from __future__ import annotations

import base64
import json
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from cryptography.exceptions import InvalidSignature
from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.asymmetric.ed25519 import (
    Ed25519PrivateKey,
    Ed25519PublicKey,
)

from .security import SapSecurityError


class Ed25519KeyRing:
    """Asymmetric Ed25519 keyring with strict separation of signing (private) and verification (public).

    Architecture:
    - Approval Service holds the active private key (never exposed to MCP Server or AI agents).
    - Execution Gateway holds ONLY the public keyring (`verify_only=True`) and cannot sign approvals.
    - Supports key rotation (`rotate_key`), `key_id` tagging, and immediate key revocation (`revoke_key`).
    """

    def __init__(
        self,
        *,
        active_key_id: str | None = None,
        private_key: Ed25519PrivateKey | None = None,
        public_keys: dict[str, Ed25519PublicKey] | None = None,
        revoked_key_ids: set[str] | None = None,
    ) -> None:
        self._active_key_id: str | None = active_key_id
        self._private_key: Ed25519PrivateKey | None = private_key
        self._public_keys: dict[str, Ed25519PublicKey] = dict(public_keys or {})
        self._revoked_key_ids: set[str] = set(revoked_key_ids or set())
        if private_key is not None and active_key_id:
            self._public_keys[active_key_id] = private_key.public_key()

    @classmethod
    def generate(cls, *, key_id: str | None = None) -> "Ed25519KeyRing":
        """Generate a new signing keyring (Approval Service side)."""
        kid = key_id or f"ed25519_{datetime.now(timezone.utc).strftime('%Y%m%d')}_{uuid.uuid4().hex[:8]}"
        priv = Ed25519PrivateKey.generate()
        return cls(active_key_id=kid, private_key=priv, public_keys={kid: priv.public_key()})

    @property
    def active_key_id(self) -> str | None:
        return self._active_key_id

    @property
    def can_sign(self) -> bool:
        return self._private_key is not None and bool(self._active_key_id)

    @property
    def revoked_key_ids(self) -> frozenset[str]:
        return frozenset(self._revoked_key_ids)

    @property
    def known_key_ids(self) -> list[str]:
        return sorted(self._public_keys.keys())

    def rotate_key(self, *, new_key_id: str | None = None, revoke_previous: bool = False) -> str:
        """Rotate to a fresh Ed25519 keypair. Previous public key remains verifiable unless revoked."""
        if not self.can_sign:
            raise SapSecurityError("Cannot rotate key on a verify-only Ed25519 keyring.")
        prev_kid = self._active_key_id
        kid = new_key_id or f"ed25519_{datetime.now(timezone.utc).strftime('%Y%m%d')}_{uuid.uuid4().hex[:8]}"
        priv = Ed25519PrivateKey.generate()
        self._private_key = priv
        self._active_key_id = kid
        self._public_keys[kid] = priv.public_key()
        if revoke_previous and prev_kid:
            self._revoked_key_ids.add(prev_kid)
        return kid

    def revoke_key(self, key_id: str) -> None:
        """Immediately revoke a key_id so any approval signed by it is rejected."""
        self._revoked_key_ids.add(key_id)
        if self._active_key_id == key_id:
            self._private_key = None
            self._active_key_id = None

    def sign(self, payload: bytes) -> tuple[str, str]:
        """Sign canonical bytes with the active private key; returns (key_id, base64url_signature)."""
        if not self.can_sign or self._private_key is None or not self._active_key_id:
            raise SapSecurityError("Ed25519 signing key is not available in this component (verify-only).")
        if self._active_key_id in self._revoked_key_ids:
            raise SapSecurityError(f"Active Ed25519 key '{self._active_key_id}' is revoked.")
        raw_sig = self._private_key.sign(payload)
        return self._active_key_id, base64.urlsafe_b64encode(raw_sig).decode("ascii")

    def verify(self, payload: bytes, *, key_id: str, signature_b64: str) -> None:
        """Verify an Ed25519 signature using the public key for key_id. Raises SapSecurityError on failure."""
        if not key_id:
            raise SapSecurityError("Missing Ed25519 key_id on approval.")
        if key_id in self._revoked_key_ids:
            raise SapSecurityError(f"Ed25519 key '{key_id}' has been revoked.")
        pub = self._public_keys.get(key_id)
        if pub is None:
            raise SapSecurityError(f"Unknown Ed25519 key_id '{key_id}'.")
        try:
            raw_sig = base64.urlsafe_b64decode(signature_b64.encode("ascii"))
            pub.verify(raw_sig, payload)
        except (InvalidSignature, ValueError, TypeError) as exc:
            raise SapSecurityError("Invalid Ed25519 approval signature.") from exc

    def export_public_keyring(self) -> "Ed25519KeyRing":
        """Return a verify-only keyring containing ONLY public keys and revocations (for Execution Gateway)."""
        return Ed25519KeyRing(
            active_key_id=None,
            private_key=None,
            public_keys=dict(self._public_keys),
            revoked_key_ids=set(self._revoked_key_ids),
        )

    def save_private_key(self, path: Path | str) -> None:
        """Persist private key PEM (for Approval Service directory only)."""
        if self._private_key is None or not self._active_key_id:
            raise SapSecurityError("No private key to save.")
        out = Path(path)
        out.parent.mkdir(parents=True, exist_ok=True)
        pem = self._private_key.private_bytes(
            encoding=serialization.Encoding.PEM,
            format=serialization.PrivateFormat.PKCS8,
            encryption_algorithm=serialization.NoEncryption(),
        )
        out.write_bytes(pem)

    def save_public_keyring_json(self, path: Path | str) -> None:
        """Persist public keys and revoked key IDs as JSON (safe to share with Execution Gateway)."""
        out = Path(path)
        out.parent.mkdir(parents=True, exist_ok=True)
        payload: dict[str, Any] = {
            "revoked_key_ids": sorted(self._revoked_key_ids),
            "public_keys": {
                kid: pub.public_bytes(
                    encoding=serialization.Encoding.PEM,
                    format=serialization.PublicFormat.SubjectPublicKeyInfo,
                ).decode("ascii")
                for kid, pub in sorted(self._public_keys.items())
            },
        }
        out.write_text(json.dumps(payload, indent=2), encoding="utf-8")

    @classmethod
    def load_verify_only(cls, public_keyring_json: Path | str) -> "Ed25519KeyRing":
        """Load a verify-only keyring from a public keys JSON file (Execution Gateway side)."""
        data = json.loads(Path(public_keyring_json).read_text(encoding="utf-8"))
        pub_keys: dict[str, Ed25519PublicKey] = {}
        for kid, pem_str in (data.get("public_keys") or {}).items():
            loaded = serialization.load_pem_public_key(pem_str.encode("ascii"))
            if not isinstance(loaded, Ed25519PublicKey):
                raise SapSecurityError(f"Key '{kid}' is not an Ed25519 public key.")
            pub_keys[kid] = loaded
        return cls(
            active_key_id=None,
            private_key=None,
            public_keys=pub_keys,
            revoked_key_ids=set(data.get("revoked_key_ids") or []),
        )

    @classmethod
    def load_signing(
        cls,
        *,
        active_key_id: str,
        private_key_pem_path: Path | str,
        public_keyring_json: Path | str | None = None,
    ) -> "Ed25519KeyRing":
        """Load signing keyring (Approval Service side)."""
        loaded_priv = serialization.load_pem_private_key(
            Path(private_key_pem_path).read_bytes(),
            password=None,
        )
        if not isinstance(loaded_priv, Ed25519PrivateKey):
            raise SapSecurityError("Loaded private key is not an Ed25519PrivateKey.")
        pub_keys: dict[str, Ed25519PublicKey] = {active_key_id: loaded_priv.public_key()}
        revoked: set[str] = set()
        if public_keyring_json and Path(public_keyring_json).is_file():
            existing = cls.load_verify_only(public_keyring_json)
            pub_keys.update(existing._public_keys)
            revoked.update(existing._revoked_key_ids)
        return cls(
            active_key_id=active_key_id,
            private_key=loaded_priv,
            public_keys=pub_keys,
            revoked_key_ids=revoked,
        )
