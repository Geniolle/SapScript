from __future__ import annotations

import hashlib
import hmac
import json
import threading
import urllib.error
import urllib.request
import uuid
from dataclasses import asdict, dataclass, field
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any

from .audit import SapAuditLogger
from .crypto_ed25519 import Ed25519KeyRing
from .models import SapEnvironment
from .security import SapSecurityError, mask_sensitive_data
from .state_machine import ExternalApproval, compute_plan_hash


@dataclass
class ApprovalRequestRecord:
    """Pending approval request submitted by an investigation before human decision."""

    request_id: str
    investigation_id: str
    system: str
    client: str
    target_user: str
    plan_hash: str
    requested_operations: list[str]
    max_steps: int = 10
    max_breakpoints: int = 3
    status: str = "PENDING"  # PENDING | APPROVED | REJECTED | REVOKED | CONSUMED
    created_at: str = field(default_factory=lambda: datetime.now(timezone.utc).isoformat())

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


class ExternalApprovalService:
    """Independent human approval service designed to run OUTSIDE the AI agent process.

    Security boundary:
    - Holds `signing_secret` in an isolated server process (e.g. FastAPI Web Cockpit
      or dedicated local approval daemon) inaccessible to the AI agent.
    - Verifies human approver identity (separate from the AI agent identity).
    - Binds approval cryptographically to `plan_hash` (SHA-256) + `nonce` + `expires_at`.
    - Enforces atomic single-use consumption (`consume_approval`) with thread lock to
      prevent replay or race conditions.
    - Permanently blocks active debugging approvals in PRD.
    """

    def __init__(
        self,
        *,
        signing_secret: str | None = None,
        ed25519_keyring: Ed25519KeyRing | None = None,
        allow_legacy_hmac: bool = False,
        policy_version: str = "2026.1",
        store_dir: Path | str | None = None,
        audit_logger: SapAuditLogger | None = None,
        allowed_approvers: set[str] | None = None,
    ) -> None:
        if ed25519_keyring is None and (not signing_secret or len(signing_secret) < 16):
            raise ValueError(
                "ExternalApprovalService requires an Ed25519KeyRing (recommended) or a strong signing_secret (>= 16 chars)."
            )
        self._keyring: Ed25519KeyRing | None = ed25519_keyring
        self._secret: str | None = signing_secret
        # If initialized ONLY with signing_secret (legacy tests), allow HMAC unless explicitly disabled;
        # whenever Ed25519 is configured, reject legacy HMAC unless explicitly authorized.
        self._allow_legacy_hmac: bool = allow_legacy_hmac if ed25519_keyring is not None else True
        self.policy_version = policy_version
        self._lock = threading.Lock()
        self._allowed_approvers = {a.strip().upper() for a in (allowed_approvers or set()) if a.strip()}
        self.store_dir = Path(store_dir or (Path(__file__).resolve().parent.parent / "output" / "sap_debug_approval_service"))
        self.audit = audit_logger or SapAuditLogger()
        self._requests: dict[str, ApprovalRequestRecord] = {}
        self._approvals: dict[str, ExternalApproval] = {}

    @property
    def uses_ed25519(self) -> bool:
        return self._keyring is not None

    def export_public_keyring(self) -> Ed25519KeyRing:
        if self._keyring is None:
            raise SapSecurityError("Ed25519 keyring is not configured on this Approval Service.")
        return self._keyring.export_public_keyring()

    def rotate_signing_key(self, *, new_key_id: str | None = None, revoke_previous: bool = False) -> str:
        if self._keyring is None:
            raise SapSecurityError("Ed25519 keyring is not configured.")
        with self._lock:
            return self._keyring.rotate_key(new_key_id=new_key_id, revoke_previous=revoke_previous)

    def revoke_signing_key(self, key_id: str) -> None:
        if self._keyring is None:
            raise SapSecurityError("Ed25519 keyring is not configured.")
        with self._lock:
            self._keyring.revoke_key(key_id)

    def _sign_approval(self, approval: ExternalApproval) -> None:
        if self._keyring is not None:
            if not self._keyring.can_sign or not self._keyring.active_key_id:
                raise SapSecurityError("Cannot sign approval: Approval Service has no active Ed25519 private key.")
            approval.signature_algorithm = "Ed25519"
            approval.key_id = self._keyring.active_key_id
            approval.policy_version = self.policy_version
            kid, sig = self._keyring.sign(approval.canonical_payload().encode("utf-8"))
            approval.key_id = kid
            approval.signature = sig
            return
        if not self._secret:
            raise SapSecurityError("No signing key configured.")
        approval.signature_algorithm = "HMAC-SHA256"
        approval.key_id = "hmac-legacy"
        approval.policy_version = self.policy_version
        approval.signature = hmac.new(
            self._secret.encode("utf-8"),
            approval.canonical_payload().encode("utf-8"),
            hashlib.sha256,
        ).hexdigest()

    def _verify_signature(self, approval: ExternalApproval, signature: str, *, verifier_keyring: Ed25519KeyRing | None = None) -> None:
        algo = (approval.signature_algorithm or "").strip()
        if algo == "Ed25519":
            ring = verifier_keyring or self._keyring
            if ring is None:
                raise SapSecurityError("Ed25519 public keyring is required to verify Ed25519 approvals.")
            ring.verify(
                approval.canonical_payload().encode("utf-8"),
                key_id=approval.key_id,
                signature_b64=signature,
            )
            return
        if algo == "HMAC-SHA256":
            if not self._allow_legacy_hmac:
                raise SapSecurityError(
                    "Legacy HMAC-SHA256 approvals are rejected in operational Ed25519 mode without an authorized migration policy."
                )
            if not self._secret:
                raise SapSecurityError("Legacy HMAC secret not configured.")
            expected = hmac.new(
                self._secret.encode("utf-8"),
                approval.canonical_payload().encode("utf-8"),
                hashlib.sha256,
            ).hexdigest()
            if not hmac.compare_digest(signature, expected):
                raise SapSecurityError("Invalid HMAC signature (possible forgery).")
            return
        raise SapSecurityError(f"Unsupported approval signature algorithm: '{algo}'.")

    def _persist(self, approval: ExternalApproval) -> None:
        self.store_dir.mkdir(parents=True, exist_ok=True)
        path = self.store_dir / f"{approval.approval_id}.json"
        path.write_text(json.dumps(mask_sensitive_data(approval.to_dict()), indent=2, ensure_ascii=False), encoding="utf-8")

    def submit_request(
        self,
        *,
        investigation_id: str,
        system: str,
        client: str,
        target_user: str,
        debug_plan: dict[str, Any],
        requested_operations: list[str],
        max_steps: int = 10,
        max_breakpoints: int = 3,
    ) -> ApprovalRequestRecord:
        env = SapEnvironment.parse(system)
        if env == SapEnvironment.PRD:
            raise SapSecurityError("Active debugging approval requests are forbidden for PRD.")
        req = ApprovalRequestRecord(
            request_id=f"req_{uuid.uuid4().hex[:12]}",
            investigation_id=investigation_id,
            system=env.value,
            client=str(client),
            target_user=target_user.strip().upper(),
            plan_hash=compute_plan_hash(debug_plan),
            requested_operations=list(requested_operations),
            max_steps=max_steps,
            max_breakpoints=max_breakpoints,
        )
        with self._lock:
            self._requests[req.request_id] = req
        return req

    def approve_request(
        self,
        request_id: str,
        *,
        approver_identity: str,
        ttl_minutes: int = 30,
        notes: str = "",
    ) -> ExternalApproval:
        approver_norm = approver_identity.strip().upper()
        if not approver_norm or approver_norm in ("AGENT", "AI", "MCP", "SYSTEM"):
            raise SapSecurityError("Approver must be a verifiable human identity, never an AI agent.")
        if self._allowed_approvers and approver_norm not in self._allowed_approvers:
            raise SapSecurityError(f"Approver '{approver_norm}' is not in the authorized approvers list.")

        with self._lock:
            req = self._requests.get(request_id)
            if req is None:
                raise KeyError(f"Approval request not found: {request_id}")
            if req.status != "PENDING":
                raise SapSecurityError(f"Approval request '{request_id}' is not pending (status={req.status}).")

            now = datetime.now(timezone.utc)
            approval = ExternalApproval(
                approval_id=f"apr_{uuid.uuid4().hex[:12]}",
                investigation_id=req.investigation_id,
                system=req.system,
                client=req.client,
                approved_by=approver_norm,
                target_user=req.target_user,
                allowed_operations=list(req.requested_operations),
                max_steps=req.max_steps,
                max_breakpoints=req.max_breakpoints,
                created_at=now.isoformat(),
                expires_at=(now + timedelta(minutes=max(1, ttl_minutes))).isoformat(),
                notes=notes,
                plan_hash=req.plan_hash,
            )
            self._sign_approval(approval)
            req.status = "APPROVED"
            self._approvals[approval.approval_id] = approval
            self._persist(approval)

        self.audit.record(
            environment=approval.system,
            client=approval.client,
            user=approval.target_user,
            tool_name="external_approval_service",
            abap_object=approval.investigation_id,
            operation="approve_request",
            result="approved",
            approval=f"{approval.approval_id} by {approver_norm}",
        )
        return approval

    def revoke_approval(self, approval_id: str, *, revoked_by: str) -> bool:
        with self._lock:
            approval = self._approvals.get(approval_id)
            if approval is None:
                return False
            approval.revoked = True
            self._persist(approval)
        self.audit.record(
            environment=approval.system,
            client=approval.client,
            user=approval.target_user,
            tool_name="external_approval_service",
            abap_object=approval.investigation_id,
            operation="revoke_approval",
            result="revoked",
            approval=f"{approval_id} revoked by {revoked_by}",
        )
        return True

    def verify_and_consume(
        self,
        *,
        approval_id: str,
        investigation_id: str,
        system: str,
        client: str,
        user: str,
        operation: str,
        plan_hash: str,
        signature: str,
        verifier_keyring: Ed25519KeyRing | None = None,
        now: datetime | None = None,
    ) -> ExternalApproval:
        """Atomically verify signature, scope, plan_hash, expiry, revocation, and single-use consumption."""
        env = SapEnvironment.parse(system)
        if env == SapEnvironment.PRD:
            raise SapSecurityError("Active debugging is permanently blocked in PRD.")

        with self._lock:
            approval = self._approvals.get(approval_id)
            if approval is None:
                raise SapSecurityError(f"Unknown approval_id '{approval_id}'.")
            if approval.revoked:
                raise SapSecurityError(f"Approval '{approval_id}' was revoked.")
            if approval.used:
                raise SapSecurityError(f"Approval '{approval_id}' already consumed (replay blocked).")
            if approval.is_expired(now=now):
                raise SapSecurityError(f"Approval '{approval_id}' expired at {approval.expires_at}.")
            if approval.investigation_id != investigation_id:
                raise SapSecurityError("Approval investigation_id mismatch.")
            if approval.system != env.value or approval.client != str(client):
                raise SapSecurityError("Approval system/client mismatch.")
            if approval.target_user.upper() != user.strip().upper():
                raise SapSecurityError("Approval target_user mismatch.")
            if operation not in approval.allowed_operations and "*" not in approval.allowed_operations:
                raise SapSecurityError(f"Operation '{operation}' not authorized by approval '{approval_id}'.")
            if approval.plan_hash != plan_hash:
                raise SapSecurityError("Approval plan_hash mismatch; debug plan was altered.")
            self._verify_signature(approval, signature, verifier_keyring=verifier_keyring)

            # Atomic consumption
            approval.used = True
            approval.used_at = (now or datetime.now(timezone.utc)).isoformat()
            self._persist(approval)

        self.audit.record(
            environment=approval.system,
            client=approval.client,
            user=approval.target_user,
            tool_name="external_approval_service",
            abap_object=investigation_id,
            operation=f"consume:{operation}",
            result="consumed",
            approval=approval.approval_id,
        )
        return approval
