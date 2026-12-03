from __future__ import annotations

import hashlib
import hmac
import json
import os
import secrets
import sqlite3
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Iterator

from fastapi import HTTPException, Request

ROLE_VIEWER = "VIEWER"
ROLE_INVESTIGATOR = "INVESTIGATOR"
ROLE_APPROVER = "SAP_DEBUG_APPROVER"
ROLE_LEAD = "SAP_LEAD"
ROLE_ADMIN = "ADMIN"

READ_ROLES = frozenset({ROLE_VIEWER, ROLE_INVESTIGATOR, ROLE_APPROVER, ROLE_LEAD, ROLE_ADMIN})
INVESTIGATE_ROLES = frozenset({ROLE_INVESTIGATOR, ROLE_APPROVER, ROLE_LEAD, ROLE_ADMIN})
APPROVE_ROLES = frozenset({ROLE_APPROVER, ROLE_LEAD, ROLE_ADMIN})

SESSION_COOKIE_NAME = "sap_dbg_session"


@dataclass(frozen=True)
class AuthenticatedPrincipal:
    username: str
    role: str
    session_id: str
    csrf_token: str
    auth_method: str  # "cookie" or "bearer"


def _hash_secret(secret_value: str, salt_hex: str) -> str:
    dk = hashlib.pbkdf2_hmac("sha256", secret_value.encode("utf-8"), bytes.fromhex(salt_hex), 120_000)
    return dk.hex()


class SapDebugAuthManager:
    """Server-side individual identity, RBAC, session expiration, revocation, and CSRF manager.

    Security guarantees:
    - Never trusts client-supplied identity or role headers (X-Approver-User, X-Approver-Role).
    - Identity and role are resolved EXCLUSIVELY from server-side verified sessions/accounts.
    - Enforces session expiration, immediate revocation, and CSRF protection for cookie sessions.
    - Does not rely on AI-name blacklists as an authentication mechanism.
    """

    def __init__(self, db_path: Path | str | None = None, *, session_ttl_minutes: int = 60) -> None:
        if db_path is None:
            db_path = Path(__file__).resolve().parents[2] / "output" / "sap_debug_auth.sqlite3"
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.session_ttl_minutes = max(5, int(session_ttl_minutes))
        self._init_schema()
        self._sync_env_accounts()

    @contextmanager
    def _connect(self) -> Iterator[sqlite3.Connection]:
        conn = sqlite3.connect(str(self.db_path), timeout=10.0, isolation_level="IMMEDIATE")
        conn.row_factory = sqlite3.Row
        try:
            yield conn
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    def _init_schema(self) -> None:
        with self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS auth_users (
                    username TEXT PRIMARY KEY,
                    role TEXT NOT NULL,
                    salt_hex TEXT NOT NULL,
                    secret_hash TEXT NOT NULL,
                    active INTEGER NOT NULL DEFAULT 1,
                    created_at TEXT NOT NULL
                );
                CREATE TABLE IF NOT EXISTS auth_sessions (
                    session_id TEXT PRIMARY KEY,
                    token_hash TEXT NOT NULL UNIQUE,
                    username TEXT NOT NULL,
                    role TEXT NOT NULL,
                    csrf_token TEXT NOT NULL,
                    created_at TEXT NOT NULL,
                    expires_at TEXT NOT NULL,
                    revoked INTEGER NOT NULL DEFAULT 0
                );
                """
            )

    def register_user(self, *, username: str, role: str, secret: str) -> None:
        uname = username.strip().upper()
        r = role.strip().upper()
        if not uname or len(uname) < 2:
            raise ValueError("Invalid username.")
        if r not in READ_ROLES:
            raise ValueError(f"Unsupported role '{r}'.")
        if not secret or len(secret) < 8:
            raise ValueError("User secret must be at least 8 characters.")
        salt_hex = secrets.token_hex(16)
        sec_hash = _hash_secret(secret, salt_hex)
        now = datetime.now(timezone.utc).isoformat()
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO auth_users (username, role, salt_hex, secret_hash, active, created_at)
                VALUES (?, ?, ?, ?, 1, ?)
                ON CONFLICT(username) DO UPDATE SET
                    role = excluded.role,
                    salt_hex = excluded.salt_hex,
                    secret_hash = excluded.secret_hash,
                    active = 1
                """,
                (uname, r, salt_hex, sec_hash, now),
            )

    def _sync_env_accounts(self) -> None:
        """Load individual user definitions from SAP_DEBUG_USERS_JSON if configured."""
        raw = os.getenv("SAP_DEBUG_USERS_JSON", "").strip()
        if not raw:
            return
        try:
            items = json.loads(raw)
        except Exception:
            return
        if not isinstance(items, list):
            return
        for item in items:
            if not isinstance(item, dict):
                continue
            uname = str(item.get("username", "")).strip()
            role = str(item.get("role", "")).strip()
            sec = str(item.get("secret", "")).strip()
            if uname and role in READ_ROLES and len(sec) >= 8:
                self.register_user(username=uname, role=role, secret=sec)

    def authenticate_and_create_session(
        self,
        *,
        username: str,
        secret: str,
        ttl_minutes: int | None = None,
    ) -> dict[str, Any]:
        uname = username.strip().upper()
        with self._connect() as conn:
            row = conn.execute(
                "SELECT username, role, salt_hex, secret_hash, active FROM auth_users WHERE username = ?",
                (uname,),
            ).fetchone()
            if row is None or not row["active"]:
                raise HTTPException(status_code=401, detail="Credenciais individuais inválidas.")
            expected = _hash_secret(secret, row["salt_hex"])
            if not hmac.compare_digest(expected, row["secret_hash"]):
                raise HTTPException(status_code=401, detail="Credenciais individuais inválidas.")

            raw_token = secrets.token_urlsafe(32)
            token_hash = hashlib.sha256(raw_token.encode("utf-8")).hexdigest()
            session_id = f"sess_{secrets.token_hex(8)}"
            csrf_token = secrets.token_urlsafe(24)
            now = datetime.now(timezone.utc)
            ttl = max(1, int(ttl_minutes if ttl_minutes is not None else self.session_ttl_minutes))
            expires_at = (now + timedelta(minutes=ttl)).isoformat()

            conn.execute(
                """
                INSERT INTO auth_sessions
                (session_id, token_hash, username, role, csrf_token, created_at, expires_at, revoked)
                VALUES (?, ?, ?, ?, ?, ?, ?, 0)
                """,
                (session_id, token_hash, row["username"], row["role"], csrf_token, now.isoformat(), expires_at),
            )
            return {
                "session_id": session_id,
                "token": raw_token,
                "csrf_token": csrf_token,
                "username": row["username"],
                "role": row["role"],
                "expires_at": expires_at,
            }

    def revoke_session(self, session_id: str) -> bool:
        with self._connect() as conn:
            cur = conn.execute("UPDATE auth_sessions SET revoked = 1 WHERE session_id = ?", (session_id,))
            return cur.rowcount > 0

    def verify_request(
        self,
        request: Request,
        *,
        allowed_roles: frozenset[str],
        require_csrf: bool = False,
        now: datetime | None = None,
    ) -> AuthenticatedPrincipal:
        # Detect and reject spoofed legacy client-supplied identity/role headers
        spoofed_headers = [
            h for h in ("x-approver-user", "x-approver-role", "x-approver-token") if request.headers.get(h)
        ]
        if spoofed_headers:
            raise HTTPException(
                status_code=403,
                detail=(
                    f"Headers de identidade/função fornecidos pelo cliente ({', '.join(spoofed_headers)}) "
                    "são rejeitados. Utilize sessão autenticada ou token individual verificável pelo servidor."
                ),
            )

        raw_token = ""
        auth_method = ""
        auth_hdr = (request.headers.get("authorization") or "").strip()
        if auth_hdr.lower().startswith("bearer "):
            raw_token = auth_hdr[7:].strip()
            auth_method = "bearer"
        elif request.cookies.get(SESSION_COOKIE_NAME):
            raw_token = request.cookies.get(SESSION_COOKIE_NAME, "").strip()
            auth_method = "cookie"

        if not raw_token:
            raise HTTPException(status_code=401, detail="Autenticação individual obrigatória.")

        token_hash = hashlib.sha256(raw_token.encode("utf-8")).hexdigest()
        with self._connect() as conn:
            row = conn.execute(
                """
                SELECT s.session_id, s.username, s.role, s.csrf_token, s.expires_at, s.revoked, u.active
                FROM auth_sessions s
                JOIN auth_users u ON u.username = s.username
                WHERE s.token_hash = ?
                """,
                (token_hash,),
            ).fetchone()

        if row is None or not row["active"]:
            raise HTTPException(status_code=401, detail="Sessão inválida ou utilizador inativo.")
        if row["revoked"]:
            raise HTTPException(status_code=401, detail="Sessão revogada.")

        current = now or datetime.now(timezone.utc)
        exp = datetime.fromisoformat(row["expires_at"])
        if exp.tzinfo is None:
            exp = exp.replace(tzinfo=timezone.utc)
        if current > exp:
            raise HTTPException(status_code=401, detail="Sessão expirada.")

        if require_csrf and auth_method == "cookie":
            sent_csrf = (request.headers.get("x-csrf-token") or "").strip()
            if not sent_csrf or not hmac.compare_digest(sent_csrf, row["csrf_token"]):
                raise HTTPException(status_code=403, detail="Falha na validação CSRF (X-CSRF-Token inválido ou ausente).")

        if row["role"] not in allowed_roles:
            raise HTTPException(
                status_code=403,
                detail=f"Perfil '{row['role']}' sem autorização para esta operação.",
            )

        return AuthenticatedPrincipal(
            username=row["username"],
            role=row["role"],
            session_id=row["session_id"],
            csrf_token=row["csrf_token"],
            auth_method=auth_method,
        )
