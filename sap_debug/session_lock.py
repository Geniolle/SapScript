from __future__ import annotations

import sqlite3
import uuid
from contextlib import contextmanager
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Iterator

from .security import SapSecurityError


class SapDebugSessionLockStore:
    """Persistent SQLite lock store enforcing exclusive SAP debug sessions per (system, client, technical_user).

    Guarantees:
    - Exclusive session lock per (system, client, technical_user) across restarts.
    - Heartbeat & timeout tracking.
    - Blocks new sessions whenever ANY resource for that identity is in CLEANUP_REQUIRED.
    - Reconciles orphaned active sessions after service restart by marking them CLEANUP_REQUIRED
      (never silently repeating unknown SAP operations).
    """

    def __init__(self, db_path: Path | str | None = None) -> None:
        if db_path is None:
            db_path = Path(__file__).resolve().parent.parent / "output" / "sap_debug_gateway.sqlite3"
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._init_schema()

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
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS debug_session_locks (
                    session_id TEXT PRIMARY KEY,
                    investigation_id TEXT NOT NULL,
                    system TEXT NOT NULL,
                    client TEXT NOT NULL,
                    technical_user TEXT NOT NULL,
                    state TEXT NOT NULL,
                    stage TEXT NOT NULL DEFAULT 'LOCK_ACQUIRED',
                    acquired_at TEXT NOT NULL,
                    heartbeat_at TEXT NOT NULL,
                    expires_at TEXT NOT NULL,
                    released_at TEXT DEFAULT '',
                    details TEXT DEFAULT ''
                )
                """
            )
            cols = {row["name"] for row in conn.execute("PRAGMA table_info(debug_session_locks)").fetchall()}
            if "stage" not in cols:
                conn.execute("ALTER TABLE debug_session_locks ADD COLUMN stage TEXT NOT NULL DEFAULT 'LOCK_ACQUIRED'")

    def acquire(
        self,
        *,
        investigation_id: str,
        system: str,
        client: str,
        technical_user: str,
        timeout_seconds: int = 120,
    ) -> dict[str, Any]:
        sys_u = system.strip().upper()
        cli_s = str(client).strip()
        usr_u = technical_user.strip().upper()
        now = datetime.now(timezone.utc)

        with self._connect() as conn:
            # 1. Block if ANY pending CLEANUP_REQUIRED exists for this technical identity
            cleanup_row = conn.execute(
                """
                SELECT session_id, investigation_id FROM debug_session_locks
                WHERE system = ? AND client = ? AND technical_user = ? AND state = 'CLEANUP_REQUIRED'
                LIMIT 1
                """,
                (sys_u, cli_s, usr_u),
            ).fetchone()
            if cleanup_row is not None:
                raise SapSecurityError(
                    f"New debug sessions blocked for {sys_u}/{cli_s}/{usr_u}: "
                    f"session '{cleanup_row['session_id']}' (investigation '{cleanup_row['investigation_id']}') "
                    "is in CLEANUP_REQUIRED state."
                )

            # 2. Check for active non-expired lock; expire timed-out locks into CLEANUP_REQUIRED
            active_rows = conn.execute(
                """
                SELECT session_id, investigation_id, expires_at FROM debug_session_locks
                WHERE system = ? AND client = ? AND technical_user = ? AND state = 'ACTIVE'
                """,
                (sys_u, cli_s, usr_u),
            ).fetchall()
            for row in active_rows:
                exp = datetime.fromisoformat(row["expires_at"])
                if exp.tzinfo is None:
                    exp = exp.replace(tzinfo=timezone.utc)
                if now > exp:
                    conn.execute(
                        "UPDATE debug_session_locks SET state = 'CLEANUP_REQUIRED', details = 'Session timed out' WHERE session_id = ?",
                        (row["session_id"],),
                    )
                    conn.commit()
                    raise SapSecurityError(
                        f"Previous session '{row['session_id']}' timed out and entered CLEANUP_REQUIRED; "
                        "explicit cleanup is required before acquiring a new lock."
                    )
                raise SapSecurityError(
                    f"Concurrent session blocked: {sys_u}/{cli_s}/{usr_u} is already locked by "
                    f"session '{row['session_id']}' (investigation '{row['investigation_id']}')."
                )

            session_id = f"lck_{uuid.uuid4().hex[:12]}"
            expires_at = (now + timedelta(seconds=max(10, int(timeout_seconds)))).isoformat()
            conn.execute(
                """
                INSERT INTO debug_session_locks
                (session_id, investigation_id, system, client, technical_user, state, acquired_at, heartbeat_at, expires_at)
                VALUES (?, ?, ?, ?, ?, 'ACTIVE', ?, ?, ?)
                """,
                (session_id, investigation_id, sys_u, cli_s, usr_u, now.isoformat(), now.isoformat(), expires_at),
            )
            return {
                "session_id": session_id,
                "investigation_id": investigation_id,
                "system": sys_u,
                "client": cli_s,
                "technical_user": usr_u,
                "state": "ACTIVE",
                "expires_at": expires_at,
            }

    def heartbeat(self, session_id: str, *, extend_seconds: int = 120) -> dict[str, Any]:
        now = datetime.now(timezone.utc)
        new_exp = (now + timedelta(seconds=max(10, int(extend_seconds)))).isoformat()
        with self._connect() as conn:
            cur = conn.execute(
                "UPDATE debug_session_locks SET heartbeat_at = ?, expires_at = ? WHERE session_id = ? AND state = 'ACTIVE'",
                (now.isoformat(), new_exp, session_id),
            )
            if cur.rowcount == 0:
                raise SapSecurityError(f"Cannot heartbeat inactive or unknown session '{session_id}'.")
        return {"session_id": session_id, "heartbeat_at": now.isoformat(), "expires_at": new_exp}

    def update_stage(self, session_id: str, stage: str, *, details: str = "") -> None:
        """Persist current execution checkpoint stage for crash recovery (never replay unknown SAP state)."""
        now = datetime.now(timezone.utc).isoformat()
        with self._connect() as conn:
            cur = conn.execute(
                "UPDATE debug_session_locks SET stage = ?, heartbeat_at = ?, details = ? WHERE session_id = ? AND state = 'ACTIVE'",
                (stage.strip().upper(), now, details[:300], session_id),
            )
            if cur.rowcount == 0:
                raise SapSecurityError(f"Cannot update stage on inactive or unknown session '{session_id}'.")

    def mark_cleanup_required(self, session_id: str, *, reason: str = "") -> None:
        with self._connect() as conn:
            conn.execute(
                "UPDATE debug_session_locks SET state = 'CLEANUP_REQUIRED', details = ? WHERE session_id = ?",
                (reason[:300], session_id),
            )

    def release(self, session_id: str, *, details: str = "Released cleanly") -> None:
        now = datetime.now(timezone.utc).isoformat()
        with self._connect() as conn:
            conn.execute(
                "UPDATE debug_session_locks SET state = 'RELEASED', released_at = ?, details = ? WHERE session_id = ?",
                (now, details[:300], session_id),
            )

    def reconcile_after_restart(self) -> list[str]:
        """Mark any leftover ACTIVE sessions from a crashed process as CLEANUP_REQUIRED (preserving last stage)."""
        reconciled: list[str] = []
        with self._connect() as conn:
            rows = conn.execute("SELECT session_id, stage FROM debug_session_locks WHERE state = 'ACTIVE'").fetchall()
            for r in rows:
                sid = r["session_id"]
                last_stage = r["stage"] or "UNKNOWN"
                conn.execute(
                    "UPDATE debug_session_locks SET state = 'CLEANUP_REQUIRED', details = ? WHERE session_id = ?",
                    (f"Orphaned after service restart at stage={last_stage}; manual/controlled cleanup required", sid),
                )
                reconciled.append(sid)
        return reconciled

    def list_locks(self, *, state: str | None = None) -> list[dict[str, Any]]:
        with self._connect() as conn:
            if state:
                rows = conn.execute(
                    "SELECT * FROM debug_session_locks WHERE state = ? ORDER BY acquired_at DESC LIMIT 100",
                    (state.strip().upper(),),
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM debug_session_locks ORDER BY acquired_at DESC LIMIT 100"
                ).fetchall()
            return [dict(r) for r in rows]
