from __future__ import annotations

import os
import urllib.parse
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from .adt_client import SapAdtClient
from .approval_service import ExternalApprovalService
from .audit import SapAuditLogger
from .breakpoint_guard import BreakpointSafetyController
from .crypto_ed25519 import Ed25519KeyRing
from .debugger_client import SapDebuggerClient
from .models import SapEnvironment
from .security import SapSecurityError, SapSecurityGuard
from .session_lock import SapDebugSessionLockStore
from .state_machine import compute_plan_hash


def _parse_csv_set(raw: str) -> set[str]:
    return {item.strip().upper() for item in raw.split(",") if item.strip()}


@dataclass(frozen=True)
class GatewayPolicyConfig:
    """Execution Gateway policy enforcing authorized SAP users and strict HTTPS."""

    mode: str = "personal"  # "personal" (CSILVA) or "enterprise" (dedicated technical users)
    dedicated_users_dev: frozenset[str] = frozenset({"CSILVA"})
    dedicated_users_qad: frozenset[str] = frozenset({"CSILVA"})
    require_https_for_active_debug: bool = True
    allow_unencrypted_http_dev: bool = False
    http_authorized_by_secops: bool = False

    @classmethod
    def from_env(cls) -> "GatewayPolicyConfig":
        mode = os.getenv("SAP_DEBUG_MODE", "personal").strip().lower()
        if mode not in ("personal", "enterprise"):
            mode = "personal"
        default_dev = "CSILVA" if mode == "personal" else "Z_AIDBG_DEV"
        default_qad = "CSILVA" if mode == "personal" else "Z_AIDBG_QAD"
        dev_raw = os.getenv("SAP_DEBUG_ALLOWED_USERS_DEV") or os.getenv("SAP_DEBUG_TECH_USERS_DEV") or default_dev
        qad_raw = os.getenv("SAP_DEBUG_ALLOWED_USERS_QAD") or os.getenv("SAP_DEBUG_TECH_USERS_QAD") or default_qad
        dev_users = _parse_csv_set(dev_raw)
        qad_users = _parse_csv_set(qad_raw)
        return cls(
            mode=mode,
            dedicated_users_dev=frozenset(dev_users or {default_dev}),
            dedicated_users_qad=frozenset(qad_users or {default_qad}),
            require_https_for_active_debug=os.getenv("SAP_DEBUG_REQUIRE_HTTPS", "true").strip().lower() not in ("0", "false", "no"),
            allow_unencrypted_http_dev=os.getenv("SAP_DEBUG_ALLOW_HTTP_DEV", "false").strip().lower() in ("1", "true", "yes"),
            http_authorized_by_secops=os.getenv("SAP_DEBUG_HTTP_AUTHORIZED_BY_SECOPS", "false").strip().lower() in ("1", "true", "yes"),
        )

    def allowed_technical_users_for(self, env: SapEnvironment) -> frozenset[str]:
        if env == SapEnvironment.DEV:
            return self.dedicated_users_dev
        if env == SapEnvironment.QAD:
            return self.dedicated_users_qad
        return frozenset()


class SapDebugExecutionGateway:
    """Isolated execution gateway for controlled SAP debugging operations.

    Responsibilities:
    - Validates external human approvals (HMAC/Ed25519 signature, plan_hash, expiry, replay).
    - Enforces dedicated SAP technical user allowlist (e.g. Z_AIDBG_DEV, Z_AIDBG_QAD).
    - Blocks active debugging in PRD and on shared human consultant accounts.
    - Blocks requestUser tampering (authenticated user == requestUser == dedicated technical user).
    - Enforces strict HTTPS (SAP_ADT_BASE_URL + SAP_ADT_CA_BUNDLE, never verify=False).
    - Enforces exclusive persistent SQLite locks per (system, client, technical_user).
    - Keeps privileged credentials and signing verification outside the MCP agent boundary.
    """

    def __init__(
        self,
        *,
        approval_service: ExternalApprovalService,
        lock_store: SapDebugSessionLockStore | None = None,
        policy: GatewayPolicyConfig | None = None,
        audit_logger: SapAuditLogger | None = None,
        public_keyring: Ed25519KeyRing | None = None,
    ) -> None:
        if public_keyring is not None and public_keyring.can_sign:
            raise SapSecurityError(
                "Execution Gateway must NEVER hold an Ed25519 private key; pass export_public_keyring()."
            )
        self.approval_service = approval_service
        self.locks = lock_store or SapDebugSessionLockStore()
        self.policy = policy or GatewayPolicyConfig.from_env()
        self.audit = audit_logger or SapAuditLogger()
        self.public_keyring = public_keyring

    def validate_channel_security(self, *, environment: SapEnvironment, base_url: str, verify_ssl: bool, ca_bundle: str | None) -> None:
        parsed = urllib.parse.urlparse(base_url)
        scheme = parsed.scheme.lower()
        if not verify_ssl:
            raise SapSecurityError("TLS certificate validation (verify_ssl=True) cannot be disabled in Execution Gateway.")
        if scheme != "https":
            if (
                environment in (SapEnvironment.DEV, SapEnvironment.QAD)
                and self.policy.http_authorized_by_secops
                and not self.policy.require_https_for_active_debug
            ):
                return
            if environment == SapEnvironment.DEV and self.policy.allow_unencrypted_http_dev and not self.policy.require_https_for_active_debug:
                return
            raise SapSecurityError(
                f"Active debugging blocked on unencrypted channel '{base_url}'. "
                "Configure HTTPS (SAP_ADT_BASE_URL=https://... + SAP_ADT_CA_BUNDLE) with valid CA certificate, "
                "or obtain explicit InfoSec authorization for internal HTTP."
            )
        if ca_bundle and not Path(ca_bundle).is_file():
            raise SapSecurityError(f"Configured SAP_ADT_CA_BUNDLE does not exist: {ca_bundle}")

    def validate_dedicated_identity(
        self,
        *,
        environment: SapEnvironment,
        authenticated_user: str,
        request_user: str,
    ) -> str:
        if environment in (SapEnvironment.PRD, SapEnvironment.CUA):
            raise SapSecurityError(f"Active debugging is permanently blocked in {environment.value}.")
        auth_u = authenticated_user.strip().upper()
        req_u = request_user.strip().upper()
        if auth_u != req_u:
            raise SapSecurityError(
                f"requestUser tampering blocked: authenticated='{auth_u}' != requestUser='{req_u}'."
            )
        allowed = self.policy.allowed_technical_users_for(environment)
        if auth_u not in allowed:
            raise SapSecurityError(
                f"Debugging blocked on shared/non-dedicated SAP user '{auth_u}' in {environment.value}. "
                f"Allowed dedicated technical identities: {sorted(allowed)}."
            )
        return auth_u

    def execute_approved_debug_plan(
        self,
        *,
        investigation_id: str,
        environment: str | SapEnvironment,
        client: str,
        authenticated_user: str,
        request_user: str,
        debug_plan: dict[str, Any],
        approval_id: str,
        approval_signature: str,
        adt_client: SapAdtClient,
        step_over_count: int = 1,
        timeout_seconds: float = 15.0,
    ) -> dict[str, Any]:
        env = environment if isinstance(environment, SapEnvironment) else SapEnvironment.parse(environment)

        # 1. Dedicated technical user + anti-tampering + PRD block
        tech_user = self.validate_dedicated_identity(
            environment=env,
            authenticated_user=authenticated_user,
            request_user=request_user,
        )

        # 2. Strict HTTPS/TLS channel validation
        self.validate_channel_security(
            environment=env,
            base_url=adt_client.config.base_url,
            verify_ssl=adt_client.config.verify_ssl,
            ca_bundle=adt_client.config.ca_bundle,
        )

        # 3. External approval cryptographic verification + atomic single-use consumption
        plan_hash = compute_plan_hash(debug_plan)
        approval = self.approval_service.verify_and_consume(
            approval_id=approval_id,
            investigation_id=investigation_id,
            system=env.value,
            client=client,
            user=tech_user,
            operation="execute_debug",
            plan_hash=plan_hash,
            signature=approval_signature,
            verifier_keyring=self.public_keyring,
        )

        bps = debug_plan.get("recommended_breakpoints") or []
        if len(bps) > approval.max_breakpoints:
            raise SapSecurityError(f"Breakpoints ({len(bps)}) exceed approved limit ({approval.max_breakpoints}).")
        if step_over_count > approval.max_steps:
            raise SapSecurityError(f"Steps ({step_over_count}) exceed approved limit ({approval.max_steps}).")

        # 4. Acquire exclusive persistent SQLite lock per (system, client, tech_user)
        lock = self.locks.acquire(
            investigation_id=investigation_id,
            system=env.value,
            client=client,
            technical_user=tech_user,
            timeout_seconds=int(max(timeout_seconds * 4, 60)),
        )
        lock_id = lock["session_id"]

        sec_guard = SapSecurityGuard(
            environment=env,
            dry_run=False,
            qad_debug_approved=True,
            approval_reference=approval.approval_id,
            max_debug_steps=approval.max_steps,
        )
        bp_guard = BreakpointSafetyController(
            dedicated_technical_users=set(self.policy.allowed_technical_users_for(env))
        )
        dbg = SapDebuggerClient(
            adt_client,
            sec_guard,
            self.audit,
            debugging_mode="user",
            breakpoint_guard=bp_guard,
        )

        cleanup_ok = False
        result_payload: dict[str, Any] = {"status": "ok", "lock_id": lock_id, "steps": [], "variables": [], "stack": []}
        try:
            for bp in bps:
                res_bp = dbg.set_breakpoint(bp["uri"], int(bp["line"]), kind="external", target_user=tech_user, approved=True)
                if res_bp.get("status") != "ok":
                    raise RuntimeError(f"Breakpoint creation failed: {res_bp}")

            self.locks.heartbeat(lock_id)
            listen_res = dbg.start_listener(target_user=tech_user, timeout_seconds=timeout_seconds, approved=True)
            if listen_res.get("status") != "ok" or not listen_res.get("sessions"):
                result_payload["status"] = "inconclusive"
                result_payload["reason"] = "Breakpoint not hit within listener timeout."
                return result_payload

            debuggee_id = listen_res["sessions"][0]["debuggee_id"]
            att = dbg.attach_debug_session(debuggee_id, target_user=tech_user, approved=True)
            if att.get("status") != "ok":
                raise RuntimeError(f"Attach failed: {att}")

            st = dbg.get_call_stack(approved=True)
            result_payload["stack"] = st.get("stack", [])
            vr = dbg.get_variables(debug_plan.get("variables_to_inspect", []), include_system_vars=True, approved=True)
            result_payload["variables"] = vr.get("variables", [])

            for _ in range(step_over_count):
                s_res = dbg.step_over(approved=True)
                result_payload["steps"].append(s_res.get("status"))
                if s_res.get("status") != "ok":
                    break
            return result_payload
        finally:
            try:
                det = dbg.detach(cleanup_breakpoints=True, stop_listener=True, approved=True)
                cleanup_ok = det.get("status") == "ok" and dbg.list_breakpoints()["count"] == 0
            except Exception as exc:
                cleanup_ok = False
                self.locks.mark_cleanup_required(lock_id, reason=str(exc))
            if cleanup_ok:
                self.locks.release(lock_id, details="Detached and cleaned all breakpoints/listeners")
            else:
                self.locks.mark_cleanup_required(lock_id, reason="Cleanup incomplete")
