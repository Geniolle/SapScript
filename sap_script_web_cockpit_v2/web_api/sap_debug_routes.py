from __future__ import annotations

import json
import os
import sys
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from fastapi import APIRouter, HTTPException, Request, Response
from pydantic import BaseModel, Field

_REPO_ROOT = Path(__file__).resolve().parents[2]
if str(_REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(_REPO_ROOT))

from sap_debug.approval_service import ExternalApprovalService
from sap_debug.audit import SapAuditLogger
from sap_debug.crypto_ed25519 import Ed25519KeyRing
from sap_debug.finance_profiles import interpret_problem_description
from sap_debug.models import SapEnvironment
from sap_debug.security import SapSecurityError, mask_sensitive_data
from sap_debug.session_lock import SapDebugSessionLockStore
from sap_debug.state_machine import (
    InvestigationRecord,
    InvestigationState,
    InvestigationStore,
    compute_plan_hash,
)
from web_api.sap_debug_auth import (
    APPROVE_ROLES,
    INVESTIGATE_ROLES,
    READ_ROLES,
    SESSION_COOKIE_NAME,
    AuthenticatedPrincipal,
    SapDebugAuthManager,
)

router = APIRouter(prefix="/api/sap-debugger", tags=["sap-ai-debugger"])

_SINGLETON_KEYRING: Ed25519KeyRing | None = None
_SINGLETON_APPROVAL_SVC: ExternalApprovalService | None = None
_SINGLETON_AUTH_MGR: SapDebugAuthManager | None = None


def _get_ed25519_keyring(base_dir: Path) -> Ed25519KeyRing:
    global _SINGLETON_KEYRING
    if _SINGLETON_KEYRING is not None:
        return _SINGLETON_KEYRING
    priv_path = Path(os.getenv("SAP_DEBUG_ED25519_PRIVATE_KEY", str(base_dir / "sap_debug_ed25519_priv.pem")))
    pub_path = Path(os.getenv("SAP_DEBUG_ED25519_PUBLIC_KEYRING", str(base_dir / "sap_debug_ed25519_pub.json")))
    kid_path = base_dir / "sap_debug_ed25519_active_kid.txt"
    if priv_path.is_file() and kid_path.is_file():
        active_kid = kid_path.read_text(encoding="utf-8").strip()
        _SINGLETON_KEYRING = Ed25519KeyRing.load_signing(
            active_key_id=active_kid,
            private_key_pem_path=priv_path,
            public_keyring_json=pub_path if pub_path.is_file() else None,
        )
    else:
        ring = Ed25519KeyRing.generate()
        ring.save_private_key(priv_path)
        ring.save_public_keyring_json(pub_path)
        kid_path.write_text(ring.active_key_id or "", encoding="utf-8")
        _SINGLETON_KEYRING = ring
    return _SINGLETON_KEYRING


def _get_runtime_components() -> tuple[
    InvestigationStore,
    ExternalApprovalService,
    SapDebugSessionLockStore,
    SapAuditLogger,
    SapDebugAuthManager,
]:
    global _SINGLETON_APPROVAL_SVC, _SINGLETON_AUTH_MGR
    base = Path(os.getenv("SAP_DEBUG_DATA_DIR", str(_REPO_ROOT / "output")))
    inv_store = InvestigationStore(base / "sap_debug_investigations")
    lock_store = SapDebugSessionLockStore(base / "sap_debug_gateway.sqlite3")
    audit = SapAuditLogger(base / "sap_debug_audit.jsonl")

    if _SINGLETON_APPROVAL_SVC is None:
        ring = _get_ed25519_keyring(base / "sap_debug_keys")
        _SINGLETON_APPROVAL_SVC = ExternalApprovalService(
            ed25519_keyring=ring,
            allow_legacy_hmac=False,
            store_dir=base / "sap_debug_approvals",
            audit_logger=audit,
        )
    if _SINGLETON_AUTH_MGR is None:
        _SINGLETON_AUTH_MGR = SapDebugAuthManager(base / "sap_debug_auth.sqlite3")
    return inv_store, _SINGLETON_APPROVAL_SVC, lock_store, audit, _SINGLETON_AUTH_MGR


def _load_all_investigations(store: InvestigationStore) -> list[InvestigationRecord]:
    if not store.store_dir.exists():
        return []
    records: list[InvestigationRecord] = []
    for path in sorted(store.store_dir.glob("*.json"), key=lambda p: p.stat().st_mtime, reverse=True):
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            records.append(InvestigationRecord(**data))
        except Exception:
            continue
    return records


def _audit_auth_failure(audit: SapAuditLogger, request: Request, exc: HTTPException, operation: str) -> None:
    audit.record(
        environment="COCKPIT",
        client="000",
        user=request.headers.get("x-approver-user", "ANONYMOUS"),
        tool_name="cockpit_web_auth",
        abap_object=operation,
        operation=operation,
        result=f"denied_{exc.status_code}",
        error=str(exc.detail),
    )


def _authorize(
    request: Request,
    auth_mgr: SapDebugAuthManager,
    audit: SapAuditLogger,
    *,
    allowed_roles: frozenset[str],
    operation: str,
    require_csrf: bool = False,
) -> AuthenticatedPrincipal:
    try:
        return auth_mgr.verify_request(request, allowed_roles=allowed_roles, require_csrf=require_csrf)
    except HTTPException as exc:
        _audit_auth_failure(audit, request, exc, operation)
        raise


class LoginRequest(BaseModel):
    username: str = Field(..., min_length=2, max_length=64)
    secret: str = Field(..., min_length=8, max_length=256)
    ttl_minutes: int = Field(default=60, ge=5, le=480)


class CreateInvestigationRequest(BaseModel):
    problem_description: str = Field(..., min_length=5, max_length=2000)
    system: str = Field(default="DEV")
    client: str = Field(default="100")
    user: str = Field(default="CSILVA")
    message_class: str | None = None
    message_number: str | None = None


class ApproveInvestigationRequest(BaseModel):
    ttl_minutes: int = Field(default=30, ge=1, le=240)
    max_steps: int = Field(default=10, ge=1, le=50)
    max_breakpoints: int = Field(default=3, ge=1, le=10)
    interactive_mode: bool = False
    notes: str = ""


class RejectOrCancelRequest(BaseModel):
    reason: str = "Cancelado pelo consultor via Cockpit Web"


# ---------------------------------------------------------------------------
# Authentication Endpoints (Individual Verified Sessions + CSRF + Revocation)
# ---------------------------------------------------------------------------


@router.post("/auth/login")
def api_sap_debugger_login(payload: LoginRequest, response: Response) -> dict[str, Any]:
    _, _, _, audit, auth_mgr = _get_runtime_components()
    try:
        sess = auth_mgr.authenticate_and_create_session(
            username=payload.username,
            secret=payload.secret,
            ttl_minutes=payload.ttl_minutes,
        )
    except HTTPException as exc:
        audit.record(
            environment="COCKPIT",
            client="000",
            user=payload.username.strip().upper(),
            tool_name="cockpit_web_auth",
            abap_object="login",
            operation="login",
            result="failed",
            error=str(exc.detail),
        )
        raise

    response.set_cookie(
        key=SESSION_COOKIE_NAME,
        value=sess["token"],
        httponly=True,
        samesite="strict",
        secure=os.getenv("SAP_DEBUG_COOKIE_SECURE", "false").lower() in ("1", "true", "yes"),
        max_age=payload.ttl_minutes * 60,
    )
    audit.record(
        environment="COCKPIT",
        client="000",
        user=sess["username"],
        tool_name="cockpit_web_auth",
        abap_object=sess["session_id"],
        operation="login",
        result="ok",
    )
    return {
        "status": "ok",
        "session_id": sess["session_id"],
        "username": sess["username"],
        "role": sess["role"],
        "csrf_token": sess["csrf_token"],
        "expires_at": sess["expires_at"],
        "access_token": sess["token"],
    }


@router.post("/auth/logout")
def api_sap_debugger_logout(request: Request, response: Response) -> dict[str, Any]:
    _, _, _, audit, auth_mgr = _get_runtime_components()
    principal = _authorize(request, auth_mgr, audit, allowed_roles=READ_ROLES, operation="logout", require_csrf=True)
    auth_mgr.revoke_session(principal.session_id)
    response.delete_cookie(SESSION_COOKIE_NAME)
    audit.record(
        environment="COCKPIT",
        client="000",
        user=principal.username,
        tool_name="cockpit_web_auth",
        abap_object=principal.session_id,
        operation="logout",
        result="revoked",
    )
    return {"status": "ok", "revoked": True}


@router.get("/auth/me")
def api_sap_debugger_me(request: Request) -> dict[str, Any]:
    _, _, _, audit, auth_mgr = _get_runtime_components()
    principal = _authorize(request, auth_mgr, audit, allowed_roles=READ_ROLES, operation="auth_me")
    return {
        "status": "ok",
        "username": principal.username,
        "role": principal.role,
        "session_id": principal.session_id,
        "csrf_token": principal.csrf_token,
    }


# ---------------------------------------------------------------------------
# Protected SAP AI Debugger Endpoints
# ---------------------------------------------------------------------------


@router.get("/dashboard")
def api_sap_debugger_dashboard(request: Request) -> dict[str, Any]:
    inv_store, _, lock_store, audit, auth_mgr = _get_runtime_components()
    _authorize(request, auth_mgr, audit, allowed_roles=READ_ROLES, operation="dashboard")
    records = _load_all_investigations(inv_store)
    locks = lock_store.list_locks()

    open_states = {
        InvestigationState.CREATED.value,
        InvestigationState.DISCOVERING.value,
        InvestigationState.COLLECTING_EVIDENCE.value,
        InvestigationState.ANALYZING_SOURCE.value,
        InvestigationState.BUILDING_HYPOTHESES.value,
        InvestigationState.PLANNING_DEBUG.value,
        InvestigationState.WAITING_APPROVAL.value,
        InvestigationState.WAITING_BREAKPOINT.value,
        InvestigationState.SESSION_ATTACHED.value,
        InvestigationState.INSPECTING.value,
        InvestigationState.STEPPING.value,
        InvestigationState.ANALYZING_RUNTIME.value,
        InvestigationState.CLEANING_UP.value,
    }

    by_module: dict[str, int] = {}
    by_env: dict[str, int] = {}
    durations_sec: list[float] = []
    open_cnt = completed_cnt = inconclusive_cnt = failed_cnt = waiting_apr_cnt = 0

    for rec in records:
        if rec.state in open_states:
            open_cnt += 1
        if rec.state == InvestigationState.COMPLETED.value:
            completed_cnt += 1
        elif rec.state == InvestigationState.INCONCLUSIVE.value:
            inconclusive_cnt += 1
        elif rec.state == InvestigationState.FAILED.value:
            failed_cnt += 1
        if rec.state == InvestigationState.WAITING_APPROVAL.value:
            waiting_apr_cnt += 1

        mod = str((rec.interpretation or {}).get("module") or "OUTROS")
        by_module[mod] = by_module.get(mod, 0) + 1
        by_env[rec.system] = by_env.get(rec.system, 0) + 1

        try:
            t_start = datetime.fromisoformat(rec.created_at)
            t_end = datetime.fromisoformat(rec.updated_at)
            durations_sec.append(max(0.0, (t_end - t_start).total_seconds()))
        except Exception:
            pass

    active_sessions = sum(1 for l in locks if l.get("state") == "ACTIVE")
    cleanup_pending = sum(1 for l in locks if l.get("state") == "CLEANUP_REQUIRED") + sum(
        1 for r in records if r.state == InvestigationState.CLEANUP_REQUIRED.value
    )
    avg_seconds = round(sum(durations_sec) / len(durations_sec), 1) if durations_sec else 0.0

    return {
        "status": "ok",
        "metrics": {
            "total_investigations": len(records),
            "open_investigations": open_cnt,
            "completed_investigations": completed_cnt,
            "inconclusive_investigations": inconclusive_cnt,
            "failed_investigations": failed_cnt,
            "pending_approvals": waiting_apr_cnt,
            "active_debug_sessions": active_sessions,
            "cleanup_pending_resources": cleanup_pending,
            "avg_investigation_seconds": avg_seconds,
            "by_module": by_module,
            "by_environment": by_env,
        },
    }


@router.get("/investigations")
def api_list_investigations(
    request: Request,
    system: str | None = None,
    client: str | None = None,
    user: str | None = None,
    module: str | None = None,
    state: str | None = None,
    investigation_id: str | None = None,
    date_from: str | None = None,
    date_to: str | None = None,
) -> dict[str, Any]:
    inv_store, _, _, audit, auth_mgr = _get_runtime_components()
    _authorize(request, auth_mgr, audit, allowed_roles=READ_ROLES, operation="list_investigations")
    records = _load_all_investigations(inv_store)
    filtered: list[dict[str, Any]] = []
    for rec in records:
        if system and rec.system.upper() != system.strip().upper():
            continue
        if client and str(rec.client) != str(client).strip():
            continue
        if user and rec.user.upper() != user.strip().upper():
            continue
        if module and str((rec.interpretation or {}).get("module", "")).upper() != module.strip().upper():
            continue
        if state and rec.state.upper() != state.strip().upper():
            continue
        if investigation_id and investigation_id.strip().lower() not in rec.investigation_id.lower():
            continue
        if date_from and rec.created_at[:10] < date_from.strip()[:10]:
            continue
        if date_to and rec.created_at[:10] > date_to.strip()[:10]:
            continue
        filtered.append(mask_sensitive_data(rec.to_dict()))
    return {"status": "ok", "count": len(filtered), "investigations": filtered}


@router.post("/investigations")
def api_create_investigation(payload: CreateInvestigationRequest, request: Request) -> dict[str, Any]:
    inv_store, _, _, audit, auth_mgr = _get_runtime_components()
    principal = _authorize(
        request,
        auth_mgr,
        audit,
        allowed_roles=INVESTIGATE_ROLES,
        operation="create_investigation",
        require_csrf=True,
    )
    try:
        env = SapEnvironment.parse(payload.system)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))

    interp, profile = interpret_problem_description(
        payload.problem_description,
        system=env.value,
        client=payload.client,
        explicit_message_class=payload.message_class,
        explicit_message_number=payload.message_number,
    )
    interp["created_by"] = principal.username

    rec = InvestigationRecord(
        investigation_id=f"inv_{uuid.uuid4().hex[:12]}",
        problem_description=payload.problem_description,
        system=env.value,
        client=payload.client,
        user=payload.user.strip().upper(),
        state=InvestigationState.CREATED.value,
        interpretation=interp,
        finance_profile=profile.to_dict(),
    )
    inv_store.save(rec)
    audit.record(
        environment=rec.system,
        client=rec.client,
        user=principal.username,
        tool_name="cockpit_web_create_investigation",
        abap_object=rec.investigation_id,
        operation="create_investigation",
        result="ok",
    )
    return {"status": "ok", "investigation": mask_sensitive_data(rec.to_dict())}


@router.get("/investigations/{investigation_id}")
def api_get_investigation_detail(investigation_id: str, request: Request) -> dict[str, Any]:
    inv_store, apr_svc, _, audit, auth_mgr = _get_runtime_components()
    _authorize(request, auth_mgr, audit, allowed_roles=READ_ROLES, operation="get_investigation_detail")
    try:
        rec = inv_store.load(investigation_id)
    except FileNotFoundError:
        raise HTTPException(status_code=404, detail=f"Investigação não encontrada: {investigation_id}")

    latest_apr = None
    for apr in apr_svc._approvals.values():
        if apr.investigation_id == investigation_id:
            latest_apr = apr

    return {
        "status": "ok",
        "investigation": mask_sensitive_data(rec.to_dict()),
        "approval": mask_sensitive_data(latest_apr.to_dict()) if latest_apr else None,
        "plan_hash": compute_plan_hash(rec.debug_plan) if rec.debug_plan else "",
    }


@router.post("/investigations/{investigation_id}/approve")
def api_approve_investigation(
    investigation_id: str,
    payload: ApproveInvestigationRequest,
    request: Request,
) -> dict[str, Any]:
    inv_store, apr_svc, _, audit, auth_mgr = _get_runtime_components()
    principal = _authorize(
        request,
        auth_mgr,
        audit,
        allowed_roles=APPROVE_ROLES,
        operation="approve_investigation",
        require_csrf=True,
    )
    try:
        rec = inv_store.load(investigation_id)
    except FileNotFoundError:
        raise HTTPException(status_code=404, detail=f"Investigação não encontrada: {investigation_id}")
    if rec.system == SapEnvironment.PRD.value:
        raise HTTPException(status_code=403, detail="Aprovações de debugging ativo são permanentemente proibidas em PRD.")

    # Separation of duties: enforced in enterprise mode; in SAP_DEBUG_MODE=personal the authenticated
    # human consultant (e.g. CSILVA) may approve their own investigation while AI self-approval stays blocked.
    debug_mode = os.getenv("SAP_DEBUG_MODE", "enterprise").strip().lower()
    created_by = str((rec.interpretation or {}).get("created_by") or "").strip().upper()
    if debug_mode != "personal" and created_by and created_by == principal.username:
        audit.record(
            environment=rec.system,
            client=rec.client,
            user=principal.username,
            tool_name="cockpit_web_approve",
            abap_object=rec.investigation_id,
            operation="approve_investigation",
            result="blocked_sod",
            error="Separation of duties violation: creator cannot self-approve.",
        )
        raise HTTPException(
            status_code=403,
            detail="Separação de funções: o investigador que criou a investigação não pode aprová-la.",
        )

    try:
        req = apr_svc.submit_request(
            investigation_id=rec.investigation_id,
            system=rec.system,
            client=rec.client,
            target_user=rec.user,
            debug_plan=rec.debug_plan or {},
            requested_operations=["execute_debug", "set_breakpoint", "attach", "step_over", "detach"],
            max_steps=payload.max_steps,
            max_breakpoints=payload.max_breakpoints,
        )
        apr = apr_svc.approve_request(
            req.request_id,
            approver_identity=f"{principal.username} ({principal.role})",
            ttl_minutes=payload.ttl_minutes,
            notes=payload.notes,
        )
    except SapSecurityError as exc:
        raise HTTPException(status_code=403, detail=str(exc))

    audit.record(
        environment=rec.system,
        client=rec.client,
        user=principal.username,
        tool_name="cockpit_web_approve",
        abap_object=rec.investigation_id,
        operation="approve_investigation",
        result="approved_ed25519",
        approval=f"{apr.approval_id} kid={apr.key_id}",
    )
    return {"status": "ok", "approval": mask_sensitive_data(apr.to_dict())}


@router.post("/investigations/{investigation_id}/reject")
def api_reject_investigation(
    investigation_id: str,
    payload: RejectOrCancelRequest,
    request: Request,
) -> dict[str, Any]:
    inv_store, apr_svc, _, audit, auth_mgr = _get_runtime_components()
    principal = _authorize(
        request,
        auth_mgr,
        audit,
        allowed_roles=APPROVE_ROLES,
        operation="reject_investigation",
        require_csrf=True,
    )
    try:
        rec = inv_store.load(investigation_id)
    except FileNotFoundError:
        raise HTTPException(status_code=404, detail=f"Investigação não encontrada: {investigation_id}")

    for apr in list(apr_svc._approvals.values()):
        if apr.investigation_id == investigation_id and not apr.revoked:
            apr_svc.revoke_approval(apr.approval_id, revoked_by=principal.username)

    try:
        inv_store.transition(rec, InvestigationState.CANCELLED, reason=f"Rejeitado por {principal.username}: {payload.reason}")
    except ValueError:
        rec.state = InvestigationState.CANCELLED.value
        inv_store.save(rec)

    audit.record(
        environment=rec.system,
        client=rec.client,
        user=principal.username,
        tool_name="cockpit_web_reject",
        abap_object=rec.investigation_id,
        operation="reject_investigation",
        result="rejected",
    )
    return {"status": "ok", "investigation_id": investigation_id, "state": rec.state}


@router.post("/investigations/{investigation_id}/cancel")
def api_cancel_investigation(
    investigation_id: str,
    payload: RejectOrCancelRequest,
    request: Request,
) -> dict[str, Any]:
    inv_store, apr_svc, _, audit, auth_mgr = _get_runtime_components()
    principal = _authorize(
        request,
        auth_mgr,
        audit,
        allowed_roles=INVESTIGATE_ROLES,
        operation="cancel_investigation",
        require_csrf=True,
    )
    try:
        rec = inv_store.load(investigation_id)
    except FileNotFoundError:
        raise HTTPException(status_code=404, detail=f"Investigação não encontrada: {investigation_id}")

    for apr in list(apr_svc._approvals.values()):
        if apr.investigation_id == investigation_id and not apr.revoked:
            apr_svc.revoke_approval(apr.approval_id, revoked_by=principal.username)

    try:
        inv_store.transition(rec, InvestigationState.CANCELLED, reason=f"{payload.reason} (por {principal.username})")
    except ValueError:
        rec.state = InvestigationState.CANCELLED.value
        inv_store.save(rec)
    return {"status": "ok", "investigation_id": investigation_id, "state": rec.state}


@router.post("/investigations/{investigation_id}/cleanup")
def api_cleanup_investigation(investigation_id: str, request: Request) -> dict[str, Any]:
    inv_store, _, lock_store, audit, auth_mgr = _get_runtime_components()
    principal = _authorize(
        request,
        auth_mgr,
        audit,
        allowed_roles=APPROVE_ROLES,
        operation="cleanup_investigation",
        require_csrf=True,
    )
    try:
        rec = inv_store.load(investigation_id)
    except FileNotFoundError:
        raise HTTPException(status_code=404, detail=f"Investigação não encontrada: {investigation_id}")

    released_locks: list[str] = []
    for lock in lock_store.list_locks():
        if lock.get("investigation_id") == investigation_id and lock.get("state") in ("ACTIVE", "CLEANUP_REQUIRED"):
            lock_store.release(lock["session_id"], details=f"Limpeza controlada por {principal.username}")
            released_locks.append(lock["session_id"])

    rec.cleanup_status = {"clean": True, "released_locks": released_locks, "cleaned_by": principal.username}
    if rec.state == InvestigationState.CLEANUP_REQUIRED.value:
        inv_store.transition(rec, InvestigationState.COMPLETED, reason=f"Limpeza concluída por {principal.username}")
    else:
        inv_store.save(rec)
    audit.record(
        environment=rec.system,
        client=rec.client,
        user=principal.username,
        tool_name="cockpit_web_cleanup",
        abap_object=investigation_id,
        operation="cleanup",
        result="ok",
    )
    return {"status": "ok", "state": rec.state, "released_locks": released_locks}


@router.get("/investigations/{investigation_id}/report")
def api_get_investigation_report(investigation_id: str, request: Request) -> dict[str, Any]:
    inv_store, apr_svc, _, audit, auth_mgr = _get_runtime_components()
    _authorize(request, auth_mgr, audit, allowed_roles=READ_ROLES, operation="get_investigation_report")
    try:
        rec = inv_store.load(investigation_id)
    except FileNotFoundError:
        raise HTTPException(status_code=404, detail=f"Investigação não encontrada: {investigation_id}")

    latest_apr = None
    for apr in apr_svc._approvals.values():
        if apr.investigation_id == investigation_id:
            latest_apr = apr

    interp = rec.interpretation or {}
    lines = [
        f"# Relatório SAP AI Debugger — {rec.investigation_id}",
        "",
        f"- **Sistema/Mandante:** {rec.system}/{rec.client}",
        f"- **Utilizador Técnico:** {rec.user}",
        f"- **Criado por:** {interp.get('created_by', '-')}",
        f"- **Estado:** {rec.state}",
        f"- **Módulo:** {interp.get('module', '-')}",
        f"- **Transação:** {interp.get('transaction', '-')}",
        f"- **Mensagem:** {interp.get('message_class', '')} {interp.get('message_number', '')}".strip(),
        "",
        "## Problema",
        rec.problem_description,
        "",
        "## Hipóteses",
    ]
    if rec.hypotheses:
        for h in rec.hypotheses:
            lines.append(f"- **{h.get('hypothesis_id', '-')}** [{h.get('probability', '-')}]: {h.get('description', '')}")
    else:
        lines.append("- Sem hipóteses registadas.")
    lines.append("")
    lines.append("## Evidências")
    if rec.evidences:
        for e in rec.evidences:
            lines.append(f"- [{e.get('source', '-')}] {e.get('summary', '')}")
    else:
        lines.append("- Sem evidências registadas.")
    if rec.diagnosis:
        lines.extend(["", "## Diagnóstico Final", json.dumps(mask_sensitive_data(rec.diagnosis), ensure_ascii=False, indent=2)])
    return {
        "status": "ok",
        "investigation_id": rec.investigation_id,
        "markdown": "\n".join(lines),
        "report": mask_sensitive_data(
            {
                "investigation": rec.to_dict(),
                "approval": latest_apr.to_dict() if latest_apr else None,
            }
        ),
    }


@router.get("/locks")
def api_list_locks(request: Request, state: str | None = None) -> dict[str, Any]:
    _, _, lock_store, audit, auth_mgr = _get_runtime_components()
    _authorize(request, auth_mgr, audit, allowed_roles=READ_ROLES, operation="list_locks")
    locks = lock_store.list_locks(state=state)
    return {"status": "ok", "count": len(locks), "locks": locks}


@router.get("/audit")
def api_list_audit(request: Request, limit: int = 100) -> dict[str, Any]:
    _, _, _, audit, auth_mgr = _get_runtime_components()
    _authorize(request, auth_mgr, audit, allowed_roles=READ_ROLES, operation="list_audit")
    entries: list[dict[str, Any]] = []
    if audit.log_path.exists():
        lines = audit.log_path.read_text(encoding="utf-8").splitlines()
        for raw in reversed(lines[-min(max(1, limit), 500):]):
            try:
                entries.append(mask_sensitive_data(json.loads(raw)))
            except Exception:
                continue
    return {"status": "ok", "count": len(entries), "entries": entries}
