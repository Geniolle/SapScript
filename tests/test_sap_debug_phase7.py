from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path
from unittest.mock import MagicMock

import pytest

from sap_debug.approval_service import ExternalApprovalService, compute_plan_hash
from sap_debug.audit import SapAuditLogger
from sap_debug.crypto_ed25519 import Ed25519KeyRing
from sap_debug.execution_gateway import GatewayPolicyConfig, SapDebugExecutionGateway
from sap_debug.mcp_server import DIRECT_DEBUG_BYPASS_TOOLS, SapDebugMcpServer
from sap_debug.models import SapEnvironment
from sap_debug.readiness import STATUS_NOT_READY, run_readiness_check
from sap_debug.security import SapSecurityError, SapSecurityGuard
from sap_debug.session_lock import SapDebugSessionLockStore


# ---------------------------------------------------------------------------
# 1. Ed25519 Asymmetric Signing, Rotation, Revocation & Legacy HMAC Rejection
# ---------------------------------------------------------------------------


def test_ed25519_separation_rotation_revocation_and_hmac_rejection(tmp_path: Path):
    # Approval Service generates private signing keyring
    signing_ring = Ed25519KeyRing.generate()
    pub_ring = signing_ring.export_public_keyring()
    assert signing_ring.can_sign is True
    assert pub_ring.can_sign is False

    # Verify-only keyring CANNOT sign
    with pytest.raises(SapSecurityError, match="verify-only"):
        pub_ring.sign(b"forged")

    # Execution Gateway rejects a signing keyring with private key
    apr_svc = ExternalApprovalService(
        ed25519_keyring=signing_ring,
        allow_legacy_hmac=False,
        store_dir=tmp_path / "approvals",
        audit_logger=SapAuditLogger(tmp_path / "audit.jsonl"),
    )
    with pytest.raises(SapSecurityError, match="private key"):
        SapDebugExecutionGateway(
            approval_service=apr_svc,
            lock_store=SapDebugSessionLockStore(tmp_path / "gw.sqlite3"),
            public_keyring=signing_ring,
        )

    # Issue approval signed with key #1
    plan = {"target_uri": "/sap/bc/adt/functions/groups/stfc/includes/lstfcu01", "line": 13}
    plan_hash = compute_plan_hash(plan)
    req1 = apr_svc.submit_request(
        investigation_id="inv_ed1",
        system="QAD",
        client="100",
        target_user="Z_AIDBG_QAD",
        debug_plan=plan,
        requested_operations=["execute_debug"],
    )
    apr1 = apr_svc.approve_request(req1.request_id, approver_identity="CSILVA", ttl_minutes=20)
    assert apr1.signature_algorithm == "Ed25519"
    assert apr1.key_id == signing_ring.active_key_id
    assert apr1.policy_version == "2026.1"

    # Gateway verifies using ONLY public keyring (no private key)
    gw_pub = apr_svc.export_public_keyring()
    consumed = apr_svc.verify_and_consume(
        approval_id=apr1.approval_id,
        investigation_id="inv_ed1",
        system="QAD",
        client="100",
        user="Z_AIDBG_QAD",
        operation="execute_debug",
        plan_hash=plan_hash,
        signature=apr1.signature,
        verifier_keyring=gw_pub,
    )
    assert consumed.used is True

    # Rotate key and revoke previous key
    old_kid = apr1.key_id
    new_kid = apr_svc.rotate_signing_key(revoke_previous=False)
    assert new_kid != old_kid

    req2 = apr_svc.submit_request(
        investigation_id="inv_ed2",
        system="QAD",
        client="100",
        target_user="Z_AIDBG_QAD",
        debug_plan=plan,
        requested_operations=["execute_debug"],
    )
    apr2 = apr_svc.approve_request(req2.request_id, approver_identity="CSILVA", ttl_minutes=20)
    assert apr2.key_id == new_kid

    # Revoking new_kid immediately invalidates apr2
    apr_svc.revoke_signing_key(new_kid)
    with pytest.raises(SapSecurityError, match="revoked"):
        apr_svc.verify_and_consume(
            approval_id=apr2.approval_id,
            investigation_id="inv_ed2",
            system="QAD",
            client="100",
            user="Z_AIDBG_QAD",
            operation="execute_debug",
            plan_hash=plan_hash,
            signature=apr2.signature,
            verifier_keyring=apr_svc.export_public_keyring(),
        )

    # Legacy HMAC approval injected into operational Ed25519 service MUST be rejected
    apr2.used = False
    apr2.signature_algorithm = "HMAC-SHA256"
    with pytest.raises(SapSecurityError, match="Legacy HMAC-SHA256"):
        apr_svc.verify_and_consume(
            approval_id=apr2.approval_id,
            investigation_id="inv_ed2",
            system="QAD",
            client="100",
            user="Z_AIDBG_QAD",
            operation="execute_debug",
            plan_hash=plan_hash,
            signature="deadbeef",
        )


# ---------------------------------------------------------------------------
# 2. Mandatory Fail-Closed Execution Gateway in MCP Server
# ---------------------------------------------------------------------------


def test_mcp_server_fail_closed_without_gateway_and_blocks_direct_bypass(tmp_path: Path):
    rfc = MagicMock()
    rfc.get_system_info.return_value = {"status": "ok", "system": "DEV"}
    guard = SapSecurityGuard(environment=SapEnvironment.DEV, dry_run=False)
    audit = SapAuditLogger(tmp_path / "mcp_audit.jsonl")

    # Default require_execution_gateway=True, no gateway provided -> fail-closed
    server = SapDebugMcpServer(
        environment=SapEnvironment.DEV,
        security_guard=guard,
        audit_logger=audit,
        rfc_client=rfc,
        adt_client=None,
        execution_gateway=None,
    )

    # Safe non-mutating investigation creation tool still works without gateway
    res_create = server.call_tool(
        "sap_investigation_create",
        {"problem_description": "Teste leitura/criação segura sem gateway"},
    )
    assert res_create["status"] == "ok"

    # Every active debug tool MUST be blocked (fail-closed, no fallback)
    for tool_name in ("sap_set_breakpoint", "sap_attach_debug_session", "sap_debug_step_over", "sap_investigation_execute_debug"):
        sample_args = {
            "sap_set_breakpoint": {"object_uri": "/sap/bc/adt/programs/programs/ztest", "line": 10},
            "sap_attach_debug_session": {"debuggee_id": "dbg1"},
            "sap_debug_step_over": {},
            "sap_investigation_execute_debug": {"investigation_id": "inv_1"},
        }[tool_name]
        res = server.call_tool(tool_name, sample_args)
        assert res["status"] == "blocked", f"{tool_name} must be blocked when gateway is unavailable"
        assert "fail-closed" in res["error"].lower()

    # Even WITH gateway attached, low-level direct bypass tools remain blocked
    ring = Ed25519KeyRing.generate()
    apr_svc = ExternalApprovalService(ed25519_keyring=ring, store_dir=tmp_path / "aprs", audit_logger=audit)
    gw = SapDebugExecutionGateway(
        approval_service=apr_svc,
        lock_store=SapDebugSessionLockStore(tmp_path / "locks.sqlite3"),
        public_keyring=ring.export_public_keyring(),
    )
    server_with_gw = SapDebugMcpServer(
        environment=SapEnvironment.DEV,
        security_guard=guard,
        audit_logger=audit,
        rfc_client=rfc,
        execution_gateway=gw,
    )
    assert len(DIRECT_DEBUG_BYPASS_TOOLS) == 12
    res_bp = server_with_gw.call_tool(
        "sap_set_breakpoint",
        {"object_uri": "/sap/bc/adt/programs/programs/ztest", "line": 10},
    )
    assert res_bp["status"] == "blocked"
    assert "mandatory Execution Gateway" in res_bp["error"]


# ---------------------------------------------------------------------------
# 3. Crash Recovery Across All Stages & Multi-Instance Concurrency
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    "crash_stage",
    [
        "APPROVAL_CONSUMED",
        "LOCK_ACQUIRED",
        "BREAKPOINT_CREATED",
        "LISTENER_STARTED",
        "SESSION_CAPTURED",
        "ATTACHED",
        "STEP_OVER",
        "DETACHED",
    ],
)
def test_crash_recovery_at_every_stage_blocks_new_sessions_until_cleanup(tmp_path: Path, crash_stage: str):
    db_file = tmp_path / f"locks_{crash_stage}.sqlite3"
    gw1_locks = SapDebugSessionLockStore(db_path=db_file)
    lck = gw1_locks.acquire(
        investigation_id=f"inv_{crash_stage}",
        system="QAD",
        client="100",
        technical_user="Z_AIDBG_QAD",
        timeout_seconds=120,
    )
    gw1_locks.update_stage(lck["session_id"], crash_stage, details=f"Reached {crash_stage}")

    # Simulate abrupt crash (no finally block executed) and fresh gateway instance starting up
    gw2_locks = SapDebugSessionLockStore(db_path=db_file)
    reconciled = gw2_locks.reconcile_after_restart()
    assert reconciled == [lck["session_id"]]

    # New session MUST be blocked while CLEANUP_REQUIRED exists
    with pytest.raises(SapSecurityError, match="CLEANUP_REQUIRED"):
        gw2_locks.acquire(
            investigation_id="inv_after_crash",
            system="QAD",
            client="100",
            technical_user="Z_AIDBG_QAD",
        )

    # Last stage is preserved for audit/operator recovery (never silently replayed)
    cleanup_rows = gw2_locks.list_locks(state="CLEANUP_REQUIRED")
    assert len(cleanup_rows) == 1
    assert cleanup_rows[0]["stage"] == crash_stage
    assert crash_stage in cleanup_rows[0]["details"]

    # Explicit cleanup unblocks
    gw2_locks.release(lck["session_id"], details="Operator verified SAP clean")
    lck2 = gw2_locks.acquire(
        investigation_id="inv_after_cleanup",
        system="QAD",
        client="100",
        technical_user="Z_AIDBG_QAD",
    )
    assert lck2["state"] == "ACTIVE"


def test_cross_instance_lock_exclusivity(tmp_path: Path):
    db_file = tmp_path / "shared_locks.sqlite3"
    inst_a = SapDebugSessionLockStore(db_path=db_file)
    inst_b = SapDebugSessionLockStore(db_path=db_file)

    lck_a = inst_a.acquire(
        investigation_id="inv_a",
        system="QAD",
        client="100",
        technical_user="Z_AIDBG_QAD",
    )
    with pytest.raises(SapSecurityError, match="Concurrent session blocked"):
        inst_b.acquire(
            investigation_id="inv_b",
            system="QAD",
            client="100",
            technical_user="Z_AIDBG_QAD",
        )
    inst_a.release(lck_a["session_id"])


# ---------------------------------------------------------------------------
# 4. Readiness Check Diagnostic (Non-Mutating, Honest NOT_READY)
# ---------------------------------------------------------------------------


def test_readiness_check_reports_not_ready_when_blockers_exist(tmp_path: Path):
    rep = run_readiness_check(system="QAD", data_dir=tmp_path)
    assert rep["overall_status"] == STATUS_NOT_READY
    assert len(rep["checks"]) == 15
    assert "https_transport" in rep["critical_blockers"]
    assert "permission_separation" in rep["critical_blockers"]


# ---------------------------------------------------------------------------
# 5. Real MCP Stdio Protocol E2E Handshake & Dry-Run Investigation Flow
# ---------------------------------------------------------------------------


def test_mcp_stdio_real_process_handshake_and_investigation_flow(tmp_path: Path):
    """Spawns the real MCP server subprocess over stdio (exact protocol used by Codex CLI)."""
    msgs = [
        {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2024-11-05", "capabilities": {}, "clientInfo": {"name": "codex-e2e-test", "version": "0.163.0"}}},
        {"jsonrpc": "2.0", "method": "notifications/initialized"},
        {"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}},
        {"jsonrpc": "2.0", "id": 3, "method": "tools/call", "params": {"name": "sap_investigation_create", "arguments": {"problem_description": "Erro F5 201 na FB60 em DEV (teste dry-run Codex)", "message_class": "F5", "message_number": "201"}}},
    ]
    stdin_payload = "\n".join(json.dumps(m) for m in msgs) + "\n"
    proc = subprocess.run(
        [sys.executable, "-m", "sap_debug", "mcp", "--system", "DEV", "--dry-run"],
        input=stdin_payload,
        capture_output=True,
        text=True,
        timeout=20,
        cwd=str(Path(__file__).resolve().parent.parent),
    )
    assert proc.returncode == 0, f"STDERR: {proc.stderr}"
    responses = [json.loads(line) for line in proc.stdout.splitlines() if line.strip()]
    assert len(responses) == 3
    assert responses[0]["result"]["serverInfo"]["name"] == "sap-debug-mcp"
    assert len(responses[1]["result"]["tools"]) >= 52
    create_res = json.loads(responses[2]["result"]["content"][0]["text"])
    assert create_res["status"] == "ok"
    inv_id = create_res["investigation"]["investigation_id"]

    # Second round: status, plan, block execute without approval, cancel
    msgs2 = [
        {"jsonrpc": "2.0", "id": 4, "method": "tools/call", "params": {"name": "sap_investigation_get_status", "arguments": {"investigation_id": inv_id}}},
        {"jsonrpc": "2.0", "id": 5, "method": "tools/call", "params": {"name": "sap_investigation_execute_debug", "arguments": {"investigation_id": inv_id}}},
        {"jsonrpc": "2.0", "id": 6, "method": "tools/call", "params": {"name": "sap_investigation_cancel", "arguments": {"investigation_id": inv_id, "reason": "E2E Codex dry-run cleanup"}}},
    ]
    proc2 = subprocess.run(
        [sys.executable, "-m", "sap_debug", "mcp", "--system", "DEV", "--dry-run"],
        input="\n".join(json.dumps(m) for m in msgs2) + "\n",
        capture_output=True,
        text=True,
        timeout=20,
        cwd=str(Path(__file__).resolve().parent.parent),
    )
    assert proc2.returncode == 0, f"STDERR: {proc2.stderr}"
    res2 = [json.loads(line) for line in proc2.stdout.splitlines() if line.strip()]
    status_res = json.loads(res2[0]["result"]["content"][0]["text"])
    assert status_res["status"] == "ok"
    assert status_res["investigation_id"] == inv_id
    exec_res = json.loads(res2[1]["result"]["content"][0]["text"])
    assert exec_res["status"] == "blocked"
    cancel_res = json.loads(res2[2]["result"]["content"][0]["text"])
    assert cancel_res["state"] == "CANCELLED"


# ---------------------------------------------------------------------------
# 6. Personal Mode (CSILVA): Terminal Mode, Partial SyncScope, SAP Passport & Collision Guard
# ---------------------------------------------------------------------------


def test_personal_mode_csilva_terminal_partial_passport_and_collision_guard(tmp_path: Path):
    from types import SimpleNamespace
    from sap_debug.breakpoint_guard import BreakpointInterferenceError, BreakpointSafetyController
    from sap_debug.debugger_client import SapDebuggerClient

    # 1. GatewayPolicyConfig in personal mode authorizes CSILVA in DEV/QAD, still blocks PRD and unapproved HTTP
    policy = GatewayPolicyConfig(mode="personal")
    assert "CSILVA" in policy.allowed_technical_users_for(SapEnvironment.DEV)
    assert "CSILVA" in policy.allowed_technical_users_for(SapEnvironment.QAD)
    assert policy.allowed_technical_users_for(SapEnvironment.PRD) == frozenset()

    # 2. BreakpointSafetyController blocks syncScope="full" on CSILVA in debuggingMode="user"
    guard_bp = BreakpointSafetyController(isolated_technical_user=False)
    with pytest.raises(BreakpointInterferenceError, match="mode='full'"):
        guard_bp.assert_sync_allowed(sync_mode="full", debugging_mode="user", request_user="CSILVA")

    # 3. Pre-existing consultant breakpoint on same URI blocks partial sync in debuggingMode="user"
    target_uri = "/sap/bc/adt/functions/groups/stfc/includes/lstfcu01"
    guard_bp.record_foreign_uris({target_uri})
    with pytest.raises(BreakpointInterferenceError, match="pre-existing consultant breakpoint"):
        guard_bp.assert_sync_allowed(
            sync_mode="partial",
            debugging_mode="user",
            request_user="CSILVA",
            target_uri=target_uri,
        )

    # 4. debuggingMode="terminal" + syncScope="partial" + SAP-PASSPORT succeeds and sends exact XML/headers
    fake_adt = MagicMock()
    fake_adt.config = SimpleNamespace(
        environment=SapEnvironment.QAD,
        base_url="https://sjsaps4hapq01.salsajeans.corp:44300",
        client="100",
        user="CSILVA",
        verify_ssl=True,
        ca_bundle=None,
    )
    fake_adt.request.return_value = SimpleNamespace(
        status=200,
        headers={},
        body='<dbg:breakpoints xmlns:dbg="http://www.sap.com/adt/debugger"><breakpoint id="bp_term_1" clientId="x"/></dbg:breakpoints>',
    )
    sec_guard = SapSecurityGuard(environment=SapEnvironment.QAD, qad_debug_approved=True)
    dbg = SapDebuggerClient(
        fake_adt,
        sec_guard,
        SapAuditLogger(tmp_path / "bp_audit.jsonl"),
        debugging_mode="terminal",
        breakpoint_guard=guard_bp,
    )
    res = dbg.set_breakpoint(
        target_uri,
        13,
        target_user="CSILVA",
        approved=True,
        sync_mode="partial",
        sap_passport="2A54482A03000000",
    )
    assert res["status"] == "ok"
    call_kwargs = fake_adt.request.call_args.kwargs
    assert 'debuggingMode="terminal"' in call_kwargs["body"]
    assert f'<syncScope mode="partial"><uri>{target_uri}</uri></syncScope>' in call_kwargs["body"]
    assert call_kwargs["headers"]["SAP-PASSPORT"] == "2A54482A03000000"
    assert call_kwargs["params"]["checkConflict"] == "true"

    # 5. Individual removal uses DELETE /breakpoints/{id} with debuggingMode="terminal" (never global sync)
    rem = dbg.remove_breakpoint("bp_term_1", approved=True)
    assert rem["status"] == "ok"
    del_call = fake_adt.request.call_args
    assert del_call.args[0] == "DELETE"
    assert "/sap/bc/adt/debugger/breakpoints/bp_term_1" in del_call.args[1]
    assert del_call.kwargs["params"]["debuggingMode"] == "terminal"
