from __future__ import annotations

from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any

import pytest

from sap_debug.adt_client import AdtResponse, SapAdtClient
from sap_debug.approval_service import ExternalApprovalService
from sap_debug.audit import SapAuditLogger
from sap_debug.breakpoint_guard import BreakpointInterferenceError, BreakpointSafetyController
from sap_debug.debugger_client import SapDebuggerClient
from sap_debug.models import AdtEndpointConfig, SapEnvironment
from sap_debug.security import SapSecurityError, SapSecurityGuard
from sap_debug.state_machine import compute_plan_hash
from tests.test_sap_debug import DISCOVERY_XML_FULL


def _make_cfg(user: str = "CSILVA", env: SapEnvironment = SapEnvironment.QAD) -> AdtEndpointConfig:
    return AdtEndpointConfig(
        environment=env,
        host="172.19.66.22",
        port=44300,
        client="100",
        user=user,
        passwd="SecretPassword!5",
        scheme="https",
        verify_ssl=True,
    )


# 1. BreakpointSafetyController blocks destructive full sync on shared users
def test_breakpoint_guard_blocks_shared_user_full_sync(tmp_path: Path):
    bp_guard = BreakpointSafetyController(
        isolated_technical_user=False,
        dedicated_technical_users={"Z_AIDBG_QAD"},
    )
    bp_guard.record_initial_snapshot(
        scope="external",
        debugging_mode="user",
        request_user="CSILVA",
        terminal_id="TERM_1",
        existing_breakpoint_ids=["ECLIPSE_BP_1"],
    )

    # Shared human user CSILVA MUST be blocked from full sync
    with pytest.raises(BreakpointInterferenceError):
        bp_guard.assert_sync_allowed(sync_mode="full", debugging_mode="user", request_user="CSILVA")

    # Dedicated technical user with no foreign BPs is allowed
    bp_guard_tech = BreakpointSafetyController(dedicated_technical_users={"Z_AIDBG_QAD"})
    bp_guard_tech.record_initial_snapshot(
        scope="external",
        debugging_mode="user",
        request_user="Z_AIDBG_QAD",
        terminal_id="TERM_1",
        existing_breakpoint_ids=[],
    )
    bp_guard_tech.assert_sync_allowed(sync_mode="full", debugging_mode="user", request_user="Z_AIDBG_QAD")

    # Terminal mode allowed
    bp_guard.assert_sync_allowed(sync_mode="full", debugging_mode="terminal", request_user="CSILVA")


# 2. Post-sync interference detection & foreign removal block
def test_breakpoint_guard_detects_foreign_disappearance_and_blocks_removal():
    bp_guard = BreakpointSafetyController(isolated_technical_user=True)
    bp_guard.record_initial_snapshot(
        scope="external",
        debugging_mode="user",
        request_user="Z_AIDBG_QAD",
        terminal_id="TERM_1",
        existing_breakpoint_ids=["FOREIGN_BP_A", "FOREIGN_BP_B"],
    )
    bp_guard.register_owned("OWN_BP_1")

    # Foreign BP removal blocked
    with pytest.raises(BreakpointInterferenceError):
        bp_guard.assert_removal_allowed("FOREIGN_BP_A")

    # Owned BP removal allowed
    bp_guard.assert_removal_allowed("OWN_BP_1")

    # Post-sync integrity passes when all foreign BPs remain
    ok = bp_guard.verify_post_sync_integrity(
        after_breakpoint_ids=["FOREIGN_BP_A", "FOREIGN_BP_B", "OWN_BP_1"],
        expected_added_id="OWN_BP_1",
    )
    assert ok["integrity_ok"] is True
    assert ok["foreign_preserved_count"] == 2

    # Post-sync integrity FAILS immediately if any foreign BP disappeared
    with pytest.raises(BreakpointInterferenceError):
        bp_guard.verify_post_sync_integrity(
            after_breakpoint_ids=["FOREIGN_BP_A", "OWN_BP_1"],
            expected_added_id="OWN_BP_1",
        )


# 3. SapDebuggerClient integration: blocks HTTP POST before touching SAP when guard rejects
def test_debugger_client_blocks_before_http_on_shared_user(tmp_path: Path):
    http_called = {"count": 0}

    def transport(req: Any, timeout: float, ssl_ctx: Any) -> AdtResponse:
        http_called["count"] += 1
        return AdtResponse(200, {"X-CSRF-Token": "tok"}, DISCOVERY_XML_FULL)

    sec_guard = SapSecurityGuard(environment=SapEnvironment.QAD, qad_debug_approved=True)
    bp_guard = BreakpointSafetyController(dedicated_technical_users={"Z_AIDBG_QAD"})
    audit = SapAuditLogger(tmp_path / "audit.jsonl")
    adt = SapAdtClient(_make_cfg(user="CSILVA"), sec_guard, transport=transport)
    dbg = SapDebuggerClient(adt, sec_guard, audit, debugging_mode="user", breakpoint_guard=bp_guard)

    with pytest.raises(BreakpointInterferenceError):
        dbg.set_breakpoint("/sap/bc/adt/functions/groups/stfc/fmodules/stfc_connection/source/main", 13, approved=True)
    assert http_called["count"] == 0  # Zero HTTP requests sent to SAP!


# 4. ExternalApprovalService: separation of agent vs human, HMAC, plan_hash, atomic replay protection, PRD block
def test_external_approval_service_security_boundary(tmp_path: Path):
    audit = SapAuditLogger(tmp_path / "apr_audit.jsonl")
    svc = ExternalApprovalService(
        signing_secret="super-secret-external-key-2026!",
        store_dir=tmp_path / "apr_store",
        audit_logger=audit,
        allowed_approvers={"CLAYTON", "LEAD_FI"},
    )
    plan = {"target_program": "STFC_CONNECTION", "recommended_breakpoints": [{"line": 13}]}
    plan_hash = compute_plan_hash(plan)

    # PRD permanently forbidden
    with pytest.raises(SapSecurityError):
        svc.submit_request(
            investigation_id="inv_prd",
            system="PRD",
            client="100",
            target_user="Z_AIDBG_PRD",
            debug_plan=plan,
            requested_operations=["execute_debug"],
        )

    req = svc.submit_request(
        investigation_id="inv_p5_1",
        system="QAD",
        client="100",
        target_user="Z_AIDBG_QAD",
        debug_plan=plan,
        requested_operations=["execute_debug"],
    )

    # AI agent identity CANNOT approve
    for fake in ("AGENT", "AI", "MCP", "UNKNOWN_USER"):
        with pytest.raises(SapSecurityError):
            svc.approve_request(req.request_id, approver_identity=fake)

    # Authorized human approver succeeds
    apr = svc.approve_request(req.request_id, approver_identity="CLAYTON", ttl_minutes=15)
    assert apr.approved_by == "CLAYTON"
    assert apr.signature != ""

    # Forged signature rejected
    with pytest.raises(SapSecurityError):
        svc.verify_and_consume(
            approval_id=apr.approval_id,
            investigation_id="inv_p5_1",
            system="QAD",
            client="100",
            user="Z_AIDBG_QAD",
            operation="execute_debug",
            plan_hash=plan_hash,
            signature="0" * 64,
        )

    # Tampered plan hash rejected
    with pytest.raises(SapSecurityError):
        svc.verify_and_consume(
            approval_id=apr.approval_id,
            investigation_id="inv_p5_1",
            system="QAD",
            client="100",
            user="Z_AIDBG_QAD",
            operation="execute_debug",
            plan_hash=compute_plan_hash({"target_program": "TAMPERED"}),
            signature=apr.signature,
        )

    # Expired approval rejected
    with pytest.raises(SapSecurityError):
        svc.verify_and_consume(
            approval_id=apr.approval_id,
            investigation_id="inv_p5_1",
            system="QAD",
            client="100",
            user="Z_AIDBG_QAD",
            operation="execute_debug",
            plan_hash=plan_hash,
            signature=apr.signature,
            now=datetime.now(timezone.utc) + timedelta(hours=2),
        )

    # Valid atomic consumption succeeds once
    consumed = svc.verify_and_consume(
        approval_id=apr.approval_id,
        investigation_id="inv_p5_1",
        system="QAD",
        client="100",
        user="Z_AIDBG_QAD",
        operation="execute_debug",
        plan_hash=plan_hash,
        signature=apr.signature,
    )
    assert consumed.used is True

    # Replay attempt rejected
    with pytest.raises(SapSecurityError):
        svc.verify_and_consume(
            approval_id=apr.approval_id,
            investigation_id="inv_p5_1",
            system="QAD",
            client="100",
            user="Z_AIDBG_QAD",
            operation="execute_debug",
            plan_hash=plan_hash,
            signature=apr.signature,
        )

    # Audit log never contains the signing secret
    audit_text = (tmp_path / "apr_audit.jsonl").read_text(encoding="utf-8")
    assert "super-secret-external-key-2026!" not in audit_text
    assert "approve_request" in audit_text
    assert "consume:execute_debug" in audit_text
