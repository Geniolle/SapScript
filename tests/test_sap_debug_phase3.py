from __future__ import annotations

from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any

import pytest

from sap_debug.adt_client import AdtHttpError, AdtResponse, SapAdtClient
from sap_debug.audit import SapAuditLogger
from sap_debug.debugger_client import SapDebuggerClient
from sap_debug.finance_profiles import interpret_problem_description
from sap_debug.investigation_engine import AutonomousInvestigationEngine
from sap_debug.mcp_server import SapDebugMcpServer
from sap_debug.models import AdtEndpointConfig, SapEnvironment
from sap_debug.rfc_adapter import SapRfcDiagnosticsClient
from sap_debug.security import SapSecurityError, SapSecurityGuard
from sap_debug.state_machine import (
    ApprovalStore,
    InvestigationState,
    InvestigationStore,
    OperationalLimits,
)
from tests.test_sap_debug import DISCOVERY_XML_FULL, FakeRfcConnection


def _make_cfg(env: SapEnvironment = SapEnvironment.QAD) -> AdtEndpointConfig:
    return AdtEndpointConfig(
        environment=env,
        host="172.19.66.22",
        port=44300,
        client="100",
        user="CSILVA",
        passwd="SecretPassword!99",
        scheme="https",
        verify_ssl=True,
    )


def _make_e2e_transport(hit_breakpoint: bool = True, fail_detach: bool = False):
    def transport(req: Any, timeout: float, ssl_ctx: Any) -> AdtResponse:
        m = req.get_method().upper()
        url = req.full_url
        if m == "GET" and "/discovery" in url:
            return AdtResponse(200, {"X-CSRF-Token": "tok-3"}, DISCOVERY_XML_FULL)
        if m == "POST" and "/debugger/breakpoints" in url:
            return AdtResponse(200, {}, '<dbg:breakpoints xmlns:dbg="http://www.sap.com/adt/debugger"><breakpoint id="BP_P3_1"/></dbg:breakpoints>')
        if m == "DELETE" and "/debugger/breakpoints/" in url:
            if fail_detach:
                raise AdtHttpError("Cleanup failure", status_code=500)
            return AdtResponse(200, {}, "")
        if m == "POST" and "/debugger/listeners" in url:
            if not hit_breakpoint:
                return AdtResponse(200, {}, '<dbg:listeners xmlns:dbg="http://www.sap.com/adt/debugger"/>')
            return AdtResponse(
                200,
                {},
                '<asx:abap xmlns:asx="http://www.sap.com/abapxml" version="1.0"><asx:values><DATA>'
                '<STPDA_DEBUGGEE><DEBUGGEE_ID>DBG_P3_99</DEBUGGEE_ID><DEBUGGEE_USER>CSILVA</DEBUGGEE_USER>'
                '<PRG_CURR>ZTEST_FI</PRG_CURR><INCL_CURR>ZTEST_FI</INCL_CURR><LINE_CURR>4</LINE_CURR></STPDA_DEBUGGEE>'
                '</DATA></asx:values></asx:abap>',
            )
        if m == "DELETE" and "/debugger/listeners" in url:
            return AdtResponse(200, {}, "")
        if m == "POST" and "method=attach" in url:
            return AdtResponse(200, {}, '<dbg:state xmlns:dbg="http://www.sap.com/adt/debugger" PRG_CURR="ZTEST_FI" LINE_CURR="4"/>')
        if m == "GET" and "/debugger/stack" in url:
            return AdtResponse(200, {}, '<dbg:stack xmlns:dbg="http://www.sap.com/adt/debugger"><stackEntry programName="ZTEST_FI" includeName="ZTEST_FI" eventName="START" line="4"/></dbg:stack>')
        if m == "GET" and "/valueStatement" in url:
            return AdtResponse(200, {}, "value #( 'PT50000201231234567890154' )")
        if m == "POST" and "method=stepOver" in url:
            return AdtResponse(200, {}, '<dbg:step xmlns:dbg="http://www.sap.com/adt/debugger" PRG_CURR="ZTEST_FI" LINE_CURR="5"/>')
        if m == "POST" and "method=detach" in url:
            if fail_detach:
                raise AdtHttpError("Detach failed", status_code=500)
            return AdtResponse(200, {}, "")
        if m == "PUT" and "/debugger/stack/type/ABAP/position/" in url:
            return AdtResponse(200, {}, "")
        if m == "GET" and "/subcomponents" in url:
            return AdtResponse(200, {}, '<dbg:vars xmlns:dbg="http://www.sap.com/adt/debugger"><dbg:variable NAME="BUKRS" TECHNICAL_TYPE="CHAR4" VALUE="2010"/></dbg:vars>')
        if m == "POST" and "/debugger/watchpoints" in url:
            return AdtResponse(200, {}, "")
        return AdtResponse(200, {}, "")

    return transport


# 1. Finance Specialization Profiles (FI, FI-AA, CO, PS, CREDIT, INTEGRATIONS)
def test_finance_profiles_interpretation():
    cases = [
        ("Erro na F110 empresa 2010 mensagem F5 001", "FI", "F110", "2010", "F5", "001"),
        ("Ativo apresenta erro na AFAB depreciação", "FI-AA", "AFAB", "", "", ""),
        ("Erro imputação OKB9 centro de custo", "CO", "OKB9", "", "", ""),
        ("Orçamento excedido na CJ20N / CJ8G projeto", "PS", "CJ20N", "", "", ""),
        ("Bloqueio de entrega na verificação de crédito UKM_BP", "CREDIT", "UKM_BP", "", "", ""),
        ("Erro integração HR para FI no IDoc BD87", "INTEGRATIONS", "BD87", "", "", ""),
    ]
    for desc, exp_mod, exp_tc, exp_bk, exp_mc, exp_mn in cases:
        interp, prof = interpret_problem_description(desc, system="QAD", client="100")
        assert prof.module == exp_mod
        assert interp["transaction"] == exp_tc
        assert interp["company_code"] == exp_bk
        assert interp["message_class"] == exp_mc
        assert interp["message_number"] == exp_mn


# 2. State Machine Transitions, Persistence, Recovery, and Idempotency
def test_state_machine_persistence_idempotency_and_invalid_transition(tmp_path: Path):
    store = InvestigationStore(tmp_path / "invs")
    approvals = ApprovalStore(tmp_path / "aprs")
    guard = SapSecurityGuard(environment=SapEnvironment.QAD, qad_debug_approved=False)
    audit = SapAuditLogger(tmp_path / "audit.jsonl")
    rfc = SapRfcDiagnosticsClient(SapEnvironment.QAD, connection=FakeRfcConnection())

    eng = AutonomousInvestigationEngine(
        environment=SapEnvironment.QAD,
        rfc_client=rfc,
        security_guard=guard,
        audit_logger=audit,
        store=store,
        approval_store=approvals,
    )

    rec = eng.create_investigation(
        problem_description="Documento FI não contabilizado empresa 2010 F5 001",
        user="CSILVA",
        client="100",
    )
    assert rec.state == InvestigationState.CREATED.value

    # Invalid direct transition CREATED -> COMPLETED rejected
    with pytest.raises(ValueError):
        store.transition(rec, InvestigationState.COMPLETED)

    # Idempotent evidence collection (second call does NOT increment rfc_calls)
    r1 = eng.collect_evidence(rec.investigation_id, log_object="ZFI")
    calls_after_first = r1.counters["rfc_calls"]
    r2 = eng.collect_evidence(rec.investigation_id, log_object="ZFI")
    assert r2.counters["rfc_calls"] == calls_after_first

    # Reload from disk (recovery)
    reloaded = store.load(rec.investigation_id)
    assert reloaded.investigation_id == rec.investigation_id
    assert len(reloaded.evidences) == len(r1.evidences)


# 3. External Approval Enforcement, Expiration, Revocation & PRD Protection
def test_external_approvals_expiration_and_prd_block(tmp_path: Path):
    approvals = ApprovalStore(tmp_path / "aprs")

    # PRD can NEVER receive debugging approval
    with pytest.raises(SapSecurityError):
        approvals.grant_external_approval(
            investigation_id="inv_prd",
            system="PRD",
            client="100",
            approved_by="MANAGER",
            target_user="CSILVA",
            allowed_operations=["execute_debug"],
        )

    # Valid approval in QAD
    apr = approvals.grant_external_approval(
        investigation_id="inv_qad_1",
        system="QAD",
        client="100",
        approved_by="CONSULTANT",
        target_user="CSILVA",
        allowed_operations=["execute_debug"],
        ttl_minutes=10,
    )
    validated = approvals.validate(
        investigation_id="inv_qad_1",
        system="QAD",
        client="100",
        user="CSILVA",
        operation="execute_debug",
    )
    assert validated.approval_id == apr.approval_id

    # Expired approval blocked
    future = datetime.now(timezone.utc) + timedelta(minutes=60)
    with pytest.raises(SapSecurityError):
        approvals.validate(
            investigation_id="inv_qad_1",
            system="QAD",
            client="100",
            user="CSILVA",
            operation="execute_debug",
            now=future,
        )

    # Wrong user blocked
    with pytest.raises(SapSecurityError):
        approvals.validate(
            investigation_id="inv_qad_1",
            system="QAD",
            client="100",
            user="OTHERUSER",
            operation="execute_debug",
        )

    # Revoked approval blocked
    assert approvals.revoke("inv_qad_1") is True
    with pytest.raises(SapSecurityError):
        approvals.validate(
            investigation_id="inv_qad_1",
            system="QAD",
            client="100",
            user="CSILVA",
            operation="execute_debug",
        )

    # HMAC signature, plan_hash binding, and atomic single-use consumption (replay protection)
    from sap_debug.state_machine import compute_plan_hash

    signed_store = ApprovalStore(tmp_path / "signed_aprs", signing_secret="external-hsm-secret-key", require_signature=True)
    plan_a = {"target_program": "STFC_CONNECTION", "recommended_breakpoints": [{"line": 13}]}
    plan_b = {"target_program": "STFC_CONNECTION", "recommended_breakpoints": [{"line": 15}]}
    hash_a = compute_plan_hash(plan_a)
    hash_b = compute_plan_hash(plan_b)

    apr_s = signed_store.grant_external_approval(
        investigation_id="inv_signed",
        system="QAD",
        client="100",
        approved_by="CLAYTON",
        target_user="CSILVA",
        allowed_operations=["execute_debug"],
        plan_hash=hash_a,
    )
    assert apr_s.signature != ""

    # Plan tampering rejected
    with pytest.raises(SapSecurityError):
        signed_store.validate(
            investigation_id="inv_signed",
            system="QAD",
            client="100",
            user="CSILVA",
            operation="execute_debug",
            plan_hash=hash_b,
        )

    # First consumption succeeds
    signed_store.validate(
        investigation_id="inv_signed",
        system="QAD",
        client="100",
        user="CSILVA",
        operation="execute_debug",
        plan_hash=hash_a,
        consume=True,
    )

    # Replay attempt rejected
    with pytest.raises(SapSecurityError):
        signed_store.validate(
            investigation_id="inv_signed",
            system="QAD",
            client="100",
            user="CSILVA",
            operation="execute_debug",
            plan_hash=hash_a,
        )


# 4. Full Autonomous Lifecycle (Etapas A-F) via MCP Tools + Masking + Inconclusive + Cancel + Limits
def test_autonomous_investigation_mcp_lifecycle_and_inconclusive(tmp_path: Path):
    inv_store = InvestigationStore(tmp_path / "invs")
    apr_store = ApprovalStore(tmp_path / "aprs")
    guard = SapSecurityGuard(environment=SapEnvironment.QAD, qad_debug_approved=True)
    audit = SapAuditLogger(tmp_path / "audit.jsonl")
    rfc = SapRfcDiagnosticsClient(SapEnvironment.QAD, connection=FakeRfcConnection())
    adt = SapAdtClient(_make_cfg(SapEnvironment.QAD), guard, transport=_make_e2e_transport(hit_breakpoint=True))

    server = SapDebugMcpServer(
        environment=SapEnvironment.QAD,
        security_guard=guard,
        audit_logger=audit,
        rfc_client=rfc,
        adt_client=adt,
        investigation_store=inv_store,
        approval_store=apr_store,
        require_execution_gateway=False,
    )

    # Etapa A: Create via MCP
    c_res = server.call_tool(
        "sap_investigation_create",
        {"problem_description": "Documento FI não contabilizado empresa 2010 F5 001"},
    )
    assert c_res["status"] == "ok"
    inv_id = c_res["investigation"]["investigation_id"]

    # Etapa B & C: Collect evidence, analyze source, build hypotheses
    assert server.call_tool("sap_investigation_collect_evidence", {"investigation_id": inv_id, "log_object": "ZFI"})["status"] == "ok"
    assert server.call_tool("sap_investigation_analyze_source", {"investigation_id": inv_id, "abap_object": "ZTEST_FI"})["status"] == "ok"
    assert server.call_tool("sap_investigation_build_hypotheses", {"investigation_id": inv_id})["status"] == "ok"

    # Etapa D: Plan debug -> WAITING_APPROVAL
    p_res = server.call_tool("sap_investigation_plan_debug", {"investigation_id": inv_id, "interactive_mode": True})
    assert p_res["status"] == "ok"
    assert p_res["state"] == InvestigationState.WAITING_APPROVAL.value

    # Without external approval, execute_debug MUST be blocked
    unapproved = server.call_tool("sap_investigation_execute_debug", {"investigation_id": inv_id})
    assert unapproved["status"] == "blocked"

    # Grant external approval (outside agent)
    apr_store.grant_external_approval(
        investigation_id=inv_id,
        system="QAD",
        client="100",
        approved_by="CLAYTON",
        target_user="CSILVA",
        allowed_operations=["execute_debug"],
    )
    assert server.call_tool("sap_investigation_get_approval_status", {"investigation_id": inv_id})["approved"] is True

    # Etapa E: Execute controlled debug
    ex = server.call_tool("sap_investigation_execute_debug", {"investigation_id": inv_id, "step_over_count": 1})
    assert ex["status"] == "ok"
    assert ex["state"] == InvestigationState.COMPLETED.value
    assert ex["cleanup_status"]["clean"] is True

    # Inspect runtime & generate Markdown/JSON report with IBAN masking
    rt = server.call_tool("sap_investigation_inspect_runtime", {"investigation_id": inv_id})
    assert rt["status"] == "ok"
    assert len(rt["variables"]) >= 1

    rep = server.call_tool("sap_investigation_generate_report", {"investigation_id": inv_id, "output_dir": str(tmp_path / "reports")})
    assert rep["status"] == "ok"
    md_text = Path(rep["files"]["markdown"]).read_text(encoding="utf-8")
    assert "PT50000201231234567890154" not in md_text  # IBAN masked!
    assert "Estado Final da Limpeza" in md_text

    # Inconclusive scenario (breakpoint not hit)
    adt_miss = SapAdtClient(_make_cfg(SapEnvironment.QAD), guard, transport=_make_e2e_transport(hit_breakpoint=False))
    eng_miss = AutonomousInvestigationEngine(
        environment=SapEnvironment.QAD,
        rfc_client=rfc,
        security_guard=guard,
        audit_logger=audit,
        adt_client=adt_miss,
        store=inv_store,
        approval_store=apr_store,
    )
    rec_m = eng_miss.create_investigation(problem_description="Erro F5 001", user="CSILVA")
    eng_miss.analyze_source(rec_m.investigation_id, abap_object="ZTEST_FI")
    eng_miss.plan_debug(rec_m.investigation_id)
    apr_store.grant_external_approval(
        investigation_id=rec_m.investigation_id,
        system="QAD",
        client="100",
        approved_by="CLAYTON",
        target_user="CSILVA",
        allowed_operations=["execute_debug"],
    )
    res_m = eng_miss.execute_debug(rec_m.investigation_id)
    assert res_m.state == InvestigationState.INCONCLUSIVE.value
    assert res_m.diagnosis["root_cause_proven"] is False

    # Cancel scenario
    rec_c = eng_miss.create_investigation(problem_description="Cancel test", user="CSILVA")
    cancelled = eng_miss.cancel(rec_c.investigation_id)
    assert cancelled.state == InvestigationState.CANCELLED.value


# 5. Operational Limits Enforcement & Advanced Debugger Methods (stack nav, subcomponents, watchpoint)
def test_operational_limits_and_advanced_debugger_methods(tmp_path: Path):
    guard = SapSecurityGuard(environment=SapEnvironment.DEV)
    audit = SapAuditLogger(tmp_path / "adv.jsonl")
    adt = SapAdtClient(_make_cfg(SapEnvironment.DEV), guard, transport=_make_e2e_transport(hit_breakpoint=True))
    dbg = SapDebuggerClient(adt, guard, audit)

    assert dbg.attach_debug_session("DBG_P3_99")["status"] == "ok"
    assert dbg.set_stack_position(3)["status"] == "ok"
    sub = dbg.get_variable_subcomponents("LS_BKPF")
    assert sub["status"] == "ok" and sub["subcomponents"][0]["name"] == "BUKRS"
    assert dbg.set_watchpoint("LV_SUBRC", condition="LV_SUBRC <> 0")["status"] == "ok"

    # Limit enforcement: max_rfc_calls = 1
    rfc = SapRfcDiagnosticsClient(SapEnvironment.DEV, connection=FakeRfcConnection())
    eng = AutonomousInvestigationEngine(
        environment=SapEnvironment.DEV,
        rfc_client=rfc,
        security_guard=guard,
        audit_logger=audit,
        store=InvestigationStore(tmp_path / "lim_invs"),
        approval_store=ApprovalStore(tmp_path / "lim_aprs"),
        limits=OperationalLimits(max_rfc_calls=1),
    )
    rec = eng.create_investigation(problem_description="Erro F5 001", user="CSILVA")
    with pytest.raises(SapSecurityError):
        eng.collect_evidence(rec.investigation_id, log_object="ZFI", jobname="ZJOB")
