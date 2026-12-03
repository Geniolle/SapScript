from __future__ import annotations

import io
import json
from pathlib import Path
from typing import Any

import pytest

from sap_debug.adt_client import AdtHttpError, AdtResponse, SapAdtClient
from sap_debug.audit import SapAuditLogger
from sap_debug.debugger_client import SapDebuggerClient
from sap_debug.diagnostic_engine import SapDiagnosticEngine
from sap_debug.mcp_server import TOOL_DEFINITIONS, SapDebugMcpServer
from sap_debug.models import AdtEndpointConfig, SapEnvironment
from sap_debug.rfc_adapter import SapRfcDiagnosticsClient
from sap_debug.security import SapSecurityError, SapSecurityGuard, mask_sensitive_data
from sap_debug.source_analyzer import SapSourceAnalyzer


DISCOVERY_XML_FULL = """<?xml version="1.0" encoding="utf-8"?>
<app:service xmlns:app="http://www.w3.org/2007/app">
  <app:workspace>
    <app:collection href="/sap/bc/adt/debugger"/>
    <app:collection href="/sap/bc/adt/debugger/breakpoints"/>
    <app:collection href="/sap/bc/adt/debugger/listeners"/>
    <app:collection href="/sap/bc/adt/debugger/stack"/>
    <app:collection href="/sap/bc/adt/debugger/batch"/>
    <app:collection href="/sap/bc/adt/runtime/traces/abaptraces"/>
    <app:collection href="/sap/bc/adt/programs/programs"/>
    <app:collection href="/sap/bc/adt/repository/informationsystem/messagesearch"/>
  </app:workspace>
</app:service>
"""


class FakeRfcConnection:
    """In-memory mock for pyrfc.Connection used in unit tests."""

    def call(self, func_name: str, **kwargs: Any) -> dict[str, Any]:
        if func_name == "RFC_SYSTEM_INFO":
            return {
                "RFCSI_EXPORT": {
                    "RFCSYSID": "S4D",
                    "RFCSAPRL": "758",
                    "RFCDBSYS": "HDB",
                    "RFCOPSYS": "Linux",
                    "RFCHOST": "sjsaps4h",
                }
            }
        if func_name == "TH_GET_VIRT_HOST_DATA":
            proto = kwargs.get("PROTOCOL")
            return {"HOSTNAME": "sjsaps4hapd01.corp", "PORT": "8000" if proto == 1 else "44300"}
        if func_name == "SUSR_USER_AUTH_FOR_OBJ_GET":
            obj = kwargs.get("SEL_OBJECT")
            if obj == "S_DEBUG":
                raise RuntimeError("INTERNAL_ERROR ID:01 Number:128 S_DEBUG")
            if obj == "S_DEVELOP":
                return {
                    "VALUES": [
                        {"AUTH": "A1", "FIELD": "OBJTYPE", "VON": "DEBUG"},
                        {"AUTH": "A1", "FIELD": "ACTVT", "VON": "03"},
                    ]
                }
            return {"VALUES": [{"AUTH": "A1", "FIELD": "URI", "VON": "*"}]}
        if func_name == "RPY_PROGRAM_READ":
            return {
                "SOURCE_EXTENDED": [
                    {"LINE": "REPORT ZTEST_FI."},
                    {"LINE": "DATA lv_bukrs TYPE bukrs."},
                    {"LINE": "IF lv_bukrs IS INITIAL."},
                    {"LINE": "  MESSAGE e001(f5)."},
                    {"LINE": "ENDIF."},
                ]
            }
        if func_name == "RFC_READ_TABLE":
            tbl = kwargs.get("QUERY_TABLE")
            if tbl == "CVERS":
                return {"DATA": [{"WA": "SAP_BASIS|758|0002"}, {"WA": "S4CORE|108|0002"}]}
            if tbl == "T100":
                return {"DATA": [{"WA": "P|F5|001|Empresa não encontrada no sistema"}]}
            if tbl == "TADIR":
                return {"DATA": [{"WA": "R3TR|PROG|ZTEST_FI|ZFI|CSILVA"}]}
            if tbl == "BALHDR":
                return {"DATA": [{"WA": "000001|ZFI|ZFI_OM_VOUCHER|EXT1|20261203|100000|CSILVA|2|1"}]}
            if tbl == "SNAP":
                return {"DATA": [{"WA": "20261203|101500|sjsaps4h|CSILVA|100|0|RAISE_EXCEPTION"}]}
            if tbl == "TBTCO":
                return {"DATA": [{"WA": "ZJOB_FI|0001|CSILVA|20261203|090000|20261203|090001|20261203|090010|A"}]}
        return {}


def _make_config(env: SapEnvironment = SapEnvironment.DEV) -> AdtEndpointConfig:
    return AdtEndpointConfig(
        environment=env,
        host="sap-dev.internal",
        port=44300,
        client="100",
        user="CSILVA",
        passwd="SuperSecretPassword123!",
        scheme="https",
        verify_ssl=True,
    )


def _make_mock_adt_transport(responses: dict[tuple[str, str], AdtResponse | Exception]):
    calls: list[dict[str, Any]] = []

    def transport(req: Any, timeout: float, ssl_ctx: Any) -> AdtResponse:
        method = req.get_method().upper()
        url = req.full_url
        path = url.split("://", 1)[1].split("/", 1)[1].split("?", 1)[0]
        path = "/" + path
        calls.append({"method": method, "path": path, "url": url, "headers": dict(req.header_items())})
        for (m_key, p_key), resp in sorted(responses.items(), key=lambda kv: len(kv[0][1]), reverse=True):
            if m_key == method and path.startswith(p_key):
                if isinstance(resp, Exception):
                    raise resp
                return resp
        return AdtResponse(status=404, headers={}, body="Not Found")

    return transport, calls


# 1. ADT Communication, Authentication & Capability Discovery
def test_adt_discovery_and_auth_header_masking():
    guard = SapSecurityGuard(environment=SapEnvironment.DEV)
    transport, calls = _make_mock_adt_transport(
        {("GET", "/sap/bc/adt/discovery"): AdtResponse(200, {"X-CSRF-Token": "tok-123"}, DISCOVERY_XML_FULL)}
    )
    cfg = _make_config(SapEnvironment.DEV)
    assert "SuperSecretPassword123!" not in repr(cfg)
    assert "passwd" not in cfg.safe_summary()

    client = SapAdtClient(cfg, guard, transport=transport)
    caps = client.discover_capabilities()

    assert caps.adt_reachable is True
    assert caps.debugger_supported is True
    assert caps.breakpoints_supported is True
    assert caps.listeners_supported is True
    assert caps.stack_supported is True
    assert caps.dumps_adt_supported is False
    assert any("SNAP" in lim for lim in caps.limitations)
    assert calls[0]["headers"]["Authorization"].startswith("Basic ")


# 2. HTTP Error, SSL Error, and Timeout Handling
def test_adt_http_ssl_and_timeout_handling():
    guard = SapSecurityGuard(environment=SapEnvironment.DEV)

    # SSL self-signed error
    t_ssl, _ = _make_mock_adt_transport(
        {
            ("GET", "/sap/bc/adt/discovery"): AdtHttpError(
                "SSL cert failed", is_ssl_error=True
            )
        }
    )
    caps_ssl = SapAdtClient(_make_config(), guard, transport=t_ssl).discover_capabilities()
    assert caps_ssl.adt_reachable is False
    assert any("SAP_ADT_CA_BUNDLE" in lim for lim in caps_ssl.limitations)

    # HTTP 403 Forbidden
    t_403, _ = _make_mock_adt_transport(
        {("GET", "/sap/bc/adt/discovery"): AdtHttpError("Forbidden", status_code=403)}
    )
    caps_403 = SapAdtClient(_make_config(), guard, transport=t_403).discover_capabilities()
    assert caps_403.adt_reachable is False
    assert caps_403.http_status == 403


# 3. PRD Protection, QAD Approval, Dry-Run, Write Blocking, Deny-by-Default
def test_security_guard_prd_qad_dry_run_and_mutations():
    # PRD blocks all active debugging and non-GET HTTP
    prd_guard = SapSecurityGuard(environment=SapEnvironment.PRD)
    prd_guard.assert_operation_allowed("sap_get_system_info")
    for op in ("sap_set_breakpoint", "sap_attach_debug_session", "sap_debug_step_over", "sap_debug_continue", "sap_debug_get_variables"):
        with pytest.raises(SapSecurityError):
            prd_guard.assert_operation_allowed(op, approved=True)
    with pytest.raises(SapSecurityError):
        prd_guard.assert_http_method_allowed("POST", "/sap/bc/adt/debugger/breakpoints")

    # QAD requires explicit approval
    qad_guard = SapSecurityGuard(environment=SapEnvironment.QAD, qad_debug_approved=False)
    with pytest.raises(SapSecurityError):
        qad_guard.assert_operation_allowed("sap_set_breakpoint", approved=False)
    qad_guard.assert_operation_allowed("sap_set_breakpoint", approved=True)

    # Dry-run blocks breakpoints even in DEV
    dry_guard = SapSecurityGuard(environment=SapEnvironment.DEV, dry_run=True)
    dry_guard.assert_operation_allowed("sap_analyze_error")
    with pytest.raises(SapSecurityError):
        dry_guard.assert_operation_allowed("sap_set_breakpoint")

    # Forbidden mutations & unclassified operations blocked (deny-by-default)
    dev_guard = SapSecurityGuard(environment=SapEnvironment.DEV)
    for bad in ("change_variable", "edit_abap_source", "commit_work", "create_transport", "unknown_magic_op"):
        with pytest.raises(SapSecurityError):
            dev_guard.assert_operation_allowed(bad)

    # Block modifying ABAP source or variables over ADT HTTP
    with pytest.raises(SapSecurityError):
        dev_guard.assert_http_method_allowed("PUT", "/sap/bc/adt/programs/programs/ztest/source/main")
    with pytest.raises(SapSecurityError):
        dev_guard.assert_http_method_allowed("PUT", "/sap/bc/adt/debugger/variables/LV_X")

    # Block interrupting another user's session
    with pytest.raises(SapSecurityError):
        dev_guard.assert_operation_allowed("sap_attach_debug_session", target_user="OTHERUSER", current_user="CSILVA")


# 4. Breakpoints, Sessions, Stepping, Variables, Internal Tables, Ownership & Timeout
def test_debugger_lifecycle_and_safety(tmp_path: Path):
    guard = SapSecurityGuard(environment=SapEnvironment.DEV, max_debug_steps=2, max_table_rows=2)
    audit = SapAuditLogger(tmp_path / "audit.jsonl")

    responses: dict[tuple[str, str], AdtResponse | Exception] = {
        ("GET", "/sap/bc/adt/discovery"): AdtResponse(200, {"X-CSRF-Token": "csrf-ok"}, DISCOVERY_XML_FULL),
        ("POST", "/sap/bc/adt/debugger/breakpoints"): AdtResponse(
            200, {}, '<dbg:breakpoints xmlns:dbg="http://www.sap.com/adt/debugger"><dbg:breakpoint id="BP_001"/></dbg:breakpoints>'
        ),
        ("DELETE", "/sap/bc/adt/debugger/breakpoints/BP_001"): AdtResponse(204, {}, ""),
        ("GET", "/sap/bc/adt/debugger/listeners"): AdtResponse(
            200, {}, '<dbg:listeners xmlns:dbg="http://www.sap.com/adt/debugger"><dbg:debuggee ID="DBG_99" DEBUGGEE_USER="CSILVA" PRG_CURR="ZTEST_FI" LINE_CURR="4"/></dbg:listeners>'
        ),
        ("POST", "/sap/bc/adt/debugger"): AdtResponse(
            200, {}, '<dbg:state xmlns:dbg="http://www.sap.com/adt/debugger" PRG_CURR="ZTEST_FI" INCL_CURR="ZTEST_FI" LINE_CURR="4"/>'
        ),
        ("GET", "/sap/bc/adt/debugger/stack"): AdtResponse(
            200, {}, '<dbg:stack xmlns:dbg="http://www.sap.com/adt/debugger"><dbg:stackEntry programName="ZTEST_FI" includeName="ZTEST_FI" eventName="START-OF-SELECTION" eventType="EVENT" line="4"/></dbg:stack>'
        ),
        ("POST", "/sap/bc/adt/debugger/variables"): AdtResponse(
            200, {}, '<dbg:vars xmlns:dbg="http://www.sap.com/adt/debugger"><dbg:variable NAME="LV_BUKRS" TECHNICAL_TYPE="CHAR4" VALUE="2100"/><dbg:variable NAME="LV_IBAN" TECHNICAL_TYPE="CHAR34" VALUE="PT50000201231234567890154"/></dbg:vars>'
        ),
        ("GET", "/sap/bc/adt/debugger/variables/LT_BSEG"): AdtResponse(
            200, {}, '<tbl><row><c name="BELNR">7040000143</c><c name="DMBTR">53.95</c></row><row><c name="BELNR">7040000144</c><c name="DMBTR">10.00</c></row><row><c name="BELNR">7040000145</c></row></tbl>'
        ),
    }
    transport, _ = _make_mock_adt_transport(responses)
    adt = SapAdtClient(_make_config(SapEnvironment.DEV), guard, transport=transport)
    dbg = SapDebuggerClient(adt, guard, audit)

    # Create and list breakpoint
    bp_res = dbg.set_breakpoint("/sap/bc/adt/programs/programs/ztest_fi/source/main", 4)
    assert bp_res["status"] == "ok"
    assert bp_res["breakpoint"]["breakpoint_id"] == "BP_001"
    assert dbg.list_breakpoints()["count"] == 1

    # Refuse to remove foreign breakpoint
    with pytest.raises(SapSecurityError):
        dbg.remove_breakpoint("FOREIGN_BP_999")

    # List & attach session
    sess_list = dbg.list_debug_sessions()
    assert sess_list["status"] == "ok"
    assert sess_list["sessions"][0]["debuggee_id"] == "DBG_99"

    att = dbg.attach_debug_session("DBG_99")
    assert att["status"] == "ok"
    assert att["session"]["program"] == "ZTEST_FI"

    # Inspect call stack, variables (with IBAN masking), and internal table (bounded to max_table_rows=2)
    stack = dbg.get_call_stack()
    assert stack["status"] == "ok"
    assert stack["stack"][0]["program"] == "ZTEST_FI"

    vars_res = dbg.get_variables(["LV_BUKRS", "LV_IBAN"])
    assert vars_res["status"] == "ok"
    iban_var = [v for v in vars_res["variables"] if v["name"] == "LV_IBAN"][0]
    assert "PT50000201231234567890154" not in iban_var["value"]
    assert "***" in iban_var["value"]

    tbl_res = dbg.get_internal_table("LT_BSEG", max_rows=50)
    assert tbl_res["status"] == "ok"
    assert tbl_res["row_count"] == 2  # capped by guard.max_table_rows

    # Step budget enforcement (max_debug_steps = 2)
    assert dbg.step_over()["status"] == "ok"
    assert dbg.step_into()["status"] == "ok"
    with pytest.raises(SapSecurityError):
        dbg.continue_execution()

    # Detach cleans up owned breakpoint
    det = dbg.detach(cleanup_breakpoints=True)
    assert det["detached"] is True
    assert "BP_001" in det["removed_breakpoints"]
    assert dbg.list_breakpoints()["count"] == 0

    # Audit log written and free of password
    audit_text = (tmp_path / "audit.jsonl").read_text(encoding="utf-8")
    assert "SuperSecretPassword123!" not in audit_text
    assert "sap_set_breakpoint" in audit_text
    assert "sap_debug_detach" in audit_text


def test_debugger_timeout_on_listeners(tmp_path: Path):
    guard = SapSecurityGuard(environment=SapEnvironment.DEV)
    audit = SapAuditLogger(tmp_path / "audit_to.jsonl")
    transport, _ = _make_mock_adt_transport(
        {("GET", "/sap/bc/adt/debugger/listeners"): AdtHttpError("timed out", is_timeout=True)}
    )
    adt = SapAdtClient(_make_config(), guard, transport=transport)
    dbg = SapDebuggerClient(adt, guard, audit)
    res = dbg.list_debug_sessions(timeout_seconds=1)
    assert res["status"] == "timeout"
    assert res["sessions"] == []


# 5. Credential Masking
def test_mask_sensitive_data():
    sample = {
        "user": "CSILVA",
        "passwd": "Secret123",
        "header": "Basic Q1NJTFZBOlNlY3JldA==",
        "iban_text": "Transfer to PT50000201231234567890154 done",
        "salary": 5000,
    }
    masked = mask_sensitive_data(sample)
    assert masked["user"] == "CSILVA"
    assert masked["passwd"] == "***REDACTED***"
    assert "Q1NJTFZBOlNlY3JldA==" not in masked["header"]
    assert "PT50000201231234567890154" not in masked["iban_text"]
    assert masked["salary"] == "***REDACTED***"


# 6. MCP Server Protocol, Parameter Validation, 24 Tools & Diagnostic Reports
def test_mcp_server_jsonrpc_and_diagnostic_report(tmp_path: Path):
    assert len(TOOL_DEFINITIONS) >= 52
    guard = SapSecurityGuard(environment=SapEnvironment.DEV, dry_run=True)
    audit = SapAuditLogger(tmp_path / "mcp_audit.jsonl")
    rfc = SapRfcDiagnosticsClient(SapEnvironment.DEV, connection=FakeRfcConnection())
    transport, _ = _make_mock_adt_transport(
        {("GET", "/sap/bc/adt/discovery"): AdtResponse(200, {}, DISCOVERY_XML_FULL)}
    )
    adt = SapAdtClient(_make_config(SapEnvironment.DEV), guard, transport=transport)
    server = SapDebugMcpServer(
        environment=SapEnvironment.DEV,
        security_guard=guard,
        audit_logger=audit,
        rfc_client=rfc,
        adt_client=adt,
    )

    # JSON-RPC initialize + tools/list
    init_resp = server.handle_jsonrpc_message({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {}})
    assert init_resp is not None
    assert init_resp["result"]["serverInfo"]["name"] == "sap-debug-mcp"

    list_resp = server.handle_jsonrpc_message({"jsonrpc": "2.0", "id": 2, "method": "tools/list"})
    assert len(list_resp["result"]["tools"]) >= 52

    # Invalid parameters rejected
    bad_call = server.call_tool("sap_read_abap_source", {})
    assert bad_call["status"] == "invalid_params"

    # Dry-run blocks breakpoint via MCP
    blocked = server.call_tool("sap_set_breakpoint", {"object_uri": "/sap/bc/adt/programs/programs/ztest_fi/source/main", "line": 4})
    assert blocked["status"] == "blocked"

    # Analyze error + generate Markdown/JSON report via MCP
    rep = server.call_tool(
        "sap_generate_diagnostic_report",
        {
            "problem_description": "Documento FI não contabilizado na empresa 2010",
            "message_class": "F5",
            "message_number": "001",
            "abap_object": "ZTEST_FI",
            "object_type": "PROG",
            "output_dir": str(tmp_path),
            "stem": "f5_001_report",
        },
    )
    assert rep["status"] == "ok"
    assert rep["report"]["root_cause_proven"] is True
    assert rep["report"]["code_line"] == 4
    assert Path(rep["files"]["markdown"]).exists()
    assert Path(rep["files"]["json"]).exists()
    md_content = Path(rep["files"]["markdown"]).read_text(encoding="utf-8")
    assert "Relatório de Diagnóstico SAP" in md_content
    assert "F5 001" in md_content

    # Test stdio loop directly
    stdin = io.StringIO(json.dumps({"jsonrpc": "2.0", "id": 9, "method": "ping"}) + "\n")
    stdout = io.StringIO()
    server.serve_stdio(stdin=stdin, stdout=stdout)
    out_msg = json.loads(stdout.getvalue().strip())
    assert out_msg["id"] == 9
    assert out_msg["result"] == {}


def test_source_analyzer_skips_declarations():
    analyzer = SapSourceAnalyzer()
    assert analyzer.is_executable_line("DATA lv_x TYPE i.") is False
    assert analyzer.is_executable_line("METHODS: run.") is False
    assert analyzer.is_executable_line("* comment") is False
    assert analyzer.is_executable_line("CHECK sy-subrc = 0.") is True
    res = analyzer.analyze(
        "ZTEST",
        [
            "DATA lv_a TYPE i.",
            "IF lv_a IS INITIAL.",
            "  lo_obj->check_data( ).",
            "  CHECK sy-subrc = 0.",
            "  MESSAGE e001(f5).",
            "ENDIF.",
        ],
        target_message_class="F5",
        target_message_number="001",
    )
    assert res.suggested_breakpoints == [5]
    assert len(res.branch_conditions) == 1
    assert res.called_methods[0]["method"] == "CHECK_DATA"


# 7. Phase 2 — Breakpoint preservation (syncScope=partial), broad DELETE block, communication failure
def test_breakpoint_preservation_and_broad_delete_blocked(tmp_path: Path):
    guard = SapSecurityGuard(environment=SapEnvironment.DEV)
    audit = SapAuditLogger(tmp_path / "bp_preserve.jsonl")
    captured_bodies: list[str] = []

    def transport(req: Any, timeout: float, ssl_ctx: Any) -> AdtResponse:
        if req.get_method() == "GET":
            return AdtResponse(200, {"X-CSRF-Token": "tok"}, DISCOVERY_XML_FULL)
        body = req.data.decode("utf-8") if isinstance(req.data, (bytes, bytearray)) else str(req.data or "")
        captured_bodies.append(body)
        return AdtResponse(200, {}, '<dbg:breakpoints xmlns:dbg="http://www.sap.com/adt/debugger"><breakpoint id="BP_OWN_1"/></dbg:breakpoints>')

    adt = SapAdtClient(_make_config(), guard, transport=transport)
    dbg = SapDebuggerClient(adt, guard, audit)

    res = dbg.set_breakpoint("/sap/bc/adt/programs/programs/ztest/source/main", 10)
    assert res["status"] == "ok"
    assert '<syncScope mode="full">' in captured_bodies[0]
    assert f'terminalId="{dbg.terminal_id}"' in captured_bodies[0]

    # Adding a second breakpoint preserves the first owned breakpoint in the sync payload
    res2 = dbg.set_breakpoint("/sap/bc/adt/programs/programs/ztest/source/main", 20)
    assert res2["status"] == "ok"
    assert "#start=10" in captured_bodies[1] and "#start=20" in captured_bodies[1]

    # Broad DELETE without breakpoint ID must be blocked
    with pytest.raises(SapSecurityError):
        guard.assert_http_method_allowed("DELETE", "/sap/bc/adt/debugger/breakpoints")

    # Communication failure during set_breakpoint returns communication_error without wiping owned list
    t_err, _ = _make_mock_adt_transport(
        {
            ("GET", "/sap/bc/adt/discovery"): AdtResponse(200, {"X-CSRF-Token": "tok"}, DISCOVERY_XML_FULL),
            ("POST", "/sap/bc/adt/debugger/breakpoints"): AdtHttpError("Network dropped"),
        }
    )
    dbg_err = SapDebuggerClient(SapAdtClient(_make_config(), guard, transport=t_err), guard, audit)
    err_res = dbg_err.set_breakpoint("/sap/bc/adt/programs/programs/ztest/source/main", 12)
    assert err_res["status"] == "communication_error"


# 8. Phase 2 — Expired session, breakpoint not hit, abandoned listener, auth error, concurrent session
def test_phase2_edge_cases_expired_concurrent_auth_listener(tmp_path: Path):
    guard = SapSecurityGuard(environment=SapEnvironment.DEV)
    audit = SapAuditLogger(tmp_path / "phase2_edges.jsonl")

    # 8a. Breakpoint not hit (empty listeners response)
    t_empty, _ = _make_mock_adt_transport(
        {
            ("GET", "/sap/bc/adt/discovery"): AdtResponse(200, {"X-CSRF-Token": "tok"}, DISCOVERY_XML_FULL),
            ("POST", "/sap/bc/adt/debugger/listeners"): AdtResponse(200, {}, '<dbg:listeners xmlns:dbg="http://www.sap.com/adt/debugger"/>'),
            ("DELETE", "/sap/bc/adt/debugger/listeners"): AdtResponse(200, {}, ""),
        }
    )
    dbg_empty = SapDebuggerClient(SapAdtClient(_make_config(), guard, transport=t_empty), guard, audit)
    res_nh = dbg_empty.start_listener(timeout_seconds=1)
    assert res_nh["status"] == "breakpoint_not_hit"
    assert dbg_empty.stop_listener()["status"] == "ok"

    # 8b. Authorization error (HTTP 403)
    t_403, _ = _make_mock_adt_transport(
        {
            ("GET", "/sap/bc/adt/discovery"): AdtResponse(200, {"X-CSRF-Token": "tok"}, DISCOVERY_XML_FULL),
            ("POST", "/sap/bc/adt/debugger/listeners"): AdtHttpError("Forbidden", status_code=403),
        }
    )
    dbg_403 = SapDebuggerClient(SapAdtClient(_make_config(), guard, transport=t_403), guard, audit)
    assert dbg_403.start_listener(timeout_seconds=1)["status"] == "unauthorized"

    # 8c. Concurrent session blocked + expired session (HTTP 410) + SY-* vars + CSV table pagination
    call_count = {"step": 0}

    def dynamic_transport(req: Any, timeout: float, ssl_ctx: Any) -> AdtResponse:
        m = req.get_method().upper()
        url = req.full_url
        if m == "GET" and "/discovery" in url:
            return AdtResponse(200, {"X-CSRF-Token": "tok"}, DISCOVERY_XML_FULL)
        if m == "POST" and "method=attach" in url:
            return AdtResponse(200, {}, '<dbg:state xmlns:dbg="http://www.sap.com/adt/debugger" PRG_CURR="ZTEST" LINE_CURR="10"/>')
        if m == "POST" and "/debugger/variables" in url:
            body = req.data.decode("utf-8") if isinstance(req.data, (bytes, bytearray)) else ""
            assert "SY-SUBRC" in body and "SY-MSGID" in body
            return AdtResponse(200, {}, '<dbg:vars xmlns:dbg="http://www.sap.com/adt/debugger"><dbg:variable NAME="SY-SUBRC" TECHNICAL_TYPE="I" VALUE="0"/></dbg:vars>')
        if m == "GET" and "/debugger/variables/LT_DATA" in url:
            return AdtResponse(200, {}, "BELNR,DMBTR\n700001,10.00\n700002,20.00\n")
        if m == "POST" and "method=stepOver" in url:
            call_count["step"] += 1
            if call_count["step"] == 1:
                return AdtResponse(200, {}, '<dbg:state xmlns:dbg="http://www.sap.com/adt/debugger" PRG_CURR="ZTEST" LINE_CURR="11"/>')
            raise AdtHttpError("Gone", status_code=410)
        return AdtResponse(200, {}, "")

    dbg_dyn = SapDebuggerClient(SapAdtClient(_make_config(), guard, transport=dynamic_transport), guard, audit)
    assert dbg_dyn.attach_debug_session("DBG_1")["status"] == "ok"
    # Concurrent attach blocked
    assert dbg_dyn.attach_debug_session("DBG_2")["status"] == "concurrent_session_blocked"
    # SY-* vars inspection
    v_res = dbg_dyn.get_variables([], include_system_vars=True)
    assert v_res["status"] == "ok" and v_res["variables"][0]["name"] == "SY-SUBRC"
    # CSV paginated internal table
    t_res = dbg_dyn.get_internal_table("LT_DATA", offset=0, max_rows=2)
    assert t_res["status"] == "ok" and t_res["row_count"] == 2 and t_res["offset"] == 0
    # First stepOver succeeds with write_risk_warning
    s1 = dbg_dyn.step_over()
    assert s1["status"] == "ok" and "write_risk_warning" in s1
    # Second stepOver hits HTTP 410 -> session_expired
    s2 = dbg_dyn.step_over()
    assert s2["status"] == "session_expired"

