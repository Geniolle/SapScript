from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path
from typing import Any
from unittest.mock import MagicMock

import pytest

from sap_debug.audit import SapAuditLogger
from sap_debug.gui_debugger import SapGuiDebuggerAdapter
from sap_debug.mcp_server import SapDebugMcpServer
from sap_debug.models import SapEnvironment
from sap_debug.security import SapSecurityError, SapSecurityGuard


# ---------------------------------------------------------------------------
# Simulated SAP GUI Scripting COM hierarchy (zero SAP connection required)
# ---------------------------------------------------------------------------


class _FakeControl:
    def __init__(
        self,
        ctrl_id: str,
        ctrl_type: str,
        *,
        text: str = "",
        children: list[Any] | None = None,
        current_line: int | None = None,
        rows: list[dict[str, str]] | None = None,
    ) -> None:
        self.Id = ctrl_id
        self.Type = ctrl_type
        self.Text = text
        self.Children = children or []
        self.CurrentLine = current_line
        self._rows = rows or []
        self.RowCount = len(self._rows)
        self.ColumnOrder = list(self._rows[0].keys()) if self._rows else []
        self.sent_vkeys: list[int] = []

    def GetCellValue(self, row: int, col: str) -> str:
        return self._rows[row][col]

    def sendVKey(self, vkey: int) -> None:
        self.sent_vkeys.append(vkey)
        # Simulate advancing 1 line on F6 (Step Over)
        if vkey == 6:
            for ch in self.Children:
                if ch.Id.endswith("TPDA_LINE"):
                    ch.Text = str(int(ch.Text) + 1)
                if ch.CurrentLine is not None:
                    ch.CurrentLine += 1


class _FakeInfo:
    def __init__(self, sid: str, client: str, user: str, tcode: str, prog: str, screen: str = "0100") -> None:
        self.SystemName = sid
        self.Client = client
        self.User = user
        self.Transaction = tcode
        self.Program = prog
        self.ScreenNumber = screen


class _FakeSession:
    def __init__(self, info: _FakeInfo, wnd0: _FakeControl, sbar: _FakeControl | None = None) -> None:
        self.Info = info
        self._wnd0 = wnd0
        self._sbar = sbar or _FakeControl("wnd[0]/sbar", "GuiStatusbar", text="")
        self._sbar.MessageType = ""
        self._sbar.MessageId = ""
        self._sbar.MessageNumber = ""

    def findById(self, path: str) -> Any:
        if path == "wnd[0]":
            return self._wnd0
        if path == "wnd[0]/sbar":
            return self._sbar
        raise KeyError(path)


class _FakeCollection:
    def __init__(self, items: list[Any]) -> None:
        self.Children = items


def _build_simulated_sapgui(*, sid: str = "S4Q", user: str = "CSILVA", in_debugger: bool = True):
    prog_ctrl = _FakeControl("wnd[0]/usr/txtTPDA_PROGRAM", "GuiTextField", text="SAPLSTFC")
    incl_ctrl = _FakeControl("wnd[0]/usr/txtTPDA_INCLUDE", "GuiTextField", text="LSTFCU01")
    line_ctrl = _FakeControl("wnd[0]/usr/txtTPDA_LINE", "GuiTextField", text="13")
    editor = _FakeControl(
        "wnd[0]/usr/cntlEDITOR",
        "GuiAbapEdit",
        text="FUNCTION STFC_CONNECTION.\n  ECHOTEXT = REQUTEXT.\nENDFUNCTION.",
        current_line=13,
    )
    stack_grid = _FakeControl(
        "wnd[0]/usr/cntlSTACK_GRID",
        "GuiGridView",
        rows=[
            {"LEVEL": "1", "EVENT": "FUNCTION STFC_CONNECTION", "PROGRAM": "SAPLSTFC", "LINE": "13"},
            {"LEVEL": "2", "EVENT": "START-OF-SELECTION", "PROGRAM": "RS_TESTFRAME_CALL", "LINE": "45"},
        ],
    )
    vars_grid = _FakeControl(
        "wnd[0]/usr/cntlVAR_GRID",
        "GuiGridView",
        rows=[
            {"NAME": "REQUTEXT", "VALUE": "SAP_DEBUG_VSCODE_TEST"},
            {"NAME": "SY-SUBRC", "VALUE": "0"},
            {"NAME": "SY-UNAME", "VALUE": "CSILVA"},
            {"NAME": "SY-MANDT", "VALUE": "100"},
        ],
    )
    itab_grid = _FakeControl(
        "wnd[0]/usr/cntlITAB_GRID",
        "GuiGridView",
        rows=[{"ROW": "1", "BUKRS": "2010", "BELNR": "5100000001"}],
    )
    wnd0 = _FakeControl(
        "wnd[0]",
        "GuiMainWindow",
        text="ABAP Debugger (S4Q/100)" if in_debugger else "Function Builder: SE37",
        children=[prog_ctrl, incl_ctrl, line_ctrl, editor, stack_grid, vars_grid, itab_grid],
    )
    sess = _FakeSession(
        _FakeInfo(
            sid=sid,
            client="100",
            user=user,
            tcode="SE37",
            prog="SAPLTPDA_GUI" if in_debugger else "SAPLSEU_FB",
        ),
        wnd0,
    )
    app = _FakeCollection([_FakeCollection([sess])])
    return app, wnd0


# ---------------------------------------------------------------------------
# Unit & MCP Integration Tests for Local VS Code SAP GUI Debugger
# ---------------------------------------------------------------------------


def test_gui_debugger_full_simulated_workflow_and_human_confirm(tmp_path: Path):
    app, wnd0 = _build_simulated_sapgui(sid="S4Q", user="CSILVA", in_debugger=True)
    confirm_calls: list[tuple[str, str]] = []

    def fake_confirm(action: str, details: str) -> bool:
        confirm_calls.append((action, details))
        return True

    adapter = SapGuiDebuggerAdapter(
        allowed_user="CSILVA",
        audit_logger=SapAuditLogger(tmp_path / "gui_audit.jsonl"),
        application_provider=lambda: app,
        human_confirm_callback=fake_confirm,
    )

    # 1. List & select session
    listed = adapter.list_sessions()
    assert listed["count"] == 1
    assert listed["sessions"][0]["system_id"] == "S4Q"
    assert listed["sessions"][0]["is_debugger"] is True

    sel = adapter.select_session(system_id="S4Q", client="100")
    assert sel["selected"]["session_key"] == "conn[0]/ses[0]"

    # 2. Read status, source, stack, variables, specific variable, internal table
    st = adapter.get_debug_status()
    assert st["debug_program"] == "SAPLSTFC"
    assert st["debug_include"] == "LSTFCU01"
    assert st["debug_line"] == 13

    src = adapter.get_visible_source()
    assert src["status"] == "ok"
    assert "STFC_CONNECTION" in src["lines"][0]

    stack = adapter.get_call_stack()
    assert stack["depth"] == 2

    var_req = adapter.read_variable("REQUTEXT")
    assert var_req["found"] is True
    assert var_req["entries"][0]["VALUE"] == "SAP_DEBUG_VSCODE_TEST"

    tbl = adapter.read_internal_table("LT_DOC")
    assert tbl["row_count"] == 1

    # 3. Step Over (F6) triggers local human confirmation and advances line 13 -> 14
    step = adapter.step_over()
    assert len(confirm_calls) == 1
    assert "Step Over (F6)" in confirm_calls[0][0]
    assert step["line_before"] == 13
    assert step["line_after"] == 14
    assert wnd0.sent_vkeys == [6]

    # 4. Finish cleanly
    fin = adapter.finish_session()
    assert fin["status"] == "ok"


def test_gui_debugger_blocks_prd_wrong_user_and_human_rejection(tmp_path: Path):
    # PRD (S4P) MUST be permanently blocked
    prd_app, _ = _build_simulated_sapgui(sid="S4P", user="CSILVA", in_debugger=True)
    prd_adapter = SapGuiDebuggerAdapter(
        allowed_user="CSILVA",
        audit_logger=SapAuditLogger(tmp_path / "prd_audit.jsonl"),
        application_provider=lambda: prd_app,
        human_confirm_callback=lambda a, d: True,
    )
    with pytest.raises(SapSecurityError, match="produção|PRD|S4P"):
        prd_adapter.select_session(system_id="S4P")

    # Wrong SAP user MUST not be selectable
    other_app, _ = _build_simulated_sapgui(sid="S4Q", user="OTHERUSER", in_debugger=True)
    other_adapter = SapGuiDebuggerAdapter(
        allowed_user="CSILVA",
        audit_logger=SapAuditLogger(tmp_path / "other_audit.jsonl"),
        application_provider=lambda: other_app,
        human_confirm_callback=lambda a, d: True,
    )
    with pytest.raises(SapSecurityError, match="Nenhuma sessão SAP GUI elegível"):
        other_adapter.select_session(system_id="S4Q")

    # Human rejection blocks Step Over without sending VKey
    qad_app, wnd0 = _build_simulated_sapgui(sid="S4Q", user="CSILVA", in_debugger=True)
    reject_adapter = SapGuiDebuggerAdapter(
        allowed_user="CSILVA",
        audit_logger=SapAuditLogger(tmp_path / "rej_audit.jsonl"),
        application_provider=lambda: qad_app,
        human_confirm_callback=lambda a, d: False,
    )
    reject_adapter.select_session(system_id="S4Q")
    with pytest.raises(SapSecurityError, match="recusada na confirmação humana"):
        reject_adapter.step_over()
    assert wnd0.sent_vkeys == []


def test_mcp_server_exposes_gui_tools_and_gui_only_stdio_works(tmp_path: Path):
    app, _ = _build_simulated_sapgui(sid="S4Q", user="CSILVA", in_debugger=True)
    adapter = SapGuiDebuggerAdapter(
        allowed_user="CSILVA",
        audit_logger=SapAuditLogger(tmp_path / "mcp_gui_audit.jsonl"),
        application_provider=lambda: app,
        human_confirm_callback=lambda a, d: True,
    )
    rfc = MagicMock()
    server = SapDebugMcpServer(
        environment=SapEnvironment.QAD,
        security_guard=SapSecurityGuard(SapEnvironment.QAD, dry_run=False),
        audit_logger=SapAuditLogger(tmp_path / "mcp_audit.jsonl"),
        rfc_client=rfc,
        adt_client=None,
        gui_debugger=adapter,
    )

    assert server.call_tool("sap_gui_list_sessions", {})["count"] == 1
    assert server.call_tool("sap_gui_select_session", {"system_id": "S4Q", "client": "100"})["status"] == "ok"
    assert server.call_tool("sap_gui_debug_status", {})["debug_line"] == 13
    assert server.call_tool("sap_gui_debug_step_over", {})["line_after"] == 14
    assert server.call_tool("sap_gui_debug_finish", {})["status"] == "ok"

    # Real subprocess STDIO handshake in --gui-only mode (exact VS Code / Codex launch command)
    msgs = [
        {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2024-11-05", "capabilities": {}, "clientInfo": {"name": "vscode-mcp", "version": "1.0"}}},
        {"jsonrpc": "2.0", "method": "notifications/initialized"},
        {"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}},
    ]
    proc = subprocess.run(
        [sys.executable, "-m", "sap_debug", "mcp", "--system", "QAD", "--gui-only"],
        input="\n".join(json.dumps(m) for m in msgs) + "\n",
        capture_output=True,
        text=True,
        timeout=15,
        cwd=str(Path(__file__).resolve().parent.parent),
    )
    assert proc.returncode == 0, f"STDERR: {proc.stderr}"
    responses = [json.loads(line) for line in proc.stdout.splitlines() if line.strip()]
    tool_names = {t["name"] for t in responses[1]["result"]["tools"]}
    for expected in (
        "sap_gui_list_sessions",
        "sap_gui_select_session",
        "sap_gui_debug_status",
        "sap_gui_debug_source",
        "sap_gui_debug_stack",
        "sap_gui_debug_variables",
        "sap_gui_debug_read_variable",
        "sap_gui_debug_read_table",
        "sap_gui_debug_step_into",
        "sap_gui_debug_step_over",
        "sap_gui_debug_step_out",
        "sap_gui_debug_continue",
        "sap_gui_debug_breakpoints",
        "sap_gui_set_breakpoint",
        "sap_gui_debug_finish",
        "sap_investigate_error",
        "sap_generate_diagnosis",
    ):
        assert expected in tool_names


def test_scripting_preflight_reads_enables_qad_blocks_prd_and_checks_complementary(tmp_path: Path):
    from sap_debug.gui_scripting_preflight import SapGuiScriptingPreflight

    # 1. PRD is permanently blocked
    prd_pf = SapGuiScriptingPreflight(environment=SapEnvironment.PRD, audit_logger=SapAuditLogger(tmp_path / "pf.jsonl"))
    with pytest.raises(SapSecurityError, match="PRD"):
        prd_pf.ensure_ready()

    # 2. QAD with sapgui/user_scripting=FALSE -> dynamically enables to TRUE and reads 4 complementary params
    state = {
        "sapgui/user_scripting": "FALSE",
        "sapgui/user_scripting_per_user": "FALSE",
        "sapgui/user_scripting_set_readonly": "TRUE",
        "sapgui/user_scripting_disable_recording": "FALSE",
        "sapgui/user_scripting_force_notification": "TRUE",
    }

    class _FakeConn:
        def call(self, fn: str, **kwargs: Any) -> dict[str, Any]:
            if fn == "TH_GET_PARAMETER":
                return {"PARAMETER_VALUE": state[kwargs["PARAMETER_NAME"]]}
            if fn == "TH_CHANGE_PARAMETER":
                assert kwargs["PARAMETER_NAME"] == "sapgui/user_scripting"
                assert kwargs["PARAMETER_VALUE"] == "TRUE"
                assert kwargs["CHECK_PARAMETER"] == 1
                state["sapgui/user_scripting"] = "TRUE"
                return {}
            raise AssertionError(f"Unexpected RFC call: {fn}")

    fake_rfc = MagicMock()
    fake_rfc._ensure_connection.return_value = _FakeConn()
    fake_rfc.get_system_info.return_value = MagicMock(sysid="S4Q", client="100", user="CSILVA")

    qad_pf = SapGuiScriptingPreflight(
        environment=SapEnvironment.QAD,
        rfc_client=fake_rfc,
        audit_logger=SapAuditLogger(tmp_path / "pf_qad.jsonl"),
        allowed_user="CSILVA",
    )
    rep = qad_pf.ensure_ready()
    assert rep.before_value == "FALSE"
    assert rep.after_value == "TRUE"
    assert rep.active is True
    assert rep.changed is True
    assert rep.complementary_parameters["sapgui/user_scripting_set_readonly"] == "TRUE"
    assert len(rep.blockers) == 1
    assert len(rep.warnings) == 1


def test_get_variables_auto_switches_to_locals_and_read_variable_auto_watches_v1(tmp_path: Path):
    """Verify auto-switching to Locais tab when V1 is empty, and auto-watching in V1 VARNAME only."""
    from sap_debug.gui_debugger import SapGuiDebuggerAdapter

    class _Cell:
        def __init__(self, cid: str, text: str = ""):
            self.Type = "GuiTextField"
            self.Id = cid
            self.Text = text
            self.writes: list[str] = []

        @property
        def text(self) -> str:
            return self.Text

        @text.setter
        def text(self, val: str) -> None:
            self.writes.append(val)
            self.Text = val

    class _TableCtrl:
        def __init__(self, cid: str, cells: list[_Cell]):
            self.Type = "GuiTableControl"
            self.Id = cid
            self.Children = cells
            self.Columns = []

    class _Tab:
        def __init__(self, cid: str, on_select):
            self.Type = "GuiTab"
            self.Id = cid
            self._on_select = on_select
            self.selected_count = 0

        def select(self):
            self.selected_count += 1
            self._on_select()

    v1_name_0 = _Cell("/wnd[0]/tblSAPLSTPDA_TOOL_QUICK_VARSTC_QUICK_VARS_1/txtDYNP_VARS-WA_V1-VARNAME[1,0]", "")
    v1_val_0 = _Cell("/wnd[0]/tblSAPLSTPDA_TOOL_QUICK_VARSTC_QUICK_VARS_1/txtDYNP_VARS-WA_V1-VARVALUE[3,0]", "")
    loc_name_0 = _Cell("/wnd[0]/tblSAPLSTPDA_TOOL_QUICK_VARSTC_LOCALS/txtDYNP_VARS-WA_LOCAL-VARNAME[2,0]", "LV_BUKRS")
    loc_val_0 = _Cell("/wnd[0]/tblSAPLSTPDA_TOOL_QUICK_VARSTC_LOCALS/txtDYNP_VARS-WA_LOCAL-VARVALUE[4,0]", "2110")

    tbl_v1 = _TableCtrl("/wnd[0]/tblSAPLSTPDA_TOOL_QUICK_VARSTC_QUICK_VARS_1", [v1_name_0, v1_val_0])
    tbl_locals = _TableCtrl("/wnd[0]/tblSAPLSTPDA_TOOL_QUICK_VARSTC_LOCALS", [loc_name_0, loc_val_0])

    active_tab = {"name": "V1"}

    class _Wnd0:
        Type = "GuiMainWindow"
        Id = "/wnd[0]"
        Text = "ABAP debugger(2)"

        def __init__(self):
            self.tab_v1 = _Tab("/wnd[0]/tabsTAB_QUICK_VARS/tabp_TOOL_QVS1_V1", lambda: active_tab.__setitem__("name", "V1"))
            self.tab_l = _Tab("/wnd[0]/tabsTAB_QUICK_VARS/tabp_TOOL_QVS1_L", lambda: active_tab.__setitem__("name", "L"))
            self.vkeys: list[int] = []

        @property
        def Children(self):
            tbl = tbl_v1 if active_tab["name"] == "V1" else tbl_locals
            return [self.tab_v1, self.tab_l, tbl]

        def sendVKey(self, k: int):
            self.vkeys.append(k)
            if k == 0 and v1_name_0.Text == "<FS_ACC>-BUKRS":
                v1_val_0.Text = "2110"

    wnd0 = _Wnd0()

    class _FakeSess:
        Info = MagicMock(SystemName="S4Q", Client="100", User="CSILVA", ApplicationServer="sjsaps4hapq01", Transaction="S000", Program="RSTPDAMAIN", ScreenNumber=100)

        def findById(self, cid: str):
            assert cid == "wnd[0]"
            return wnd0

    fake_sess = _FakeSess()
    fake_conn = MagicMock(Children=[fake_sess])
    fake_app = MagicMock(Children=[fake_conn])

    adapter = SapGuiDebuggerAdapter(
        application_provider=lambda: fake_app,
        audit_logger=SapAuditLogger(tmp_path / "audit_watch.jsonl"),
        allowed_user="CSILVA",
    )
    adapter.select_session(system_id="S4Q", client="100")

    # 1. V1 is empty -> get_variables() auto-switches to Locais and returns LV_BUKRS
    res_vars = adapter.get_variables()
    assert res_vars["status"] == "ok"
    assert wnd0.tab_l.selected_count == 1
    assert any(r.get("VARNAME") == "LV_BUKRS" and r.get("VARVALUE") == "2110" for r in res_vars["variables"])

    # 2. read_variable('<FS_ACC>-BUKRS') auto-switches back to V1, writes ONLY VARNAME (never VARVALUE!), presses Enter
    res_watch = adapter.read_variable("<FS_ACC>-BUKRS")
    assert res_watch["status"] == "ok"
    assert res_watch["found"] is True
    assert res_watch.get("auto_watched") is True
    assert v1_name_0.writes == ["<FS_ACC>-BUKRS"]
    assert v1_val_0.writes == []
    assert 0 in wnd0.vkeys
    assert res_watch["entries"][0]["VARVALUE"] == "2110"


def test_set_session_breakpoint_qad_display_only_and_blocks_prd(tmp_path: Path):
    """Verify sap_gui_set_breakpoint sets session BP in SE38 Display mode in S4Q and permanently blocks S4P."""
    from sap_debug.gui_debugger import SapGuiDebuggerAdapter

    class _FakeEditor:
        Type = "GuiShell"
        SubType = "AbapEditor"
        Id = "/wnd[0]/usr/cntlEDITOR/shellcont/shell"
        FirstVisibleLine = 1

        def __init__(self):
            self.positions: list[tuple[int, int]] = []

        def SetSelectionPosInLine(self, line: int, col: int):
            self.positions.append((line, col))

    class _FakeBtn:
        Type = "GuiButton"

        def __init__(self, cid: str, tooltip: str):
            self.Id = cid
            self.Name = cid.split("/")[-1]
            self.Tooltip = tooltip
            self.pressed = 0

        def press(self):
            self.pressed += 1

    class _FakeToolbar:
        Type = "GuiToolbar"
        Id = "/wnd[0]/tbar[1]"

        def __init__(self, buttons):
            self.Children = buttons

    editor = _FakeEditor()
    btn_ext = _FakeBtn("/wnd[0]/tbar[1]/btn[30]", "Definir/eliminar ponto de parada externo")
    btn_sess = _FakeBtn("/wnd[0]/tbar[1]/btn[29]", "Definir/eliminar ponto de parada de sessão (Ctrl+Shift+F12)")
    tbar1 = _FakeToolbar([btn_ext, btn_sess])
    sbar = MagicMock(Text="Ponto de parada de sessão definido", MessageType="S", MessageId="ED", MessageNumber="111")

    class _Wnd0:
        Type = "GuiMainWindow"
        Id = "/wnd[0]"
        Text = "Editor ABAP: Include ZFI_INC_CHANGE_PROFIT_CENTER exibir"
        Children = [editor]
        vkeys: list[int] = []

        def sendVKey(self, k: int):
            self.vkeys.append(k)

    wnd0 = _Wnd0()

    def _make_sess(sysid: str):
        class _Sess:
            Info = MagicMock(
                SystemName=sysid, Client="100", User="CSILVA",
                ApplicationServer="sjsaps4hapq01", Transaction="SE38",
                Program="SAPLS38E", ScreenNumber=500,
            )

            def findById(self, cid: str):
                if cid == "wnd[0]":
                    return wnd0
                if cid == "wnd[0]/tbar[1]":
                    return tbar1
                if cid == "wnd[0]/sbar":
                    return sbar
                raise KeyError(cid)

        return _Sess()

    # 1. QAD (S4Q) -> succeeds, positions line 97, presses session BP button (not external)
    qad_app = MagicMock(Children=[MagicMock(Children=[_make_sess("S4Q")])])
    qad_adapter = SapGuiDebuggerAdapter(
        application_provider=lambda: qad_app,
        human_confirm_callback=lambda t, m: True,
        audit_logger=SapAuditLogger(tmp_path / "bp_qad.jsonl"),
        allowed_user="CSILVA",
    )
    res = qad_adapter.set_session_breakpoint(program_name="ZFI_INC_CHANGE_PROFIT_CENTER", line_number=97)
    assert res["status"] == "ok"
    assert res["program_name"] == "ZFI_INC_CHANGE_PROFIT_CENTER"
    assert res["line_number"] == 97
    assert res["cursor_positioned"] is True
    assert editor.positions == [(97, 1)]
    assert btn_sess.pressed == 1
    assert btn_ext.pressed == 0
    assert "definido" in res["status_bar"]["text"].lower()

    # 1b. Verify full MCP server dispatch (SapSecurityGuard + SapDebugMcpServer) in QAD
    qad_server = SapDebugMcpServer(
        environment=SapEnvironment.QAD,
        security_guard=SapSecurityGuard(SapEnvironment.QAD, dry_run=False),
        audit_logger=SapAuditLogger(tmp_path / "bp_mcp_qad.jsonl"),
        rfc_client=MagicMock(),
        adt_client=None,
        gui_debugger=qad_adapter,
    )
    mcp_res = qad_server.call_tool("sap_gui_set_breakpoint", {"program_name": "ZFI_INC_CHANGE_PROFIT_CENTER", "line_number": 97})
    assert mcp_res["status"] == "ok"

    # 2. PRD (S4P) -> permanently blocked!
    prd_app = MagicMock(Children=[MagicMock(Children=[_make_sess("S4P")])])
    prd_adapter = SapGuiDebuggerAdapter(
        application_provider=lambda: prd_app,
        human_confirm_callback=lambda t, m: True,
        audit_logger=SapAuditLogger(tmp_path / "bp_prd.jsonl"),
        allowed_user="CSILVA",
    )
    with pytest.raises(SapSecurityError):
        prd_adapter.set_session_breakpoint(program_name="ZFI_INC_CHANGE_PROFIT_CENTER", line_number=97)


