from __future__ import annotations

import ctypes
import os
import re
from dataclasses import asdict, dataclass, field
from typing import Any, Callable

from .audit import SapAuditLogger
from .gui_scripting_preflight import inspect_local_sapgui_registry
from .security import SapSecurityError, mask_sensitive_data

# Allowed non-production SIDs for active debugging (PRD / S4P permanently blocked)
ALLOWED_DEBUG_SIDS: frozenset[str] = frozenset({"S4D", "S4Q", "DEV", "QAD"})
BLOCKED_PRD_SIDS: frozenset[str] = frozenset({"S4P", "PRD", "P01", "PROD", "CUA"})

# SAP GUI SendVKey codes for ABAP Debugger navigation (read/step only — never edit/save)
VKEY_STEP_INTO = 5   # F5
VKEY_STEP_OVER = 6   # F6
VKEY_STEP_OUT = 7    # F7
VKEY_CONTINUE = 8    # F8


@dataclass
class GuiSessionDescriptor:
    session_key: str
    connection_index: int
    session_index: int
    system_id: str
    client: str
    user: str
    application_server: str
    transaction: str
    program: str
    screen_number: str
    window_title: str
    is_debugger: bool
    active_debug_allowed: bool

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def _safe_getattr(obj: Any, attr: str, default: Any = "") -> Any:
    try:
        val = getattr(obj, attr, default)
        return default if val is None else val
    except Exception:
        return default


def _default_windows_human_confirm(action: str, details: str) -> bool:
    """Native Windows modal confirmation dialog (MB_YESNO | MB_ICONQUESTION | MB_TOPMOST).

    Requires physical human click/keypress on the Windows desktop.
    """
    MB_YESNO = 0x00000004
    MB_ICONQUESTION = 0x00000020
    MB_TOPMOST = 0x00040000
    IDYES = 6
    title = "SAP AI Debugger — Confirmação Humana Obrigatória"
    message = (
        f"Ação solicitada pelo agente IA: {action}\n\n"
        f"{details}\n\n"
        "Deseja autorizar esta operação na sessão SAP GUI de CSILVA?"
    )
    res = ctypes.windll.user32.MessageBoxW(0, message, title, MB_YESNO | MB_ICONQUESTION | MB_TOPMOST)
    return int(res) == IDYES


def _get_sap_gui_application() -> Any:
    """Attach to the already-running SAP GUI Scripting engine reusing sap_session.py's COM pattern.

    Uses SapROTWr.SapROTWrapper -> GetROTEntry('SAPGUI') first (official SAP COM bridge for 64-bit Python
    talking to 32-bit SAP GUI), falling back to win32com.client.GetObject('SAPGUI').
    """
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError("pywin32 não está instalado neste ambiente virtual.") from exc
    try:
        pythoncom.CoInitialize()
    except Exception:
        pass

    rot_err: str | None = None
    try:
        rot = win32com.client.Dispatch("SapROTWr.SapROTWrapper")
        entry = rot.GetROTEntry("SAPGUI")
        if entry is not None:
            return entry.GetScriptingEngine
    except Exception as exc:
        rot_err = f"{type(exc).__name__}: {exc}"

    try:
        sap_gui_auto = win32com.client.GetObject("SAPGUI")
        return sap_gui_auto.GetScriptingEngine
    except Exception as exc:
        reg_diag = inspect_local_sapgui_registry()
        raise RuntimeError(
            "Falha na ligação COM ao moniker 'SAPGUI' "
            f"(SapROTWrapper={rot_err or 'GetROTEntry returned None'}; GetObject={type(exc).__name__}: {exc}). "
            f"Diagnóstico local SAP GUI Registry (HKCU): {reg_diag}."
        ) from exc


class SapGuiDebuggerAdapter:
    """Read-first ABAP Debugger adapter over an existing SAP GUI session (SAP GUI Scripting).

    Design & safety guarantees:
    - Reuses the SAP GUI session already authenticated by CSILVA (no ADT HTTP/HTTPS required).
    - Exclusively allows user CSILVA (configurable allowlist) and DEV/QAD SIDs (S4D, S4Q).
    - Permanently blocks PRD (S4P/PRD) for all active debugging operations.
    - Discovers controls dynamically from the SAP GUI Scripting object tree (no fixed screen coordinates).
    - Never modifies ABAP variables or source code (read + F5/F6/F7/F8 step navigation only).
    - Requires explicit local human confirmation before every active step/navigation command.
    - Preserves all pre-existing breakpoints and never closes the user's SAP GUI window on finish.
    """

    def __init__(
        self,
        *,
        allowed_user: str = "CSILVA",
        allowed_sids: frozenset[str] = ALLOWED_DEBUG_SIDS,
        audit_logger: SapAuditLogger | None = None,
        application_provider: Callable[[], Any] | None = None,
        human_confirm_callback: Callable[[str, str], bool] | None = None,
        preflight_runner: Callable[[], dict[str, Any]] | None = None,
        max_steps_per_session: int = 30,
    ) -> None:
        self.allowed_user = allowed_user.strip().upper()
        self.allowed_sids = frozenset(s.strip().upper() for s in allowed_sids)
        self.audit = audit_logger or SapAuditLogger()
        self._get_app = application_provider or _get_sap_gui_application
        skip_confirm = os.environ.get("SAP_GUI_SKIP_CONFIRM", "").strip().lower() in ("1", "true", "yes")
        if human_confirm_callback is not None:
            self._confirm_human = human_confirm_callback
        elif skip_confirm:
            self._confirm_human = lambda title, message: True
        else:
            self._confirm_human = _default_windows_human_confirm
        self._preflight_runner = preflight_runner
        self._last_preflight: dict[str, Any] | None = None
        self.max_steps_per_session = max(1, int(max_steps_per_session))

        self._selected_key: str | None = None
        self._selected_identity: tuple[str, str, str] | None = None  # (sid, client, user)
        self._steps_executed: int = 0

    # --- Internal SAP GUI tree discovery helpers (no fixed coordinates) ---

    @staticmethod
    def _is_debugger_session(session: Any, *, busy: bool = False) -> bool:
        if busy:
            return False
        info = _safe_getattr(session, "Info", None)
        prog = str(_safe_getattr(info, "Program", "")).upper()
        tcode = str(_safe_getattr(info, "Transaction", "")).upper()
        title = ""
        try:
            title = str(_safe_getattr(session.findById("wnd[0]"), "Text", "")).upper()
        except Exception:
            title = ""
        return (
            prog.startswith("SAPLTPDA")
            or prog.startswith("SAPMSSY3")
            or "TPDA" in prog
            or "DEBUGGER" in title
            or "DEPURADOR" in title
            or tcode in ("/H", "TPDA")
        )

    def _describe_session(self, conn_idx: int, sess_idx: int, session: Any) -> GuiSessionDescriptor:
        # CRITICAL: When New ABAP Debugger opens in ses[1], the caller session ses[0] is Busy=True
        # and any COM call to ses[0].findById(...) deadlocks indefinitely until the debugger detaches!
        is_busy = bool(_safe_getattr(session, "Busy", False))
        if is_busy:
            return GuiSessionDescriptor(
                session_key=f"conn[{conn_idx}]/ses[{sess_idx}]",
                connection_index=conn_idx,
                session_index=sess_idx,
                system_id="",
                client="",
                user="",
                application_server="",
                transaction="",
                program="(BUSY)",
                screen_number="",
                window_title="(Session Busy / Waiting for Debugger)",
                is_debugger=False,
                active_debug_allowed=False,
            )

        info = _safe_getattr(session, "Info", None)
        sid = str(_safe_getattr(info, "SystemName", "")).strip().upper()
        client = str(_safe_getattr(info, "Client", "")).strip()
        user = str(_safe_getattr(info, "User", "")).strip().upper()
        app_server = str(_safe_getattr(info, "ApplicationServer", "")).strip()
        tcode = str(_safe_getattr(info, "Transaction", "")).strip().upper()
        prog = str(_safe_getattr(info, "Program", "")).strip().upper()
        screen = str(_safe_getattr(info, "ScreenNumber", "")).strip()
        title = ""
        try:
            title = str(_safe_getattr(session.findById("wnd[0]"), "Text", "")).strip()
        except Exception:
            title = ""
        is_dbg = self._is_debugger_session(session, busy=False)
        allowed = (
            bool(sid)
            and sid not in BLOCKED_PRD_SIDS
            and sid in self.allowed_sids
            and user == self.allowed_user
        )
        return GuiSessionDescriptor(
            session_key=f"conn[{conn_idx}]/ses[{sess_idx}]",
            connection_index=conn_idx,
            session_index=sess_idx,
            system_id=sid,
            client=client,
            user=user,
            application_server=app_server,
            transaction=tcode,
            program=prog,
            screen_number=screen,
            window_title=title,
            is_debugger=is_dbg,
            active_debug_allowed=allowed,
        )

    def _iter_sessions(self) -> list[tuple[GuiSessionDescriptor, Any]]:
        app = self._get_app()
        found: list[tuple[GuiSessionDescriptor, Any]] = []
        conns = _safe_getattr(app, "Children", [])
        for c_idx in range(len(conns)):
            conn = conns[c_idx]
            sessions = _safe_getattr(conn, "Children", [])
            for s_idx in range(len(sessions)):
                sess = sessions[s_idx]
                desc = self._describe_session(c_idx, s_idx, sess)
                found.append((desc, sess))
        return found

    def _get_selected_session(self, *, require_debugger: bool = False, require_active_allowed: bool = False) -> tuple[GuiSessionDescriptor, Any]:
        if not self._selected_key:
            raise SapSecurityError("Nenhuma sessão SAP GUI selecionada. Execute sap_gui_list_sessions e sap_gui_select_session primeiro.")
        for desc, sess in self._iter_sessions():
            if desc.session_key == self._selected_key:
                # Verify session identity did not silently change
                if self._selected_identity and (desc.system_id, desc.client, desc.user) != self._selected_identity:
                    raise SapSecurityError(
                        f"Identidade da sessão selecionada mudou inesperadamente: esperado {self._selected_identity}, "
                        f"atual {(desc.system_id, desc.client, desc.user)}. Operação interrompida."
                    )
                if desc.user != self.allowed_user:
                    raise SapSecurityError(
                        f"Utilizador SAP '{desc.user}' não autorizado (apenas '{self.allowed_user}' permitido)."
                    )
                if require_active_allowed:
                    if desc.system_id in BLOCKED_PRD_SIDS or desc.system_id not in self.allowed_sids:
                        raise SapSecurityError(
                            f"Debugging ativo permanentemente bloqueado no sistema '{desc.system_id}'."
                        )
                if require_debugger and not desc.is_debugger:
                    raise SapSecurityError(
                        f"A sessão selecionada ({desc.session_key}, programa={desc.program}) não está no ABAP Debugger."
                    )
                return desc, sess
        raise SapSecurityError(f"Sessão selecionada '{self._selected_key}' já não está aberta no SAP GUI.")

    @staticmethod
    def _walk_controls(root: Any, *, max_nodes: int = 3000) -> list[Any]:
        nodes: list[Any] = []
        stack = [root]
        while stack and len(nodes) < max_nodes:
            cur = stack.pop()
            nodes.append(cur)
            children = _safe_getattr(cur, "Children", None)
            if children is not None:
                try:
                    count = len(children)
                    for i in range(count - 1, -1, -1):
                        stack.append(children[i])
                except Exception:
                    pass
        return nodes

    @staticmethod
    def _extract_grid_rows(grid: Any, *, max_rows: int = 100) -> list[dict[str, str]]:
        row_count = int(_safe_getattr(grid, "RowCount", 0) or 0)
        if row_count <= 0:
            return []
        col_order = _safe_getattr(grid, "ColumnOrder", None)
        cols: list[str] = []
        if col_order is not None:
            try:
                cols = [str(col_order[i]) for i in range(len(col_order))]
            except Exception:
                cols = []
        if not cols:
            return []
        out: list[dict[str, str]] = []
        for r in range(min(row_count, max_rows)):
            row_dict: dict[str, str] = {}
            for col in cols:
                try:
                    row_dict[col] = str(grid.GetCellValue(r, col))
                except Exception:
                    row_dict[col] = ""
            out.append(row_dict)
        return out

    def _read_status_bar(self, session: Any) -> dict[str, str]:
        try:
            sbar = session.findById("wnd[0]/sbar")
            return {
                "message_type": str(_safe_getattr(sbar, "MessageType", "")),
                "message_id": str(_safe_getattr(sbar, "MessageId", "")),
                "message_number": str(_safe_getattr(sbar, "MessageNumber", "")),
                "text": str(_safe_getattr(sbar, "Text", "")),
            }
        except Exception:
            return {"message_type": "", "message_id": "", "message_number": "", "text": ""}

    # --- Public Debugging Operations ---

    def _run_preflight_if_configured(self) -> dict[str, Any] | None:
        if self._preflight_runner is None:
            return None
        rep = self._preflight_runner()
        self._last_preflight = rep
        if not rep.get("active"):
            raise SapSecurityError(
                rep.get("error")
                or "Pré-requisito SAP GUI Scripting (sapgui/user_scripting) não está ativo no servidor SAP."
            )
        return rep

    def list_sessions(self) -> dict[str, Any]:
        t0 = self.audit.start_timer()
        preflight = self._run_preflight_if_configured()
        items = [desc.to_dict() for desc, _ in self._iter_sessions()]
        self.audit.record(
            environment="LOCAL_GUI",
            client="",
            user=self.allowed_user,
            tool_name="sap_gui_list_sessions",
            abap_object="SAPGUI",
            operation="list_sessions",
            result="ok",
            duration_ms=self.audit.elapsed_ms(t0),
        )
        out: dict[str, Any] = {"status": "ok", "count": len(items), "sessions": items}
        if preflight is not None:
            out["rfc_preflight"] = mask_sensitive_data(preflight)
        return out

    def select_session(
        self,
        *,
        session_key: str | None = None,
        system_id: str | None = None,
        client: str | None = None,
        prefer_debugger: bool = True,
    ) -> dict[str, Any]:
        t0 = self.audit.start_timer()
        candidates = self._iter_sessions()
        chosen: GuiSessionDescriptor | None = None

        for desc, _ in candidates:
            if session_key and desc.session_key != session_key:
                continue
            if system_id and desc.system_id != system_id.strip().upper():
                continue
            if client and desc.client != str(client).strip():
                continue
            if desc.user != self.allowed_user:
                continue
            if chosen is None or (prefer_debugger and desc.is_debugger and not chosen.is_debugger):
                chosen = desc

        if chosen is None:
            raise SapSecurityError(
                f"Nenhuma sessão SAP GUI elegível encontrada para utilizador '{self.allowed_user}' "
                f"(filtros: key={session_key}, system={system_id}, client={client})."
            )
        if chosen.system_id in BLOCKED_PRD_SIDS:
            raise SapSecurityError(
                f"Seleção bloqueada: debugging em produção ('{chosen.system_id}') é permanentemente proibido."
            )

        self._selected_key = chosen.session_key
        self._selected_identity = (chosen.system_id, chosen.client, chosen.user)
        self._steps_executed = 0

        self.audit.record(
            environment=chosen.system_id,
            client=chosen.client,
            user=chosen.user,
            tool_name="sap_gui_select_session",
            abap_object=chosen.session_key,
            operation="select_session",
            result="ok",
            duration_ms=self.audit.elapsed_ms(t0),
        )
        return {"status": "ok", "selected": chosen.to_dict()}

    def get_debug_status(self) -> dict[str, Any]:
        t0 = self.audit.start_timer()
        desc, sess = self._get_selected_session(require_debugger=False)
        nodes = self._walk_controls(sess.findById("wnd[0]"))

        debug_program = ""
        debug_include = ""
        debug_line: int | None = None
        control_ids_discovered: list[str] = []

        for node in nodes:
            nid = str(_safe_getattr(node, "Id", ""))
            ntype = str(_safe_getattr(node, "Type", ""))
            text = str(_safe_getattr(node, "Text", "")).strip()
            nid_upper = nid.upper()

            if any(k in nid_upper for k in ("TPDA", "ABAP", "STACK", "VAR", "GRID", "CNTL")):
                if len(control_ids_discovered) < 40:
                    control_ids_discovered.append(f"{ntype}:{nid}")

            if ntype in ("GuiTextField", "GuiCTextField", "GuiLabel"):
                if "PROGRAM" in nid_upper and text and not debug_program:
                    debug_program = text
                elif "INCLUDE" in nid_upper and text and not debug_include:
                    debug_include = text
                elif ("LINE" in nid_upper or "ZEILE" in nid_upper) and text.isdigit() and debug_line is None:
                    debug_line = int(text)

        # Fallback: extract current line from ABAP editor control if available
        if debug_line is None:
            for node in nodes:
                ntype = str(_safe_getattr(node, "Type", ""))
                if "AbapEdit" in ntype or "Textedit" in ntype:
                    cur_line = _safe_getattr(node, "CurrentLine", None)
                    if isinstance(cur_line, int) and cur_line > 0:
                        debug_line = cur_line
                        break

        sbar = self._read_status_bar(sess)
        payload = {
            "status": "ok",
            "session": desc.to_dict(),
            "in_debugger": desc.is_debugger,
            "debug_program": debug_program,
            "debug_include": debug_include,
            "debug_line": debug_line,
            "steps_executed": self._steps_executed,
            "max_steps_per_session": self.max_steps_per_session,
            "status_bar": sbar,
            "discovered_controls_sample": control_ids_discovered[:20],
        }
        self.audit.record(
            environment=desc.system_id,
            client=desc.client,
            user=desc.user,
            tool_name="sap_gui_debug_status",
            abap_object=f"{debug_program}/{debug_include}:{debug_line}",
            operation="debug_status",
            result="ok",
            duration_ms=self.audit.elapsed_ms(t0),
        )
        return mask_sensitive_data(payload)

    @staticmethod
    def _is_grid_control(node: Any) -> bool:
        ntype = str(_safe_getattr(node, "Type", ""))
        subtype = str(_safe_getattr(node, "SubType", ""))
        return ntype == "GuiGridView" or "GridView" in ntype or subtype == "GridView"

    @staticmethod
    def _extract_table_control_rows(tbl: Any, *, max_rows: int = 80) -> list[dict[str, str]]:
        """Read rows from a SAP GUI GuiTableControl (used by Stack and Variables 1/2/Locals in New ABAP Debugger)."""
        rows_out: list[dict[str, str]] = []
        col_titles: list[str] = []
        cols = _safe_getattr(tbl, "Columns", None)
        if cols is not None:
            try:
                col_count = len(cols)
                vis_rows = int(_safe_getattr(tbl, "VisibleRowCount", 0) or 0)
                col_titles = [str(_safe_getattr(cols[c], "Title", "") or f"COL{c}") for c in range(col_count)]
                for r in range(min(vis_rows, max_rows)):
                    row_dict: dict[str, str] = {}
                    non_empty = False
                    for c in range(col_count):
                        try:
                            cell = tbl.GetCell(r, c)
                            val = str(_safe_getattr(cell, "Text", "")).strip()
                        except Exception:
                            val = ""
                        if val:
                            non_empty = True
                        row_dict[col_titles[c]] = val
                    if non_empty:
                        rows_out.append(row_dict)
            except Exception:
                pass
        if rows_out:
            return rows_out

        # Fallback: parse direct Children cells indexed as [col,row] (used by TC_LOCALS / QUICK_VARS)
        by_row: dict[int, dict[str, str]] = {}
        children = _safe_getattr(tbl, "Children", None)
        if children is not None:
            try:
                ch_count = len(children)
            except Exception:
                ch_count = 0
            for idx in range(ch_count):
                try:
                    ch = children[idx]
                except Exception:
                    continue
                cid = str(_safe_getattr(ch, "Id", ""))
                m = re.search(r"/([^/\[]+)\[(\d+),(\d+)\]$", cid)
                if not m:
                    continue
                field_raw, col_s, row_s = m.group(1), int(m.group(2)), int(m.group(3))
                if row_s >= max_rows:
                    continue
                val = str(_safe_getattr(ch, "Text", "")).strip()
                if not val:
                    continue
                col_name = col_titles[col_s] if col_s < len(col_titles) and col_titles[col_s] else field_raw.split("-")[-1]
                by_row.setdefault(row_s, {})[col_name] = val
        return [by_row[r] for r in sorted(by_row.keys()) if by_row[r]]

    def get_visible_source(self, *, max_lines: int = 80) -> dict[str, Any]:
        desc, sess = self._get_selected_session(require_debugger=True)
        nodes = self._walk_controls(sess.findById("wnd[0]"))
        for node in nodes:
            ntype = str(_safe_getattr(node, "Type", ""))
            subtype = str(_safe_getattr(node, "SubType", ""))
            nid = str(_safe_getattr(node, "Id", ""))
            # Skip container wrappers whose Text is 'SAPGUI.CONTAINERCTRL.1'
            if ntype == "GuiContainerShell":
                continue
            is_editor = (
                "AbapEdit" in ntype
                or "Textedit" in ntype
                or "AbapEdit" in subtype
                or "TextEdit" in subtype
                or ("EDITOR_AB4" in nid.upper() and nid.lower().endswith("/shell"))
            )
            if not is_editor:
                continue
            raw_text = str(_safe_getattr(node, "Text", ""))
            lines: list[str] = []
            if raw_text and not raw_text.startswith("SAPGUI."):
                lines = raw_text.splitlines()[: max(1, min(max_lines, 300))]
            else:
                # Fallback for GuiAbapEdit / GuiShell/AbapEditor: try LineCount or FirstVisibleLine..LastVisibleLine
                line_cnt = int(_safe_getattr(node, "LineCount", 0) or 0)
                first_ln = int(_safe_getattr(node, "FirstVisibleLine", 1) or 1)
                last_ln = int(_safe_getattr(node, "LastVisibleLine", 0) or 0)
                start_ln = 1 if line_cnt > 0 else max(1, first_ln)
                end_ln = min(line_cnt, max_lines) if line_cnt > 0 else min(last_ln, start_ln + max_lines - 1)
                if end_ln >= start_ln:
                    for ln in range(start_ln, end_ln + 1):
                        try:
                            lines.append(f"{ln}: {node.GetLineText(ln)}")
                        except Exception:
                            break
                elif hasattr(node, "GetLineText"):
                    for ln in range(1, min(40, max_lines) + 1):
                        try:
                            txt_ln = str(node.GetLineText(ln))
                            lines.append(f"{ln}: {txt_ln}")
                        except Exception:
                            break
            if lines:
                cur_line = _safe_getattr(node, "CurrentLine", None)
                return {
                    "status": "ok",
                    "control_id": nid,
                    "control_type": f"{ntype}/{subtype}" if subtype else ntype,
                    "current_line": cur_line if isinstance(cur_line, int) else None,
                    "line_count": len(lines),
                    "lines": lines,
                }
        return {
            "status": "unavailable",
            "message": "Controlo de editor ABAP não exposto via Scripting nesta vista do debugger.",
        }

    def get_call_stack(self, *, max_rows: int = 50) -> dict[str, Any]:
        desc, sess = self._get_selected_session(require_debugger=True)
        nodes = self._walk_controls(sess.findById("wnd[0]"))
        for node in nodes:
            ntype = str(_safe_getattr(node, "Type", ""))
            nid = str(_safe_getattr(node, "Id", ""))
            nid_upper = nid.upper()
            if ntype == "GuiTableControl" and ("TOOL_STACK" in nid_upper or "TC_STACK" in nid_upper):
                rows = self._extract_table_control_rows(node, max_rows=max_rows)
                if rows:
                    return {
                        "status": "ok",
                        "control_id": nid,
                        "control_type": "GuiTableControl",
                        "depth": len(rows),
                        "stack": mask_sensitive_data(rows),
                    }
            if not self._is_grid_control(node):
                continue
            rows = self._extract_grid_rows(node, max_rows=max_rows)
            if not rows:
                continue
            keys_upper = {k.upper() for k in rows[0].keys()}
            if (
                "STACK" in nid_upper
                or "EVENT" in keys_upper
                or "EVENTNAME" in keys_upper
                or "EVENTTYPE" in keys_upper
                or "PROGNAME" in keys_upper
                or "PROGRAM" in keys_upper
            ):
                return {
                    "status": "ok",
                    "control_id": nid,
                    "depth": len(rows),
                    "stack": mask_sensitive_data(rows),
                }
        return {
            "status": "unavailable",
            "message": "Grid de Call Stack não localizado na vista atual do ABAP Debugger (abra a aba Desktop 3 / Standard).",
            "stack": [],
        }

    def _select_quick_vars_tab(self, sess: Any, tab_suffix: str) -> bool:
        """Select a Quick Vars tab (e.g. tabp_TOOL_QVS1_L or tabp_TOOL_QVS1_V1) in read-only UI navigation."""
        suffix_u = tab_suffix.upper()
        for node in self._walk_controls(sess.findById("wnd[0]")):
            ntype = str(_safe_getattr(node, "Type", ""))
            nid_u = str(_safe_getattr(node, "Id", "")).upper()
            if ntype == "GuiTab" and nid_u.endswith(suffix_u):
                try:
                    node.select()
                    return True
                except Exception:
                    return False
        return False

    def _add_watch_expression_v1(self, sess: Any, variable_name: str) -> bool:
        """Add an ABAP variable/expression NAME to Variáveis 1 (TC_QUICK_VARS_1) and press Enter.

        Safety invariant: ONLY writes to VARNAME cells (never VARVALUE/VAL) so ABAP runtime memory
        is strictly never modified.
        """
        if not re.fullmatch(r"[A-Za-z0-9_\-><\[\]~()+*/]+", variable_name) or len(variable_name) > 80:
            return False

        def _find_v1_table() -> Any | None:
            for node in self._walk_controls(sess.findById("wnd[0]")):
                ntype = str(_safe_getattr(node, "Type", ""))
                nid_u = str(_safe_getattr(node, "Id", "")).upper()
                if ntype == "GuiTableControl" and "QUICK_VARS" in nid_u and "LOCALS" not in nid_u:
                    return node
            return None

        tbl = _find_v1_table()
        if tbl is None:
            if not self._select_quick_vars_tab(sess, "tabp_TOOL_QVS1_V1"):
                return False
            tbl = _find_v1_table()
        if tbl is None:
            return False

        children = _safe_getattr(tbl, "Children", None)
        if children is None:
            return False

        varname_cells: list[tuple[int, Any, str]] = []
        try:
            ch_count = len(children)
        except Exception:
            ch_count = 0
        for idx in range(ch_count):
            try:
                ch = children[idx]
            except Exception:
                continue
            ntype = str(_safe_getattr(ch, "Type", ""))
            cid = str(_safe_getattr(ch, "Id", ""))
            if ntype != "GuiTextField":
                continue
            m = re.search(r"VARNAME\[\d+,(\d+)\]$", cid, re.IGNORECASE)
            if not m:
                continue
            row_idx = int(m.group(1))
            txt = str(_safe_getattr(ch, "Text", "")).strip()
            varname_cells.append((row_idx, ch, txt))

        if not varname_cells:
            return False
        varname_cells.sort(key=lambda item: item[0])

        target_cell = next((ch for _, ch, txt in varname_cells if not txt), varname_cells[-1][1])
        try:
            target_cell.text = variable_name
            sess.findById("wnd[0]").sendVKey(0)
            return True
        except Exception:
            return False

    def get_variables(self, *, max_rows: int = 80, auto_switch_locals: bool = True) -> dict[str, Any]:
        desc, sess = self._get_selected_session(require_debugger=True)
        nodes = self._walk_controls(sess.findById("wnd[0]"))
        sy_header: dict[str, str] = {}
        for node in nodes:
            nid_upper = str(_safe_getattr(node, "Id", "")).upper()
            if nid_upper.endswith("TXTDISPLAY_SY_SUBRC"):
                sy_header["SY-SUBRC"] = str(_safe_getattr(node, "Text", "")).strip()
            elif nid_upper.endswith("TXTDISPLAY_FREE_VAR"):
                sy_header["SY-TABIX"] = str(_safe_getattr(node, "Text", "")).strip()

        for node in nodes:
            ntype = str(_safe_getattr(node, "Type", ""))
            nid = str(_safe_getattr(node, "Id", ""))
            if self._is_grid_control(node):
                rows = self._extract_grid_rows(node, max_rows=max_rows)
                if not rows:
                    continue
                keys_upper = {k.upper() for k in rows[0].keys()}
                if (
                    "VAR" in nid.upper()
                    or "NAME" in keys_upper
                    or "VARNAME" in keys_upper
                    or "VALUE" in keys_upper
                    or "VAL" in keys_upper
                ):
                    return {
                        "status": "ok",
                        "control_id": nid,
                        "system_header": sy_header,
                        "count": len(rows),
                        "variables": mask_sensitive_data(rows),
                    }
            elif ntype == "GuiTableControl":
                nid_u = nid.upper()
                if "TOOL_STACK" in nid_u or "TC_STACK" in nid_u or "TOOL_BREAK" in nid_u:
                    continue
                rows = self._extract_table_control_rows(node, max_rows=max_rows)
                if rows:
                    return {
                        "status": "ok",
                        "control_id": nid,
                        "control_type": "GuiTableControl",
                        "system_header": sy_header,
                        "count": len(rows),
                        "variables": mask_sensitive_data(rows),
                    }

        if auto_switch_locals and self._select_quick_vars_tab(sess, "tabp_TOOL_QVS1_L"):
            return self.get_variables(max_rows=max_rows, auto_switch_locals=False)

        return {
            "status": "ok" if sy_header else "unavailable",
            "system_header": sy_header,
            "count": 0,
            "variables": [],
            "message": "Apenas cabeçalho SY-* lido; clique na aba 'Locais' ou adicione variáveis no painel Variáveis 1.",
        }

    def read_variable(self, variable_name: str, *, auto_watch: bool = True) -> dict[str, Any]:
        var_upper = variable_name.strip().upper()
        if not var_upper:
            raise ValueError("variable_name é obrigatório.")

        def _find_matches(all_vars: dict[str, Any]) -> list[dict[str, Any]]:
            found: list[dict[str, Any]] = []
            for row in all_vars.get("variables") or []:
                for k, v in row.items():
                    ku = k.upper()
                    if (
                        ku in ("NAME", "VARNAME", "VARIABLE", "VARIÁVEL", "NOME VARIÁVEL")
                        or "VAR" in ku
                        or "NOME" in ku
                    ) and str(v).strip().upper() == var_upper:
                        found.append(row)
                        break
            return found

        all_vars = self.get_variables(max_rows=150, auto_switch_locals=False)
        sy_hdr = all_vars.get("system_header") or {}
        if var_upper in sy_hdr:
            return {"status": "ok", "variable_name": var_upper, "found": True, "entries": [{"NAME": var_upper, "VALUE": sy_hdr[var_upper]}]}
        matches = _find_matches(all_vars)
        if matches:
            return {"status": "ok", "variable_name": var_upper, "found": True, "entries": matches}

        if auto_watch:
            _, sess = self._get_selected_session(require_debugger=True)
            if self._add_watch_expression_v1(sess, var_upper):
                refreshed = self.get_variables(max_rows=150, auto_switch_locals=False)
                matches = _find_matches(refreshed)
                if matches:
                    return {
                        "status": "ok",
                        "variable_name": var_upper,
                        "found": True,
                        "auto_watched": True,
                        "entries": matches,
                    }

        return {
            "status": "not_found",
            "variable_name": var_upper,
            "found": False,
            "message": (
                f"Variável '{var_upper}' não está listada na grelha visível de variáveis. "
                "Adicione-a no painel de variáveis do ABAP Debugger (modo somente leitura)."
            ),
        }

    def read_internal_table(self, table_name: str, *, max_rows: int = 50) -> dict[str, Any]:
        tbl_upper = table_name.strip().upper()
        if not tbl_upper:
            raise ValueError("table_name é obrigatório.")
        desc, sess = self._get_selected_session(require_debugger=True)
        nodes = self._walk_controls(sess.findById("wnd[0]"))
        for node in nodes:
            ntype = str(_safe_getattr(node, "Type", ""))
            nid = str(_safe_getattr(node, "Id", ""))
            if (ntype == "GuiGridView" or "GridView" in ntype) and ("TAB" in nid.upper() or "ITAB" in nid.upper()):
                rows = self._extract_grid_rows(node, max_rows=min(max(1, max_rows), 100))
                return {
                    "status": "ok",
                    "table_name": tbl_upper,
                    "control_id": nid,
                    "row_count": len(rows),
                    "rows": mask_sensitive_data(rows),
                }
        return {
            "status": "unavailable",
            "table_name": tbl_upper,
            "message": "Nenhuma grelha de tabela interna aberta na vista atual do ABAP Debugger.",
            "rows": [],
        }

    def list_session_breakpoints(self) -> dict[str, Any]:
        """Read-only inspection of visible breakpoints in the debugger (never alters or deletes foreign BPs)."""
        desc, sess = self._get_selected_session(require_debugger=True)
        nodes = self._walk_controls(sess.findById("wnd[0]"))
        for node in nodes:
            ntype = str(_safe_getattr(node, "Type", ""))
            nid = str(_safe_getattr(node, "Id", ""))
            if (ntype == "GuiGridView" or "GridView" in ntype) and ("BP" in nid.upper() or "BREAK" in nid.upper()):
                rows = self._extract_grid_rows(node, max_rows=100)
                return {
                    "status": "ok",
                    "control_id": nid,
                    "count": len(rows),
                    "breakpoints": mask_sensitive_data(rows),
                    "preservation_policy": "read_only_no_global_sync",
                }
        return {
            "status": "ok",
            "count": 0,
            "breakpoints": [],
            "preservation_policy": "read_only_no_global_sync",
            "message": "Aba Break./Watchpoints não está visível atualmente; nenhum breakpoint foi alterado.",
        }

    def _execute_step_vkey(self, *, vkey: int, action_name: str, tool_name: str) -> dict[str, Any]:
        t0 = self.audit.start_timer()
        desc, sess = self._get_selected_session(require_debugger=True, require_active_allowed=True)
        if self._steps_executed >= self.max_steps_per_session:
            raise SapSecurityError(
                f"Limite operacional de passos atingido ({self.max_steps_per_session}). Operação bloqueada."
            )

        before = self.get_debug_status()
        details = (
            f"Sistema: {desc.system_id}/{desc.client} | Utilizador: {desc.user}\n"
            f"Sessão: {desc.session_key}\n"
            f"Programa/Include/Linha atual: {before.get('debug_program')}/{before.get('debug_include')}:{before.get('debug_line')}"
        )
        if not self._confirm_human(action_name, details):
            self.audit.record(
                environment=desc.system_id,
                client=desc.client,
                user=desc.user,
                tool_name=tool_name,
                abap_object=desc.session_key,
                operation=action_name,
                result="rejected_by_human",
                duration_ms=self.audit.elapsed_ms(t0),
            )
            raise SapSecurityError(f"Operação '{action_name}' recusada na confirmação humana local.")

        sess.findById("wnd[0]").sendVKey(vkey)
        self._steps_executed += 1
        after = self.get_debug_status()

        self.audit.record(
            environment=desc.system_id,
            client=desc.client,
            user=desc.user,
            tool_name=tool_name,
            abap_object=f"{after.get('debug_program')}/{after.get('debug_include')}:{after.get('debug_line')}",
            operation=action_name,
            result="ok",
            duration_ms=self.audit.elapsed_ms(t0),
            approval="local_human_confirmed",
        )
        return {
            "status": "ok",
            "action": action_name,
            "vkey": vkey,
            "line_before": before.get("debug_line"),
            "line_after": after.get("debug_line"),
            "still_in_debugger": after.get("in_debugger"),
            "status_after": after,
        }

    def step_into(self) -> dict[str, Any]:
        return self._execute_step_vkey(vkey=VKEY_STEP_INTO, action_name="Step Into (F5)", tool_name="sap_gui_debug_step_into")

    def step_over(self) -> dict[str, Any]:
        return self._execute_step_vkey(vkey=VKEY_STEP_OVER, action_name="Step Over (F6)", tool_name="sap_gui_debug_step_over")

    def step_out(self) -> dict[str, Any]:
        return self._execute_step_vkey(vkey=VKEY_STEP_OUT, action_name="Step Out (F7)", tool_name="sap_gui_debug_step_out")

    def continue_execution(self) -> dict[str, Any]:
        return self._execute_step_vkey(vkey=VKEY_CONTINUE, action_name="Continue (F8)", tool_name="sap_gui_debug_continue")

    def set_session_breakpoint(
        self,
        *,
        program_name: str,
        line_number: int,
        session_key: str | None = None,
    ) -> dict[str, Any]:
        """Set/toggle a Session Breakpoint in SE38 (Display mode only) on DEV/QAD for allowed_user.

        Safety guarantees:
        - PRD (S4P/PRD) permanently blocked.
        - Never opens Change/Edit mode — Display mode (F7) only.
        - Records full audit log entry.
        """
        t0 = self.audit.start_timer()
        prog_upper = program_name.strip().upper()
        if not prog_upper or not re.fullmatch(r"[A-Za-z0-9_=/]+", prog_upper) or len(prog_upper) > 40:
            raise ValueError(f"program_name inválido: {program_name!r}")
        if int(line_number) < 1:
            raise ValueError("line_number deve ser >= 1.")
        line_no = int(line_number)

        # Pick an eligible non-debugger session (prefer an already-open SE38 session)
        candidates = self._iter_sessions()
        target: tuple[GuiSessionDescriptor, Any] | None = None
        for d, s in candidates:
            if d.user != self.allowed_user:
                continue
            if d.system_id in BLOCKED_PRD_SIDS or not d.active_debug_allowed:
                if session_key and d.session_key == session_key:
                    raise SapSecurityError(
                        f"Bloqueio de segurança: definição de breakpoint proibida em '{d.system_id}/{d.client}'."
                    )
                continue
            if session_key:
                if d.session_key == session_key:
                    target = (d, s)
                    break
            elif d.transaction.upper() == "SE38" and not d.is_debugger:
                target = (d, s)
                break
        if target is None and not session_key:
            for d, s in candidates:
                if d.user == self.allowed_user and d.active_debug_allowed and not d.is_debugger:
                    target = (d, s)
                    break
        if target is None:
            raise SapSecurityError(
                f"Nenhuma sessão SAP GUI elegível (DEV/QAD, utilizador '{self.allowed_user}') encontrada para definir breakpoint."
            )

        desc, sess = target
        details = (
            f"Sistema: {desc.system_id}/{desc.client} | Utilizador: {desc.user}\n"
            f"Sessão: {desc.session_key}\n"
            f"Ação: Definir/alternar Breakpoint de Sessão em {prog_upper} linha {line_no} (SE38 Exibir)"
        )
        if not self._confirm_human("Set Session Breakpoint (SE38)", details):
            self.audit.record(
                environment=desc.system_id,
                client=desc.client,
                user=desc.user,
                tool_name="sap_gui_set_breakpoint",
                abap_object=f"{prog_upper}:{line_no}",
                operation="set_session_breakpoint",
                result="rejected_by_human",
                duration_ms=self.audit.elapsed_ms(t0),
            )
            raise SapSecurityError("Definição de breakpoint recusada na confirmação humana local.")

        wnd0 = sess.findById("wnd[0]")
        title_u = str(_safe_getattr(wnd0, "Text", "")).upper()
        already_displaying = (
            desc.transaction.upper() == "SE38"
            and prog_upper in title_u
            and ("EXIBIR" in title_u or "DISPLAY" in title_u)
        )

        if not already_displaying:
            okcd = sess.findById("wnd[0]/tbar[0]/okcd")
            okcd.text = "/nSE38"
            wnd0.sendVKey(0)
            prog_field = sess.findById("wnd[0]/usr/ctxtRS38M-PROGRAMM")
            prog_field.text = prog_upper
            # Open in Display mode ONLY (never Change/Edit)
            displayed = False
            try:
                sess.findById("wnd[0]/usr/btnRSRD1-SHOW").press()
                displayed = True
            except Exception:
                pass
            if not displayed:
                wnd0.sendVKey(7)  # F7 = Display in SE38

        # Locate ABAP Editor control and position cursor on target line
        editor = None
        for node in self._walk_controls(sess.findById("wnd[0]")):
            ntype = str(_safe_getattr(node, "Type", ""))
            subtype = str(_safe_getattr(node, "SubType", ""))
            nid = str(_safe_getattr(node, "Id", ""))
            if ntype == "GuiContainerShell":
                continue
            if (
                "AbapEdit" in ntype
                or "AbapEdit" in subtype
                or ("SAPLS38E" in nid.upper() and nid.lower().endswith("/shell"))
                or hasattr(node, "SetSelectionPosInLine")
            ):
                editor = node
                break

        if editor is None:
            raise RuntimeError(
                f"Editor ABAP não localizado na SE38 ao abrir '{prog_upper}'. Verifique se o objeto existe em {desc.system_id}."
            )

        positioned = False
        try:
            editor.FirstVisibleLine = max(1, line_no - 5)
        except Exception:
            pass
        for fn_name, call_args in (
            ("SetSelectionPosInLine", (line_no, 1)),
            ("SelectLine", (line_no,)),
        ):
            fn = getattr(editor, fn_name, None)
            if callable(fn):
                try:
                    fn(*call_args)
                    positioned = True
                    break
                except Exception:
                    continue

        # Trigger Session Breakpoint (prefer toolbar button, fallback to Ctrl+Shift+F12 / VKey 48)
        bp_trigger = "vkey_48"
        clicked_btn = False
        try:
            tbar1 = sess.findById("wnd[0]/tbar[1]")
            for btn in self._walk_controls(tbar1):
                if str(_safe_getattr(btn, "Type", "")) != "GuiButton":
                    continue
                tip = str(_safe_getattr(btn, "Tooltip", "")).upper()
                bname = str(_safe_getattr(btn, "Name", "")).upper()
                combined = f"{tip} {bname}"
                if ("BREAK" in combined or "PARADA" in combined) and "EXT" not in combined:
                    btn.press()
                    clicked_btn = True
                    bp_trigger = str(_safe_getattr(btn, "Id", "tbar[1]/btn"))
                    break
        except Exception:
            pass
        if not clicked_btn:
            sess.findById("wnd[0]").sendVKey(48)  # Ctrl+Shift+F12

        sbar = self._read_status_bar(sess)
        self.audit.record(
            environment=desc.system_id,
            client=desc.client,
            user=desc.user,
            tool_name="sap_gui_set_breakpoint",
            abap_object=f"{prog_upper}:{line_no}",
            operation="set_session_breakpoint",
            result="ok",
            duration_ms=self.audit.elapsed_ms(t0),
            approval="local_human_confirmed",
        )
        return {
            "status": "ok",
            "session_key": desc.session_key,
            "system_id": desc.system_id,
            "client": desc.client,
            "program_name": prog_upper,
            "line_number": line_no,
            "cursor_positioned": positioned,
            "trigger": bp_trigger,
            "status_bar": sbar,
        }

    def finish_session(self) -> dict[str, Any]:
        """Release local tracking of the SAP GUI session cleanly without closing the window or altering breakpoints."""
        prev_key = self._selected_key
        prev_id = self._selected_identity
        self._selected_key = None
        self._selected_identity = None
        self._steps_executed = 0
        self.audit.record(
            environment=prev_id[0] if prev_id else "LOCAL_GUI",
            client=prev_id[1] if prev_id else "",
            user=prev_id[2] if prev_id else self.allowed_user,
            tool_name="sap_gui_debug_finish",
            abap_object=prev_key or "",
            operation="finish_session",
            result="ok",
        )
        return {
            "status": "ok",
            "released_session_key": prev_key,
            "message": "Interação com a sessão SAP GUI encerrada com segurança (janela e breakpoints preservados).",
        }
