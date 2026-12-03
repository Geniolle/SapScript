from __future__ import annotations

import csv
import io
import time
import urllib.parse
import uuid
import xml.etree.ElementTree as ET
from typing import Any
from xml.sax.saxutils import escape as xml_escape

from .adt_client import AdtHttpError, SapAdtClient
from .audit import SapAuditLogger
from .breakpoint_guard import BreakpointInterferenceError, BreakpointSafetyController
from .models import Breakpoint, DebugSession, StackFrame, VariableInfo
from .security import SapSecurityGuard, mask_sensitive_data


SYSTEM_DEBUG_VARIABLES: tuple[str, ...] = (
    "SY-SUBRC",
    "SY-MSGID",
    "SY-MSGNO",
    "SY-MSGTY",
    "SY-MSGV1",
    "SY-MSGV2",
    "SY-MSGV3",
    "SY-MSGV4",
)


class SapDebuggerClient:
    """Controlled SAP ADT Debugger client with strict security guardrails.

    Key guarantees:
    - Never modifies variable values during debugging.
    - Never removes breakpoints not created by this tool instance.
    - Enforces PRD read-only block, QAD explicit approval, DEV limits, and --dry-run.
    - Returns explicit status='unavailable' when ADT debugger endpoints are not supported.
    """

    def __init__(
        self,
        adt_client: SapAdtClient,
        security_guard: SapSecurityGuard,
        audit_logger: SapAuditLogger,
        *,
        terminal_id: str | None = None,
        ide_id: str | None = None,
        debugging_mode: str = "user",
        breakpoint_guard: BreakpointSafetyController | None = None,
    ) -> None:
        self.adt = adt_client
        self.guard = security_guard
        self.audit = audit_logger
        self.terminal_id = terminal_id or uuid.uuid4().hex[:16].upper()
        self.ide_id = ide_id or "SAP_DEBUG_MCP"
        self.debugging_mode = debugging_mode.strip().lower()
        self.breakpoint_guard = breakpoint_guard
        self._owned_breakpoints: dict[str, Breakpoint] = {}
        self._active_session: DebugSession | None = None
        self._session_started_monotonic: float | None = None
        self._listener_active: bool = False
        self._listener_user: str = ""

    @staticmethod
    def _classify_adt_error(exc: AdtHttpError, *, in_session: bool = False) -> str:
        if exc.is_timeout:
            return "timeout"
        if exc.status_code in (401, 403):
            return "unauthorized"
        if in_session and exc.status_code in (404, 409, 410):
            return "session_expired"
        if exc.status_code in (404, 405, 501):
            return "unavailable"
        if exc.status_code is None:
            return "communication_error"
        return "error"

    def _assert_session_valid(self) -> dict[str, Any] | None:
        if not self._active_session or not self._active_session.attached:
            return {"status": "error", "error": "Nenhuma sessão de debugger anexada."}
        if self._session_started_monotonic is not None:
            elapsed = time.monotonic() - self._session_started_monotonic
            self.guard.assert_session_duration_within_limit(elapsed)
        return None

    @property
    def active_session(self) -> DebugSession | None:
        return self._active_session

    @property
    def owned_breakpoint_ids(self) -> set[str]:
        return set(self._owned_breakpoints.keys())

    @staticmethod
    def build_object_uri(
        object_name: str,
        *,
        object_type: str = "PROG",
        include_name: str | None = None,
        function_group: str | None = None,
    ) -> str:
        name = object_name.strip().lower()
        otype = object_type.strip().upper()
        if otype == "PROG":
            return f"/sap/bc/adt/programs/programs/{name}/source/main"
        if otype == "INCL":
            return f"/sap/bc/adt/programs/includes/{name}/source/main"
        if otype == "CLAS":
            inc = (include_name or "main").strip().lower()
            return f"/sap/bc/adt/oo/classes/{name}/source/{inc}"
        if otype == "FUNC":
            if not function_group:
                raise ValueError("function_group is required to build ADT URI for a function module.")
            fg = function_group.strip().lower()
            return f"/sap/bc/adt/functions/groups/{fg}/fmodules/{name}/source/main"
        if name.startswith("/sap/bc/adt/"):
            return name
        raise ValueError(f"Unsupported object_type for ADT URI: {object_type}")

    def _audit(
        self,
        *,
        tool_name: str,
        abap_object: str,
        operation: str,
        start_time: float,
        result: str = "ok",
        error: str = "",
        approval: str = "",
    ) -> None:
        self.audit.record(
            environment=self.adt.config.environment.value,
            client=self.adt.config.client,
            user=self.adt.config.user,
            tool_name=tool_name,
            abap_object=abap_object,
            operation=operation,
            session_id=self._active_session.session_id if self._active_session else "",
            result=result,
            duration_ms=self.audit.elapsed_ms(start_time),
            error=error,
            approval=approval,
            dry_run=self.guard.dry_run,
        )

    def set_breakpoint(
        self,
        object_uri: str,
        line: int,
        *,
        kind: str = "external",
        target_user: str | None = None,
        approved: bool = False,
        sync_mode: str = "full",
        sap_passport: str | None = None,
    ) -> dict[str, Any]:
        t0 = self.audit.start_timer()
        effective_user = (target_user or self.adt.config.user).strip().upper()
        self.guard.assert_operation_allowed(
            "sap_set_breakpoint",
            approved=approved,
            target_user=effective_user,
            current_user=self.adt.config.user,
        )
        if line <= 0:
            raise ValueError("Breakpoint line number must be positive.")

        s_mode = sync_mode.strip().lower()
        if s_mode not in ("partial", "full"):
            raise ValueError(f"Unsupported sync_mode: '{sync_mode}'. Expected 'partial' or 'full'.")

        base_uri = object_uri.split("#")[0]
        if self.breakpoint_guard is not None:
            self.breakpoint_guard.assert_sync_allowed(
                sync_mode=s_mode,
                debugging_mode=self.debugging_mode,
                request_user=effective_user,
                payload_breakpoint_ids=self.owned_breakpoint_ids,
                target_uri=base_uri,
            )

        bp_client_id = f"bp_{uuid.uuid4().hex[:12]}"
        bp_uri = f"{object_uri}#start={line}" if "#start=" not in object_uri else object_uri

        bp_nodes: list[str] = []
        for existing in self._owned_breakpoints.values():
            if s_mode == "partial" and existing.object_uri.split("#")[0] != base_uri:
                continue
            ex_uri = f"{existing.object_uri}#start={existing.line}" if "#start=" not in existing.object_uri else existing.object_uri
            bp_nodes.append(
                '<breakpoint xmlns:adtcore="http://www.sap.com/adt/core" '
                f'kind="line" clientId="{xml_escape(existing.breakpoint_id)}" skipCount="0" '
                f'adtcore:uri="{xml_escape(ex_uri)}"/>'
            )
        bp_nodes.append(
            '<breakpoint xmlns:adtcore="http://www.sap.com/adt/core" '
            f'kind="line" clientId="{xml_escape(bp_client_id)}" skipCount="0" '
            f'adtcore:uri="{xml_escape(bp_uri)}"/>'
        )
        if s_mode == "partial":
            sync_scope_xml = f'<syncScope mode="partial"><uri>{xml_escape(base_uri)}</uri></syncScope>'
        else:
            sync_scope_xml = '<syncScope mode="full"></syncScope>'
        payload = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<dbg:breakpoints xmlns:dbg="http://www.sap.com/adt/debugger" '
            'scope="external" '
            f'debuggingMode="{xml_escape(self.debugging_mode)}" '
            f'requestUser="{xml_escape(effective_user)}" '
            f'terminalId="{xml_escape(self.terminal_id)}" '
            f'ideId="{xml_escape(self.ide_id)}" '
            'systemDebugging="false" '
            'deactivated="false">'
            f'{sync_scope_xml}'
            f'{"".join(bp_nodes)}'
            '</dbg:breakpoints>'
        )
        req_headers = {"Content-Type": "application/xml", "Accept": "application/xml"}
        if sap_passport:
            req_headers["SAP-PASSPORT"] = sap_passport
        try:
            resp = self.adt.request(
                "POST",
                "/sap/bc/adt/debugger/breakpoints",
                params={"checkConflict": "true"},
                headers=req_headers,
                body=payload,
                stateful=True,
                require_csrf=True,
            )
            bp_id = self._parse_breakpoint_id(resp.body, client_id=bp_client_id)
            if not bp_id:
                self._audit(
                    tool_name="sap_set_breakpoint",
                    abap_object=f"{object_uri}:{line}",
                    operation="set_breakpoint",
                    start_time=t0,
                    result="error",
                    error="SAP ADT returned empty breakpoint list; breakpoint was not created.",
                )
                return {
                    "status": "error",
                    "error": "SAP ADT devolveu lista vazia de breakpoints; verifique se a linha é executável e o URI está correto.",
                }
            bp = Breakpoint(
                breakpoint_id=bp_id,
                environment=self.adt.config.environment.value,
                object_uri=object_uri,
                line=line,
                kind=kind,
                user=effective_user,
                owner_session=self.terminal_id,
                created_by_tool=True,
            )
            self._owned_breakpoints[bp_id] = bp
            self._audit(
                tool_name="sap_set_breakpoint",
                abap_object=f"{object_uri}:{line}",
                operation="set_breakpoint",
                start_time=t0,
                approval=self.guard.approval_reference if approved else "",
            )
            return {"status": "ok", "breakpoint": bp.to_dict()}
        except AdtHttpError as exc:
            self._audit(
                tool_name="sap_set_breakpoint",
                abap_object=f"{object_uri}:{line}",
                operation="set_breakpoint",
                start_time=t0,
                result="error",
                error=str(exc),
            )
            return {"status": self._classify_adt_error(exc), "error": str(exc)}

    def list_breakpoints(self) -> dict[str, Any]:
        t0 = self.audit.start_timer()
        self.guard.assert_operation_allowed("sap_list_breakpoints")
        bps = [bp.to_dict() for bp in self._owned_breakpoints.values()]
        self._audit(tool_name="sap_list_breakpoints", abap_object="breakpoints", operation="list_breakpoints", start_time=t0)
        return {"status": "ok", "count": len(bps), "breakpoints": bps}

    def remove_breakpoint(self, breakpoint_id: str, *, approved: bool = False) -> dict[str, Any]:
        t0 = self.audit.start_timer()
        self.guard.assert_operation_allowed("sap_remove_breakpoint", approved=approved)
        self.guard.assert_breakpoint_owned(breakpoint_id, self.owned_breakpoint_ids)
        bp = self._owned_breakpoints[breakpoint_id]
        encoded_bp_id = urllib.parse.quote(breakpoint_id, safe="=.")
        try:
            self.adt.request(
                "DELETE",
                f"/sap/bc/adt/debugger/breakpoints/{encoded_bp_id}",
                params={
                    "scope": "external",
                    "debuggingMode": self.debugging_mode,
                    "requestUser": bp.user,
                    "terminalId": self.terminal_id,
                    "ideId": self.ide_id,
                },
                stateful=True,
                require_csrf=True,
            )
            del self._owned_breakpoints[breakpoint_id]
            self._audit(
                tool_name="sap_remove_breakpoint",
                abap_object=f"{bp.object_uri}:{bp.line}",
                operation="remove_breakpoint",
                start_time=t0,
            )
            return {"status": "ok", "removed_breakpoint_id": breakpoint_id}
        except AdtHttpError as exc:
            self._audit(
                tool_name="sap_remove_breakpoint",
                abap_object=breakpoint_id,
                operation="remove_breakpoint",
                start_time=t0,
                result="error",
                error=str(exc),
            )
            return {"status": "error", "error": str(exc)}

    def start_listener(
        self,
        *,
        target_user: str | None = None,
        timeout_seconds: float = 15.0,
        approved: bool = False,
    ) -> dict[str, Any]:
        """Register an ADT debugger listener (POST /sap/bc/adt/debugger/listeners) and wait for a debuggee event."""
        t0 = self.audit.start_timer()
        effective_user = (target_user or self.adt.config.user).strip().upper()
        self.guard.assert_operation_allowed(
            "sap_attach_debug_session",
            approved=approved,
            target_user=effective_user,
            current_user=self.adt.config.user,
        )
        self._listener_active = True
        self._listener_user = effective_user
        try:
            resp = self.adt.request(
                "POST",
                "/sap/bc/adt/debugger/listeners",
                params={
                    "debuggingMode": self.debugging_mode,
                    "requestUser": effective_user,
                    "terminalId": self.terminal_id,
                    "ideId": self.ide_id,
                    "timeout": str(int(timeout_seconds)),
                    "checkConflict": "true",
                    "isNotifiedOnConflict": "true",
                },
                headers={"Accept": "application/vnd.sap.as+xml, application/xml"},
                stateful=True,
                require_csrf=True,
                timeout=max(timeout_seconds + 5.0, 10.0),
            )
            sessions = self._parse_listeners_xml(resp.body, effective_user)
            self._listener_active = False
            self._audit(tool_name="sap_list_debug_sessions", abap_object=effective_user, operation="start_listener", start_time=t0)
            if not sessions:
                return {"status": "breakpoint_not_hit", "sessions": [], "message": "Listener terminou sem capturar evento de breakpoint."}
            return {"status": "ok", "sessions": [s.to_dict() for s in sessions]}
        except AdtHttpError as exc:
            self._listener_active = False
            status = self._classify_adt_error(exc)
            self._audit(
                tool_name="sap_list_debug_sessions",
                abap_object=effective_user,
                operation="start_listener",
                start_time=t0,
                result=status,
                error=str(exc),
            )
            if exc.is_timeout:
                return {"status": "timeout", "sessions": [], "message": "Breakpoint não atingido dentro do timeout do listener."}
            return {"status": status, "error": str(exc)}

    def stop_listener(self, *, target_user: str | None = None, approved: bool = False) -> dict[str, Any]:
        """Stop any active/abandoned ADT debugger listener (DELETE /sap/bc/adt/debugger/listeners)."""
        t0 = self.audit.start_timer()
        effective_user = (target_user or self._listener_user or self.adt.config.user).strip().upper()
        self.guard.assert_operation_allowed(
            "sap_stop_debug_listener",
            approved=approved,
            target_user=effective_user,
            current_user=self.adt.config.user,
        )
        try:
            self.adt.request(
                "DELETE",
                "/sap/bc/adt/debugger/listeners",
                params={
                    "debuggingMode": "user",
                    "requestUser": effective_user,
                    "terminalId": self.terminal_id,
                    "ideId": self.ide_id,
                    "checkConflict": "true",
                },
                stateful=True,
                require_csrf=True,
            )
            self._listener_active = False
            self._audit(tool_name="sap_stop_debug_listener", abap_object=effective_user, operation="stop_listener", start_time=t0)
            return {"status": "ok", "stopped": True}
        except AdtHttpError as exc:
            self._listener_active = False
            status = self._classify_adt_error(exc)
            self._audit(tool_name="sap_stop_debug_listener", abap_object=effective_user, operation="stop_listener", start_time=t0, result=status, error=str(exc))
            return {"status": status, "error": str(exc)}

    def list_debug_sessions(self, *, target_user: str | None = None, timeout_seconds: float = 5.0) -> dict[str, Any]:
        t0 = self.audit.start_timer()
        effective_user = (target_user or self.adt.config.user).strip().upper()
        self.guard.assert_operation_allowed(
            "sap_list_debug_sessions",
            target_user=effective_user,
            current_user=self.adt.config.user,
        )
        try:
            resp = self.adt.request(
                "GET",
                "/sap/bc/adt/debugger/listeners",
                params={
                    "debuggingMode": self.debugging_mode,
                    "requestUser": effective_user,
                    "terminalId": self.terminal_id,
                    "ideId": self.ide_id,
                    "timeout": str(int(timeout_seconds)),
                },
                headers={"Accept": "application/vnd.sap.as+xml, application/xml"},
                stateful=True,
                timeout=max(timeout_seconds + 3.0, 5.0),
            )
            sessions = self._parse_listeners_xml(resp.body, effective_user)
            self._audit(tool_name="sap_list_debug_sessions", abap_object=effective_user, operation="list_sessions", start_time=t0)
            return {"status": "ok", "sessions": [s.to_dict() for s in sessions]}
        except AdtHttpError as exc:
            self._audit(
                tool_name="sap_list_debug_sessions",
                abap_object=effective_user,
                operation="list_sessions",
                start_time=t0,
                result="error",
                error=str(exc),
            )
            if exc.is_timeout:
                return {"status": "timeout", "sessions": [], "message": "Nenhuma sessão de debug capturada dentro do timeout."}
            return {"status": self._classify_adt_error(exc), "error": str(exc)}

    def attach_debug_session(
        self,
        debuggee_id: str,
        *,
        target_user: str | None = None,
        approved: bool = False,
    ) -> dict[str, Any]:
        t0 = self.audit.start_timer()
        effective_user = (target_user or self.adt.config.user).strip().upper()
        self.guard.assert_operation_allowed(
            "sap_attach_debug_session",
            approved=approved,
            target_user=effective_user,
            current_user=self.adt.config.user,
        )
        if self._active_session and self._active_session.attached and self._active_session.debuggee_id != debuggee_id:
            return {
                "status": "concurrent_session_blocked",
                "error": (
                    f"Já existe uma sessão ativa ({self._active_session.session_id}). "
                    "Liberte a sessão atual com detach antes de anexar outra."
                ),
            }
        try:
            resp = self.adt.request(
                "POST",
                "/sap/bc/adt/debugger",
                params={
                    "method": "attach",
                    "debuggeeId": debuggee_id,
                    "debuggingMode": "user",
                    "requestUser": effective_user,
                },
                headers={"Accept": "application/vnd.sap.as+xml, application/xml"},
                stateful=True,
                require_csrf=True,
            )
            session = DebugSession(
                session_id=f"dbg_{uuid.uuid4().hex[:10]}",
                debuggee_id=debuggee_id,
                environment=self.adt.config.environment.value,
                user=effective_user,
                attached=True,
            )
            self._update_session_position(session, resp.body)
            self._active_session = session
            self._session_started_monotonic = time.monotonic()
            self._audit(
                tool_name="sap_attach_debug_session",
                abap_object=session.program or debuggee_id,
                operation="attach",
                start_time=t0,
                approval=self.guard.approval_reference if approved else "",
            )
            return {"status": "ok", "session": session.to_dict()}
        except AdtHttpError as exc:
            self._audit(
                tool_name="sap_attach_debug_session",
                abap_object=debuggee_id,
                operation="attach",
                start_time=t0,
                result="error",
                error=str(exc),
            )
            return {"status": "error", "error": str(exc)}

    def _step(self, tool_name: str, step_type: str, *, approved: bool = False) -> dict[str, Any]:
        t0 = self.audit.start_timer()
        self.guard.assert_operation_allowed(tool_name, approved=approved)
        err = self._assert_session_valid()
        if err is not None:
            return err
        assert self._active_session is not None
        self.guard.assert_step_budget(self._active_session.steps_executed)

        try:
            resp = self.adt.request(
                "POST",
                "/sap/bc/adt/debugger",
                params={"method": step_type},
                headers={"Accept": "application/vnd.sap.as+xml, application/xml"},
                stateful=True,
                require_csrf=True,
            )
            self._active_session.steps_executed += 1
            self._update_session_position(self._active_session, resp.body)
            self._audit(
                tool_name=tool_name,
                abap_object=f"{self._active_session.program}:{self._active_session.line}",
                operation=step_type,
                start_time=t0,
            )
            return {
                "status": "ok",
                "session": self._active_session.to_dict(),
                "write_risk_warning": "Execução ABAP pode disparar operações de escrita; continuar/step não é read-only.",
            }
        except AdtHttpError as exc:
            status = self._classify_adt_error(exc, in_session=True)
            if status == "session_expired":
                self._active_session.attached = False
            self._audit(
                tool_name=tool_name,
                abap_object=self._active_session.program,
                operation=step_type,
                start_time=t0,
                result=status,
                error=str(exc),
            )
            return {"status": status, "error": str(exc)}

    def step_into(self, *, approved: bool = False) -> dict[str, Any]:
        return self._step("sap_debug_step_into", "stepInto", approved=approved)

    def step_over(self, *, approved: bool = False) -> dict[str, Any]:
        return self._step("sap_debug_step_over", "stepOver", approved=approved)

    def step_out(self, *, approved: bool = False) -> dict[str, Any]:
        return self._step("sap_debug_step_out", "stepReturn", approved=approved)

    def continue_execution(self, *, approved: bool = False) -> dict[str, Any]:
        # Intentionally NEVER falls back to detach(): Continue and Detach have distinct semantics.
        return self._step("sap_debug_continue", "stepContinue", approved=approved)

    def set_stack_position(self, stack_position: int, *, approved: bool = False) -> dict[str, Any]:
        """Navigate to a specific ABAP call stack frame to inspect variables at that level."""
        t0 = self.audit.start_timer()
        self.guard.assert_operation_allowed("sap_debug_set_stack_position", approved=approved)
        err = self._assert_session_valid()
        if err is not None:
            return err
        try:
            resp = self.adt.request(
                "PUT",
                f"/sap/bc/adt/debugger/stack/type/ABAP/position/{int(stack_position)}",
                headers={"Accept": "application/vnd.sap.as+xml, application/xml"},
                stateful=True,
                require_csrf=True,
            )
            self._audit(tool_name="sap_debug_set_stack_position", abap_object=f"stack:{stack_position}", operation="set_stack_position", start_time=t0)
            return {"status": "ok", "stack_position": int(stack_position), "http_status": resp.status}
        except AdtHttpError as exc:
            status = self._classify_adt_error(exc, in_session=True)
            self._audit(tool_name="sap_debug_set_stack_position", abap_object=f"stack:{stack_position}", operation="set_stack_position", start_time=t0, result=status, error=str(exc))
            return {"status": status, "error": str(exc)}

    def get_variable_subcomponents(
        self,
        variable_name: str,
        *,
        component: str = "",
        line: int = 0,
        approved: bool = False,
    ) -> dict[str, Any]:
        """Inspect subcomponents of complex structures, field symbols, or object references."""
        t0 = self.audit.start_timer()
        self.guard.assert_operation_allowed("sap_debug_get_subcomponents", approved=approved)
        err = self._assert_session_valid()
        if err is not None:
            return err
        v_name = variable_name.strip().upper()
        enc_name = urllib.parse.quote(v_name, safe="")
        params: dict[str, str] = {}
        if component:
            params["component"] = component.strip().upper()
        if line > 0:
            params["line"] = str(int(line))
        try:
            resp = self.adt.request(
                "GET",
                f"/sap/bc/adt/debugger/variables/{enc_name}/subcomponents",
                params=params,
                headers={"Accept": "application/vnd.sap.as+xml, application/xml"},
                stateful=True,
            )
            sub_vars = self._parse_variables_xml(resp.body)
            sanitized = mask_sensitive_data([v.to_dict() for v in sub_vars])
            self._audit(tool_name="sap_debug_get_subcomponents", abap_object=v_name, operation="get_subcomponents", start_time=t0)
            return {"status": "ok", "variable": v_name, "subcomponents": sanitized}
        except AdtHttpError as exc:
            status = self._classify_adt_error(exc, in_session=True)
            self._audit(tool_name="sap_debug_get_subcomponents", abap_object=v_name, operation="get_subcomponents", start_time=t0, result=status, error=str(exc))
            return {"status": status, "error": str(exc)}

    def set_watchpoint(
        self,
        variable_name: str,
        *,
        condition: str = "",
        approved: bool = False,
    ) -> dict[str, Any]:
        """Insert a debugger watchpoint via /sap/bc/adt/debugger/watchpoints (when session attached)."""
        t0 = self.audit.start_timer()
        self.guard.assert_operation_allowed("sap_set_watchpoint", approved=approved)
        err = self._assert_session_valid()
        if err is not None:
            return err
        v_name = variable_name.strip().upper()
        params = {"variableName": v_name}
        if condition:
            params["condition"] = condition.strip()
        try:
            resp = self.adt.request(
                "POST",
                "/sap/bc/adt/debugger/watchpoints",
                params=params,
                headers={"Accept": "application/vnd.sap.as+xml, application/xml"},
                stateful=True,
                require_csrf=True,
            )
            self._audit(tool_name="sap_set_watchpoint", abap_object=v_name, operation="set_watchpoint", start_time=t0)
            return {"status": "ok", "variable_name": v_name, "condition": condition, "http_status": resp.status}
        except AdtHttpError as exc:
            status = self._classify_adt_error(exc, in_session=True)
            self._audit(tool_name="sap_set_watchpoint", abap_object=v_name, operation="set_watchpoint", start_time=t0, result=status, error=str(exc))
            return {"status": status, "error": str(exc)}

    def get_call_stack(self, *, approved: bool = False) -> dict[str, Any]:
        t0 = self.audit.start_timer()
        self.guard.assert_operation_allowed("sap_debug_get_call_stack", approved=approved)
        if not self._active_session or not self._active_session.attached:
            return {"status": "error", "error": "Nenhuma sessão de debugger anexada."}
        try:
            resp = self.adt.request(
                "GET",
                "/sap/bc/adt/debugger/stack",
                headers={"Accept": "application/vnd.sap.as+xml, application/xml"},
                stateful=True,
            )
            frames = self._parse_stack_xml(resp.body)
            self._audit(tool_name="sap_debug_get_call_stack", abap_object=self._active_session.program, operation="get_call_stack", start_time=t0)
            return {"status": "ok", "stack": [f.to_dict() for f in frames]}
        except AdtHttpError as exc:
            self._audit(tool_name="sap_debug_get_call_stack", abap_object=self._active_session.program, operation="get_call_stack", start_time=t0, result="error", error=str(exc))
            return {"status": "error", "error": str(exc)}

    def get_variables(
        self,
        variable_names: list[str],
        *,
        include_system_vars: bool = False,
        approved: bool = False,
    ) -> dict[str, Any]:
        t0 = self.audit.start_timer()
        self.guard.assert_operation_allowed("sap_debug_get_variables", approved=approved)
        err = self._assert_session_valid()
        if err is not None:
            return err
        raw_names = list(variable_names)
        if include_system_vars:
            raw_names.extend(SYSTEM_DEBUG_VARIABLES)
        names = list(dict.fromkeys(n.strip().upper() for n in raw_names if n and n.strip()))[:50]
        if not names:
            return {"status": "ok", "variables": []}

        # Primary SAP_BASIS 758 proven endpoint: GET /sap/bc/adt/debugger/variables/{name}/valueStatement
        collected: list[VariableInfo] = []
        used_value_statement = False
        for vn in names:
            enc_vn = urllib.parse.quote(vn, safe="")
            try:
                resp_v = self.adt.request(
                    "GET",
                    f"/sap/bc/adt/debugger/variables/{enc_vn}/valueStatement",
                    params={"maxStringLength": "200"},
                    headers={"Accept": "text/plain, application/xml"},
                    stateful=True,
                )
                if resp_v.status == 200 and resp_v.body.strip():
                    used_value_statement = True
                    collected.append(
                        VariableInfo(
                            name=vn,
                            var_type="ABAP_VALUE_STATEMENT",
                            value=resp_v.body.strip(),
                        )
                    )
            except AdtHttpError as exc:
                if exc.status_code in (401, 403, 409, 410):
                    status = self._classify_adt_error(exc, in_session=True)
                    self._audit(tool_name="sap_debug_get_variables", abap_object=vn, operation="get_variables", start_time=t0, result=status, error=str(exc))
                    return {"status": status, "error": str(exc)}
                # Fallback to batch POST /sap/bc/adt/debugger/variables below
                break

        if used_value_statement and collected:
            sanitized = mask_sensitive_data([v.to_dict() for v in collected])
            self._audit(
                tool_name="sap_debug_get_variables",
                abap_object=",".join(names[:5]),
                operation="get_variables",
                start_time=t0,
            )
            return {"status": "ok", "variables": sanitized}

        items_xml = "".join(f'<dbg:variable name="{xml_escape(n)}"/>' for n in names)
        payload = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<dbg:variablesRequest xmlns:dbg="http://www.sap.com/adt/debugger">'
            f"{items_xml}"
            "</dbg:variablesRequest>"
        )
        try:
            resp = self.adt.request(
                "POST",
                "/sap/bc/adt/debugger/variables",
                headers={"Content-Type": "application/vnd.sap.as+xml", "Accept": "application/vnd.sap.as+xml, application/xml"},
                body=payload,
                stateful=True,
                require_csrf=True,
            )
            variables = self._parse_variables_xml(resp.body)
            sanitized = mask_sensitive_data([v.to_dict() for v in variables])
            self._audit(
                tool_name="sap_debug_get_variables",
                abap_object=",".join(names[:5]),
                operation="get_variables",
                start_time=t0,
            )
            return {"status": "ok", "variables": sanitized}
        except AdtHttpError as exc:
            status = self._classify_adt_error(exc, in_session=True)
            self._audit(tool_name="sap_debug_get_variables", abap_object=",".join(names[:5]), operation="get_variables", start_time=t0, result=status, error=str(exc))
            return {"status": status, "error": str(exc)}

    def get_internal_table(
        self,
        table_name: str,
        *,
        offset: int = 0,
        max_rows: int = 50,
        approved: bool = False,
    ) -> dict[str, Any]:
        t0 = self.audit.start_timer()
        self.guard.assert_operation_allowed("sap_debug_get_internal_table", approved=approved)
        err = self._assert_session_valid()
        if err is not None:
            return err
        safe_offset = max(0, int(offset))
        safe_limit = min(max(1, int(max_rows)), self.guard.max_table_rows)
        t_name = table_name.strip().upper()
        try:
            resp = self.adt.request(
                "GET",
                f"/sap/bc/adt/debugger/variables/{t_name}",
                params={"offset": str(safe_offset), "length": str(safe_limit), "maxRows": str(safe_limit)},
                headers={"Accept": "application/xml, text/csv"},
                stateful=True,
            )
            if resp.body.lstrip().startswith("<"):
                rows = self._parse_table_xml(resp.body, safe_limit)
            else:
                rows = self._parse_table_csv(resp.body, safe_limit)
            sanitized_rows = mask_sensitive_data(rows)
            self._audit(tool_name="sap_debug_get_internal_table", abap_object=t_name, operation="get_internal_table", start_time=t0)
            return {
                "status": "ok",
                "table_name": t_name,
                "offset": safe_offset,
                "max_rows": safe_limit,
                "row_count": len(sanitized_rows),
                "rows": sanitized_rows,
            }
        except AdtHttpError as exc:
            status = self._classify_adt_error(exc, in_session=True)
            self._audit(tool_name="sap_debug_get_internal_table", abap_object=t_name, operation="get_internal_table", start_time=t0, result=status, error=str(exc))
            return {"status": status, "error": str(exc)}

    def detach(self, *, cleanup_breakpoints: bool = True, stop_listener: bool = True, approved: bool = False) -> dict[str, Any]:
        t0 = self.audit.start_timer()
        self.guard.assert_operation_allowed("sap_debug_detach", approved=approved)
        removed_bps: list[str] = []
        listener_stopped = False
        if self._active_session and self._active_session.attached:
            try:
                self.adt.request(
                    "POST",
                    "/sap/bc/adt/debugger",
                    params={"method": "detach"},
                    stateful=True,
                    require_csrf=True,
                )
            except AdtHttpError:
                pass
            self._active_session.attached = False
            self._active_session = None
            self._session_started_monotonic = None

        if cleanup_breakpoints:
            for bp_id in list(self._owned_breakpoints.keys()):
                res = self.remove_breakpoint(bp_id, approved=approved)
                if res.get("status") == "ok":
                    removed_bps.append(bp_id)

        if stop_listener and self._listener_active:
            stop_res = self.stop_listener(approved=approved)
            listener_stopped = stop_res.get("status") == "ok"

        self._audit(tool_name="sap_debug_detach", abap_object="session", operation="detach", start_time=t0)
        return {
            "status": "ok",
            "detached": True,
            "removed_breakpoints": removed_bps,
            "listener_stopped": listener_stopped,
        }

    @staticmethod
    def _parse_table_csv(csv_text: str, max_rows: int) -> list[dict[str, Any]]:
        rows: list[dict[str, Any]] = []
        reader = csv.DictReader(io.StringIO(csv_text))
        for row in reader:
            rows.append({k: (v or "").strip() for k, v in row.items() if k})
            if len(rows) >= max_rows:
                break
        return rows

    @staticmethod
    def _parse_breakpoint_id(xml_text: str, *, client_id: str | None = None) -> str:
        try:
            root = ET.fromstring(xml_text)
            fallback_id = ""
            for elem in root.iter():
                if elem.tag.endswith("breakpoint") and elem.attrib.get("id"):
                    if client_id and elem.attrib.get("clientId") == client_id:
                        return elem.attrib["id"]
                    if not fallback_id:
                        fallback_id = elem.attrib["id"]
            return fallback_id
        except ET.ParseError:
            pass
        return ""

    def _parse_listeners_xml(self, xml_text: str, user: str) -> list[DebugSession]:
        sessions: list[DebugSession] = []
        try:
            root = ET.fromstring(xml_text)
            for elem in root.iter():
                tag = elem.tag.split("}")[-1].upper()
                if tag == "STPDA_DEBUGGEE":
                    children = {c.tag.split("}")[-1].upper(): (c.text or "").strip() for c in elem}
                    did = children.get("DEBUGGEE_ID", "")
                    if did:
                        sessions.append(
                            DebugSession(
                                session_id="",
                                debuggee_id=did,
                                environment=self.adt.config.environment.value,
                                user=children.get("DEBUGGEE_USER", user),
                                program=children.get("PRG_CURR", ""),
                                include=children.get("INCL_CURR", ""),
                                line=int(children.get("LINE_CURR", "0") or "0"),
                                attached=False,
                            )
                        )
                elif elem.tag.endswith("debuggee"):
                    did = elem.attrib.get("ID") or elem.attrib.get("id") or ""
                    if did:
                        sessions.append(
                            DebugSession(
                                session_id="",
                                debuggee_id=did,
                                environment=self.adt.config.environment.value,
                                user=elem.attrib.get("DEBUGGEE_USER", user),
                                program=elem.attrib.get("PRG_CURR", ""),
                                include=elem.attrib.get("INCL_CURR", ""),
                                line=int(elem.attrib.get("LINE_CURR", "0") or "0"),
                                attached=False,
                            )
                        )
        except ET.ParseError:
            pass
        return sessions

    @staticmethod
    def _update_session_position(session: DebugSession, xml_text: str) -> None:
        try:
            root = ET.fromstring(xml_text)
            for elem in root.iter():
                if elem.attrib.get("PRG_CURR") or elem.attrib.get("program"):
                    session.program = elem.attrib.get("PRG_CURR") or elem.attrib.get("program") or session.program
                    session.include = elem.attrib.get("INCL_CURR") or elem.attrib.get("include") or session.include
                    raw_line = elem.attrib.get("LINE_CURR") or elem.attrib.get("line") or "0"
                    if str(raw_line).isdigit():
                        session.line = int(raw_line)
                    break
        except ET.ParseError:
            pass

    @staticmethod
    def _parse_stack_xml(xml_text: str) -> list[StackFrame]:
        frames: list[StackFrame] = []
        try:
            root = ET.fromstring(xml_text)
            idx = 0
            for elem in root.iter():
                if elem.tag.endswith("stackEntry") or elem.tag.endswith("frame"):
                    frames.append(
                        StackFrame(
                            index=idx,
                            program=elem.attrib.get("programName", elem.attrib.get("program", "")),
                            include=elem.attrib.get("includeName", elem.attrib.get("include", "")),
                            event_name=elem.attrib.get("eventName", ""),
                            event_type=elem.attrib.get("eventType", ""),
                            line=int(elem.attrib.get("line", "0") or "0"),
                            uri=elem.attrib.get("uri", ""),
                        )
                    )
                    idx += 1
        except ET.ParseError:
            pass
        return frames

    @staticmethod
    def _parse_variables_xml(xml_text: str) -> list[VariableInfo]:
        variables: list[VariableInfo] = []
        try:
            root = ET.fromstring(xml_text)
            for elem in root.iter():
                if elem.tag.endswith("variable") or elem.tag.endswith("STPDA_ADT_VARIABLE"):
                    name = elem.attrib.get("NAME") or elem.attrib.get("name") or ""
                    if not name:
                        continue
                    meta = (elem.attrib.get("META_TYPE") or elem.attrib.get("type") or "").upper()
                    variables.append(
                        VariableInfo(
                            name=name,
                            var_type=elem.attrib.get("TECHNICAL_TYPE") or meta or "UNKNOWN",
                            value=elem.attrib.get("VALUE") or elem.attrib.get("value") or (elem.text or "").strip(),
                            is_table="TABLE" in meta,
                            is_structure="STRUCT" in meta,
                            is_reference="REF" in meta or "OBJ" in meta,
                        )
                    )
        except ET.ParseError:
            pass
        return variables

    @staticmethod
    def _parse_table_xml(xml_text: str, max_rows: int) -> list[dict[str, Any]]:
        rows: list[dict[str, Any]] = []
        try:
            root = ET.fromstring(xml_text)
            for elem in root.iter():
                if elem.tag.endswith("row"):
                    row_dict = {child.attrib.get("name", child.tag): (child.text or "").strip() for child in elem}
                    if row_dict:
                        rows.append(row_dict)
                    if len(rows) >= max_rows:
                        break
        except ET.ParseError:
            pass
        return rows
