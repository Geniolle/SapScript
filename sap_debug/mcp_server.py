from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any, Callable, TextIO

from . import __version__
from .adt_client import SapAdtClient
from .audit import SapAuditLogger
from .debugger_client import SapDebuggerClient
from .diagnostic_engine import SapDiagnosticEngine
from .execution_gateway import SapDebugExecutionGateway
from .gui_debugger import SapGuiDebuggerAdapter
from .gui_scripting_preflight import SapGuiScriptingPreflight
from .investigation_engine import AutonomousInvestigationEngine
from .models import SapEnvironment
from .rfc_adapter import SapRfcDiagnosticsClient
from .security import SapSecurityError, SapSecurityGuard, mask_sensitive_data
from .state_machine import ApprovalStore, InvestigationStore


MCP_PROTOCOL_VERSION = "2024-11-05"

DIRECT_DEBUG_BYPASS_TOOLS: frozenset[str] = frozenset(
    {
        "sap_set_breakpoint",
        "sap_remove_breakpoint",
        "sap_list_debug_sessions",
        "sap_attach_debug_session",
        "sap_debug_step_into",
        "sap_debug_step_over",
        "sap_debug_step_out",
        "sap_debug_continue",
        "sap_debug_get_variables",
        "sap_debug_get_internal_table",
        "sap_debug_get_call_stack",
        "sap_debug_detach",
    }
)

GATEWAY_REQUIRED_TOOLS: frozenset[str] = DIRECT_DEBUG_BYPASS_TOOLS | frozenset(
    {"sap_investigation_execute_debug"}
)


def _tool_spec(name: str, description: str, properties: dict[str, Any], required: list[str] | None = None) -> dict[str, Any]:
    return {
        "name": name,
        "description": description,
        "inputSchema": {
            "type": "object",
            "properties": properties,
            "required": required or [],
            "additionalProperties": False,
        },
    }


TOOL_DEFINITIONS: list[dict[str, Any]] = [
    _tool_spec("sap_get_system_info", "Read SAP system info, SAP_BASIS/S4CORE release, and ICM HTTP/HTTPS ports via RFC (read-only).", {}),
    _tool_spec("sap_check_adt_connection", "Verify connectivity and authentication to /sap/bc/adt/discovery (read-only).", {}),
    _tool_spec("sap_check_debug_capabilities", "Inspect ADT debugger endpoints and user authorizations (S_ADT_RES, S_DEVELOP, S_RFC).", {}),
    _tool_spec(
        "sap_read_abap_source",
        "Read ABAP source code for a program, function module, or class method (read-only).",
        {
            "object_name": {"type": "string"},
            "object_type": {"type": "string", "enum": ["PROG", "FUNC", "CLAS", "INCL"], "default": "PROG"},
            "method_name": {"type": "string"},
        },
        required=["object_name"],
    ),
    _tool_spec(
        "sap_search_abap_objects",
        "Search ABAP repository objects in TADIR by pattern (e.g. ZFI_*).",
        {
            "pattern": {"type": "string"},
            "object_type": {"type": "string"},
            "limit": {"type": "integer", "minimum": 1, "maximum": 200, "default": 50},
        },
        required=["pattern"],
    ),
    _tool_spec(
        "sap_get_error_message",
        "Lookup SAP T100 message text by message class and number.",
        {
            "message_class": {"type": "string"},
            "message_number": {"type": "string"},
            "language": {"type": "string", "default": "P"},
        },
        required=["message_class", "message_number"],
    ),
    _tool_spec(
        "sap_read_application_log",
        "Query SAP Application Log headers (SLG1 / BALHDR).",
        {
            "log_object": {"type": "string"},
            "subobject": {"type": "string"},
            "date_from": {"type": "string"},
            "user": {"type": "string"},
            "limit": {"type": "integer", "minimum": 1, "maximum": 100, "default": 25},
        },
    ),
    _tool_spec(
        "sap_read_short_dump",
        "Query ABAP runtime dumps (ST22 / SNAP) via RFC.",
        {
            "date_from": {"type": "string"},
            "user": {"type": "string"},
            "limit": {"type": "integer", "minimum": 1, "maximum": 100, "default": 20},
        },
    ),
    _tool_spec(
        "sap_get_background_job",
        "Query SAP background jobs (SM37 / TBTCO).",
        {
            "jobname": {"type": "string"},
            "status": {"type": "string"},
            "date_from": {"type": "string"},
            "limit": {"type": "integer", "minimum": 1, "maximum": 100, "default": 25},
        },
    ),
    _tool_spec(
        "sap_set_breakpoint",
        "Create an authorized ABAP breakpoint via ADT (blocked in PRD and --dry-run; requires approval in QAD).",
        {
            "object_uri": {"type": "string"},
            "line": {"type": "integer", "minimum": 1},
            "kind": {"type": "string", "enum": ["line", "function", "method", "external"], "default": "external"},
            "target_user": {"type": "string"},
            "approved": {"type": "boolean", "default": False},
        },
        required=["object_uri", "line"],
    ),
    _tool_spec("sap_list_breakpoints", "List breakpoints created by this sap_debug session.", {}),
    _tool_spec(
        "sap_remove_breakpoint",
        "Remove a breakpoint created by this sap_debug session (never removes foreign breakpoints).",
        {"breakpoint_id": {"type": "string"}, "approved": {"type": "boolean", "default": False}},
        required=["breakpoint_id"],
    ),
    _tool_spec(
        "sap_list_debug_sessions",
        "List or listen for authorized debuggee sessions for the configured user.",
        {"target_user": {"type": "string"}, "timeout_seconds": {"type": "number", "minimum": 1, "maximum": 30, "default": 5}},
    ),
    _tool_spec(
        "sap_attach_debug_session",
        "Attach to an authorized ABAP debuggee session (blocked in PRD and --dry-run).",
        {
            "debuggee_id": {"type": "string"},
            "target_user": {"type": "string"},
            "approved": {"type": "boolean", "default": False},
        },
        required=["debuggee_id"],
    ),
    _tool_spec("sap_debug_step_into", "Execute Step Into in the attached debug session.", {"approved": {"type": "boolean", "default": False}}),
    _tool_spec("sap_debug_step_over", "Execute Step Over in the attached debug session.", {"approved": {"type": "boolean", "default": False}}),
    _tool_spec("sap_debug_step_out", "Execute Step Out in the attached debug session.", {"approved": {"type": "boolean", "default": False}}),
    _tool_spec("sap_debug_continue", "Continue execution until next authorized breakpoint.", {"approved": {"type": "boolean", "default": False}}),
    _tool_spec(
        "sap_debug_get_variables",
        "Read-only inspection of specified ABAP variables (and optional SY-* system fields) in the attached debug session.",
        {
            "variable_names": {"type": "array", "items": {"type": "string"}},
            "include_system_vars": {"type": "boolean", "default": False},
            "approved": {"type": "boolean", "default": False},
        },
        required=["variable_names"],
    ),
    _tool_spec(
        "sap_debug_get_internal_table",
        "Read-only paginated inspection of an ABAP internal table in the attached debug session (bounded rows).",
        {
            "table_name": {"type": "string"},
            "offset": {"type": "integer", "minimum": 0, "default": 0},
            "max_rows": {"type": "integer", "minimum": 1, "maximum": 100, "default": 50},
            "approved": {"type": "boolean", "default": False},
        },
        required=["table_name"],
    ),
    _tool_spec("sap_debug_get_call_stack", "Inspect the active ABAP call stack in the attached debug session.", {"approved": {"type": "boolean", "default": False}}),
    _tool_spec(
        "sap_debug_detach",
        "Detach from the active debug session and clean up tool-owned breakpoints.",
        {"cleanup_breakpoints": {"type": "boolean", "default": True}, "approved": {"type": "boolean", "default": False}},
    ),
    _tool_spec(
        "sap_analyze_error",
        "Run structured read-only SAP error investigation combining T100, ABAP source analysis, SLG1, and SM37.",
        {
            "problem_description": {"type": "string"},
            "message_class": {"type": "string"},
            "message_number": {"type": "string"},
            "abap_object": {"type": "string"},
            "object_type": {"type": "string", "default": "PROG"},
            "method_name": {"type": "string"},
            "log_object": {"type": "string"},
            "jobname": {"type": "string"},
            "sap_process": {"type": "string"},
        },
        required=["problem_description"],
    ),
    _tool_spec(
        "sap_generate_diagnostic_report",
        "Generate Markdown and JSON diagnostic report files from an analysis.",
        {
            "problem_description": {"type": "string"},
            "message_class": {"type": "string"},
            "message_number": {"type": "string"},
            "abap_object": {"type": "string"},
            "object_type": {"type": "string", "default": "PROG"},
            "output_dir": {"type": "string"},
            "stem": {"type": "string", "default": "sap_diagnostic_report"},
        },
        required=["problem_description"],
    ),
    # --- Phase 3: High-level Autonomous Investigation MCP Tools (12) ---
    _tool_spec(
        "sap_investigation_create",
        "Create a new persistent SAP investigation from a natural-language problem description (Etapa A).",
        {
            "problem_description": {"type": "string"},
            "client": {"type": "string", "default": "100"},
            "message_class": {"type": "string"},
            "message_number": {"type": "string"},
        },
        required=["problem_description"],
    ),
    _tool_spec(
        "sap_investigation_get_status",
        "Get current state-machine status, counters, limits, and cleanup status of an investigation.",
        {"investigation_id": {"type": "string"}},
        required=["investigation_id"],
    ),
    _tool_spec(
        "sap_investigation_collect_evidence",
        "Collect read-only SAP evidence (T100, SLG1, SM37, ST22) idempotently (Etapa B).",
        {
            "investigation_id": {"type": "string"},
            "log_object": {"type": "string"},
            "jobname": {"type": "string"},
            "include_dumps": {"type": "boolean", "default": False},
        },
        required=["investigation_id"],
    ),
    _tool_spec(
        "sap_investigation_analyze_source",
        "Read and statically analyze ABAP source code for an investigation.",
        {
            "investigation_id": {"type": "string"},
            "abap_object": {"type": "string"},
            "object_type": {"type": "string", "enum": ["PROG", "FUNC", "CLAS", "INCL"], "default": "PROG"},
            "method_name": {"type": "string"},
        },
        required=["investigation_id", "abap_object"],
    ),
    _tool_spec(
        "sap_investigation_build_hypotheses",
        "Formulate grounded hypotheses with evidence, missing facts, probability, and risk (Etapa C).",
        {"investigation_id": {"type": "string"}},
        required=["investigation_id"],
    ),
    _tool_spec(
        "sap_investigation_plan_debug",
        "Build a controlled debug plan and transition investigation to WAITING_APPROVAL (Etapa D).",
        {
            "investigation_id": {"type": "string"},
            "target_uri": {"type": "string"},
            "interactive_mode": {"type": "boolean", "default": False},
            "variables_to_inspect": {"type": "array", "items": {"type": "string"}},
            "internal_tables": {"type": "array", "items": {"type": "string"}},
        },
        required=["investigation_id"],
    ),
    _tool_spec(
        "sap_investigation_get_approval_status",
        "Check whether an external human approval has been granted and is still valid (agents cannot self-approve).",
        {"investigation_id": {"type": "string"}},
        required=["investigation_id"],
    ),
    _tool_spec(
        "sap_investigation_execute_debug",
        "Execute the planned debug capture ONLY if a valid external human approval exists (Etapa E; blocked in PRD).",
        {
            "investigation_id": {"type": "string"},
            "timeout_seconds": {"type": "number", "minimum": 1, "maximum": 60, "default": 15},
            "step_over_count": {"type": "integer", "minimum": 0, "maximum": 25, "default": 1},
        },
        required=["investigation_id"],
    ),
    _tool_spec(
        "sap_investigation_inspect_runtime",
        "Return captured call stack, masked variables, and runtime trace for an investigation.",
        {"investigation_id": {"type": "string"}},
        required=["investigation_id"],
    ),
    _tool_spec(
        "sap_investigation_cancel",
        "Cancel an investigation safely.",
        {"investigation_id": {"type": "string"}, "reason": {"type": "string", "default": "Cancelled via MCP"}},
        required=["investigation_id"],
    ),
    _tool_spec(
        "sap_investigation_cleanup",
        "Trigger explicit cleanup of breakpoints, listeners, and active sessions for an investigation.",
        {"investigation_id": {"type": "string"}},
        required=["investigation_id"],
    ),
    _tool_spec(
        "sap_investigation_generate_report",
        "Generate Markdown and JSON investigation report files with masked data and cleanup status (Etapa F).",
        {"investigation_id": {"type": "string"}, "output_dir": {"type": "string"}},
        required=["investigation_id"],
    ),
    # --- Local VS Code / SAP GUI Scripting tools (no web app or ADT HTTPS required) ---
    _tool_spec(
        "sap_gui_list_sessions",
        "List open local SAP GUI sessions with SID, client, user, transaction, and debugger detection (read-only).",
        {},
    ),
    _tool_spec(
        "sap_gui_select_session",
        "Select a specific open SAP GUI session for user CSILVA (DEV/QAD only; PRD permanently blocked).",
        {
            "session_key": {"type": "string"},
            "system_id": {"type": "string"},
            "client": {"type": "string"},
            "prefer_debugger": {"type": "boolean", "default": True},
        },
    ),
    _tool_spec(
        "sap_gui_debug_status",
        "Read current SAP GUI ABAP Debugger status: program, include, execution line, and status bar message.",
        {},
    ),
    _tool_spec(
        "sap_gui_debug_source",
        "Read visible ABAP source code lines from the active SAP GUI ABAP Debugger editor (read-only).",
        {"max_lines": {"type": "integer", "minimum": 1, "maximum": 300, "default": 80}},
    ),
    _tool_spec(
        "sap_gui_debug_stack",
        "Read the ABAP call stack from the active SAP GUI ABAP Debugger session (read-only).",
        {"max_rows": {"type": "integer", "minimum": 1, "maximum": 100, "default": 50}},
    ),
    _tool_spec(
        "sap_gui_debug_variables",
        "Read visible variables from the active SAP GUI ABAP Debugger session (read-only, masked).",
        {"max_rows": {"type": "integer", "minimum": 1, "maximum": 150, "default": 80}},
    ),
    _tool_spec(
        "sap_gui_debug_read_variable",
        "Read a specific variable or system field (e.g. REQUTEXT, SY-SUBRC) from the SAP GUI Debugger (read-only).",
        {"variable_name": {"type": "string"}},
        required=["variable_name"],
    ),
    _tool_spec(
        "sap_gui_debug_read_table",
        "Read rows from an open internal table grid in the SAP GUI Debugger (read-only, max 100 rows).",
        {
            "table_name": {"type": "string"},
            "max_rows": {"type": "integer", "minimum": 1, "maximum": 100, "default": 50},
        },
        required=["table_name"],
    ),
    _tool_spec(
        "sap_gui_debug_step_into",
        "Execute Step Into (F5) in the selected SAP GUI ABAP Debugger session after local human confirmation (DEV/QAD only).",
        {},
    ),
    _tool_spec(
        "sap_gui_debug_step_over",
        "Execute Step Over (F6) in the selected SAP GUI ABAP Debugger session after local human confirmation (DEV/QAD only).",
        {},
    ),
    _tool_spec(
        "sap_gui_debug_step_out",
        "Execute Step Out (F7) in the selected SAP GUI ABAP Debugger session after local human confirmation (DEV/QAD only).",
        {},
    ),
    _tool_spec(
        "sap_gui_debug_continue",
        "Execute Continue (F8) in the selected SAP GUI ABAP Debugger session after local human confirmation (DEV/QAD only).",
        {},
    ),
    _tool_spec(
        "sap_gui_debug_breakpoints",
        "Inspect visible session breakpoints in SAP GUI Debugger without modifying or deleting pre-existing breakpoints.",
        {},
    ),
    _tool_spec(
        "sap_gui_set_breakpoint",
        "Set or toggle a Session Breakpoint in SE38 (Display mode only) on DEV/QAD for CSILVA. Permanently blocked in PRD.",
        {
            "program_name": {"type": "string"},
            "line_number": {"type": "integer", "minimum": 1},
            "session_key": {"type": "string"},
        },
        required=["program_name", "line_number"],
    ),
    _tool_spec(
        "sap_gui_debug_finish",
        "Release local SAP GUI debugger interaction cleanly without closing the SAP GUI window or altering breakpoints.",
        {},
    ),
    _tool_spec(
        "sap_investigate_error",
        "Investigate a SAP error locally via RFC diagnostics + Finance profiles (read-only, no web app required).",
        {
            "problem_description": {"type": "string"},
            "message_class": {"type": "string"},
            "message_number": {"type": "string"},
            "abap_object": {"type": "string"},
            "object_type": {"type": "string", "enum": ["PROG", "FUNC", "CLAS", "INCL"], "default": "PROG"},
        },
        required=["problem_description"],
    ),
    _tool_spec(
        "sap_generate_diagnosis",
        "Generate a structured root-cause diagnosis report combining RFC evidence and current SAP GUI debugger context.",
        {
            "problem_description": {"type": "string"},
            "message_class": {"type": "string"},
            "message_number": {"type": "string"},
            "abap_object": {"type": "string"},
            "output_dir": {"type": "string"},
        },
        required=["problem_description"],
    ),
]


class SapDebugMcpServer:
    """Zero-dependency Model Context Protocol (MCP) server over stdio (JSON-RPC 2.0)."""

    def __init__(
        self,
        *,
        environment: SapEnvironment,
        security_guard: SapSecurityGuard,
        audit_logger: SapAuditLogger,
        rfc_client: SapRfcDiagnosticsClient,
        adt_client: SapAdtClient | None = None,
        debugger_client: SapDebuggerClient | None = None,
        investigation_store: InvestigationStore | None = None,
        approval_store: ApprovalStore | None = None,
        execution_gateway: SapDebugExecutionGateway | None = None,
        require_execution_gateway: bool = True,
        gui_debugger: SapGuiDebuggerAdapter | None = None,
    ) -> None:
        self.environment = environment
        self.guard = security_guard
        self.audit = audit_logger
        self.rfc = rfc_client
        self.adt = adt_client
        self.execution_gateway = execution_gateway
        self.require_execution_gateway = require_execution_gateway
        self.gui_debugger = gui_debugger or SapGuiDebuggerAdapter(
            allowed_user="CSILVA",
            audit_logger=audit_logger,
            preflight_runner=(
                (lambda: SapGuiScriptingPreflight(
                    environment=environment,
                    rfc_client=rfc_client,
                    audit_logger=audit_logger,
                    allowed_user="CSILVA",
                    allow_dynamic_enable=environment in (SapEnvironment.DEV, SapEnvironment.QAD),
                ).ensure_ready().to_dict())
                if environment in (SapEnvironment.DEV, SapEnvironment.QAD)
                else None
            ),
        )
        self.debugger = debugger_client or (
            SapDebuggerClient(adt_client, security_guard, audit_logger) if adt_client is not None else None
        )
        self.engine = SapDiagnosticEngine(rfc_client, adt_client)
        self.investigations = AutonomousInvestigationEngine(
            environment=environment,
            rfc_client=rfc_client,
            security_guard=security_guard,
            audit_logger=audit_logger,
            adt_client=adt_client,
            debugger_client=self.debugger,
            store=investigation_store,
            approval_store=approval_store,
        )
        self._tool_specs = {t["name"]: t for t in TOOL_DEFINITIONS}
        self._handlers: dict[str, Callable[[dict[str, Any]], dict[str, Any]]] = {
            "sap_get_system_info": self._h_get_system_info,
            "sap_check_adt_connection": self._h_check_adt_connection,
            "sap_check_debug_capabilities": self._h_check_debug_capabilities,
            "sap_read_abap_source": self._h_read_abap_source,
            "sap_search_abap_objects": self._h_search_abap_objects,
            "sap_get_error_message": self._h_get_error_message,
            "sap_read_application_log": self._h_read_application_log,
            "sap_read_short_dump": self._h_read_short_dump,
            "sap_get_background_job": self._h_get_background_job,
            "sap_set_breakpoint": self._h_set_breakpoint,
            "sap_list_breakpoints": self._h_list_breakpoints,
            "sap_remove_breakpoint": self._h_remove_breakpoint,
            "sap_list_debug_sessions": self._h_list_debug_sessions,
            "sap_attach_debug_session": self._h_attach_debug_session,
            "sap_debug_step_into": self._h_step_into,
            "sap_debug_step_over": self._h_step_over,
            "sap_debug_step_out": self._h_step_out,
            "sap_debug_continue": self._h_continue,
            "sap_debug_get_variables": self._h_get_variables,
            "sap_debug_get_internal_table": self._h_get_internal_table,
            "sap_debug_get_call_stack": self._h_get_call_stack,
            "sap_debug_detach": self._h_detach,
            "sap_analyze_error": self._h_analyze_error,
            "sap_generate_diagnostic_report": self._h_generate_report,
            "sap_investigation_create": self._h_inv_create,
            "sap_investigation_get_status": self._h_inv_get_status,
            "sap_investigation_collect_evidence": self._h_inv_collect_evidence,
            "sap_investigation_analyze_source": self._h_inv_analyze_source,
            "sap_investigation_build_hypotheses": self._h_inv_build_hypotheses,
            "sap_investigation_plan_debug": self._h_inv_plan_debug,
            "sap_investigation_get_approval_status": self._h_inv_approval_status,
            "sap_investigation_execute_debug": self._h_inv_execute_debug,
            "sap_investigation_inspect_runtime": self._h_inv_inspect_runtime,
            "sap_investigation_cancel": self._h_inv_cancel,
            "sap_investigation_cleanup": self._h_inv_cleanup,
            "sap_investigation_generate_report": self._h_inv_generate_report,
            "sap_gui_list_sessions": self._h_gui_list_sessions,
            "sap_gui_select_session": self._h_gui_select_session,
            "sap_gui_debug_status": self._h_gui_debug_status,
            "sap_gui_debug_source": self._h_gui_debug_source,
            "sap_gui_debug_stack": self._h_gui_debug_stack,
            "sap_gui_debug_variables": self._h_gui_debug_variables,
            "sap_gui_debug_read_variable": self._h_gui_debug_read_variable,
            "sap_gui_debug_read_table": self._h_gui_debug_read_table,
            "sap_gui_debug_step_into": self._h_gui_debug_step_into,
            "sap_gui_debug_step_over": self._h_gui_debug_step_over,
            "sap_gui_debug_step_out": self._h_gui_debug_step_out,
            "sap_gui_debug_continue": self._h_gui_debug_continue,
            "sap_gui_debug_breakpoints": self._h_gui_debug_breakpoints,
            "sap_gui_set_breakpoint": self._h_gui_set_breakpoint,
            "sap_gui_debug_finish": self._h_gui_debug_finish,
            "sap_investigate_error": self._h_analyze_error,
            "sap_generate_diagnosis": self._h_generate_report,
        }

    def list_tools(self) -> list[dict[str, Any]]:
        return list(TOOL_DEFINITIONS)

    def _validate_args(self, tool_name: str, args: dict[str, Any]) -> None:
        spec = self._tool_specs.get(tool_name)
        if not spec:
            raise ValueError(f"Unknown MCP tool: {tool_name}")
        schema = spec["inputSchema"]
        required = schema.get("required", [])
        for req_key in required:
            if req_key not in args or args[req_key] in (None, ""):
                raise ValueError(f"Missing required parameter '{req_key}' for tool '{tool_name}'.")
        allowed = set(schema.get("properties", {}).keys())
        unknown = set(args.keys()) - allowed
        if unknown:
            raise ValueError(f"Unknown parameter(s) {sorted(unknown)} for tool '{tool_name}'.")

    def call_tool(self, tool_name: str, arguments: dict[str, Any] | None = None) -> dict[str, Any]:
        args = dict(arguments or {})
        t0 = self.audit.start_timer()
        try:
            self._validate_args(tool_name, args)
            if self.require_execution_gateway and tool_name in GATEWAY_REQUIRED_TOOLS:
                if self.execution_gateway is None:
                    raise SapSecurityError(
                        f"Active debugging tool '{tool_name}' blocked (fail-closed): Execution Gateway is unavailable. "
                        "Direct fallback to debugger_client, RFC, or ADT is prohibited."
                    )
                if tool_name in DIRECT_DEBUG_BYPASS_TOOLS:
                    raise SapSecurityError(
                        f"Direct low-level debugging tool '{tool_name}' is blocked under mandatory Execution Gateway policy. "
                        "Use 'sap_investigation_execute_debug' with an approved plan."
                    )
            self.guard.assert_operation_allowed(tool_name, approved=bool(args.get("approved", False)))
            handler = self._handlers[tool_name]
            result = handler(args)
            sanitized = mask_sensitive_data(result)
            self.audit.record(
                environment=self.environment.value,
                client=self.adt.config.client if self.adt else "",
                user=self.adt.config.user if self.adt else "",
                tool_name=tool_name,
                abap_object=str(args.get("abap_object") or args.get("object_name") or args.get("object_uri") or ""),
                operation="mcp_tool_call",
                result=str(sanitized.get("status", "ok")),
                duration_ms=self.audit.elapsed_ms(t0),
                dry_run=self.guard.dry_run,
            )
            return sanitized
        except (SapSecurityError, ValueError) as exc:
            self.audit.record(
                environment=self.environment.value,
                client=self.adt.config.client if self.adt else "",
                user=self.adt.config.user if self.adt else "",
                tool_name=tool_name,
                abap_object=str(args.get("object_name") or args.get("object_uri") or ""),
                operation="mcp_tool_call",
                result="blocked" if isinstance(exc, SapSecurityError) else "invalid_params",
                duration_ms=self.audit.elapsed_ms(t0),
                error=str(exc),
                dry_run=self.guard.dry_run,
            )
            return mask_sensitive_data(
                {
                    "status": "blocked" if isinstance(exc, SapSecurityError) else "invalid_params",
                    "error": str(exc),
                }
            )
        except Exception as exc:
            self.audit.record(
                environment=self.environment.value,
                client=self.adt.config.client if self.adt else "",
                user=self.adt.config.user if self.adt else "",
                tool_name=tool_name,
                abap_object="",
                operation="mcp_tool_call",
                result="error",
                duration_ms=self.audit.elapsed_ms(t0),
                error=str(exc),
                dry_run=self.guard.dry_run,
            )
            return mask_sensitive_data({"status": "error", "error": str(exc)})

    def _require_debugger(self) -> SapDebuggerClient | None:
        return self.debugger

    def _h_get_system_info(self, args: dict[str, Any]) -> dict[str, Any]:
        return {"status": "ok", "system_info": self.rfc.get_system_info().to_dict()}

    def _h_check_adt_connection(self, args: dict[str, Any]) -> dict[str, Any]:
        if self.adt is None:
            return {"status": "unavailable", "error": "ADT client is not configured for this environment."}
        caps = self.adt.discover_capabilities()
        return {"status": "ok" if caps.adt_reachable else "unavailable", "capabilities": caps.to_dict()}

    def _h_check_debug_capabilities(self, args: dict[str, Any]) -> dict[str, Any]:
        auths = self.rfc.check_user_authorizations()
        caps_dict: dict[str, Any] = {"adt_reachable": False, "limitations": ["ADT client not configured."]}
        if self.adt is not None:
            caps = self.adt.discover_capabilities()
            caps.authorizations = auths
            caps_dict = caps.to_dict()
        return {
            "status": "ok" if caps_dict.get("adt_reachable") else "unavailable",
            "environment": self.environment.value,
            "policy_allows_active_debug": self.environment == SapEnvironment.DEV and not self.guard.dry_run,
            "capabilities": caps_dict,
            "authorizations": auths,
        }

    def _h_read_abap_source(self, args: dict[str, Any]) -> dict[str, Any]:
        data = self.rfc.read_abap_source(
            args["object_name"],
            object_type=args.get("object_type", "PROG"),
            method_name=args.get("method_name"),
        )
        return {"status": "ok" if data.get("found") else "not_found", **data}

    def _h_search_abap_objects(self, args: dict[str, Any]) -> dict[str, Any]:
        rows = self.rfc.search_abap_objects(
            args["pattern"],
            object_type=args.get("object_type"),
            limit=int(args.get("limit", 50)),
        )
        return {"status": "ok", "count": len(rows), "objects": rows}

    def _h_get_error_message(self, args: dict[str, Any]) -> dict[str, Any]:
        rows = self.rfc.get_error_message(
            args["message_class"],
            args["message_number"],
            language=args.get("language", "P"),
        )
        return {"status": "ok" if rows else "not_found", "messages": rows}

    def _h_read_application_log(self, args: dict[str, Any]) -> dict[str, Any]:
        rows = self.rfc.read_application_log(
            log_object=args.get("log_object", ""),
            subobject=args.get("subobject", ""),
            date_from=args.get("date_from", ""),
            user=args.get("user", ""),
            limit=int(args.get("limit", 25)),
        )
        return {"status": "ok", "count": len(rows), "logs": rows}

    def _h_read_short_dump(self, args: dict[str, Any]) -> dict[str, Any]:
        rows = self.rfc.read_short_dump(
            date_from=args.get("date_from", ""),
            user=args.get("user", ""),
            limit=int(args.get("limit", 20)),
        )
        return {"status": "ok", "count": len(rows), "dumps": rows}

    def _h_get_background_job(self, args: dict[str, Any]) -> dict[str, Any]:
        rows = self.rfc.get_background_job(
            jobname=args.get("jobname", ""),
            status=args.get("status", ""),
            date_from=args.get("date_from", ""),
            limit=int(args.get("limit", 25)),
        )
        return {"status": "ok", "count": len(rows), "jobs": rows}

    def _h_set_breakpoint(self, args: dict[str, Any]) -> dict[str, Any]:
        dbg = self._require_debugger()
        if dbg is None:
            return {"status": "unavailable", "error": "ADT debugger client is unavailable."}
        return dbg.set_breakpoint(
            args["object_uri"],
            int(args["line"]),
            kind=args.get("kind", "external"),
            target_user=args.get("target_user"),
            approved=bool(args.get("approved", False)),
        )

    def _h_list_breakpoints(self, args: dict[str, Any]) -> dict[str, Any]:
        dbg = self._require_debugger()
        if dbg is None:
            return {"status": "unavailable", "error": "ADT debugger client is unavailable."}
        return dbg.list_breakpoints()

    def _h_remove_breakpoint(self, args: dict[str, Any]) -> dict[str, Any]:
        dbg = self._require_debugger()
        if dbg is None:
            return {"status": "unavailable", "error": "ADT debugger client is unavailable."}
        return dbg.remove_breakpoint(args["breakpoint_id"], approved=bool(args.get("approved", False)))

    def _h_list_debug_sessions(self, args: dict[str, Any]) -> dict[str, Any]:
        dbg = self._require_debugger()
        if dbg is None:
            return {"status": "unavailable", "error": "ADT debugger client is unavailable."}
        return dbg.list_debug_sessions(
            target_user=args.get("target_user"),
            timeout_seconds=float(args.get("timeout_seconds", 5.0)),
        )

    def _h_attach_debug_session(self, args: dict[str, Any]) -> dict[str, Any]:
        dbg = self._require_debugger()
        if dbg is None:
            return {"status": "unavailable", "error": "ADT debugger client is unavailable."}
        return dbg.attach_debug_session(
            args["debuggee_id"],
            target_user=args.get("target_user"),
            approved=bool(args.get("approved", False)),
        )

    def _h_step_into(self, args: dict[str, Any]) -> dict[str, Any]:
        dbg = self._require_debugger()
        if dbg is None:
            return {"status": "unavailable", "error": "ADT debugger client is unavailable."}
        return dbg.step_into(approved=bool(args.get("approved", False)))

    def _h_step_over(self, args: dict[str, Any]) -> dict[str, Any]:
        dbg = self._require_debugger()
        if dbg is None:
            return {"status": "unavailable", "error": "ADT debugger client is unavailable."}
        return dbg.step_over(approved=bool(args.get("approved", False)))

    def _h_step_out(self, args: dict[str, Any]) -> dict[str, Any]:
        dbg = self._require_debugger()
        if dbg is None:
            return {"status": "unavailable", "error": "ADT debugger client is unavailable."}
        return dbg.step_out(approved=bool(args.get("approved", False)))

    def _h_continue(self, args: dict[str, Any]) -> dict[str, Any]:
        dbg = self._require_debugger()
        if dbg is None:
            return {"status": "unavailable", "error": "ADT debugger client is unavailable."}
        return dbg.continue_execution(approved=bool(args.get("approved", False)))

    def _h_get_variables(self, args: dict[str, Any]) -> dict[str, Any]:
        dbg = self._require_debugger()
        if dbg is None:
            return {"status": "unavailable", "error": "ADT debugger client is unavailable."}
        return dbg.get_variables(
            args["variable_names"],
            include_system_vars=bool(args.get("include_system_vars", False)),
            approved=bool(args.get("approved", False)),
        )

    def _h_get_internal_table(self, args: dict[str, Any]) -> dict[str, Any]:
        dbg = self._require_debugger()
        if dbg is None:
            return {"status": "unavailable", "error": "ADT debugger client is unavailable."}
        return dbg.get_internal_table(
            args["table_name"],
            offset=int(args.get("offset", 0)),
            max_rows=int(args.get("max_rows", 50)),
            approved=bool(args.get("approved", False)),
        )

    def _h_get_call_stack(self, args: dict[str, Any]) -> dict[str, Any]:
        dbg = self._require_debugger()
        if dbg is None:
            return {"status": "unavailable", "error": "ADT debugger client is unavailable."}
        return dbg.get_call_stack(approved=bool(args.get("approved", False)))

    def _h_detach(self, args: dict[str, Any]) -> dict[str, Any]:
        dbg = self._require_debugger()
        if dbg is None:
            return {"status": "unavailable", "error": "ADT debugger client is unavailable."}
        return dbg.detach(
            cleanup_breakpoints=bool(args.get("cleanup_breakpoints", True)),
            approved=bool(args.get("approved", False)),
        )

    def _h_analyze_error(self, args: dict[str, Any]) -> dict[str, Any]:
        report = self.engine.analyze_error(
            problem_description=args["problem_description"],
            message_class=args.get("message_class"),
            message_number=args.get("message_number"),
            abap_object=args.get("abap_object"),
            object_type=args.get("object_type", "PROG"),
            method_name=args.get("method_name"),
            log_object=args.get("log_object"),
            jobname=args.get("jobname"),
            sap_process=args.get("sap_process", ""),
            dry_run=self.guard.dry_run,
        )
        return {"status": "ok", "report": report.to_dict()}

    def _h_generate_report(self, args: dict[str, Any]) -> dict[str, Any]:
        report = self.engine.analyze_error(
            problem_description=args["problem_description"],
            message_class=args.get("message_class"),
            message_number=args.get("message_number"),
            abap_object=args.get("abap_object"),
            object_type=args.get("object_type", "PROG"),
            dry_run=self.guard.dry_run,
        )
        out_dir = Path(args.get("output_dir") or (Path(__file__).resolve().parent.parent / "output" / "sap_debug_reports"))
        files = self.engine.save_report(report, out_dir, stem=args.get("stem", "sap_diagnostic_report"))
        return {"status": "ok", "files": files, "report": report.to_dict()}

    # --- Phase 3: Investigation Handlers ---

    def _h_inv_create(self, args: dict[str, Any]) -> dict[str, Any]:
        rec = self.investigations.create_investigation(
            problem_description=args["problem_description"],
            client=args.get("client", self.adt.config.client if self.adt else "100"),
            user=self.adt.config.user if self.adt else "",
            message_class=args.get("message_class"),
            message_number=args.get("message_number"),
        )
        return {"status": "ok", "investigation": rec.to_dict()}

    def _h_inv_get_status(self, args: dict[str, Any]) -> dict[str, Any]:
        return {"status": "ok", **self.investigations.get_status(args["investigation_id"])}

    def _h_inv_collect_evidence(self, args: dict[str, Any]) -> dict[str, Any]:
        rec = self.investigations.collect_evidence(
            args["investigation_id"],
            log_object=args.get("log_object"),
            jobname=args.get("jobname"),
            include_dumps=bool(args.get("include_dumps", False)),
        )
        return {"status": "ok", "investigation": rec.to_dict()}

    def _h_inv_analyze_source(self, args: dict[str, Any]) -> dict[str, Any]:
        rec = self.investigations.analyze_source(
            args["investigation_id"],
            abap_object=args["abap_object"],
            object_type=args.get("object_type", "PROG"),
            method_name=args.get("method_name"),
        )
        return {"status": "ok", "investigation": rec.to_dict()}

    def _h_inv_build_hypotheses(self, args: dict[str, Any]) -> dict[str, Any]:
        rec = self.investigations.build_hypotheses(args["investigation_id"])
        return {"status": "ok", "hypotheses": rec.hypotheses, "state": rec.state}

    def _h_inv_plan_debug(self, args: dict[str, Any]) -> dict[str, Any]:
        rec = self.investigations.plan_debug(
            args["investigation_id"],
            target_uri=args.get("target_uri"),
            interactive_mode=bool(args.get("interactive_mode", False)),
            variables_to_inspect=args.get("variables_to_inspect"),
            internal_tables=args.get("internal_tables"),
        )
        return {"status": "ok", "debug_plan": rec.debug_plan, "state": rec.state}

    def _h_inv_approval_status(self, args: dict[str, Any]) -> dict[str, Any]:
        return {"status": "ok", **self.investigations.get_approval_status(args["investigation_id"])}

    def _h_inv_execute_debug(self, args: dict[str, Any]) -> dict[str, Any]:
        inv_id = args["investigation_id"]
        timeout_seconds = float(args.get("timeout_seconds", 15.0))
        step_over_count = int(args.get("step_over_count", 1))
        if self.require_execution_gateway and self.execution_gateway is None:
            raise SapSecurityError(
                "Execution Gateway is required and unavailable (fail-closed). No fallback to debugger_client."
            )
        if self.execution_gateway is not None:
            rec = self.investigations.store.load(inv_id)
            if not self.adt:
                raise SapSecurityError("ADT client is required for Execution Gateway debugging.")
            apr = self.investigations.approvals.load(inv_id)
            if apr is None:
                raise SapSecurityError(f"No external human approval found for investigation {inv_id}.")
            gw_result = self.execution_gateway.execute_approved_debug_plan(
                investigation_id=rec.investigation_id,
                environment=rec.system,
                client=rec.client,
                authenticated_user=self.adt.config.user,
                request_user=rec.user,
                debug_plan=rec.debug_plan or {},
                approval_id=apr.approval_id,
                approval_signature=apr.signature,
                adt_client=self.adt,
                step_over_count=step_over_count,
                timeout_seconds=timeout_seconds,
            )
            return {
                "status": "ok",
                "gateway": True,
                "state": rec.state,
                "result": mask_sensitive_data(gw_result),
            }
        rec = self.investigations.execute_debug(
            inv_id,
            timeout_seconds=timeout_seconds,
            step_over_count=step_over_count,
        )
        return {"status": "ok", "state": rec.state, "diagnosis": rec.diagnosis, "cleanup_status": rec.cleanup_status}

    def _h_inv_inspect_runtime(self, args: dict[str, Any]) -> dict[str, Any]:
        return {"status": "ok", **self.investigations.inspect_runtime(args["investigation_id"])}

    def _h_inv_cancel(self, args: dict[str, Any]) -> dict[str, Any]:
        rec = self.investigations.cancel(args["investigation_id"], reason=args.get("reason", "Cancelled via MCP"))
        return {"status": "ok", "investigation_id": rec.investigation_id, "state": rec.state}

    def _h_inv_cleanup(self, args: dict[str, Any]) -> dict[str, Any]:
        rec = self.investigations.cleanup(args["investigation_id"])
        return {"status": "ok", "state": rec.state, "cleanup_status": rec.cleanup_status}

    def _h_inv_generate_report(self, args: dict[str, Any]) -> dict[str, Any]:
        return self.investigations.generate_report(args["investigation_id"], output_dir=args.get("output_dir"))

    # --- Local SAP GUI Scripting Debugger Handlers ---

    def _h_gui_list_sessions(self, args: dict[str, Any]) -> dict[str, Any]:
        return self.gui_debugger.list_sessions()

    def _h_gui_select_session(self, args: dict[str, Any]) -> dict[str, Any]:
        return self.gui_debugger.select_session(
            session_key=args.get("session_key"),
            system_id=args.get("system_id"),
            client=args.get("client"),
            prefer_debugger=bool(args.get("prefer_debugger", True)),
        )

    def _h_gui_debug_status(self, args: dict[str, Any]) -> dict[str, Any]:
        return self.gui_debugger.get_debug_status()

    def _h_gui_debug_source(self, args: dict[str, Any]) -> dict[str, Any]:
        return self.gui_debugger.get_visible_source(max_lines=int(args.get("max_lines", 80)))

    def _h_gui_debug_stack(self, args: dict[str, Any]) -> dict[str, Any]:
        return self.gui_debugger.get_call_stack(max_rows=int(args.get("max_rows", 50)))

    def _h_gui_debug_variables(self, args: dict[str, Any]) -> dict[str, Any]:
        return self.gui_debugger.get_variables(max_rows=int(args.get("max_rows", 80)))

    def _h_gui_debug_read_variable(self, args: dict[str, Any]) -> dict[str, Any]:
        return self.gui_debugger.read_variable(args["variable_name"])

    def _h_gui_debug_read_table(self, args: dict[str, Any]) -> dict[str, Any]:
        return self.gui_debugger.read_internal_table(args["table_name"], max_rows=int(args.get("max_rows", 50)))

    def _h_gui_debug_step_into(self, args: dict[str, Any]) -> dict[str, Any]:
        return self.gui_debugger.step_into()

    def _h_gui_debug_step_over(self, args: dict[str, Any]) -> dict[str, Any]:
        return self.gui_debugger.step_over()

    def _h_gui_debug_step_out(self, args: dict[str, Any]) -> dict[str, Any]:
        return self.gui_debugger.step_out()

    def _h_gui_debug_continue(self, args: dict[str, Any]) -> dict[str, Any]:
        return self.gui_debugger.continue_execution()

    def _h_gui_debug_breakpoints(self, args: dict[str, Any]) -> dict[str, Any]:
        return self.gui_debugger.list_session_breakpoints()

    def _h_gui_set_breakpoint(self, args: dict[str, Any]) -> dict[str, Any]:
        return self.gui_debugger.set_session_breakpoint(
            program_name=args["program_name"],
            line_number=int(args["line_number"]),
            session_key=args.get("session_key"),
        )

    def _h_gui_debug_finish(self, args: dict[str, Any]) -> dict[str, Any]:
        return self.gui_debugger.finish_session()

    # --- JSON-RPC 2.0 stdio transport ---

    def handle_jsonrpc_message(self, payload: dict[str, Any]) -> dict[str, Any] | None:
        method = payload.get("method", "")
        req_id = payload.get("id")
        params = payload.get("params") or {}

        if method == "notifications/initialized":
            return None

        if method == "initialize":
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {
                    "protocolVersion": MCP_PROTOCOL_VERSION,
                    "capabilities": {"tools": {}},
                    "serverInfo": {"name": "sap-debug-mcp", "version": __version__},
                },
            }

        if method == "ping":
            return {"jsonrpc": "2.0", "id": req_id, "result": {}}

        if method == "tools/list":
            return {"jsonrpc": "2.0", "id": req_id, "result": {"tools": self.list_tools()}}

        if method == "tools/call":
            name = str(params.get("name", ""))
            arguments = params.get("arguments") or {}
            res = self.call_tool(name, arguments)
            is_error = res.get("status") in ("error", "blocked", "invalid_params")
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {
                    "content": [{"type": "text", "text": json.dumps(res, ensure_ascii=False)}],
                    "isError": is_error,
                },
            }

        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "error": {"code": -32601, "message": f"Method not found: {method}"},
        }

    def serve_stdio(self, stdin: TextIO | None = None, stdout: TextIO | None = None) -> None:
        in_stream = stdin or sys.stdin
        out_stream = stdout or sys.stdout
        for raw_line in in_stream:
            line = raw_line.strip()
            if not line:
                continue
            try:
                msg = json.loads(line)
            except json.JSONDecodeError as exc:
                err = {"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": f"Parse error: {exc}"}}
                out_stream.write(json.dumps(err) + "\n")
                out_stream.flush()
                continue
            response = self.handle_jsonrpc_message(msg)
            if response is not None:
                out_stream.write(json.dumps(response, ensure_ascii=False) + "\n")
                out_stream.flush()
