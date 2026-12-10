from __future__ import annotations

import re
from dataclasses import dataclass, field
from enum import Enum
from typing import Any

from .models import SapEnvironment


class SapSecurityError(PermissionError):
    """Raised when a SAP operation violates security policy."""


class OperationCategory(str, Enum):
    READ_ONLY = "read_only"
    DEBUG_BREAKPOINT = "debug_breakpoint"
    DEBUG_SESSION = "debug_session"
    DEBUG_EXECUTION = "debug_execution"
    DEBUG_INSPECT = "debug_inspect"
    TRACE_CONTROL = "trace_control"
    FORBIDDEN_MUTATION = "forbidden_mutation"


# Explicit allow-list of operations classified by risk category (deny-by-default).
OPERATION_REGISTRY: dict[str, OperationCategory] = {
    # Read-only queries
    "sap_get_system_info": OperationCategory.READ_ONLY,
    "sap_check_adt_connection": OperationCategory.READ_ONLY,
    "sap_check_debug_capabilities": OperationCategory.READ_ONLY,
    "sap_read_abap_source": OperationCategory.READ_ONLY,
    "sap_search_abap_objects": OperationCategory.READ_ONLY,
    "sap_get_error_message": OperationCategory.READ_ONLY,
    "sap_read_application_log": OperationCategory.READ_ONLY,
    "sap_read_short_dump": OperationCategory.READ_ONLY,
    "sap_get_background_job": OperationCategory.READ_ONLY,
    "sap_analyze_error": OperationCategory.READ_ONLY,
    "sap_generate_diagnostic_report": OperationCategory.READ_ONLY,
    "sap_list_breakpoints": OperationCategory.READ_ONLY,
    "sap_list_debug_sessions": OperationCategory.READ_ONLY,
    # Debugger state-affecting operations (NEVER treated as pure read-only)
    "sap_set_breakpoint": OperationCategory.DEBUG_BREAKPOINT,
    "sap_remove_breakpoint": OperationCategory.DEBUG_BREAKPOINT,
    "sap_attach_debug_session": OperationCategory.DEBUG_SESSION,
    "sap_debug_detach": OperationCategory.DEBUG_SESSION,
    "sap_stop_debug_listener": OperationCategory.DEBUG_SESSION,
    "sap_debug_step_into": OperationCategory.DEBUG_EXECUTION,
    "sap_debug_step_over": OperationCategory.DEBUG_EXECUTION,
    "sap_debug_step_out": OperationCategory.DEBUG_EXECUTION,
    "sap_debug_continue": OperationCategory.DEBUG_EXECUTION,
    # Inspection within an attached debug session (still blocked in PRD)
    "sap_debug_get_variables": OperationCategory.DEBUG_INSPECT,
    "sap_debug_get_internal_table": OperationCategory.DEBUG_INSPECT,
    "sap_debug_get_call_stack": OperationCategory.DEBUG_INSPECT,
    "sap_debug_set_stack_position": OperationCategory.DEBUG_INSPECT,
    "sap_debug_get_subcomponents": OperationCategory.DEBUG_INSPECT,
    "sap_set_watchpoint": OperationCategory.DEBUG_BREAKPOINT,
    # Phase 3: High-level Autonomous Investigation MCP tools
    "sap_investigation_create": OperationCategory.READ_ONLY,
    "sap_investigation_get_status": OperationCategory.READ_ONLY,
    "sap_investigation_collect_evidence": OperationCategory.READ_ONLY,
    "sap_investigation_analyze_source": OperationCategory.READ_ONLY,
    "sap_investigation_build_hypotheses": OperationCategory.READ_ONLY,
    "sap_investigation_plan_debug": OperationCategory.READ_ONLY,
    "sap_investigation_get_approval_status": OperationCategory.READ_ONLY,
    # Local VS Code / SAP GUI Scripting tools (personal mode CSILVA)
    "sap_gui_list_sessions": OperationCategory.READ_ONLY,
    "sap_gui_select_session": OperationCategory.READ_ONLY,
    "sap_gui_debug_status": OperationCategory.READ_ONLY,
    "sap_gui_debug_source": OperationCategory.READ_ONLY,
    "sap_gui_debug_stack": OperationCategory.READ_ONLY,
    "sap_gui_debug_variables": OperationCategory.READ_ONLY,
    "sap_gui_debug_read_variable": OperationCategory.READ_ONLY,
    "sap_gui_debug_read_table": OperationCategory.READ_ONLY,
    "sap_gui_debug_breakpoints": OperationCategory.READ_ONLY,
    "sap_gui_set_breakpoint": OperationCategory.READ_ONLY,
    "sap_gui_debug_finish": OperationCategory.READ_ONLY,
    "sap_gui_debug_step_into": OperationCategory.READ_ONLY,
    "sap_gui_debug_step_over": OperationCategory.READ_ONLY,
    "sap_gui_debug_step_out": OperationCategory.READ_ONLY,
    "sap_gui_debug_continue": OperationCategory.READ_ONLY,
    "sap_investigate_error": OperationCategory.READ_ONLY,
    "sap_generate_diagnosis": OperationCategory.READ_ONLY,
    "sap_investigation_execute_debug": OperationCategory.DEBUG_EXECUTION,
    "sap_investigation_inspect_runtime": OperationCategory.READ_ONLY,
    "sap_investigation_cancel": OperationCategory.READ_ONLY,
    "sap_investigation_cleanup": OperationCategory.DEBUG_SESSION,
    "sap_investigation_generate_report": OperationCategory.READ_ONLY,
}

# Explicit deny markers for mutations, variable modification, commits, transports, auth changes.
FORBIDDEN_OPERATIONS = frozenset({
    "change_variable",
    "modify_variable",
    "set_variable",
    "edit_abap_source",
    "write_abap_source",
    "activate_abap_object",
    "commit_work",
    "bapi_transaction_commit",
    "create_transport",
    "modify_table",
    "change_authorization",
    "modify_sicf",
    "post_fi_document",
})

_SENSITIVE_KEY_PATTERNS = (
    "PASS",
    "PWD",
    "SECRET",
    "TOKEN",
    "API_KEY",
    "APIKEY",
    "CREDENTIAL",
    "IBAN",
    "BANK",
    "SALARY",
    "SALARIO",
    "NIF",
    "CPF",
    "CNPJ",
    "SSN",
    "CARD",
)

_SENSITIVE_EXACT_KEYS = frozenset({"AUTHORIZATION", "AUTH", "AUTH_HEADER"})

_BASIC_AUTH_RE = re.compile(r"(Basic\s+)[A-Za-z0-9+/=]+", re.IGNORECASE)
_BEARER_AUTH_RE = re.compile(r"(Bearer\s+)[A-Za-z0-9._\-+/=]+", re.IGNORECASE)
_IBAN_RE = re.compile(r"\b[A-Z]{2}\d{2}[A-Z0-9]{11,30}\b")
_PWD_ASSIGN_RE = re.compile(r"(passwd|password|token|secret)\s*[:=]\s*['\"]?([^\s,'\"};]+)['\"]?", re.IGNORECASE)


def mask_sensitive_text(text: str) -> str:
    """Mask credentials, auth headers, and sensitive identifiers in text."""
    if not text:
        return text
    masked = _BASIC_AUTH_RE.sub(r"\1***REDACTED***", text)
    masked = _BEARER_AUTH_RE.sub(r"\1***REDACTED***", masked)
    masked = _PWD_ASSIGN_RE.sub(r"\1=***REDACTED***", masked)
    masked = _IBAN_RE.sub(lambda m: f"{m.group(0)[:4]}***{m.group(0)[-4:]}", masked)
    return masked


def mask_sensitive_data(obj: Any) -> Any:
    """Recursively mask sensitive keys and patterns in dicts, lists, and strings."""
    if isinstance(obj, str):
        return mask_sensitive_text(obj)
    if isinstance(obj, dict):
        sanitized: dict[str, Any] = {}
        for key, value in obj.items():
            key_upper = str(key).upper()
            if key_upper in _SENSITIVE_EXACT_KEYS or any(marker in key_upper for marker in _SENSITIVE_KEY_PATTERNS):
                sanitized[key] = "***REDACTED***"
            else:
                sanitized[key] = mask_sensitive_data(value)
        return sanitized
    if isinstance(obj, list):
        return [mask_sensitive_data(item) for item in obj]
    if isinstance(obj, tuple):
        return tuple(mask_sensitive_data(item) for item in obj)
    return obj


@dataclass
class SapSecurityGuard:
    """Deny-by-default security guard for SAP ADT, RFC, and Debugger operations.

    Policy summary:
    - PRD: Active debugging and traces are ALWAYS blocked by default. Only whitelisted
      read-only operations are allowed.
    - QAD: Read-only operations allowed; active debugging requires explicit approval.
    - DEV: Read-only and authorized debugging allowed within configured step/timeout limits.
    - dry_run: Blocks breakpoints, session attach/step/continue, and any state-affecting call.
    - Variable value modification and code/config/table mutations are ALWAYS blocked.
    """

    environment: SapEnvironment
    dry_run: bool = False
    qad_debug_approved: bool = False
    approval_reference: str = ""
    max_debug_steps: int = 25
    max_table_rows: int = 100
    max_session_duration_seconds: float = 120.0
    allowed_debug_users: set[str] = field(default_factory=set)
    strict_prd_read_only: bool = True

    def classify_operation(self, operation: str) -> OperationCategory:
        op_lower = str(operation or "").strip().lower()
        if not op_lower:
            raise SapSecurityError("Empty operation name blocked by deny-by-default policy.")
        if op_lower in FORBIDDEN_OPERATIONS:
            return OperationCategory.FORBIDDEN_MUTATION
        if op_lower in OPERATION_REGISTRY:
            return OPERATION_REGISTRY[op_lower]
        raise SapSecurityError(f"Unclassified operation blocked by deny-by-default policy: {operation}")

    def assert_operation_allowed(
        self,
        operation: str,
        *,
        approved: bool = False,
        target_user: str | None = None,
        current_user: str | None = None,
    ) -> OperationCategory:
        category = self.classify_operation(operation)

        if category == OperationCategory.FORBIDDEN_MUTATION:
            raise SapSecurityError(f"Forbidden mutation operation blocked: {operation}")

        # Dry-run blocks every non-read-only operation
        if self.dry_run and category != OperationCategory.READ_ONLY:
            raise SapSecurityError(
                f"Operation '{operation}' blocked in --dry-run mode (category={category.value})."
            )

        # PRD blocks all active debugging and trace control
        if self.environment == SapEnvironment.PRD and category != OperationCategory.READ_ONLY:
            raise SapSecurityError(
                f"Active debugging/state operation '{operation}' is strictly blocked in PRD."
            )

        # CUA is treated as read-only for debugger purposes
        if self.environment == SapEnvironment.CUA and category != OperationCategory.READ_ONLY:
            raise SapSecurityError(
                f"Active debugging operation '{operation}' is not permitted in CUA."
            )

        # QAD requires explicit approval for debugging
        if self.environment == SapEnvironment.QAD and category != OperationCategory.READ_ONLY:
            if not (self.qad_debug_approved or approved):
                raise SapSecurityError(
                    f"Operation '{operation}' in QAD requires explicit user approval."
                )

        # Prevent interrupting other users' sessions unless explicitly authorized
        if category in (OperationCategory.DEBUG_SESSION, OperationCategory.DEBUG_EXECUTION, OperationCategory.DEBUG_BREAKPOINT):
            if target_user and current_user:
                t_user = target_user.strip().upper()
                c_user = current_user.strip().upper()
                allowed = {u.strip().upper() for u in self.allowed_debug_users} | {c_user}
                if t_user and t_user not in allowed:
                    raise SapSecurityError(
                        f"Debugging session/breakpoint for another user '{t_user}' is blocked "
                        f"(authorized users: {sorted(allowed)})."
                    )

        return category

    def assert_step_budget(self, steps_executed: int) -> None:
        if steps_executed >= self.max_debug_steps:
            raise SapSecurityError(
                f"Maximum debug step budget ({self.max_debug_steps}) reached. "
                "Execution halted to prevent uncontrolled continuation."
            )

    def assert_breakpoint_owned(self, breakpoint_id: str, owned_ids: set[str]) -> None:
        if not breakpoint_id or breakpoint_id not in owned_ids:
            raise SapSecurityError(
                f"Refusing to remove breakpoint '{breakpoint_id}' not created by this tool."
            )

    def assert_session_duration_within_limit(self, elapsed_seconds: float) -> None:
        if elapsed_seconds > self.max_session_duration_seconds:
            raise SapSecurityError(
                f"Maximum debug session duration ({self.max_session_duration_seconds}s) exceeded. "
                "Session must be detached safely."
            )

    def assert_http_method_allowed(self, method: str, path: str) -> None:
        """Prevent accidental writes to ABAP source, transports, or customizing over ADT."""
        m = method.strip().upper()
        p = path.strip().lower().rstrip("/")

        # Block broad DELETE on /sap/bc/adt/debugger/breakpoints without a specific breakpoint ID
        if m == "DELETE" and p == "/sap/bc/adt/debugger/breakpoints":
            raise SapSecurityError(
                "Broad DELETE on /sap/bc/adt/debugger/breakpoints without specific breakpoint ID is forbidden."
            )

        if m in ("PUT", "DELETE", "POST", "PATCH"):
            # Block source code editing, activation, transport creation, variable modification
            blocked_prefixes = (
                "/sap/bc/adt/programs/",
                "/sap/bc/adt/oo/classes/",
                "/sap/bc/adt/functions/",
                "/sap/bc/adt/cts/transportrequests",
                "/sap/bc/adt/activation",
                "/sap/bc/adt/ddic/",
                "/sap/bc/adt/debugger/variables",  # variable modification blocked
            )
            for prefix in blocked_prefixes:
                if p.startswith(prefix) and not (m == "POST" and p.startswith("/sap/bc/adt/debugger/variables") and "value=" not in p):
                    if p.startswith("/sap/bc/adt/debugger/variables") and m == "PUT":
                        raise SapSecurityError(f"Variable modification over ADT is forbidden: {m} {path}")
                    if not p.startswith("/sap/bc/adt/debugger/"):
                        raise SapSecurityError(f"Mutating ADT request blocked by security guard: {m} {path}")

            if self.environment == SapEnvironment.PRD:
                raise SapSecurityError(f"Non-GET ADT request blocked in PRD: {m} {path}")
            if self.dry_run:
                raise SapSecurityError(f"Non-GET ADT request blocked in --dry-run mode: {m} {path}")
