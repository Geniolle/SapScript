"""SAP ABAP Debugger & Diagnostics infrastructure integrated with MCP and AI agents.

This package extends the existing SapScript project without modifying or breaking
existing RFC, SAP GUI, or web cockpit functionality.
"""

from __future__ import annotations

__version__ = "0.1.0"

from .adt_client import AdtHttpError, SapAdtClient
from .audit import SapAuditLogger
from .models import (
    AdtCapabilities,
    AdtEndpointConfig,
    AuditEntry,
    Breakpoint,
    DebugSession,
    DiagnosticFinding,
    DiagnosticReport,
    SapEnvironment,
    StackFrame,
    SystemInfo,
    VariableInfo,
)
from .security import (
    OperationCategory,
    SapSecurityError,
    SapSecurityGuard,
    mask_sensitive_data,
)

__all__ = [
    "__version__",
    "AdtCapabilities",
    "AdtEndpointConfig",
    "AdtHttpError",
    "AuditEntry",
    "Breakpoint",
    "DebugSession",
    "DiagnosticFinding",
    "DiagnosticReport",
    "OperationCategory",
    "SapAdtClient",
    "SapAuditLogger",
    "SapEnvironment",
    "SapSecurityError",
    "SapSecurityGuard",
    "StackFrame",
    "SystemInfo",
    "VariableInfo",
    "mask_sensitive_data",
]
