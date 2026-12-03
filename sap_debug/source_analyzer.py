from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any


_NON_EXECUTABLE_PREFIXES = (
    "*",
    '"',
    "DATA",
    "TYPES",
    "CONSTANTS",
    "FIELD-SYMBOLS",
    "STATICS",
    "TABLES",
    "PARAMETERS",
    "SELECT-OPTIONS",
    "CLASS-DATA",
    "CLASS",
    "ENDCLASS",
    "METHODS",
    "METHOD",
    "PUBLIC",
    "PRIVATE",
    "PROTECTED",
    "REPORT",
    "INCLUDE",
    "ENDFUNCTION",
    "ENDMETHOD",
    "ENDFORM",
    "ENDIF",
    "ENDLOOP",
    "ENDCASE",
    "ENDSELECT",
    "ENDTRY",
    "ELSE",
)

_MESSAGE_SHORT_RE = re.compile(r"\bMESSAGE\s+([EAWISX])(\d{3})\s*\(\s*([A-Z0-9_/]+)\s*\)", re.IGNORECASE)
_MESSAGE_ID_RE = re.compile(r"\bMESSAGE\b.*\bID\b\s+['\"]?([A-Z0-9_/]+)['\"]?.*\bNUMBER\b\s+['\"]?(\d{3})['\"]?", re.IGNORECASE)
_CALL_FUNC_RE = re.compile(r"\bCALL\s+FUNCTION\s+'([^']+)'", re.IGNORECASE)
_CALL_METHOD_RE = re.compile(r"([A-Z0-9_/]+)(?:=>|->)([A-Z0-9_~]+)\s*\(", re.IGNORECASE)


@dataclass
class SourceAnalysisResult:
    object_name: str
    line_count: int
    message_matches: list[dict[str, Any]] = field(default_factory=list)
    conditional_guards: list[dict[str, Any]] = field(default_factory=list)
    branch_conditions: list[dict[str, Any]] = field(default_factory=list)
    called_functions: list[dict[str, Any]] = field(default_factory=list)
    called_methods: list[dict[str, Any]] = field(default_factory=list)
    suggested_breakpoints: list[int] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "object_name": self.object_name,
            "line_count": self.line_count,
            "message_matches": self.message_matches,
            "conditional_guards": self.conditional_guards,
            "branch_conditions": self.branch_conditions,
            "called_functions": self.called_functions,
            "called_methods": self.called_methods,
            "suggested_breakpoints": self.suggested_breakpoints,
        }


class SapSourceAnalyzer:
    """Static ABAP source analyzer to pinpoint error origins and executable breakpoint lines."""

    @staticmethod
    def is_executable_line(line: str) -> bool:
        stripped = line.strip()
        if not stripped or stripped.startswith("*") or stripped.startswith('"'):
            return False
        upper = stripped.upper()
        for prefix in _NON_EXECUTABLE_PREFIXES:
            if upper == prefix or upper.startswith(f"{prefix} ") or upper.startswith(f"{prefix}:") or upper.startswith(f"{prefix}."):
                return False
        return True

    def analyze(
        self,
        object_name: str,
        lines: list[str],
        *,
        target_message_class: str | None = None,
        target_message_number: str | None = None,
    ) -> SourceAnalysisResult:
        result = SourceAnalysisResult(object_name=object_name, line_count=len(lines))
        cls_filter = target_message_class.strip().upper() if target_message_class else None
        num_filter = str(target_message_number).strip().zfill(3) if target_message_number else None
        suggested: list[int] = []

        for idx, raw_line in enumerate(lines, start=1):
            stripped = raw_line.strip()
            if not stripped or stripped.startswith("*") or stripped.startswith('"'):
                continue

            # 1. Message statements
            m_short = _MESSAGE_SHORT_RE.search(stripped)
            m_long = _MESSAGE_ID_RE.search(stripped) if not m_short else None
            if m_short:
                m_type, m_num, m_cls = m_short.group(1).upper(), m_short.group(2).zfill(3), m_short.group(3).upper()
                is_target = (not cls_filter or m_cls == cls_filter) and (not num_filter or m_num == num_filter)
                result.message_matches.append(
                    {"line": idx, "type": m_type, "message_class": m_cls, "message_number": m_num, "matches_target": is_target, "code": stripped}
                )
                if is_target:
                    suggested.append(idx)
            elif m_long:
                m_cls, m_num = m_long.group(1).upper(), m_long.group(2).zfill(3)
                is_target = (not cls_filter or m_cls == cls_filter) and (not num_filter or m_num == num_filter)
                result.message_matches.append(
                    {"line": idx, "type": "?", "message_class": m_cls, "message_number": m_num, "matches_target": is_target, "code": stripped}
                )
                if is_target:
                    suggested.append(idx)

            # 2. CHECK / SY-SUBRC / RAISE guards and IF / ELSEIF / CASE / WHEN branches
            upper = stripped.upper()
            if upper.startswith("CHECK ") or "SY-SUBRC" in upper or upper.startswith("RAISE "):
                result.conditional_guards.append({"line": idx, "code": stripped})
            if upper.startswith("IF ") or upper.startswith("ELSEIF ") or upper.startswith("CASE ") or upper.startswith("WHEN "):
                result.branch_conditions.append({"line": idx, "keyword": upper.split()[0], "code": stripped})

            # 3. Function and method calls
            m_call = _CALL_FUNC_RE.search(stripped)
            if m_call:
                result.called_functions.append({"line": idx, "function": m_call.group(1).upper(), "code": stripped})
            m_meth = _CALL_METHOD_RE.search(stripped)
            if m_meth:
                result.called_methods.append(
                    {"line": idx, "target": m_meth.group(1).upper(), "method": m_meth.group(2).upper(), "code": stripped}
                )

        # Fallback breakpoint suggestions if no exact message match was found
        if not suggested:
            for guard in result.conditional_guards[:5]:
                if self.is_executable_line(guard["code"]):
                    suggested.append(guard["line"])

        result.suggested_breakpoints = sorted(set(suggested))[:10]
        return result
