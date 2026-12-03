from __future__ import annotations

import json
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .models import AuditEntry
from .security import mask_sensitive_data, mask_sensitive_text


class SapAuditLogger:
    """Structured JSONL audit logger for SAP debug/diagnostic operations.

    Masks credentials and sensitive data before writing to disk.
    """

    def __init__(self, log_path: Path | str | None = None) -> None:
        if log_path is None:
            default_root = Path(__file__).resolve().parent.parent
            log_path = default_root / "output" / "sap_debug_audit.jsonl"
        self.log_path = Path(log_path)
        self._entries: list[AuditEntry] = []

    def record(
        self,
        *,
        environment: str,
        client: str,
        user: str,
        tool_name: str,
        abap_object: str,
        operation: str,
        session_id: str = "",
        result: str = "ok",
        duration_ms: float = 0.0,
        error: str = "",
        approval: str = "",
        dry_run: bool = False,
    ) -> AuditEntry:
        entry = AuditEntry(
            timestamp=datetime.now(timezone.utc).isoformat(),
            environment=str(environment),
            client=str(client),
            user=str(user),
            tool_name=str(tool_name),
            abap_object=mask_sensitive_text(str(abap_object)),
            operation=str(operation),
            session_id=str(session_id),
            result=str(result),
            duration_ms=round(float(duration_ms), 2),
            error=mask_sensitive_text(str(error)),
            approval=mask_sensitive_text(str(approval)),
            dry_run=bool(dry_run),
        )
        self._entries.append(entry)
        self._write_entry(entry)
        return entry

    def _write_entry(self, entry: AuditEntry) -> None:
        self.log_path.parent.mkdir(parents=True, exist_ok=True)
        payload = mask_sensitive_data(entry.to_dict())
        with self.log_path.open("a", encoding="utf-8") as fh:
            fh.write(json.dumps(payload, ensure_ascii=False) + "\n")

    @property
    def entries(self) -> list[AuditEntry]:
        return list(self._entries)

    @staticmethod
    def start_timer() -> float:
        return time.perf_counter()

    @staticmethod
    def elapsed_ms(start_time: float) -> float:
        return (time.perf_counter() - start_time) * 1000.0
