import json
import os
import sqlite3
import unicodedata
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Optional

_DEFAULT_DATA_DIR = Path(__file__).resolve().parents[2] / "data"
DATA_DIR = Path(os.getenv("DATA_DIR", str(_DEFAULT_DATA_DIR)))
DB_PATH = DATA_DIR / "sap_script_jobs.sqlite3"

INTERNAL_TASKS = {
    "select_excel_file",
    "sap_search_requests",
    "sap_agent_analysis",
    "pfcg_role_analysis",
    "obyc_excel_preview",
    "obyc_excel_validate",
    "fi_default_document",
    "f110_proposal",
    "f110_payment",
}

WORKER_CONTROL_ACTIONS = {"start", "stop", "restart"}
WORKER_CONTROL_ACTIVE_STATES = {
    "waiting_for_job",
    "pending_controller",
    "executing",
    "reconciling",
}


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


class _ClosingConnection(sqlite3.Connection):
    def __exit__(self, exc_type, exc, tb):
        try:
            if exc_type is None:
                self.commit()
            else:
                self.rollback()
        finally:
            self.close()
        return False


def get_connection() -> sqlite3.Connection:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    # timeout=30 + busy_timeout: em vez de falhar de imediato com "database is
    # locked" quando outra ligação (worker a fazer polling, sync do JIRA, etc.)
    # está a escrever, o SQLite espera até 30s antes de desistir.
    conn = sqlite3.connect(DB_PATH, timeout=30, factory=_ClosingConnection)
    conn.execute("PRAGMA busy_timeout = 30000")
    # WAL permite leitores concorrentes enquanto há uma escrita em curso,
    # reduzindo bastante a contenção entre o worker (polling) e o web app.
    conn.execute("PRAGMA journal_mode = WAL")
    conn.row_factory = sqlite3.Row
    return conn


def init_db() -> None:
    with get_connection() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS jobs (
                id TEXT PRIMARY KEY,
                task TEXT NOT NULL,
                params_json TEXT NOT NULL,
                state TEXT NOT NULL,
                status TEXT NOT NULL,
                log TEXT NOT NULL,
                worker_name TEXT NOT NULL,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
            """
        )
        try:
            conn.execute("ALTER TABLE jobs ADD COLUMN is_archived INTEGER DEFAULT 0")
        except sqlite3.OperationalError:
            pass

        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS worker_control (
                worker_name TEXT PRIMARY KEY,
                command_id INTEGER NOT NULL DEFAULT 0,
                action TEXT,
                command_state TEXT NOT NULL DEFAULT 'idle',
                desired_state TEXT NOT NULL DEFAULT 'running',
                controller_name TEXT,
                controller_last_seen TEXT,
                worker_last_seen TEXT,
                worker_pid INTEGER,
                message TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
            """
        )

        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS jira_tickets (
                key TEXT PRIMARY KEY,
                summary TEXT NOT NULL,
                status TEXT NOT NULL,
                assignee TEXT,
                created_at TEXT,
                updated_at TEXT,
                last_sync_at TEXT NOT NULL,
                priority TEXT,
                ticket_type TEXT,
                creator TEXT
            )
            """
        )
        try:
            conn.execute("ALTER TABLE jira_tickets ADD COLUMN priority TEXT")
        except sqlite3.OperationalError:
            pass
        try:
            conn.execute("ALTER TABLE jira_tickets ADD COLUMN ticket_type TEXT")
        except sqlite3.OperationalError:
            pass
        try:
            conn.execute("ALTER TABLE jira_tickets ADD COLUMN creator TEXT")
        except sqlite3.OperationalError:
            pass
        try:
            conn.execute("ALTER TABLE jira_tickets ADD COLUMN project TEXT")
        except sqlite3.OperationalError:
            pass
        try:
            conn.execute("ALTER TABLE jira_tickets ADD COLUMN team TEXT")
        except sqlite3.OperationalError:
            pass
        try:
            conn.execute("ALTER TABLE jira_tickets ADD COLUMN stream TEXT")
        except sqlite3.OperationalError:
            pass
        try:
            conn.execute("ALTER TABLE jira_tickets ADD COLUMN process TEXT")
        except sqlite3.OperationalError:
            pass
        try:
            conn.execute("ALTER TABLE jira_tickets ADD COLUMN time_to_resolution TEXT")
        except sqlite3.OperationalError:
            pass
        try:
            conn.execute("ALTER TABLE jira_tickets ADD COLUMN supplier TEXT")
        except sqlite3.OperationalError:
            pass
        try:
            conn.execute("ALTER TABLE jira_tickets ADD COLUMN linked_keys TEXT")
        except sqlite3.OperationalError:
            pass
        try:
            conn.execute("ALTER TABLE jira_tickets ADD COLUMN resolved_at TEXT")
        except sqlite3.OperationalError:
            pass

        # Index creation for JIRA tickets performance
        try:
            conn.execute(
                "CREATE INDEX IF NOT EXISTS idx_jira_tickets_status ON jira_tickets(status)"
            )
            conn.execute(
                "CREATE INDEX IF NOT EXISTS idx_jira_tickets_updated_at ON jira_tickets(updated_at)"
            )
        except sqlite3.OperationalError:
            pass

        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS jira_auto_trigger_log (
                id TEXT PRIMARY KEY,
                triggered_at TEXT NOT NULL,
                ticket_key TEXT NOT NULL,
                ticket_summary TEXT,
                job_id TEXT,
                status TEXT NOT NULL,
                reason TEXT
            )
            """
        )

        # ---------------------------------------------------------------------------
        # Agent Context Rules — tabela de parâmetros de contexto para o Agente SAP
        # ---------------------------------------------------------------------------
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS agent_context_rules (
                id TEXT PRIMARY KEY,
                campo TEXT NOT NULL,
                valor TEXT NOT NULL,
                nome_parametro TEXT,
                processo TEXT,
                subprocesso TEXT,
                transacao_sap TEXT,
                notas TEXT,
                tags TEXT,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
            """
        )
        try:
            conn.execute(
                "ALTER TABLE agent_context_rules ADD COLUMN nome_parametro TEXT"
            )
        except sqlite3.OperationalError:
            pass
        try:
            conn.execute("ALTER TABLE agent_context_rules ADD COLUMN processo TEXT")
        except sqlite3.OperationalError:
            pass
        try:
            conn.execute("ALTER TABLE agent_context_rules ADD COLUMN subprocesso TEXT")
        except sqlite3.OperationalError:
            pass
        # ---------------------------------------------------------------------------
        # Salsa IT Agent - Ticket Analysis & History (Fase 1)
        # ---------------------------------------------------------------------------
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS salsa_it_ticket_analysis (
                ticket_key TEXT PRIMARY KEY,
                classification TEXT NOT NULL,
                level TEXT NOT NULL,
                status TEXT NOT NULL,
                operational_status TEXT DEFAULT 'READY_FOR_REVIEW',
                identified_dependency TEXT,
                intent TEXT,
                justification TEXT,
                evidences_json TEXT,
                extracted_data_json TEXT,
                missing_info_json TEXT,
                suggested_next_action TEXT,
                requires_human_review INTEGER DEFAULT 0,
                confidence REAL DEFAULT 1.0,
                rules_version TEXT,
                ai_model_version TEXT,
                content_hash TEXT NOT NULL,
                error_message TEXT,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
            """
        )
        try:
            conn.execute("ALTER TABLE salsa_it_ticket_analysis ADD COLUMN operational_status TEXT DEFAULT 'READY_FOR_REVIEW'")
        except sqlite3.OperationalError:
            pass
        try:
            conn.execute("ALTER TABLE salsa_it_ticket_analysis ADD COLUMN identified_dependency TEXT")
        except sqlite3.OperationalError:
            pass

        try:
            conn.execute(
                "CREATE INDEX IF NOT EXISTS idx_salsa_it_analysis_status ON salsa_it_ticket_analysis(status)"
            )
            conn.execute(
                "CREATE INDEX IF NOT EXISTS idx_salsa_it_analysis_classification ON salsa_it_ticket_analysis(classification)"
            )
        except sqlite3.OperationalError:
            pass

        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS salsa_it_ticket_analysis_history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ticket_key TEXT NOT NULL,
                classification TEXT NOT NULL,
                level TEXT NOT NULL,
                status TEXT NOT NULL,
                operational_status TEXT DEFAULT 'READY_FOR_REVIEW',
                identified_dependency TEXT,
                intent TEXT,
                justification TEXT,
                evidences_json TEXT,
                extracted_data_json TEXT,
                missing_info_json TEXT,
                suggested_next_action TEXT,
                requires_human_review INTEGER DEFAULT 0,
                confidence REAL DEFAULT 1.0,
                rules_version TEXT,
                ai_model_version TEXT,
                content_hash TEXT NOT NULL,
                error_message TEXT,
                created_at TEXT NOT NULL
            )
            """
        )
        try:
            conn.execute("ALTER TABLE salsa_it_ticket_analysis_history ADD COLUMN operational_status TEXT DEFAULT 'READY_FOR_REVIEW'")
        except sqlite3.OperationalError:
            pass
        try:
            conn.execute("ALTER TABLE salsa_it_ticket_analysis_history ADD COLUMN identified_dependency TEXT")
        except sqlite3.OperationalError:
            pass

        try:
            conn.execute(
                "CREATE INDEX IF NOT EXISTS idx_salsa_it_history_ticket_key ON salsa_it_ticket_analysis_history(ticket_key)"
            )
        except sqlite3.OperationalError:
            pass

        conn.commit()


def save_salsa_ticket_analysis(analysis: dict[str, Any]) -> None:
    """
    Saves or updates current ticket analysis in salsa_it_ticket_analysis,
    archiving the previous state to salsa_it_ticket_analysis_history if changed.
    """
    ticket_key = analysis["ticket_key"].strip().upper()
    now = utc_now()

    evidences_json = json.dumps(analysis.get("evidences", []), ensure_ascii=False)
    extracted_data_json = json.dumps(analysis.get("extracted_data", {}), ensure_ascii=False)
    missing_info_json = json.dumps(analysis.get("missing_info", []), ensure_ascii=False)

    with get_connection() as conn:
        # Check current existing record
        cur = conn.execute(
            "SELECT * FROM salsa_it_ticket_analysis WHERE ticket_key = ?",
            (ticket_key,),
        )
        existing = cur.fetchone()

        if existing:
            # If content hash or classification changed, archive current record to history
            if (
                existing["content_hash"] != analysis.get("content_hash")
                or existing["classification"] != analysis.get("classification")
                or existing["status"] != analysis.get("status")
            ):
                conn.execute(
                    """
                    INSERT INTO salsa_it_ticket_analysis_history (
                        ticket_key, classification, level, status, operational_status, identified_dependency,
                        intent, justification, evidences_json, extracted_data_json, missing_info_json,
                        suggested_next_action, requires_human_review, confidence,
                        rules_version, ai_model_version, content_hash, error_message, created_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        existing["ticket_key"],
                        existing["classification"],
                        existing["level"],
                        existing["status"],
                        existing["operational_status"] if "operational_status" in existing.keys() else "READY_FOR_REVIEW",
                        existing["identified_dependency"] if "identified_dependency" in existing.keys() else None,
                        existing["intent"],
                        existing["justification"],
                        existing["evidences_json"],
                        existing["extracted_data_json"],
                        existing["missing_info_json"],
                        existing["suggested_next_action"],
                        existing["requires_human_review"],
                        existing["confidence"],
                        existing["rules_version"],
                        existing["ai_model_version"],
                        existing["content_hash"],
                        existing["error_message"],
                        existing["updated_at"],
                    ),
                )

            # Update existing
            conn.execute(
                """
                UPDATE salsa_it_ticket_analysis SET
                    classification = ?,
                    level = ?,
                    status = ?,
                    operational_status = ?,
                    identified_dependency = ?,
                    intent = ?,
                    justification = ?,
                    evidences_json = ?,
                    extracted_data_json = ?,
                    missing_info_json = ?,
                    suggested_next_action = ?,
                    requires_human_review = ?,
                    confidence = ?,
                    rules_version = ?,
                    ai_model_version = ?,
                    content_hash = ?,
                    error_message = ?,
                    updated_at = ?
                WHERE ticket_key = ?
                """,
                (
                    analysis.get("classification"),
                    analysis.get("level"),
                    analysis.get("status"),
                    analysis.get("operational_status", "READY_FOR_REVIEW"),
                    analysis.get("identified_dependency"),
                    analysis.get("intent"),
                    analysis.get("justification"),
                    evidences_json,
                    extracted_data_json,
                    missing_info_json,
                    analysis.get("suggested_next_action"),
                    1 if analysis.get("requires_human_review") else 0,
                    analysis.get("confidence", 1.0),
                    analysis.get("rules_version", "1.1.0"),
                    analysis.get("ai_model_version"),
                    analysis.get("content_hash"),
                    analysis.get("error_message"),
                    now,
                    ticket_key,
                ),
            )
        else:
            # Insert new
            conn.execute(
                """
                INSERT INTO salsa_it_ticket_analysis (
                    ticket_key, classification, level, status, operational_status, identified_dependency,
                    intent, justification, evidences_json, extracted_data_json, missing_info_json,
                    suggested_next_action, requires_human_review, confidence,
                    rules_version, ai_model_version, content_hash, error_message,
                    created_at, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    ticket_key,
                    analysis.get("classification"),
                    analysis.get("level"),
                    analysis.get("status"),
                    analysis.get("operational_status", "READY_FOR_REVIEW"),
                    analysis.get("identified_dependency"),
                    analysis.get("intent"),
                    analysis.get("justification"),
                    evidences_json,
                    extracted_data_json,
                    missing_info_json,
                    analysis.get("suggested_next_action"),
                    1 if analysis.get("requires_human_review") else 0,
                    analysis.get("confidence", 1.0),
                    analysis.get("rules_version", "1.1.0"),
                    analysis.get("ai_model_version"),
                    analysis.get("content_hash"),
                    analysis.get("error_message"),
                    now,
                    now,
                ),
            )


CREATE_USER_REQUIRED_FIELDS = (
    ("hr_pernr", "Nº colaborador RH"),
    ("sap_user_id", "Utilizador SAP"),
    ("reference_user", "Utilizador de Referência"),
    ("cargo", "Cargo"),
    ("departamento", "Departamento"),
    ("sap_environment", "Ambiente(s)"),
)


def _sync_create_user_state(conn, clean_key: str) -> None:
    """Recalcula estado operacional e informação em falta de um CREATE_USER a partir dos campos obrigatórios.

    Usa a ligação já aberta pela atualização (sem nova ligação, dentro do mesmo bloqueio).
    """
    row = conn.execute(
        "SELECT * FROM salsa_it_ticket_analysis WHERE ticket_key = ?",
        (clean_key,),
    ).fetchone()
    if not row or row["classification"] != "CREATE_USER":
        return
    extracted = json.loads(row["extracted_data_json"] or "{}")
    missing = [label for field, label in CREATE_USER_REQUIRED_FIELDS if not extracted.get(field)]
    conn.execute(
        """
        UPDATE salsa_it_ticket_analysis SET
            operational_status = ?,
            identified_dependency = ?,
            missing_info_json = ?
        WHERE ticket_key = ?
        """,
        (
            "MISSING_INFORMATION" if missing else "READY_FOR_REVIEW",
            "dados do utilizador ausentes" if missing else None,
            json.dumps(missing, ensure_ascii=False),
            clean_key,
        ),
    )


def update_salsa_ticket_environment(ticket_key: str, environments: list[str]) -> Optional[dict[str, Any]]:
    """
    Updates the sap_environment list in extracted_data_json for a ticket analysis.
    Recalculates missing_info_json if environment was previously missing.
    """
    clean_key = ticket_key.strip().upper()
    now = utc_now()

    with get_connection() as conn:
        cur = conn.execute(
            "SELECT * FROM salsa_it_ticket_analysis WHERE ticket_key = ?",
            (clean_key,),
        )
        row = cur.fetchone()
        if not row:
            return None

        extracted_data = json.loads(row["extracted_data_json"] or "{}")
        extracted_data["sap_environment"] = [e.upper().strip() for e in environments if e.strip()]
        raw_missing = json.loads(row["missing_info_json"] or "[]")

        # Recalculate missing information dynamically based on extracted_data
        has_user = bool(extracted_data.get("sap_user_id") or extracted_data.get("reference_user") or extracted_data.get("user_name"))
        has_envs = bool(extracted_data.get("sap_environment"))

        def is_user_missing_item(m: str) -> bool:
            low = m.lower()
            return ("utilizador" in low or "user" in low or "id sap" in low or "identificação" in low) and ("referência" not in low and "referencia" not in low)

        def is_ref_missing_item(m: str) -> bool:
            low = m.lower()
            return "referência" in low or "referencia" in low

        def is_env_missing_item(m: str) -> bool:
            low = m.lower()
            return "ambiente" in low or "prd" in low or "qad" in low or "dev" in low

        new_missing = []
        for m in raw_missing:
            if has_user and is_user_missing_item(m):
                continue
            if extracted_data.get("reference_user") and is_ref_missing_item(m):
                continue
            if has_envs and is_env_missing_item(m):
                continue
            new_missing.append(m)

        missing_info = new_missing
        extracted_data["missing_information"] = list(new_missing)

        extracted_data_json = json.dumps(extracted_data, ensure_ascii=False)
        missing_info_json = json.dumps(missing_info, ensure_ascii=False)
        requires_human = 1 if (missing_info or row["requires_human_review"]) else 0


        conn.execute(
            """
            UPDATE salsa_it_ticket_analysis SET
                extracted_data_json = ?,
                missing_info_json = ?,
                requires_human_review = ?,
                updated_at = ?
            WHERE ticket_key = ?
            """,
            (
                extracted_data_json,
                missing_info_json,
                requires_human,
                now,
                clean_key,
            ),
        )
        _sync_create_user_state(conn, clean_key)
        conn.commit()

    return get_salsa_ticket_analysis(clean_key)


def update_salsa_ticket_extracted_field(ticket_key: str, field_name: str, value: Optional[str]) -> Optional[dict[str, Any]]:
    """
    Updates a specific field in extracted_data_json (e.g. sap_user_id, reference_user).
    Recalculates missing_info_json accordingly.
    """
    clean_key = ticket_key.strip().upper()
    now = utc_now()

    with get_connection() as conn:
        cur = conn.execute(
            "SELECT * FROM salsa_it_ticket_analysis WHERE ticket_key = ?",
            (clean_key,),
        )
        row = cur.fetchone()
        if not row:
            return None

        extracted_data = json.loads(row["extracted_data_json"] or "{}")
        clean_val = value.strip() if (value and value.strip()) else None
        extracted_data[field_name] = clean_val
        raw_missing = json.loads(row["missing_info_json"] or "[]")

        # Recalculate missing information dynamically based on extracted_data
        has_user = bool(extracted_data.get("sap_user_id") or extracted_data.get("reference_user") or extracted_data.get("user_name"))
        has_envs = bool(extracted_data.get("sap_environment"))

        def is_user_missing_item(m: str) -> bool:
            low = m.lower()
            return ("utilizador" in low or "user" in low or "id sap" in low or "identificação" in low) and ("referência" not in low and "referencia" not in low)

        def is_ref_missing_item(m: str) -> bool:
            low = m.lower()
            return "referência" in low or "referencia" in low

        def is_env_missing_item(m: str) -> bool:
            low = m.lower()
            return "ambiente" in low or "prd" in low or "qad" in low or "dev" in low

        new_missing = []
        for m in raw_missing:
            if has_user and is_user_missing_item(m):
                continue
            if extracted_data.get("reference_user") and is_ref_missing_item(m):
                continue
            if has_envs and is_env_missing_item(m):
                continue
            new_missing.append(m)

        missing_info = new_missing
        extracted_data["missing_information"] = list(new_missing)

        extracted_data_json = json.dumps(extracted_data, ensure_ascii=False)
        missing_info_json = json.dumps(missing_info, ensure_ascii=False)
        requires_human = 1 if (missing_info or row["requires_human_review"]) else 0


        conn.execute(
            """
            UPDATE salsa_it_ticket_analysis SET
                extracted_data_json = ?,
                missing_info_json = ?,
                requires_human_review = ?,
                updated_at = ?
            WHERE ticket_key = ?
            """,
            (
                extracted_data_json,
                missing_info_json,
                requires_human,
                now,
                clean_key,
            ),
        )
        _sync_create_user_state(conn, clean_key)
        conn.commit()

    return get_salsa_ticket_analysis(clean_key)


def update_salsa_ticket_classification(ticket_key: str, classification: str) -> Optional[dict[str, Any]]:
    """Persists a manual classification change for a ticket analysis."""
    clean_key = ticket_key.strip().upper()
    clean_class = classification.strip().upper()
    now = utc_now()

    with get_connection() as conn:
        cur = conn.execute(
            "SELECT * FROM salsa_it_ticket_analysis WHERE ticket_key = ?",
            (clean_key,),
        )
        row = cur.fetchone()
        if not row:
            return None

        missing_info = json.loads(row["missing_info_json"] or "[]")
        extracted_data = json.loads(row["extracted_data_json"] or "{}")
        status = row["status"]
        requires_human = row["requires_human_review"]

        if clean_class in {"SEM_CONTEXTO", "AMBIGUOUS", "INSUFFICIENT_INFORMATION", "POSSIBLE_MISCATEGORIZATION", "OTHER_ACCESS"}:
            status = "REVISION_REQUIRED"
            requires_human = 1
        else:
            missing_info = [
                m for m in missing_info
                if m not in {
                    "Classificação manual do pedido FI Outros",
                    "Contexto do pedido de cadeia de pesquisa",
                }
            ]
            extracted_data["missing_information"] = list(missing_info)
            status = "LEVEL_1_COMPLETED"
            requires_human = 1 if missing_info else 0

        conn.execute(
            """
            UPDATE salsa_it_ticket_analysis SET
                classification = ?,
                status = ?,
                missing_info_json = ?,
                extracted_data_json = ?,
                requires_human_review = ?,
                updated_at = ?
            WHERE ticket_key = ?
            """,
            (
                clean_class,
                status,
                json.dumps(missing_info, ensure_ascii=False),
                json.dumps(extracted_data, ensure_ascii=False),
                requires_human,
                now,
                clean_key,
            ),
        )
        conn.commit()

    return get_salsa_ticket_analysis(clean_key)


def update_salsa_ticket_attachment_summary(
    ticket_key: str, attachment_summary: dict[str, Any]
) -> Optional[dict[str, Any]]:
    """Persists attachment_summary and records identified XLSX attachments in evidences without overwriting manual classification."""
    clean_key = ticket_key.strip().upper()
    now = utc_now()

    with get_connection() as conn:
        cur = conn.execute(
            "SELECT * FROM salsa_it_ticket_analysis WHERE ticket_key = ?",
            (clean_key,),
        )
        row = cur.fetchone()
        if not row:
            return None

        extracted_data = json.loads(row["extracted_data_json"] or "{}")
        evidences = json.loads(row["evidences_json"] or "[]")
        extracted_data["attachment_summary"] = attachment_summary or None

        files = [
            f for f in ((attachment_summary or {}).get("files") or [])
            if isinstance(f, dict) and not f.get("error") and f.get("file")
        ]
        for f in files:
            sheet = str(f.get("sheet") or "").strip()
            ev_text = (
                f"Anexo XLSX identificado: {f['file']} (folha {sheet})"
                if sheet
                else f"Anexo XLSX identificado: {f['file']}"
            )
            if ev_text not in evidences:
                evidences.append(ev_text)

        conn.execute(
            """
            UPDATE salsa_it_ticket_analysis SET
                extracted_data_json = ?,
                evidences_json = ?,
                updated_at = ?
            WHERE ticket_key = ?
            """,
            (
                json.dumps(extracted_data, ensure_ascii=False),
                json.dumps(evidences, ensure_ascii=False),
                now,
                clean_key,
            ),
        )
        conn.commit()

    return get_salsa_ticket_analysis(clean_key)


def update_salsa_ticket_hr_data(ticket_key: str, hr_data: dict[str, str]) -> Optional[dict[str, Any]]:
    """Persist a validated HR lookup result in the ticket analysis."""
    clean_key = ticket_key.strip().upper()
    now = utc_now()

    with get_connection() as conn:
        conn.execute("BEGIN IMMEDIATE")
        row = conn.execute(
            "SELECT * FROM salsa_it_ticket_analysis WHERE ticket_key = ?",
            (clean_key,),
        ).fetchone()
        if not row:
            return None

        extracted_data = json.loads(row["extracted_data_json"] or "{}")
        extracted_data.update({key: str(value or "").strip() for key, value in hr_data.items()})
        raw_missing = json.loads(row["missing_info_json"] or "[]")
        new_missing = [
            item for item in raw_missing
            if not (
                ("utilizador" in item.lower() or "user" in item.lower() or "id sap" in item.lower() or "identificação" in item.lower())
                and "referência" not in item.lower()
                and "referencia" not in item.lower()
            )
        ]
        extracted_data["missing_information"] = list(new_missing)

        conn.execute(
            """
            UPDATE salsa_it_ticket_analysis SET
                extracted_data_json = ?,
                missing_info_json = ?,
                updated_at = ?
            WHERE ticket_key = ?
            """,
            (
                json.dumps(extracted_data, ensure_ascii=False),
                json.dumps(new_missing, ensure_ascii=False),
                now,
                clean_key,
            ),
        )
        _sync_create_user_state(conn, clean_key)
        conn.commit()

    return get_salsa_ticket_analysis(clean_key)


def get_salsa_ticket_analysis(ticket_key: str) -> Optional[dict[str, Any]]:
    """Fetches the latest analysis for a ticket, with parsed JSON fields."""
    with get_connection() as conn:
        cur = conn.execute(
            "SELECT * FROM salsa_it_ticket_analysis WHERE ticket_key = ?",
            (ticket_key.strip().upper(),),
        )
        row = cur.fetchone()
        if not row:
            return None

        row_keys = row.keys()
        return {
            "ticket_key": row["ticket_key"],
            "classification": row["classification"],
            "level": row["level"],
            "status": row["status"],
            "operational_status": row["operational_status"] if "operational_status" in row_keys else "READY_FOR_REVIEW",
            "identified_dependency": row["identified_dependency"] if "identified_dependency" in row_keys else None,
            "intent": row["intent"],
            "justification": row["justification"],
            "evidences": json.loads(row["evidences_json"] or "[]"),
            "extracted_data": json.loads(row["extracted_data_json"] or "{}"),
            "missing_info": json.loads(row["missing_info_json"] or "[]"),
            "suggested_next_action": row["suggested_next_action"],
            "requires_human_review": bool(row["requires_human_review"]),
            "confidence": row["confidence"],
            "rules_version": row["rules_version"],
            "ai_model_version": row["ai_model_version"],
            "content_hash": row["content_hash"],
            "error_message": row["error_message"],
            "created_at": row["created_at"],
            "updated_at": row["updated_at"],
        }


def get_salsa_ticket_analysis_history(ticket_key: str) -> list[dict[str, Any]]:
    """Returns the history of past analyses for a ticket."""
    with get_connection() as conn:
        cur = conn.execute(
            """
            SELECT * FROM salsa_it_ticket_analysis_history
            WHERE ticket_key = ?
            ORDER BY created_at DESC
            LIMIT 20
            """,
            (ticket_key.strip().upper(),),
        )
        history = []
        for row in cur.fetchall():
            row_keys = row.keys()
            history.append({
                "id": row["id"],
                "ticket_key": row["ticket_key"],
                "classification": row["classification"],
                "level": row["level"],
                "status": row["status"],
                "operational_status": row["operational_status"] if "operational_status" in row_keys else "READY_FOR_REVIEW",
                "identified_dependency": row["identified_dependency"] if "identified_dependency" in row_keys else None,
                "intent": row["intent"],
                "justification": row["justification"],
                "evidences": json.loads(row["evidences_json"] or "[]"),
                "extracted_data": json.loads(row["extracted_data_json"] or "{}"),
                "missing_info": json.loads(row["missing_info_json"] or "[]"),
                "suggested_next_action": row["suggested_next_action"],
                "requires_human_review": bool(row["requires_human_review"]),
                "confidence": row["confidence"],
                "rules_version": row["rules_version"],
                "ai_model_version": row["ai_model_version"],
                "content_hash": row["content_hash"],
                "error_message": row["error_message"],
                "created_at": row["created_at"],
            })
        return history


def list_salsa_ticket_analyses(
    classification: Optional[str] = None,
    level: Optional[str] = None,
    status: Optional[str] = None,
    limit: int = 100,
) -> list[dict[str, Any]]:
    """Lists recent analyses with optional filtering."""
    query = "SELECT * FROM salsa_it_ticket_analysis WHERE 1=1"
    params: list[Any] = []
    if classification:
        query += " AND classification = ?"
        params.append(classification)
    if level:
        query += " AND level = ?"
        params.append(level)
    if status:
        query += " AND status = ?"
        params.append(status)

    query += " ORDER BY updated_at DESC LIMIT ?"
    params.append(limit)

    with get_connection() as conn:
        cur = conn.execute(query, tuple(params))
        results = []
        for row in cur.fetchall():
            row_keys = row.keys()
            results.append({
                "ticket_key": row["ticket_key"],
                "classification": row["classification"],
                "level": row["level"],
                "status": row["status"],
                "operational_status": row["operational_status"] if "operational_status" in row_keys else "READY_FOR_REVIEW",
                "identified_dependency": row["identified_dependency"] if "identified_dependency" in row_keys else None,
                "intent": row["intent"],
                "justification": row["justification"],
                "evidences": json.loads(row["evidences_json"] or "[]"),
                "extracted_data": json.loads(row["extracted_data_json"] or "{}"),
                "missing_info": json.loads(row["missing_info_json"] or "[]"),
                "suggested_next_action": row["suggested_next_action"],
                "requires_human_review": bool(row["requires_human_review"]),
                "confidence": row["confidence"],
                "rules_version": row["rules_version"],
                "ai_model_version": row["ai_model_version"],
                "content_hash": row["content_hash"],
                "error_message": row["error_message"],
                "created_at": row["created_at"],
                "updated_at": row["updated_at"],
            })
        return results



def row_to_job(row: sqlite3.Row) -> dict[str, Any]:
    return {
        "id": row["id"],
        "task": row["task"],
        "params": json.loads(row["params_json"] or "{}"),
        "state": row["state"],
        "status": row["status"],
        "log": row["log"],
        "worker_name": row["worker_name"],
        "created_at": row["created_at"],
        "updated_at": row["updated_at"],
        "is_archived": bool(row["is_archived"]),
    }


def _ensure_worker_control(conn: sqlite3.Connection, worker_name: str) -> sqlite3.Row:
    worker_name = worker_name.strip()
    if not worker_name:
        raise ValueError("worker_name é obrigatório.")
    row = conn.execute(
        "SELECT * FROM worker_control WHERE worker_name = ?", (worker_name,)
    ).fetchone()
    if row:
        return row
    now = utc_now()
    conn.execute(
        """
        INSERT INTO worker_control (
            worker_name, command_id, action, command_state, desired_state,
            controller_name, controller_last_seen, worker_last_seen, worker_pid,
            message, created_at, updated_at
        ) VALUES (?, 0, NULL, 'idle', 'running', NULL, NULL, NULL, NULL, '', ?, ?)
        """,
        (worker_name, now, now),
    )
    return conn.execute(
        "SELECT * FROM worker_control WHERE worker_name = ?", (worker_name,)
    ).fetchone()


def _row_to_worker_control(row: sqlite3.Row) -> dict[str, Any]:
    return {
        "worker_name": row["worker_name"],
        "command_id": int(row["command_id"]),
        "action": row["action"],
        "command_state": row["command_state"],
        "desired_state": row["desired_state"],
        "controller_name": row["controller_name"],
        "controller_last_seen": row["controller_last_seen"],
        "worker_last_seen": row["worker_last_seen"],
        "worker_pid": row["worker_pid"],
        "message": row["message"],
        "created_at": row["created_at"],
        "updated_at": row["updated_at"],
    }


def get_worker_control(worker_name: str) -> dict[str, Any]:
    with get_connection() as conn:
        row = _ensure_worker_control(conn, worker_name)
    return _row_to_worker_control(row)


def create_worker_command(worker_name: str, action: str) -> dict[str, Any]:
    worker_name = worker_name.strip()
    action = action.strip().lower()
    if action not in WORKER_CONTROL_ACTIONS:
        raise ValueError("Ação de controlo inválida.")
    now = utc_now()
    with get_connection() as conn:
        conn.execute("BEGIN IMMEDIATE")
        current = _ensure_worker_control(conn, worker_name)
        if current["command_state"] in WORKER_CONTROL_ACTIVE_STATES:
            raise RuntimeError("Já existe uma ação do worker em curso.")
        has_running_job = conn.execute(
            "SELECT 1 FROM jobs WHERE state = 'running' AND worker_name = ? LIMIT 1",
            (worker_name,),
        ).fetchone() is not None
        command_state = (
            "waiting_for_job"
            if action in {"stop", "restart"} and has_running_job
            else "pending_controller"
        )
        desired_state = "stopped" if action == "stop" else "running"
        command_id = int(current["command_id"]) + 1
        conn.execute(
            """
            UPDATE worker_control
            SET command_id = ?, action = ?, command_state = ?, desired_state = ?,
                message = '', created_at = ?, updated_at = ?
            WHERE worker_name = ?
            """,
            (command_id, action, command_state, desired_state, now, now, worker_name),
        )
        row = conn.execute(
            "SELECT * FROM worker_control WHERE worker_name = ?", (worker_name,)
        ).fetchone()
    return _row_to_worker_control(row)


def cancel_worker_command(worker_name: str, command_id: int) -> dict[str, Any]:
    worker_name = worker_name.strip()
    now = utc_now()
    with get_connection() as conn:
        conn.execute("BEGIN IMMEDIATE")
        current = _ensure_worker_control(conn, worker_name)
        if int(current["command_id"]) != int(command_id):
            raise RuntimeError("O comando já não é o comando atual.")
        if current["command_state"] != "waiting_for_job":
            raise RuntimeError("A ação já não pode ser cancelada.")
        conn.execute(
            """
            UPDATE worker_control
            SET command_state = 'cancelled', desired_state = 'running',
                message = 'Ação cancelada.', updated_at = ?
            WHERE worker_name = ?
            """,
            (now, worker_name),
        )
        row = conn.execute(
            "SELECT * FROM worker_control WHERE worker_name = ?", (worker_name,)
        ).fetchone()
    return _row_to_worker_control(row)


def record_controller_heartbeat(
    worker_name: str,
    controller_name: str,
    worker_pid: int | None,
    worker_running: bool,
) -> dict[str, Any]:
    worker_name = worker_name.strip()
    controller_name = controller_name.strip()
    if not controller_name:
        raise ValueError("controller_name é obrigatório.")
    now = utc_now()
    with get_connection() as conn:
        _ensure_worker_control(conn, worker_name)
        conn.execute(
            """
            UPDATE worker_control
            SET controller_name = ?, controller_last_seen = ?,
                worker_last_seen = ?, worker_pid = ?, updated_at = ?
            WHERE worker_name = ?
            """,
            (
                controller_name,
                now,
                now if worker_running else None,
                int(worker_pid) if worker_running and worker_pid else None,
                now,
                worker_name,
            ),
        )
        row = conn.execute(
            "SELECT * FROM worker_control WHERE worker_name = ?", (worker_name,)
        ).fetchone()
    return _row_to_worker_control(row)


def claim_worker_command(worker_name: str, command_id: int) -> dict[str, Any]:
    worker_name = worker_name.strip()
    now = utc_now()
    with get_connection() as conn:
        conn.execute("BEGIN IMMEDIATE")
        current = _ensure_worker_control(conn, worker_name)
        if int(current["command_id"]) != int(command_id):
            raise RuntimeError("O comando já não é o comando atual.")
        if current["command_state"] != "pending_controller":
            raise RuntimeError("O comando não está disponível para execução.")
        conn.execute(
            "UPDATE worker_control SET command_state = 'executing', updated_at = ? WHERE worker_name = ?",
            (now, worker_name),
        )
        row = conn.execute(
            "SELECT * FROM worker_control WHERE worker_name = ?", (worker_name,)
        ).fetchone()
    return _row_to_worker_control(row)


def complete_worker_command(
    worker_name: str,
    command_id: int,
    outcome: str,
    message: str,
) -> dict[str, Any]:
    worker_name = worker_name.strip()
    outcome = outcome.strip().lower()
    if outcome not in {"succeeded", "failed", "reconciling"}:
        raise ValueError("Resultado de controlo inválido.")
    now = utc_now()
    with get_connection() as conn:
        conn.execute("BEGIN IMMEDIATE")
        current = _ensure_worker_control(conn, worker_name)
        if int(current["command_id"]) != int(command_id):
            raise RuntimeError("O comando já não é o comando atual.")
        if current["command_state"] not in {"pending_controller", "executing", "reconciling"}:
            raise RuntimeError("O comando não aceita resultado neste estado.")
        conn.execute(
            """
            UPDATE worker_control
            SET command_state = ?, message = ?, updated_at = ?
            WHERE worker_name = ?
            """,
            (outcome, str(message or "")[:500], now, worker_name),
        )
        row = conn.execute(
            "SELECT * FROM worker_control WHERE worker_name = ?", (worker_name,)
        ).fetchone()
    return _row_to_worker_control(row)


def get_worker_poll_control(worker_name: str) -> dict[str, Any]:
    worker_name = worker_name.strip()
    now = utc_now()
    with get_connection() as conn:
        conn.execute("BEGIN IMMEDIATE")
        current = _ensure_worker_control(conn, worker_name)
        has_running_job = conn.execute(
            "SELECT 1 FROM jobs WHERE state = 'running' AND worker_name = ? LIMIT 1",
            (worker_name,),
        ).fetchone() is not None
        if current["command_state"] == "waiting_for_job" and not has_running_job:
            conn.execute(
                """
                UPDATE worker_control
                SET command_state = 'pending_controller', updated_at = ?
                WHERE worker_name = ?
                """,
                (now, worker_name),
            )
            current = conn.execute(
                "SELECT * FROM worker_control WHERE worker_name = ?", (worker_name,)
            ).fetchone()
        shutdown_requested = (
            current["action"] in {"stop", "restart"}
            and current["command_state"] in {"pending_controller", "executing"}
            and not has_running_job
        )
        return {
            "shutdown_requested": shutdown_requested,
            "command_id": int(current["command_id"]) if shutdown_requested else None,
            "action": current["action"] if shutdown_requested else None,
        }


def create_job(task: str, params: dict[str, Any]) -> dict[str, Any]:
    job_id = str(uuid.uuid4())
    now = utc_now()

    with get_connection() as conn:
        conn.execute(
            """
            INSERT INTO jobs (id, task, params_json, state, status, log, worker_name, created_at, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                job_id,
                task,
                json.dumps(params, ensure_ascii=False),
                "pending",
                "A aguardar execução",
                "",
                "",
                now,
                now,
            ),
        )
        conn.commit()

    job = get_job(job_id)
    if not job:
        raise RuntimeError("Job criado mas não encontrado na base de dados.")

    return job


def get_job(job_id: str) -> dict[str, Any] | None:
    with get_connection() as conn:
        row = conn.execute("SELECT * FROM jobs WHERE id = ?", (job_id,)).fetchone()

    return row_to_job(row) if row else None


def list_jobs(
    limit: int = 50, include_internal: bool = False, include_archived: bool = False
) -> list[dict[str, Any]]:
    """
    Lista a fila/histórico visível.

    Tasks técnicas, como select_excel_file, são usadas apenas para comunicar
    com o worker Windows e não devem aparecer visualmente na Fila / Histórico.
    """
    with get_connection() as conn:
        if include_internal:
            if include_archived:
                rows = conn.execute(
                    "SELECT * FROM jobs ORDER BY created_at DESC LIMIT ?",
                    (int(limit),),
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM jobs WHERE is_archived = 0 ORDER BY created_at DESC LIMIT ?",
                    (int(limit),),
                ).fetchall()
        else:
            placeholders = ",".join("?" for _ in INTERNAL_TASKS)
            if include_archived:
                rows = conn.execute(
                    f"""
                    SELECT *
                    FROM jobs
                    WHERE task NOT IN ({placeholders})
                    ORDER BY created_at DESC
                    LIMIT ?
                    """,
                    (*INTERNAL_TASKS, int(limit)),
                ).fetchall()
            else:
                rows = conn.execute(
                    f"""
                    SELECT *
                    FROM jobs
                    WHERE task NOT IN ({placeholders}) AND is_archived = 0
                    ORDER BY created_at DESC
                    LIMIT ?
                    """,
                    (*INTERNAL_TASKS, int(limit)),
                ).fetchall()

    return [row_to_job(row) for row in rows]


def claim_next_job(worker_name: str) -> dict[str, Any] | None:
    now = utc_now()

    with get_connection() as conn:
        conn.execute("BEGIN IMMEDIATE")

        control = _ensure_worker_control(conn, worker_name)
        if (
            control["action"] in {"stop", "restart"}
            and control["command_state"] in WORKER_CONTROL_ACTIVE_STATES
        ):
            conn.commit()
            return None

        row = conn.execute(
            "SELECT * FROM jobs WHERE state = 'pending' ORDER BY created_at ASC LIMIT 1"
        ).fetchone()

        if not row:
            conn.commit()
            return None

        conn.execute(
            """
            UPDATE jobs
            SET state = 'running', status = ?, worker_name = ?, updated_at = ?
            WHERE id = ?
            """,
            ("Em execução no worker Windows", worker_name, now, row["id"]),
        )

        conn.commit()

    return get_job(row["id"])


def _merge_job_log(task: str, current_log: str, state: str, log: str) -> str:
    current_log = (current_log or "").strip()
    log = (log or "").strip()

    if current_log:
        if task == "sap_cockpit":
            # Se for sap_cockpit e terminou com sucesso, o log do streaming já está completo.
            # Só adicionamos se o novo log for um erro/traceback que não esteja no log atual.
            if state == "failed" and log and log not in current_log:
                return current_log + "\n\n" + log
            return current_log

        # Para outras tarefas, se o log enviado já começa ou contém o atual,
        # usamos o novo log completo, senão fazemos append.
        if log:
            if log.startswith(current_log) or current_log in log:
                return log
            return current_log + "\n\n" + log
        return current_log

    return log


def complete_job(job_id: str, state: str, status: str, log: str) -> dict[str, Any]:
    if state not in {"succeeded", "failed"}:
        raise ValueError("Estado final inválido.")

    now = utc_now()
    log = (log or "").strip()

    with get_connection() as conn:
        row = conn.execute(
            "SELECT state, log, task FROM jobs WHERE id = ?", (job_id,)
        ).fetchone()
        if not row:
            raise RuntimeError("Job concluído mas não encontrado na base de dados.")

        current_state = str(row["state"] or "").strip()
        if current_state in {"succeeded", "failed"}:
            if current_state == state:
                job = get_job(job_id)
                if job:
                    return job
                raise RuntimeError("Job concluído mas não encontrado na base de dados.")
            raise ValueError("Job já foi concluído e não pode ser reescrito.")

        if current_state != "running":
            raise ValueError(f"Job não está em execução: {current_state or 'estado desconhecido'}.")

        new_log = _merge_job_log(str(row["task"] or ""), str(row["log"] or ""), state, log)

        cursor = conn.execute(
            """
            UPDATE jobs
            SET state = ?, status = ?, log = ?, updated_at = ?
            WHERE id = ? AND state = 'running'
            """,
            (state, status, new_log, now, job_id),
        )
        if cursor.rowcount == 0:
            raise ValueError("Job não está mais em execução.")
        conn.commit()

    job = get_job(job_id)

    if not job:
        raise RuntimeError("Job concluído mas não encontrado na base de dados.")

    return job


def cancel_job(job_id: str) -> dict[str, Any]:
    now = utc_now()

    with get_connection() as conn:
        row = conn.execute(
            "SELECT state FROM jobs WHERE id = ?", (job_id,)
        ).fetchone()
        if not row:
            raise RuntimeError("Job cancelado mas não encontrado na base de dados.")

        current_state = str(row["state"] or "").strip()
        if current_state in {"succeeded", "failed"}:
            job = get_job(job_id)
            if job:
                return job
            raise RuntimeError("Job cancelado mas não encontrado na base de dados.")

        cursor = conn.execute(
            """
            UPDATE jobs
            SET state = 'failed', status = 'Cancelado pelo utilizador', log = 'O pedido foi cancelado manualmente via interface web.', updated_at = ?
            WHERE id = ? AND state IN ('pending', 'running')
            """,
            (now, job_id),
        )
        if cursor.rowcount == 0:
            job = get_job(job_id)
            if job:
                return job
            raise RuntimeError("Job cancelado mas não encontrado na base de dados.")
        conn.commit()

    job = get_job(job_id)

    if not job:
        raise RuntimeError("Job cancelado mas não encontrado na base de dados.")

    return job


def reap_orphan_running_jobs(worker_name: str) -> list[str]:
    """
    Marca como 'failed' os jobs que ficaram presos em 'running' com este worker.

    Chamado pelo worker no arranque: se ele acabou de (re)iniciar, qualquer job
    ainda em 'running' com o seu nome e um orfao (o processo que o reclamou
    morreu sem reportar fim - ex.: diálogo modal do select_excel_file). Sem isto,
    o job fica 'running' para sempre e o frontend cai no timeout com a mensagem
    enganadora "verifique se o worker Windows está ativo".
    """
    worker_name = (worker_name or "").strip()
    if not worker_name:
        return []

    now = utc_now()
    with get_connection() as conn:
        rows = conn.execute(
            "SELECT id FROM jobs WHERE state = 'running' AND worker_name = ?",
            (worker_name,),
        ).fetchall()
        job_ids = [row["id"] for row in rows]
        if job_ids:
            placeholders = ",".join("?" for _ in job_ids)
            conn.execute(
                f"""
                UPDATE jobs
                SET state = 'failed',
                    status = 'Job orfao: o worker reiniciou enquanto este job estava em execucao.',
                    log = log || '\n[reap] Marcado como failed no arranque do worker ' || ? || '.',
                    updated_at = ?
                WHERE id IN ({placeholders})
                """,
                (worker_name, now, *job_ids),
            )
            conn.commit()
    return job_ids


def append_job_log(job_id: str, log_line: str) -> dict[str, Any]:
    now = utc_now()
    with get_connection() as conn:
        conn.execute(
            """
            UPDATE jobs
            SET log = log || '\n' || ?, updated_at = ?
            WHERE id = ?
            """,
            (log_line, now, job_id),
        )
        conn.commit()

    job = get_job(job_id)
    if not job:
        raise RuntimeError("Job não encontrado para append log.")
    return job


def archive_job(job_id: str) -> dict[str, Any]:
    now = utc_now()
    with get_connection() as conn:
        conn.execute(
            """
            UPDATE jobs
            SET is_archived = 1, updated_at = ?
            WHERE id = ?
            """,
            (now, job_id),
        )
        conn.commit()

    job = get_job(job_id)
    if not job:
        raise RuntimeError("Job arquivado mas não encontrado na base de dados.")
    return job


def unarchive_job(job_id: str) -> dict[str, Any]:
    now = utc_now()
    with get_connection() as conn:
        conn.execute(
            """
            UPDATE jobs
            SET is_archived = 0, updated_at = ?
            WHERE id = ?
            """,
            (now, job_id),
        )
        conn.commit()

    job = get_job(job_id)
    if not job:
        raise RuntimeError("Job desarquivado mas não encontrado na base de dados.")
    return job


def delete_job(job_id: str) -> None:
    with get_connection() as conn:
        conn.execute("DELETE FROM jobs WHERE id = ?", (job_id,))
        conn.commit()


def purge_old_jobs(days: int = 30, keep_last: int = 500) -> int:
    """
    Remove jobs antigos (finalizados) mantendo os mais recentes (keep_last)
    ou com menos de 'days' dias, evitando crescimento indefinido da tabela.
    Executa VACUUM para recuperar espaco em disco do SQLite.
    """
    with get_connection() as conn:
        # Apaga jobs succeeded/failed que excedem o limite de 'keep_last'
        # e sao mais antigos que X dias
        cur = conn.cursor()
        cur.execute(
            """
            DELETE FROM jobs
            WHERE state IN ('succeeded', 'failed')
              AND id NOT IN (
                  SELECT id FROM jobs
                  ORDER BY created_at DESC
                  LIMIT ?
              )
              AND datetime(created_at) < datetime('now', ? || ' days')
            """,
            (keep_last, f"-{days}"),
        )
        deleted = cur.rowcount
        conn.commit()

        if deleted > 0:
            try:
                conn.execute("VACUUM")
            except Exception:
                pass
    return deleted


def update_job_params(job_id: str, new_params: dict[str, Any]) -> dict[str, Any]:
    now = utc_now()
    with get_connection() as conn:
        row = conn.execute(
            "SELECT params_json FROM jobs WHERE id = ?", (job_id,)
        ).fetchone()
        if not row:
            raise RuntimeError("Job não encontrado para atualizar params.")
        params = json.loads(row["params_json"] or "{}")
        params.update(new_params)
        conn.execute(
            "UPDATE jobs SET params_json = ?, updated_at = ? WHERE id = ?",
            (json.dumps(params, ensure_ascii=False), now, job_id),
        )
        conn.commit()

    job = get_job(job_id)
    if not job:
        raise RuntimeError("Job atualizado mas não encontrado na base de dados.")
    return job


def save_jira_ticket_batch_only(tickets: list[dict[str, Any]]) -> None:
    now = utc_now()
    with get_connection() as conn:
        for t in tickets:
            conn.execute(
                """
                INSERT INTO jira_tickets (key, summary, status, assignee, created_at, updated_at, last_sync_at, priority, ticket_type, creator, project, team, stream, process, time_to_resolution, supplier, linked_keys, resolved_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(key) DO UPDATE SET
                    summary = excluded.summary,
                    status = excluded.status,
                    assignee = excluded.assignee,
                    created_at = excluded.created_at,
                    updated_at = excluded.updated_at,
                    last_sync_at = excluded.last_sync_at,
                    priority = excluded.priority,
                    ticket_type = excluded.ticket_type,
                    creator = excluded.creator,
                    project = excluded.project,
                    team = excluded.team,
                    stream = excluded.stream,
                    process = excluded.process,
                    time_to_resolution = excluded.time_to_resolution,
                    supplier = excluded.supplier,
                    linked_keys = excluded.linked_keys,
                    resolved_at = excluded.resolved_at
                """,
                (
                    t["key"],
                    t["summary"],
                    t["status"],
                    t["assignee"],
                    t["created_at"],
                    t["updated_at"],
                    now,
                    t.get("priority"),
                    t.get("ticket_type"),
                    t.get("creator"),
                    t.get("project"),
                    t.get("team"),
                    t.get("stream"),
                    t.get("process"),
                    t.get("time_to_resolution"),
                    t.get("supplier"),
                    json.dumps(t.get("linked_keys", [])),
                    t.get("resolved_at"),
                ),
            )
        conn.commit()


def save_jira_tickets_to_db(tickets: list[dict[str, Any]], prune_missing: bool = False) -> None:
    now = utc_now()
    active_keys = [t["key"] for t in tickets]

    with get_connection() as conn:
        for t in tickets:
            conn.execute(
                """
                INSERT INTO jira_tickets (key, summary, status, assignee, created_at, updated_at, last_sync_at, priority, ticket_type, creator, project, team, stream, process, time_to_resolution, supplier, linked_keys, resolved_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(key) DO UPDATE SET
                    summary = excluded.summary,
                    status = excluded.status,
                    assignee = excluded.assignee,
                    created_at = excluded.created_at,
                    updated_at = excluded.updated_at,
                    last_sync_at = excluded.last_sync_at,
                    priority = excluded.priority,
                    ticket_type = excluded.ticket_type,
                    creator = excluded.creator,
                    project = excluded.project,
                    team = excluded.team,
                    stream = excluded.stream,
                    process = excluded.process,
                    time_to_resolution = excluded.time_to_resolution,
                    supplier = excluded.supplier,
                    linked_keys = excluded.linked_keys,
                    resolved_at = excluded.resolved_at
                """,
                (
                    t["key"],
                    t["summary"],
                    t["status"],
                    t["assignee"],
                    t["created_at"],
                    t["updated_at"],
                    now,
                    t.get("priority"),
                    t.get("ticket_type"),
                    t.get("creator"),
                    t.get("project"),
                    t.get("team"),
                    t.get("stream"),
                    t.get("process"),
                    t.get("time_to_resolution"),
                    t.get("supplier"),
                    json.dumps(t.get("linked_keys", [])),
                    t.get("resolved_at"),
                ),
            )

        # Remove any ticket that is not in the current active sync set only when
        # the caller explicitly asks for a destructive sync.
        if prune_missing and active_keys:
            placeholders = ",".join("?" for _ in active_keys)
            conn.execute(
                f"""
                DELETE FROM jira_tickets
                WHERE key NOT IN ({placeholders})
                """,
                (*active_keys,),
            )
        conn.commit()


def list_jira_tickets(
    limit: int = 50, exclude_closed: bool = True
) -> list[dict[str, Any]]:
    with get_connection() as conn:
        if exclude_closed:
            query = """
                SELECT jt.*, sa.classification AS salsa_classification
                FROM jira_tickets jt
                LEFT JOIN salsa_it_ticket_analysis sa ON UPPER(sa.ticket_key) = UPPER(jt.key)
                WHERE lower(jt.status) NOT IN ('done', 'concluído', 'resolvido', 'fechada', 'closed', 'cancelled', 'fechado')
                ORDER BY jt.updated_at DESC
                LIMIT ?
            """
        else:
            query = """
                SELECT jt.*, sa.classification AS salsa_classification
                FROM jira_tickets jt
                LEFT JOIN salsa_it_ticket_analysis sa ON UPPER(sa.ticket_key) = UPPER(jt.key)
                ORDER BY
                    CASE WHEN lower(jt.status) IN ('done', 'concluído', 'resolvido', 'fechada', 'closed', 'cancelled', 'fechado') THEN 1 ELSE 0 END,
                    jt.updated_at DESC
                LIMIT ?
            """
        rows = conn.execute(query, (limit,)).fetchall()
    return [
        {
            "key": row["key"],
            "summary": row["summary"],
            "status": row["status"],
            "assignee": row["assignee"],
            "created_at": row["created_at"],
            "updated_at": row["updated_at"],
            "last_sync_at": row["last_sync_at"],
            "priority": row["priority"],
            "ticket_type": row["ticket_type"],
            "creator": row["creator"],
            "project": row["project"],
            "team": row["team"],
            "stream": row["stream"],
            "process": row["process"],
            "time_to_resolution": row["time_to_resolution"]
            if "time_to_resolution" in row.keys()
            else "",
            "supplier": row["supplier"] if "supplier" in row.keys() else "",
            "linked_keys": json.loads(row["linked_keys"])
            if "linked_keys" in row.keys() and row["linked_keys"]
            else [],
            "resolved_at": row["resolved_at"] if "resolved_at" in row.keys() else "",
            "salsa_classification": row["salsa_classification"]
            if "salsa_classification" in row.keys() and row["salsa_classification"]
            else "",
        }
        for row in rows
    ]


def update_jira_ticket_assignee(key: str, assignee: str) -> None:
    with get_connection() as conn:
        conn.execute(
            "UPDATE jira_tickets SET assignee = ?, last_sync_at = ? WHERE key = ?",
            (assignee, utc_now(), key),
        )
        conn.commit()


def update_jira_ticket_type_db(key: str, ticket_type: str) -> None:
    with get_connection() as conn:
        conn.execute(
            "UPDATE jira_tickets SET ticket_type = ?, last_sync_at = ? WHERE key = ?",
            (ticket_type, utc_now(), key),
        )
        conn.commit()


def update_jira_ticket_status_db(key: str, status: str) -> None:
    with get_connection() as conn:
        conn.execute(
            "UPDATE jira_tickets SET status = ?, last_sync_at = ? WHERE key = ?",
            (status, utc_now(), key),
        )
        conn.commit()


def update_jira_ticket_supplier_db(key: str, supplier: str) -> None:
    with get_connection() as conn:
        conn.execute(
            "UPDATE jira_tickets SET supplier = ?, last_sync_at = ? WHERE key = ?",
            (supplier, utc_now(), key),
        )
        conn.commit()


# ---------------------------------------------------------------------------
# Auto-Trigger Log
# ---------------------------------------------------------------------------


def log_auto_trigger_entry(
    ticket_key: str,
    ticket_summary: str,
    job_id: str | None,
    status: str,
    reason: str = "",
) -> None:
    """Regista uma entrada no log do auto-trigger."""
    with get_connection() as conn:
        conn.execute(
            """
            INSERT INTO jira_auto_trigger_log
                (id, triggered_at, ticket_key, ticket_summary, job_id, status, reason)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                str(uuid.uuid4()),
                utc_now(),
                ticket_key,
                ticket_summary,
                job_id,
                status,
                reason,
            ),
        )
        conn.commit()


def list_auto_trigger_log(limit: int = 50) -> list[dict[str, Any]]:
    """Lista as entradas mais recentes do log do auto-trigger."""
    with get_connection() as conn:
        rows = conn.execute(
            """
            SELECT * FROM jira_auto_trigger_log
            ORDER BY triggered_at DESC
            LIMIT ?
            """,
            (limit,),
        ).fetchall()
    return [
        {
            "id": row["id"],
            "triggered_at": row["triggered_at"],
            "ticket_key": row["ticket_key"],
            "ticket_summary": row["ticket_summary"],
            "job_id": row["job_id"],
            "status": row["status"],
            "reason": row["reason"],
        }
        for row in rows
    ]


def has_active_job_for_ticket(
    ticket_key: str,
    updated_at: str,
    *,
    task: str = "sap_cockpit",
) -> bool:
    """
    Verifica se já existe um job ativo para o ticket na fila SAP indicada.

    O filtro por task evita que rotinas de outros fluxos contaminem a
    deduplicação do auto-trigger. Assim, um ajuste num worker não bloqueia
    a atualização dos tickets do JIRA por engano.
    """
    ticket_norm = str(ticket_key or "").strip().upper()
    if not ticket_norm:
        return False

    def _is_true(value: Any) -> bool:
        return str(value).strip().lower() in {"1", "true", "yes", "on", "sim"}

    with get_connection() as conn:
        rows = conn.execute(
            """
            SELECT task, params_json
            FROM jobs
            WHERE state IN ('pending', 'running')
              AND task = ?
            ORDER BY created_at ASC
            """,
            (task,),
        ).fetchall()

        for row in rows:
            try:
                params = json.loads(row["params_json"] or "{}")
            except Exception:
                continue

            row_ticket = str(params.get("jira_key") or "").strip().upper()
            if row_ticket != ticket_norm:
                continue

            # Apenas bloqueia se o job vier de auto-trigger; jobs manuais não
            # devem travar a sincronização do ticket.
            if _is_true(params.get("auto_triggered")):
                return True

        # Verifica se já existe entrada de sucesso no log para esta versão do ticket
        row = conn.execute(
            """
            SELECT id FROM jira_auto_trigger_log
            WHERE ticket_key = ?
              AND status = 'triggered'
              AND reason = ?
            LIMIT 1
            """,
            (ticket_norm, updated_at),
        ).fetchone()
        return row is not None


def clear_auto_trigger_log() -> None:
    """Limpa todo o histórico de execuções do auto-trigger."""
    with get_connection() as conn:
        conn.execute("DELETE FROM jira_auto_trigger_log")
        conn.commit()


def delete_auto_trigger_log_entry(entry_id: str) -> None:
    """Elimina uma entrada específica do histórico do auto-trigger."""
    with get_connection() as conn:
        conn.execute("DELETE FROM jira_auto_trigger_log WHERE id = ?", (entry_id,))
        conn.commit()


def get_latest_sap_agent_analysis(ticket_key: str) -> dict[str, Any] | None:
    """Retorna o resultado mais recente e com sucesso da análise do Agente SAP para o ticket indicado."""
    with get_connection() as conn:
        row = conn.execute(
            """
            SELECT * FROM jobs
            WHERE task = 'sap_agent_analysis'
              AND state = 'succeeded'
              AND params_json LIKE ?
            ORDER BY created_at DESC
            LIMIT 1
            """,
            (f'%"ticket_key": "{ticket_key}"%',),
        ).fetchone()
        return row_to_job(row) if row else None


# ---------------------------------------------------------------------------
# Agent Context Rules CRUD
# ---------------------------------------------------------------------------


def _row_to_rule(row: sqlite3.Row) -> dict[str, Any]:
    return {
        "id": row["id"],
        "campo": row["campo"],
        "valor": row["valor"],
        "nome_parametro": row["nome_parametro"] or "",
        "processo": row["processo"] or "",
        "subprocesso": row["subprocesso"] or "",
        "transacao_sap": row["transacao_sap"] or "",
        "notas": row["notas"] or "",
        "tags": row["tags"] or "",
        "created_at": row["created_at"],
        "updated_at": row["updated_at"],
    }


def create_agent_rule(
    campo: str,
    valor: str,
    nome_parametro: str = "",
    processo: str = "",
    subprocesso: str = "",
    transacao_sap: str = "",
    notas: str = "",
    tags: str = "",
) -> dict[str, Any]:
    """Cria uma nova regra de contexto para o Agente SAP."""
    rule_id = str(uuid.uuid4())
    now = utc_now()
    with get_connection() as conn:
        conn.execute(
            """
            INSERT INTO agent_context_rules
                (id, campo, valor, nome_parametro, processo, subprocesso, transacao_sap, notas, tags, created_at, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                rule_id,
                campo.strip(),
                valor.strip(),
                nome_parametro.strip(),
                processo.strip(),
                subprocesso.strip(),
                transacao_sap.strip(),
                notas.strip(),
                tags.strip(),
                now,
                now,
            ),
        )
        conn.commit()
    return get_agent_rule(rule_id)


def get_agent_rule(rule_id: str) -> dict[str, Any] | None:
    with get_connection() as conn:
        row = conn.execute(
            "SELECT * FROM agent_context_rules WHERE id = ?", (rule_id,)
        ).fetchone()
    return _row_to_rule(row) if row else None


def list_agent_rules() -> list[dict[str, Any]]:
    """Lista todas as regras de contexto ordenadas pelo nome do parametro."""
    with get_connection() as conn:
        rows = conn.execute(
            """
            SELECT * FROM agent_context_rules
            ORDER BY
                CASE
                    WHEN TRIM(COALESCE(nome_parametro, '')) = '' THEN 1
                    ELSE 0
                END,
                nome_parametro COLLATE NOCASE,
                campo COLLATE NOCASE,
                valor COLLATE NOCASE
            """
        ).fetchall()
    return [_row_to_rule(r) for r in rows]


def update_agent_rule(
    rule_id: str,
    campo: str,
    valor: str,
    nome_parametro: str = "",
    processo: str = "",
    subprocesso: str = "",
    transacao_sap: str = "",
    notas: str = "",
    tags: str = "",
) -> dict[str, Any] | None:
    """Actualiza uma regra de contexto existente."""
    now = utc_now()
    with get_connection() as conn:
        conn.execute(
            """
            UPDATE agent_context_rules
            SET campo = ?, valor = ?, nome_parametro = ?, processo = ?, subprocesso = ?, transacao_sap = ?, notas = ?, tags = ?, updated_at = ?
            WHERE id = ?
            """,
            (
                campo.strip(),
                valor.strip(),
                nome_parametro.strip(),
                processo.strip(),
                subprocesso.strip(),
                transacao_sap.strip(),
                notas.strip(),
                tags.strip(),
                now,
                rule_id,
            ),
        )
        conn.commit()
    return get_agent_rule(rule_id)


def delete_agent_rule(rule_id: str) -> None:
    """Elimina uma regra de contexto."""
    with get_connection() as conn:
        conn.execute("DELETE FROM agent_context_rules WHERE id = ?", (rule_id,))
        conn.commit()


def get_agent_rules_for_ticket(
    processo: str = "",
    ticket_type: str = "",
    stream: str = "",
) -> list[dict[str, Any]]:
    """
    Retorna as regras de contexto que correspondem ao ticket.
    Faz match em qualquer combinacao de campo+valor que coincida
    com os metadados fornecidos.
    """
    all_rules = list_agent_rules()
    matches: list[dict[str, Any]] = []

    field_map = {
        "IT SALSA - Categoria SAP": processo,
        "Tipo de Ticket": ticket_type,
        "Stream": stream,
    }

    for rule in all_rules:
        field_value = field_map.get(rule["campo"], "")
        if field_value and rule["valor"].strip().lower() == field_value.strip().lower():
            matches.append(rule)

    return matches


def get_transacao_by_processo(categoria_sap: str) -> str:
    """
    Procura a Transacao SAP correspondente a Categoria SAP do ticket.

    Logica:
      1. Percorre todas as regras de contexto do Agente SAP.
      2. Encontra a primeira regra onde a coluna processo corresponde
         (case-insensitive) ao valor de categoria_sap fornecido.
      3. Devolve o valor de transacao_sap dessa regra, ou string vazia se nao encontrar.

    Isto e usado ao analisar um ticket: o valor do campo
    IT SALSA - Categoria SAP e pesquisado na coluna Processo das Definicoes
    e a Transacao SAP correspondente e preenchida automaticamente nos
    Sinais Identificados.
    """
    if not categoria_sap or not categoria_sap.strip():
        return ""

    categoria_norm = categoria_sap.strip().lower()
    all_rules = list_agent_rules()

    for rule in all_rules:
        processo_val = (rule.get("processo") or "").strip().lower()
        if processo_val and processo_val == categoria_norm:
            transacao = (rule.get("transacao_sap") or "").strip()
            if transacao:
                return transacao

    return ""


def append_jira_ticket_linked_key(ticket_key: str, linked_key: str) -> list[str]:
    """Adiciona uma chave linkada (ex.: SAP-170) ao campo linked_keys do ticket em jira_tickets."""
    tk = str(ticket_key or "").strip().upper()
    lk = str(linked_key or "").strip().upper()
    if not tk or not lk:
        return []
    with get_connection() as conn:
        row = conn.execute("SELECT linked_keys FROM jira_tickets WHERE key = ?", (tk,)).fetchone()
        existing: list[str] = []
        if row and row["linked_keys"]:
            try:
                parsed = json.loads(row["linked_keys"])
                if isinstance(parsed, list):
                    existing = [str(x).strip().upper() for x in parsed if str(x).strip()]
            except Exception:
                existing = []
        if lk not in existing:
            existing.append(lk)
        conn.execute(
            "UPDATE jira_tickets SET linked_keys = ? WHERE key = ?",
            (json.dumps(existing, ensure_ascii=False), tk),
        )
        conn.commit()
    return existing
