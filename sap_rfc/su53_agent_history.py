# -*- coding: utf-8 -*-
"""
Persistência de histórico e controlo de duplicados para o SU53_AGENT.

Armazena cada execução e cada ocorrência única de falha de autorização em SQLite,
garantindo idempotência e classificação determinística:
  - NOVA: falha identificada pela primeira vez no histórico.
  - RECORRENTE: falha já registada anteriormente que voltou a ocorrer com novo
    timestamp/evento SAP.
  - SEM_ALTERACAO: ocorrência já registada anteriormente e novamente observada
    com o mesmo timestamp/evento (ex.: buffer SU53 ainda não limpo ou reexecução
    sobre os mesmos dados).

A ausência de uma falha numa execução posterior nunca é interpretada
automaticamente como autorização corrigida.
"""

from __future__ import annotations

import hashlib
import json
import sqlite3
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple


CLASSIFICACAO_NOVA = "NOVA"
CLASSIFICACAO_RECORRENTE = "RECORRENTE"
CLASSIFICACAO_SEM_ALTERACAO = "SEM_ALTERACAO"


def _norm(value: Any) -> str:
    if value is None:
        return ""
    return " ".join(str(value).strip().upper().split())


def normalize_fields_for_key(campos: Iterable[Tuple[Any, Any]] | None) -> List[Tuple[str, str]]:
    """Normaliza e ordena pares (campo, valor) excluindo DUMMYFIELD."""
    normalized: List[Tuple[str, str]] = []
    for item in campos or []:
        if isinstance(item, dict):
            field_name = _norm(item.get("campo") or item.get("field"))
            field_val = _norm(item.get("valor") or item.get("value"))
        elif isinstance(item, (list, tuple)) and len(item) >= 2:
            field_name = _norm(item[0])
            field_val = _norm(item[1])
        else:
            continue
        if not field_name or field_name == "DUMMYFIELD":
            continue
        normalized.append((field_name, field_val))
    normalized.sort()
    return normalized


def build_finding_key(finding: Dict[str, Any]) -> str:
    """
    Constrói chave composta determinística (SHA-256) baseada nos dados reais da
    ocorrência. Nunca depende apenas do utilizador ou do objeto de autorização.
    """
    campos_norm = normalize_fields_for_key(finding.get("campos"))
    key_payload = {
        "sistema": _norm(finding.get("sistema")),
        "mandante": _norm(finding.get("mandante")),
        "departamento": _norm(finding.get("departamento")),
        "usuario": _norm(finding.get("usuario")),
        "objeto": _norm(finding.get("objeto")),
        "transacao": _norm(finding.get("transacao")),
        "programa": _norm(finding.get("programa")),
        "rc": int(finding.get("rc") or 0),
        "campos": campos_norm,
    }
    raw = json.dumps(key_payload, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def _event_signature(finding: Dict[str, Any]) -> str:
    """Assinatura do evento específico (data/hora/timestamp SAP) para distinguir recorrência de inalterado."""
    ts = str(finding.get("timestamp_sap") or "").strip()
    dt = str(finding.get("data_hora") or "").strip()
    srv = _norm(finding.get("servidor"))
    return f"{ts}|{dt}|{srv}"


class Su53HistoryStore:
    """Repositório SQLite persistente para histórico e deduplicação do SU53_AGENT."""

    def __init__(self, db_path: Path | str):
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._init_schema()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path), timeout=30.0)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA journal_mode=WAL;")
        conn.execute("PRAGMA foreign_keys=ON;")
        return conn

    def _init_schema(self) -> None:
        with self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS su53_runs (
                    run_id TEXT PRIMARY KEY,
                    started_at TEXT NOT NULL,
                    finished_at TEXT,
                    sistema TEXT NOT NULL,
                    mandante TEXT NOT NULL,
                    status TEXT NOT NULL,
                    total_departamentos INTEGER NOT NULL DEFAULT 0,
                    departamentos_analisados INTEGER NOT NULL DEFAULT 0,
                    utilizadores_analisados INTEGER NOT NULL DEFAULT 0,
                    total_falhas INTEGER NOT NULL DEFAULT 0,
                    novas_falhas INTEGER NOT NULL DEFAULT 0,
                    falhas_recorrentes INTEGER NOT NULL DEFAULT 0,
                    falhas_sem_alteracao INTEGER NOT NULL DEFAULT 0,
                    total_erros_tecnicos INTEGER NOT NULL DEFAULT 0,
                    report_md_path TEXT,
                    report_json_path TEXT
                );

                CREATE TABLE IF NOT EXISTS su53_occurrences (
                    fingerprint TEXT PRIMARY KEY,
                    sistema TEXT NOT NULL,
                    mandante TEXT NOT NULL,
                    departamento TEXT NOT NULL,
                    usuario TEXT NOT NULL,
                    nome_utilizador TEXT NOT NULL DEFAULT '',
                    objeto TEXT NOT NULL,
                    transacao TEXT NOT NULL DEFAULT '',
                    programa TEXT NOT NULL DEFAULT '',
                    rc INTEGER NOT NULL DEFAULT 0,
                    campos_json TEXT NOT NULL,
                    first_seen_at TEXT NOT NULL,
                    first_run_id TEXT NOT NULL,
                    last_seen_at TEXT NOT NULL,
                    last_run_id TEXT NOT NULL,
                    last_event_signature TEXT NOT NULL DEFAULT '',
                    seen_count INTEGER NOT NULL DEFAULT 1,
                    recurrence_count INTEGER NOT NULL DEFAULT 0,
                    last_payload_json TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS su53_run_findings (
                    run_id TEXT NOT NULL,
                    fingerprint TEXT NOT NULL,
                    classificacao TEXT NOT NULL,
                    event_signature TEXT NOT NULL DEFAULT '',
                    observed_at TEXT NOT NULL,
                    PRIMARY KEY (run_id, fingerprint),
                    FOREIGN KEY (run_id) REFERENCES su53_runs(run_id) ON DELETE CASCADE,
                    FOREIGN KEY (fingerprint) REFERENCES su53_occurrences(fingerprint) ON DELETE CASCADE
                );

                CREATE INDEX IF NOT EXISTS idx_su53_occ_dep_user
                    ON su53_occurrences (departamento, usuario);
                """
            )

    def has_previous_runs(self) -> bool:
        with self._connect() as conn:
            row = conn.execute("SELECT COUNT(1) AS cnt FROM su53_runs").fetchone()
            return bool(row and row["cnt"] > 0)

    def register_run_and_classify(
        self,
        *,
        run_id: str,
        started_at: str,
        finished_at: str,
        sistema: str,
        mandante: str,
        status: str,
        findings: List[Dict[str, Any]],
        total_departamentos: int,
        departamentos_analisados: int,
        utilizadores_analisados: int,
        total_erros_tecnicos: int,
        report_md_path: Optional[str] = None,
        report_json_path: Optional[str] = None,
    ) -> List[Dict[str, Any]]:
        """
        Regista a execução, classifica cada falha contra o histórico existente
        e persiste tudo numa única transação atómica (idempotente para chaves repetidas
        na mesma execução).
        """
        classified: List[Dict[str, Any]] = []
        dedup_in_run: Dict[str, Dict[str, Any]] = {}

        for raw in findings:
            item = dict(raw)
            fp = build_finding_key(item)
            item["fingerprint"] = fp
            # Se a mesma chave aparecer mais que uma vez no mesmo run, manter a mais recente
            if fp not in dedup_in_run:
                dedup_in_run[fp] = item
            else:
                prev_ts = str(dedup_in_run[fp].get("timestamp_sap") or "")
                curr_ts = str(item.get("timestamp_sap") or "")
                if curr_ts > prev_ts:
                    dedup_in_run[fp] = item

        with self._connect() as conn:
            # Inserir ou atualizar registo do run antes das foreign keys
            conn.execute(
                """
                INSERT OR REPLACE INTO su53_runs (
                    run_id, started_at, finished_at, sistema, mandante, status,
                    total_departamentos, departamentos_analisados, utilizadores_analisados,
                    total_falhas, novas_falhas, falhas_recorrentes, falhas_sem_alteracao,
                    total_erros_tecnicos, report_md_path, report_json_path
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 0, 0, 0, 0, ?, ?, ?)
                """,
                (
                    run_id,
                    started_at,
                    finished_at,
                    sistema,
                    mandante,
                    status,
                    total_departamentos,
                    departamentos_analisados,
                    utilizadores_analisados,
                    total_erros_tecnicos,
                    report_md_path,
                    report_json_path,
                ),
            )

            counts = {
                CLASSIFICACAO_NOVA: 0,
                CLASSIFICACAO_RECORRENTE: 0,
                CLASSIFICACAO_SEM_ALTERACAO: 0,
            }

            for fp, item in dedup_in_run.items():
                ev_sig = _event_signature(item)
                existing = conn.execute(
                    """
                    SELECT first_seen_at, first_run_id, last_seen_at, last_run_id,
                           last_event_signature, seen_count, recurrence_count
                    FROM su53_occurrences
                    WHERE fingerprint = ?
                    """,
                    (fp,),
                ).fetchone()

                campos_json = json.dumps(
                    normalize_fields_for_key(item.get("campos")), ensure_ascii=False
                )
                payload_json = json.dumps(item, ensure_ascii=False, default=str)

                if existing is None:
                    classificacao = CLASSIFICACAO_NOVA
                    first_seen_at = finished_at
                    seen_count = 1
                    recurrence_count = 0
                    conn.execute(
                        """
                        INSERT INTO su53_occurrences (
                            fingerprint, sistema, mandante, departamento, usuario,
                            nome_utilizador, objeto, transacao, programa, rc, campos_json,
                            first_seen_at, first_run_id, last_seen_at, last_run_id,
                            last_event_signature, seen_count, recurrence_count, last_payload_json
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            fp,
                            _norm(item.get("sistema")),
                            _norm(item.get("mandante")),
                            str(item.get("departamento") or ""),
                            _norm(item.get("usuario")),
                            str(item.get("nome_utilizador") or ""),
                            _norm(item.get("objeto")),
                            _norm(item.get("transacao")),
                            str(item.get("programa") or ""),
                            int(item.get("rc") or 0),
                            campos_json,
                            finished_at,
                            run_id,
                            finished_at,
                            run_id,
                            ev_sig,
                            seen_count,
                            recurrence_count,
                            payload_json,
                        ),
                    )
                else:
                    prev_sig = str(existing["last_event_signature"] or "")
                    first_seen_at = str(existing["first_seen_at"])
                    if ev_sig and prev_sig and ev_sig != prev_sig:
                        classificacao = CLASSIFICACAO_RECORRENTE
                        recurrence_count = int(existing["recurrence_count"]) + 1
                    else:
                        classificacao = CLASSIFICACAO_SEM_ALTERACAO
                        recurrence_count = int(existing["recurrence_count"])

                    seen_count = int(existing["seen_count"]) + 1
                    conn.execute(
                        """
                        UPDATE su53_occurrences
                        SET nome_utilizador = ?,
                            last_seen_at = ?,
                            last_run_id = ?,
                            last_event_signature = ?,
                            seen_count = ?,
                            recurrence_count = ?,
                            last_payload_json = ?
                        WHERE fingerprint = ?
                        """,
                        (
                            str(item.get("nome_utilizador") or ""),
                            finished_at,
                            run_id,
                            ev_sig or prev_sig,
                            seen_count,
                            recurrence_count,
                            payload_json,
                            fp,
                        ),
                    )

                conn.execute(
                    """
                    INSERT OR REPLACE INTO su53_run_findings (
                        run_id, fingerprint, classificacao, event_signature, observed_at
                    ) VALUES (?, ?, ?, ?, ?)
                    """,
                    (run_id, fp, classificacao, ev_sig, finished_at),
                )

                counts[classificacao] += 1
                item["classificacao"] = classificacao
                item["primeira_detecao"] = first_seen_at
                item["vezes_observada"] = seen_count
                item["contagem_recorrencias"] = recurrence_count
                classified.append(item)

            conn.execute(
                """
                UPDATE su53_runs
                SET total_falhas = ?,
                    novas_falhas = ?,
                    falhas_recorrentes = ?,
                    falhas_sem_alteracao = ?
                WHERE run_id = ?
                """,
                (
                    len(classified),
                    counts[CLASSIFICACAO_NOVA],
                    counts[CLASSIFICACAO_RECORRENTE],
                    counts[CLASSIFICACAO_SEM_ALTERACAO],
                    run_id,
                ),
            )

        return classified

    def update_run_report_paths(
        self,
        run_id: str,
        *,
        report_md_path: Optional[str],
        report_json_path: Optional[str],
    ) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                UPDATE su53_runs
                SET report_md_path = ?, report_json_path = ?
                WHERE run_id = ?
                """,
                (report_md_path, report_json_path, run_id),
            )

    def get_occurrence_count(self) -> int:
        with self._connect() as conn:
            row = conn.execute("SELECT COUNT(1) AS cnt FROM su53_occurrences").fetchone()
            return int(row["cnt"]) if row else 0

    def get_run_count(self) -> int:
        with self._connect() as conn:
            row = conn.execute("SELECT COUNT(1) AS cnt FROM su53_runs").fetchone()
            return int(row["cnt"]) if row else 0
