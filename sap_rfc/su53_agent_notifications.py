# -*- coding: utf-8 -*-
"""
Módulo independente de notificações nativas Windows para o SU53_AGENT.

Características:
  - Utiliza Windows-Toasts (WinRT nativo do Windows, zero PowerShell).
  - Não altera o processo original Pesquisa_Erros_SU53.py nem a lógica SAP.
  - Reutiliza a base SQLite existente para persistência e controlo de duplicados
    (sobrevive a reinícios do computador).
  - Consome exclusivamente o `agent_summary` sanitizado (zero nomes de
    colaboradores, zero credenciais, zero valores sensíveis nos popups).
  - Botão nativo "Abrir relatório" que abre exclusivamente o relatório local
    correspondente à execução notificada.
  - Resiliência total: qualquer falha na notificação é registada separadamente
    e nunca interrompe nem altera o resultado da recolha SAP.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import logging
import os
import sqlite3
import sys
import uuid
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from sap_rfc.su53_agent_history import (
    CLASSIFICACAO_NOVA,
    CLASSIFICACAO_RECORRENTE,
)

APP_DISPLAY_NAME = "SAP — Monitorização SU53"

EVENT_NOVAS_FALHAS = "NOVAS_FALHAS"
EVENT_NOVAS_RECORRENCIAS = "NOVAS_RECORRENCIAS"
EVENT_ERRO_TECNICO = "ERRO_TECNICO"
EVENT_EXECUCAO_INCOMPLETA = "EXECUCAO_INCOMPLETA"
EVENT_RECUPERACAO = "RECUPERACAO"
EVENT_MISTO = "MISTO"
EVENT_NENHUM = "NENHUM"


def _env_bool(name: str, default: bool) -> bool:
    raw = os.getenv(name)
    if raw is None or not raw.strip():
        return default
    return raw.strip().lower() in ("1", "true", "sim", "yes", "on")


@dataclass
class Su53NotificationConfig:
    """Configuração das notificações nativas Windows do SU53_AGENT."""

    enabled: bool = True
    notify_new_failures: bool = True
    notify_new_recurrences: bool = True
    notify_technical_errors: bool = True
    notify_recovery: bool = True
    sound_enabled: bool = False
    app_name: str = APP_DISPLAY_NAME

    @classmethod
    def from_env(cls) -> "Su53NotificationConfig":
        return cls(
            enabled=_env_bool("SU53_NOTIFY_ENABLED", True),
            notify_new_failures=_env_bool("SU53_NOTIFY_NEW_FAILURES", True),
            notify_new_recurrences=_env_bool("SU53_NOTIFY_RECURRENCES", True),
            notify_technical_errors=_env_bool("SU53_NOTIFY_ERRORS", True),
            notify_recovery=_env_bool("SU53_NOTIFY_RECOVERY", True),
            sound_enabled=_env_bool("SU53_NOTIFY_SOUND", False),
        )


def _validate_local_report_uri(report_md_path: Optional[str]) -> Optional[str]:
    """
    Valida que o relatório é um ficheiro local existente (.md/.json) e devolve
    o respetivo URI `file:///...` para o botão "Abrir relatório".
    """
    if not report_md_path:
        return None
    try:
        path = Path(report_md_path).resolve()
        if not path.is_file():
            return None
        if path.suffix.lower() not in (".md", ".json", ".txt"):
            return None
        return path.as_uri()
    except Exception:
        return None


def build_error_signature(result: Dict[str, Any]) -> str:
    """Assinatura determinística do estado de erro técnico para evitar alertas repetidos."""
    resumo = result.get("resumo_executivo") or {}
    erros = result.get("erros_execucao") or {}
    estado = str(resumo.get("estado_final") or "")

    compact_errors: Dict[str, Any] = {}
    for bucket in (
        "erros_ligacao",
        "erros_autenticacao",
        "timeouts",
        "falhas_tecnicas_recolha",
        "departamentos_nao_analisados",
        "outras_limitacoes",
    ):
        items = erros.get(bucket) or []
        if items:
            normalized_items = sorted(
                json.dumps(
                    {k: v for k, v in it.items() if k != "inicio"} if isinstance(it, dict) else str(it),
                    ensure_ascii=False,
                    sort_keys=True,
                )
                for it in items
            )
            compact_errors[bucket] = normalized_items

    payload = {"estado": estado, "erros": compact_errors}
    raw = json.dumps(payload, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def _extract_notifiable_occurrence_keys(result: Dict[str, Any]) -> Tuple[List[str], List[str]]:
    """Extrai identificadores únicos (fingerprint + timestamp) de novas falhas e recorrências."""
    novas_keys: List[str] = []
    rec_keys: List[str] = []
    for f in result.get("falhas") or []:
        cls = f.get("classificacao")
        fp = str(f.get("fingerprint") or "")
        ts = str(f.get("timestamp_sap") or f.get("data_hora") or "")
        key = f"{fp}|{ts}"
        if cls == CLASSIFICACAO_NOVA:
            novas_keys.append(key)
        elif cls == CLASSIFICACAO_RECORRENTE:
            rec_keys.append(key)
    novas_keys.sort()
    rec_keys.sort()
    return novas_keys, rec_keys


def _build_recurrences_by_department(result: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Resumo sanitizado por departamento para falhas recorrentes (sem nomes/valores sensíveis)."""
    dep_map: Dict[str, Dict[str, Any]] = {}
    for f in result.get("falhas") or []:
        if f.get("classificacao") != CLASSIFICACAO_RECORRENTE:
            continue
        dep = str(f.get("departamento") or "N/D")
        bucket = dep_map.setdefault(
            dep,
            {"departamento": dep, "recorrentes": 0, "objetos": set(), "transacoes": set()},
        )
        bucket["recorrentes"] += 1
        if f.get("objeto"):
            bucket["objetos"].add(str(f["objeto"]))
        if f.get("transacao"):
            bucket["transacoes"].add(str(f["transacao"]))

    return [
        {
            "departamento": item["departamento"],
            "recorrentes": item["recorrentes"],
            "objetos": sorted(item["objetos"]),
            "transacoes": sorted(item["transacoes"]),
        }
        for item in sorted(dep_map.values(), key=lambda x: (-x["recorrentes"], x["departamento"]))
    ]


class Su53NotificationStore:
    """Persistência de estado e histórico de notificações na mesma base SQLite do SU53_AGENT."""

    def __init__(self, db_path: Path | str):
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._init_schema()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path), timeout=30.0)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA journal_mode=WAL;")
        return conn

    def _init_schema(self) -> None:
        with self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS su53_notifications (
                    notification_id TEXT PRIMARY KEY,
                    run_id TEXT NOT NULL UNIQUE,
                    dedup_key TEXT NOT NULL,
                    event_type TEXT NOT NULL,
                    title TEXT NOT NULL,
                    body TEXT NOT NULL,
                    report_md_path TEXT,
                    delivered INTEGER NOT NULL DEFAULT 0,
                    error_message TEXT,
                    occurrences_json TEXT NOT NULL DEFAULT '[]',
                    created_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS su53_notification_state (
                    id INTEGER PRIMARY KEY CHECK (id = 1),
                    baseline_established INTEGER NOT NULL DEFAULT 0,
                    last_run_id TEXT,
                    last_valid_run_id TEXT,
                    last_status TEXT,
                    last_error_signature TEXT,
                    last_notified_error_signature TEXT,
                    updated_at TEXT NOT NULL
                );

                CREATE INDEX IF NOT EXISTS idx_su53_notif_dedup
                    ON su53_notifications (dedup_key, delivered);
                """
            )

    def get_state(self) -> Dict[str, Any]:
        with self._connect() as conn:
            row = conn.execute("SELECT * FROM su53_notification_state WHERE id = 1").fetchone()
            if row is None:
                return {
                    "baseline_established": False,
                    "last_run_id": None,
                    "last_valid_run_id": None,
                    "last_status": None,
                    "last_error_signature": None,
                    "last_notified_error_signature": None,
                }
            return {
                "baseline_established": bool(row["baseline_established"]),
                "last_run_id": row["last_run_id"],
                "last_valid_run_id": row["last_valid_run_id"],
                "last_status": row["last_status"],
                "last_error_signature": row["last_error_signature"],
                "last_notified_error_signature": row["last_notified_error_signature"],
            }

    def has_delivered_run_or_dedup(self, run_id: str, dedup_key: str) -> bool:
        with self._connect() as conn:
            row = conn.execute(
                """
                SELECT 1 FROM su53_notifications
                WHERE run_id = ? OR (dedup_key = ? AND delivered = 1)
                LIMIT 1
                """,
                (run_id, dedup_key),
            ).fetchone()
            return row is not None

    def record_notification(
        self,
        *,
        run_id: str,
        dedup_key: str,
        event_type: str,
        title: str,
        body: str,
        report_md_path: Optional[str],
        delivered: bool,
        error_message: Optional[str],
        occurrences: List[str],
    ) -> str:
        notification_id = f"notif_{uuid.uuid4().hex[:12]}"
        now_iso = datetime.now().astimezone().isoformat(timespec="seconds")
        with self._connect() as conn:
            conn.execute(
                """
                INSERT OR REPLACE INTO su53_notifications (
                    notification_id, run_id, dedup_key, event_type, title, body,
                    report_md_path, delivered, error_message, occurrences_json, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    notification_id,
                    run_id,
                    dedup_key,
                    event_type,
                    title,
                    body,
                    report_md_path,
                    1 if delivered else 0,
                    error_message,
                    json.dumps(occurrences, ensure_ascii=False),
                    now_iso,
                ),
            )
        return notification_id

    def save_state(
        self,
        *,
        baseline_established: bool,
        last_run_id: str,
        last_valid_run_id: Optional[str],
        last_status: str,
        last_error_signature: Optional[str],
        last_notified_error_signature: Optional[str],
    ) -> None:
        now_iso = datetime.now().astimezone().isoformat(timespec="seconds")
        with self._connect() as conn:
            conn.execute(
                """
                INSERT OR REPLACE INTO su53_notification_state (
                    id, baseline_established, last_run_id, last_valid_run_id,
                    last_status, last_error_signature, last_notified_error_signature, updated_at
                ) VALUES (1, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    1 if baseline_established else 0,
                    last_run_id,
                    last_valid_run_id,
                    last_status,
                    last_error_signature,
                    last_notified_error_signature,
                    now_iso,
                ),
            )

    def get_notification_count(self, *, delivered_only: bool = False) -> int:
        with self._connect() as conn:
            sql = "SELECT COUNT(1) AS cnt FROM su53_notifications"
            if delivered_only:
                sql += " WHERE delivered = 1"
            row = conn.execute(sql).fetchone()
            return int(row["cnt"]) if row else 0


def build_toast_content(
    *,
    event_type: str,
    result: Dict[str, Any],
    recovery_flag: bool = False,
) -> Tuple[str, List[str]]:
    """
    Constrói título e linhas sanitizadas da notificação a partir do `agent_summary`.
    Nunca inclui nomes de colaboradores, credenciais nem valores sensíveis.
    """
    summary = result.get("agent_summary") or {}
    sistema = str(summary.get("sistema") or "PRD")
    sid = str(summary.get("sid") or "").strip()
    mandante = str(summary.get("mandante") or "N/D")
    env_str = f"{sistema}/{sid}/{mandante}" if (sid and sid != "N/D") else f"{sistema}/{mandante}"

    novas = int(summary.get("novas_falhas") or 0)
    recorrentes = int(summary.get("falhas_recorrentes") or 0)
    estado = str(summary.get("estado_final") or "DESCONHECIDO")
    deps_ok = int(summary.get("departamentos_analisados") or 0)
    deps_tot = int(summary.get("departamentos_encontrados") or 0)
    erros_tec = int(summary.get("erros_tecnicos") or 0)

    # Título consolidado
    if novas > 0:
        title = f"SU53 — {novas} novas falhas" if novas != 1 else "SU53 — 1 nova falha"
    elif recorrentes > 0:
        title = f"SU53 — {recorrentes} falhas recorrentes" if recorrentes != 1 else "SU53 — 1 falha recorrente"
    elif event_type == EVENT_RECUPERACAO:
        title = "SU53 — Monitorização recuperada"
    elif event_type == EVENT_EXECUCAO_INCOMPLETA:
        title = "SU53 — Execução incompleta"
    else:
        title = f"SU53 — Alerta técnico ({estado})"

    lines: List[str] = [f"Sistema: {env_str}"]

    if recovery_flag:
        lines.append("Recuperação: ligação e recolha normalizadas após erro anterior.")

    if novas > 0:
        deps_novas = summary.get("resumo_por_departamento_novas") or []
        dep_parts = [f"{d['departamento']} ({d['novas_falhas']})" for d in deps_novas[:3]]
        if len(deps_novas) > 3:
            dep_parts.append(f"+{len(deps_novas) - 3} dep.")
        objetos = sorted({o for d in deps_novas for o in (d.get("objetos") or [])})
        transacoes = sorted({t for d in deps_novas for t in (d.get("transacoes") or [])})

        lines.append(f"Departamentos: {', '.join(dep_parts) if dep_parts else 'N/D'}")
        lines.append(
            f"Objetos: {', '.join(objetos[:4]) + ('...' if len(objetos) > 4 else '') if objetos else 'N/D'} | "
            f"Transações: {', '.join(transacoes[:4]) + ('...' if len(transacoes) > 4 else '') if transacoes else 'N/D'}"
        )

    if recorrentes > 0:
        rec_deps = _build_recurrences_by_department(result)
        rec_parts = [f"{d['departamento']} ({d['recorrentes']})" for d in rec_deps[:3]]
        lines.append(f"Recorrentes ({recorrentes}): {', '.join(rec_parts) if rec_parts else 'N/D'}")

    if estado != "SUCESSO":
        lines.append(f"Estado: {estado} | Departamentos: {deps_ok}/{deps_tot} | Erros técnicos: {erros_tec}")

    return title, lines


def send_windows_toast(
    *,
    app_name: str,
    title: str,
    lines: List[str],
    report_uri: Optional[str],
    sound_enabled: bool = False,
) -> None:
    """
    Apresenta uma notificação nativa do Windows via Windows-Toasts (WinRT),
    sem PowerShell, sem bloquear outras aplicações e sem alterar o Registry.
    """
    from windows_toasts import (
        AudioSource,
        InteractableWindowsToaster,
        Toast,
        ToastAudio,
        ToastButton,
    )

    toaster = InteractableWindowsToaster(applicationText=app_name)
    toast = Toast(
        text_fields=[title, *lines],
        audio=ToastAudio(sound=AudioSource.Default, silent=not sound_enabled),
        launch_action=report_uri,
    )
    if report_uri:
        toast.AddAction(ToastButton(content="Abrir relatório", launch=report_uri))
    toaster.show_toast(toast)


def evaluate_and_notify(
    result: Dict[str, Any],
    *,
    db_path: Path | str,
    config: Optional[Su53NotificationConfig] = None,
    sender: Optional[Callable[..., None]] = None,
    logger: Optional[logging.Logger] = None,
) -> Dict[str, Any]:
    """
    Avalia as regras de notificação comparando com o estado persistido em SQLite,
    envia uma única notificação consolidada quando existem alterações relevantes
    e regista o resultado de forma isolada (resiliência total).
    """
    cfg = config or Su53NotificationConfig.from_env()
    log = logger or logging.getLogger("su53_agent.notifications")

    if not cfg.enabled:
        return {
            "enabled": False,
            "should_notify": False,
            "notified": False,
            "event_type": EVENT_NENHUM,
            "reason": "Notificações desativadas na configuração.",
            "error": None,
        }

    try:
        store = Su53NotificationStore(db_path)
        prev = store.get_state()

        run_id = str(result.get("run_id") or "")
        summary = result.get("agent_summary") or {}
        estado = str(summary.get("estado_final") or "DESCONHECIDO")
        completa = bool(summary.get("execucao_completa", estado == "SUCESSO"))
        novas = int(summary.get("novas_falhas") or 0)
        recorrentes = int(summary.get("falhas_recorrentes") or 0)
        report_md = (result.get("artefactos") or {}).get("report_md")

        novas_keys, rec_keys = _extract_notifiable_occurrence_keys(result)
        is_valid_run = estado == "SUCESSO" and completa
        prev_was_error = bool(prev["last_status"] and prev["last_status"] != "SUCESSO")
        baseline_established = bool(prev["baseline_established"])

        # 1. Primeira execução válida -> estabelecer referência inicial sem alertas retroativos
        if not baseline_established and is_valid_run:
            store.save_state(
                baseline_established=True,
                last_run_id=run_id,
                last_valid_run_id=run_id,
                last_status=estado,
                last_error_signature=None,
                last_notified_error_signature=None,
            )
            return {
                "enabled": True,
                "should_notify": False,
                "notified": False,
                "event_type": EVENT_NENHUM,
                "reason": "Primeira execução válida: referência inicial estabelecida sem alertas retroativos.",
                "error": None,
            }

        triggers: List[str] = []
        recovery_flag = False
        error_sig: Optional[str] = None
        next_notified_error_sig = prev["last_notified_error_signature"]

        # 2. Recuperação após erro técnico anterior
        if is_valid_run and prev_was_error and cfg.notify_recovery:
            triggers.append(EVENT_RECUPERACAO)
            recovery_flag = True
            next_notified_error_sig = None

        # 3. Erro técnico / execução incompleta
        if not is_valid_run:
            error_sig = build_error_signature(result)
            if cfg.notify_technical_errors:
                if error_sig != prev["last_notified_error_signature"]:
                    ev = EVENT_EXECUCAO_INCOMPLETA if estado == "CONCLUIDO_COM_ERROS" else EVENT_ERRO_TECNICO
                    triggers.append(ev)

        # 4. Novas falhas de autorização
        if novas > 0 and cfg.notify_new_failures:
            triggers.append(EVENT_NOVAS_FALHAS)

        # 5. Novas ocorrências de falhas conhecidas (RECORRENTE)
        if recorrentes > 0 and cfg.notify_new_recurrences:
            triggers.append(EVENT_NOVAS_RECORRENCIAS)

        # Sem alterações relevantes -> atualizar estado sem notificar
        if not triggers:
            store.save_state(
                baseline_established=baseline_established or is_valid_run,
                last_run_id=run_id,
                last_valid_run_id=run_id if is_valid_run else prev["last_valid_run_id"],
                last_status=estado,
                last_error_signature=error_sig,
                last_notified_error_signature=None if is_valid_run else next_notified_error_sig,
            )
            reason = (
                "O mesmo erro técnico já foi notificado anteriormente e permanece inalterado."
                if (not is_valid_run and error_sig == prev["last_notified_error_signature"])
                else "Sem alterações relevantes relativamente à execução anterior."
            )
            return {
                "enabled": True,
                "should_notify": False,
                "notified": False,
                "event_type": EVENT_NENHUM,
                "reason": reason,
                "error": None,
            }

        event_type = triggers[0] if len(triggers) == 1 else EVENT_MISTO
        occurrences = novas_keys + rec_keys
        dedup_payload = {
            "event_type": event_type,
            "triggers": sorted(triggers),
            "occurrences": occurrences,
            "error_sig": error_sig or "",
            "recovery_from": prev["last_run_id"] if recovery_flag else "",
        }
        dedup_key = hashlib.sha256(
            json.dumps(dedup_payload, ensure_ascii=False, sort_keys=True).encode("utf-8")
        ).hexdigest()

        # Prevenção de duplicados persistida
        if store.has_delivered_run_or_dedup(run_id, dedup_key):
            store.save_state(
                baseline_established=baseline_established or is_valid_run,
                last_run_id=run_id,
                last_valid_run_id=run_id if is_valid_run else prev["last_valid_run_id"],
                last_status=estado,
                last_error_signature=error_sig,
                last_notified_error_signature=None if is_valid_run else next_notified_error_sig,
            )
            return {
                "enabled": True,
                "should_notify": False,
                "notified": False,
                "event_type": event_type,
                "reason": "Notificação suprimida: evento já notificado anteriormente.",
                "error": None,
            }

        title, lines = build_toast_content(
            event_type=event_type,
            result=result,
            recovery_flag=recovery_flag,
        )
        body = "\n".join(lines)
        report_uri = _validate_local_report_uri(report_md)
        dispatch_fn = sender or send_windows_toast

        delivered = False
        err_msg: Optional[str] = None
        try:
            dispatch_fn(
                app_name=cfg.app_name,
                title=title,
                lines=lines,
                report_uri=report_uri,
                sound_enabled=cfg.sound_enabled,
            )
            delivered = True
        except Exception as exc_send:
            err_msg = f"{exc_send.__class__.__name__}: {exc_send}"
            log.warning("Falha ao apresentar notificação Windows (recolha SAP intacta): %s", err_msg)

        notif_id = store.record_notification(
            run_id=run_id,
            dedup_key=dedup_key,
            event_type=event_type,
            title=title,
            body=body,
            report_md_path=report_md,
            delivered=delivered,
            error_message=err_msg,
            occurrences=occurrences,
        )

        # Só marcar erro como "já notificado" se o envio teve sucesso
        if not is_valid_run and delivered:
            next_notified_error_sig = error_sig
        elif is_valid_run:
            next_notified_error_sig = None

        store.save_state(
            baseline_established=baseline_established or is_valid_run,
            last_run_id=run_id,
            last_valid_run_id=run_id if is_valid_run else prev["last_valid_run_id"],
            last_status=estado,
            last_error_signature=error_sig,
            last_notified_error_signature=next_notified_error_sig,
        )

        return {
            "enabled": True,
            "should_notify": True,
            "notified": delivered,
            "notification_id": notif_id,
            "event_type": event_type,
            "title": title,
            "report_uri": report_uri,
            "reason": "Notificação apresentada." if delivered else "Falha ao apresentar notificação Windows.",
            "error": err_msg,
        }
    except Exception as exc_outer:
        err_str = f"{exc_outer.__class__.__name__}: {exc_outer}"
        log.warning("Erro isolado no módulo de notificações (recolha SAP intacta): %s", err_str)
        return {
            "enabled": cfg.enabled,
            "should_notify": False,
            "notified": False,
            "event_type": EVENT_NENHUM,
            "reason": "Erro isolado no módulo de notificações.",
            "error": err_str,
        }


def run_visual_notification_test(
    *,
    output_dir: Path | str,
    sound_enabled: bool = False,
    sender: Optional[Callable[..., None]] = None,
) -> Dict[str, Any]:
    """
    Executa um teste visual local do popup Windows SEM qualquer ligação ao SAP
    e sem alterar o histórico SQLite de produção.
    """
    out_path = Path(output_dir)
    out_path.mkdir(parents=True, exist_ok=True)
    preview_md = out_path / "test_notification_preview.md"
    now_iso = datetime.now().astimezone().isoformat(timespec="seconds")

    preview_md.write_text(
        "\n".join([
            "# Relatório de Teste Visual — SU53_AGENT (Simulado)",
            "",
            f"> Gerado em `{now_iso}` sem qualquer ligação ao SAP.",
            "",
            "## Resumo Simulado",
            "",
            "- **Sistema / SID / Mandante:** `PRD / S4P / 100` (simulado)",
            "- **Departamento:** `Purchase & Services` (2 novas falhas)",
            "- **Objetos:** `M_EINK_FRG`, `S_TCODE`",
            "- **Transações:** `ME23N`, `FB03`",
            "- **Nota:** Nenhum dado real ou pessoal foi recolhido do SAP neste teste visual.",
            "",
        ]),
        encoding="utf-8",
    )

    simulated_result = {
        "run_id": f"visual_test_{uuid.uuid4().hex[:8]}",
        "agent_summary": {
            "sistema": "PRD",
            "sid": "S4P",
            "mandante": "100",
            "estado_final": "SUCESSO",
            "execucao_completa": True,
            "novas_falhas": 2,
            "falhas_recorrentes": 0,
            "erros_tecnicos": 0,
            "departamentos_analisados": 12,
            "departamentos_encontrados": 12,
            "resumo_por_departamento_novas": [
                {
                    "departamento": "Purchase & Services",
                    "novas_falhas": 2,
                    "objetos": ["M_EINK_FRG", "S_TCODE"],
                    "transacoes": ["FB03", "ME23N"],
                }
            ],
        },
        "artefactos": {
            "report_md": str(preview_md),
        },
    }

    title, lines = build_toast_content(event_type=EVENT_NOVAS_FALHAS, result=simulated_result)
    report_uri = _validate_local_report_uri(str(preview_md))
    dispatch_fn = sender or send_windows_toast

    try:
        dispatch_fn(
            app_name=APP_DISPLAY_NAME,
            title=title,
            lines=lines,
            report_uri=report_uri,
            sound_enabled=sound_enabled,
        )
        return {
            "ok": True,
            "mode": "VISUAL_TEST_NO_SAP",
            "app_name": APP_DISPLAY_NAME,
            "title": title,
            "lines": lines,
            "report_md": str(preview_md),
            "report_uri": report_uri,
            "sound_enabled": sound_enabled,
            "error": None,
        }
    except Exception as exc:
        return {
            "ok": False,
            "mode": "VISUAL_TEST_NO_SAP",
            "app_name": APP_DISPLAY_NAME,
            "title": title,
            "lines": lines,
            "report_md": str(preview_md),
            "report_uri": report_uri,
            "sound_enabled": sound_enabled,
            "error": f"{exc.__class__.__name__}: {exc}",
        }


def _cli_main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        prog="su53_agent_notifications",
        description="Teste visual isolado das notificações Windows do SU53_AGENT (sem ligação ao SAP).",
    )
    parser.add_argument("--test-visual", action="store_true", help="Dispara um popup de teste visual sem ligar ao SAP.")
    parser.add_argument("--sound", action="store_true", help="Ativa som na notificação de teste.")
    parser.add_argument("--output-dir", type=Path, default=None, help="Diretório para o relatório de pré-visualização.")
    args = parser.parse_args(argv)

    if not args.test_visual:
        parser.print_help()
        return 0

    project_root = Path(__file__).resolve().parent.parent
    out_dir = args.output_dir or (project_root / "output" / "su53_agent")
    res = run_visual_notification_test(output_dir=out_dir, sound_enabled=bool(args.sound))
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["ok"] else 1


if __name__ == "__main__":
    sys.exit(_cli_main())
