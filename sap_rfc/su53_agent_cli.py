# -*- coding: utf-8 -*-
"""
Ponto de entrada CLI autónomo do SU53_AGENT (SAP PRD — Somente Leitura).

Execução única, sem menus e sem chamadas bloqueantes a input().
Sempre executa para TODOS os departamentos (dinamicamente a partir da folha CONTROLO)
e exclusivamente no sistema produtivo (PRD), sem realizar qualquer correção no SAP.

Códigos de saída:
  0 -> Execução integralmente concluída sem erros técnicos (SUCESSO)
  1 -> Falha crítica que impediu a recolha (FALHA)
  2 -> Execução parcial / concluída com erros técnicos (CONCLUIDO_COM_ERROS)
  3 -> Abortado de forma controlada por já existir execução simultânea (BLOQUEADO_EXECUCAO_SIMULTANEA)
"""

from __future__ import annotations

import argparse
import json
import logging
import sys
from pathlib import Path
from typing import List, Optional

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from sap_rfc.su53_agent_notifications import run_visual_notification_test
from sap_rfc.su53_agent_report import render_pending_summary
from sap_rfc.su53_agent_service import (
    EXIT_FAILURE,
    Su53AgentConfig,
    run_su53_agent,
    sanitize_message,
)


def _configure_utf8_console() -> None:
    if sys.platform.startswith("win"):
        for stream in (sys.stdout, sys.stderr):
            try:
                stream.reconfigure(encoding="utf-8", line_buffering=True)
            except Exception:
                pass


def _configure_logging(output_dir: Path, verbose: bool = False) -> logging.Logger:
    output_dir.mkdir(parents=True, exist_ok=True)
    log_file = output_dir / "su53_agent.log"

    logger = logging.getLogger("su53_agent")
    logger.setLevel(logging.DEBUG if verbose else logging.INFO)
    logger.handlers.clear()
    logger.propagate = False

    formatter = logging.Formatter(
        fmt="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
        datefmt="%Y-%m-%dT%H:%M:%S",
    )

    file_handler = logging.FileHandler(log_file, encoding="utf-8")
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)

    stderr_handler = logging.StreamHandler(sys.stderr)
    stderr_handler.setFormatter(formatter)
    logger.addHandler(stderr_handler)

    return logger


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="SU53_AGENT",
        description=(
            "Recolha autónoma e somente leitura de erros de autorização SU53 em SAP PRD "
            "para TODOS os departamentos (sem alterações no SAP)."
        ),
    )
    parser.add_argument(
        "--excel",
        type=Path,
        default=None,
        help="Caminho alternativo para o ficheiro Excel mestre (CONTROLO / Proposta Ativa).",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=None,
        help="Diretório de saída para relatórios Markdown, JSON e logs.",
    )
    parser.add_argument(
        "--history-db",
        type=Path,
        default=None,
        help="Caminho alternativo para a base SQLite de histórico.",
    )
    parser.add_argument(
        "--lock-file",
        type=Path,
        default=None,
        help="Caminho alternativo para o ficheiro de lock de execução simultânea.",
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=1800,
        help="Timeout global máximo em segundos (padrão: 1800).",
    )
    parser.add_argument(
        "--window-hours",
        type=int,
        default=24,
        help="Janela temporal sobreposta em horas (UTC) para leitura do buffer SU53 (padrão: 24).",
    )
    parser.add_argument(
        "--all-dates",
        action="store_true",
        help="Incluir todas as ocorrências presentes no buffer SU53 sem corte temporal.",
    )
    parser.add_argument(
        "--include-resolved",
        action="store_true",
        help="Incluir também falhas já cobertas pelas funções ativas do utilizador.",
    )
    parser.add_argument(
        "--json-stdout",
        action="store_true",
        help="Imprimir o payload JSON completo diretamente em stdout (ideal para agentes).",
    )
    parser.add_argument(
        "--verbose",
        action="store_true",
        help="Ativar logs detalhados em stderr e no ficheiro de log.",
    )
    parser.add_argument(
        "--no-notify",
        action="store_true",
        help="Desativar notificações nativas Windows nesta execução.",
    )
    parser.add_argument(
        "--notify-sound",
        action="store_true",
        help="Ativar som nas notificações nativas Windows (padrão: som desativado).",
    )
    parser.add_argument(
        "--no-notify-new",
        action="store_true",
        help="Não notificar novas falhas de autorização.",
    )
    parser.add_argument(
        "--no-notify-recurrences",
        action="store_true",
        help="Não notificar novas ocorrências de falhas recorrentes.",
    )
    parser.add_argument(
        "--no-notify-errors",
        action="store_true",
        help="Não notificar erros técnicos ou execuções incompletas.",
    )
    parser.add_argument(
        "--no-notify-recovery",
        action="store_true",
        help="Não notificar recuperação após erro técnico anterior.",
    )
    parser.add_argument(
        "--test-notification",
        action="store_true",
        help="Executar teste visual do popup Windows sem estabelecer qualquer ligação ao SAP.",
    )
    return parser


def main(argv: Optional[List[str]] = None) -> int:
    _configure_utf8_console()
    parser = build_arg_parser()
    args = parser.parse_args(argv)

    cfg = Su53AgentConfig.default()
    if args.excel is not None:
        cfg.excel_path = args.excel
    if args.output_dir is not None:
        cfg.output_dir = args.output_dir
    if args.history_db is not None:
        cfg.history_db_path = args.history_db
    if args.lock_file is not None:
        cfg.lock_path = args.lock_file
    cfg.timeout_seconds = max(1, int(args.timeout))
    if args.all_dates:
        cfg.window_hours = None
        cfg.apenas_dia_atual = False
    else:
        cfg.window_hours = max(1, int(args.window_hours))
        cfg.apenas_dia_atual = False
    cfg.filtrar_ja_resolvidas = not bool(args.include_resolved)

    if args.no_notify:
        cfg.notifications.enabled = False
    if args.notify_sound:
        cfg.notifications.sound_enabled = True
    if args.no_notify_new:
        cfg.notifications.notify_new_failures = False
    if args.no_notify_recurrences:
        cfg.notifications.notify_new_recurrences = False
    if args.no_notify_errors:
        cfg.notifications.notify_technical_errors = False
    if args.no_notify_recovery:
        cfg.notifications.notify_recovery = False

    if args.test_notification:
        res_visual = run_visual_notification_test(
            output_dir=cfg.output_dir,
            sound_enabled=cfg.notifications.sound_enabled,
        )
        print(json.dumps(res_visual, ensure_ascii=False, indent=2))
        return 0 if res_visual["ok"] else EXIT_FAILURE

    logger = _configure_logging(cfg.output_dir, verbose=bool(args.verbose))

    try:
        result, exit_code = run_su53_agent(cfg, logger=logger)
    except Exception as exc:
        logger.exception("Erro inesperado no SU53_AGENT: %s", sanitize_message(exc))
        error_payload = {
            "estado_final": "FALHA",
            "erro": sanitize_message(exc),
        }
        print(json.dumps(error_payload, ensure_ascii=False, indent=2))
        return EXIT_FAILURE

    if args.json_stdout:
        print(json.dumps(result, ensure_ascii=False, indent=2, default=str))
    else:
        summary_out = result.get("agent_summary") or {}
        print("\n".join(render_pending_summary(
            result.get("falhas", []),
            str(summary_out.get("sistema") or "PRD"),
        )))
        if summary_out.get("alerta_tecnico"):
            print(f"ALERTA TÉCNICO: {summary_out.get('erros_tecnicos', 0)} erro(s); consultar relatório local.")

    return exit_code


if __name__ == "__main__":
    sys.exit(main())
