# -*- coding: utf-8 -*-
"""
sap_rfc/config_su53_cli.py
======================================================================
CLI JSON isolada para Configurações > SU53 (100% SAP RFC, sem Excel).
======================================================================
"""

from __future__ import annotations

import argparse
import json
import sys

from sap_rfc.config_su53_service import diagnostico_su53_sap_puro


def parse_args(args_list: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="CLI JSON para diagnóstico SU53 puro em SAP (Configurações)."
    )
    parser.add_argument("--user", "--username", "-u", dest="username", default="*", help="ID do utilizador SAP.")
    parser.add_argument("--env", "--environment", dest="environment", default="PRD", help="Ambiente SAP (PRD / QAD / DEV).")
    return parser.parse_args(args_list)


def run_cli(args_list: list[str] | None = None) -> int:
    args = parse_args(args_list)
    try:
        result = diagnostico_su53_sap_puro(
            username=args.username,
            target_env=args.environment,
        )
        print(json.dumps(result, ensure_ascii=False))
        return 0 if result.get("ok") else 1
    except Exception as exc:
        err_res = {"ok": False, "status": "ERRO", "message": str(exc)}
        print(json.dumps(err_res, ensure_ascii=False))
        return 1


def main() -> int:
    return run_cli()


if __name__ == "__main__":
    sys.exit(main())
