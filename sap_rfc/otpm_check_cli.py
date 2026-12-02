from __future__ import annotations

import argparse
import contextlib
import json
import sys
from typing import Any

from sap_rfc.otpm_validation_service import OtpmValidationService, TpamaStatus


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="CLI JSON read-only: consulta TPAMA e T028P via RFC.")
    parser.add_argument("--action", required=True, choices=["check_tpama", "fetch_t028p"])
    parser.add_argument("--panam", required=True, help="Nome da cadeia (PANAM).")
    parser.add_argument("--environment", default="DEV", help="Sistema SAP (DEV/QAD/PRD).")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    panam = (args.panam or "").strip()[:20]
    environment = (args.environment or "DEV").strip().upper()

    with contextlib.redirect_stdout(sys.stderr):
        try:
            with OtpmValidationService(environment=environment) as svc:
                if args.action == "check_tpama":
                    res = svc.check_tpama(panam)
                    payload: dict[str, Any] = {
                        "ok": True,
                        "status": res.status.value,
                        "exists": (res.status == TpamaStatus.EXISTE),
                        "message": res.message,
                    }
                else:
                    recs, msg_rfc = svc.fetch_t028p_by_panam(panam)
                    if recs is not None:
                        keys = [rec.key_tuple() for rec in recs]
                        payload = {
                            "ok": True,
                            "exists": bool(recs),
                            "count": len(recs),
                            "keys": keys,
                            "message": f"{len(recs)} registo(s) lidos na T028P para PANAM='{panam}' (RFC).",
                        }
                    else:
                        payload = {
                            "ok": False,
                            "exists": None,
                            "message": f"Erro de validação RFC T028P: {msg_rfc}",
                        }
        except Exception as exc:
            payload = {
                "ok": False,
                "exists": None,
                "message": f"Falha na comunicação RFC: {exc}",
            }

    print(json.dumps(payload, ensure_ascii=False))
    return 0 if payload.get("ok") else 1


if __name__ == "__main__":
    sys.exit(main())
