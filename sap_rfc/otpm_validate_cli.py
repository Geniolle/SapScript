from __future__ import annotations

import argparse
import contextlib
import json
import sys

from sap_rfc.otpm_service import validate_otpm_excel_via_rfc


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="CLI JSON read-only: valida cadeias e atribuições OTPM (TPAMA/T028P) via RFC."
    )
    parser.add_argument("--file-path", dest="file_path", required=True, help="Caminho do Excel OTPM.")
    parser.add_argument("--environment", dest="environment", default="DEV", help="Sistema SAP (DEV).")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    # stdout é reservado ao JSON do bridge; prints internos vão para stderr.
    with contextlib.redirect_stdout(sys.stderr):
        result = validate_otpm_excel_via_rfc(file_path=args.file_path, environment=args.environment)
    print(json.dumps(result, ensure_ascii=False, default=str))
    return 0 if result.get("ok") else 1


if __name__ == "__main__":
    sys.exit(main())
