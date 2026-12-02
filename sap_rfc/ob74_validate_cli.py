"""CLI READ-ONLY para validação OB74 (TF123) via bridge .venv-rfc."""
from __future__ import annotations

import argparse
import json
import sys

from sap_rfc.ob74_validation_service import validate_ob74_excel_via_rfc


def main() -> int:
    parser = argparse.ArgumentParser(description="Valida regras OB74 (TF123) via RFC READ-ONLY.")
    parser.add_argument("--file-path", required=True)
    parser.add_argument("--environment", default="DEV")
    args = parser.parse_args()

    result = validate_ob74_excel_via_rfc(excel_path=args.file_path, environment=args.environment)
    sys.stdout.write(json.dumps(result, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
