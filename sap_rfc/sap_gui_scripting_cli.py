from __future__ import annotations

import argparse
import contextlib
import json
import sys

from pyrfc import Connection

from sap_rfc._rfc_common import build_connection_params_for_env, find_project_root, load_project_env


def main() -> int:
    parser = argparse.ArgumentParser(description="Ativa e confirma SAP GUI Scripting exclusivamente em DEV.")
    parser.add_argument("--environment", default="DEV")
    environment = parser.parse_args().environment.strip().upper()
    if environment != "DEV":
        print(json.dumps({"ok": False, "message": "Ativação automática permitida apenas em DEV."}))
        return 1

    connection = None
    try:
        with contextlib.redirect_stdout(sys.stderr):
            load_project_env(find_project_root())
            connection = Connection(**build_connection_params_for_env("DEV"))
            parameter = "sapgui/user_scripting"
            active_values = {"TRUE", "1", "X"}
            before = str(connection.call("TH_GET_PARAMETER", PARAMETER_NAME=parameter).get("PARAMETER_VALUE") or "").strip().upper()
            if before not in active_values:
                connection.call(
                    "TH_CHANGE_PARAMETER",
                    PARAMETER_NAME=parameter,
                    PARAMETER_VALUE="TRUE",
                    CHECK_PARAMETER=1,
                )
            after = str(connection.call("TH_GET_PARAMETER", PARAMETER_NAME=parameter).get("PARAMETER_VALUE") or "").strip().upper()
        if after not in active_values:
            raise RuntimeError(f"{parameter} permaneceu com o valor '{after or before}'")
        print(json.dumps({"ok": True, "before": before, "after": after, "changed": before != after}))
        return 0
    except Exception as exc:
        print(json.dumps({"ok": False, "message": str(exc)}, ensure_ascii=False))
        return 1
    finally:
        if connection is not None:
            connection.close()


if __name__ == "__main__":
    sys.exit(main())
