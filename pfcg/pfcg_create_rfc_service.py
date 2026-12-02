from __future__ import annotations

import json
import os
import subprocess
from pathlib import Path
from typing import Any

RFC_VENV_RELATIVE_PYTHON = Path(".venv-rfc") / "Scripts" / "python.exe"
RFC_SDK_HOME = r"C:\nwrfcsdk"
RFC_ALLOWED_EXIT_CODES = {0, 1}
RFC_TIMEOUT_SECONDS = 120


class PfcgCreateRfcBridgeError(Exception):
    pass


def _find_project_root() -> Path:
    # `_rfc_common` não importa pyrfc a nível de módulo, por isso pode ser usado
    # com segurança a partir da venv "normal" (não é preciso a .venv-rfc aqui).
    from sap_rfc._rfc_common import find_project_root

    return find_project_root()


def _build_bridge_env(project_dir: Path) -> dict[str, str]:
    env = os.environ.copy()
    sdk_home = (
        str(env.get("SAP_NWRFC_HOME") or "").strip()
        or str(env.get("SAPNWRFC_HOME") or "").strip()
        or RFC_SDK_HOME
    )
    env["SAP_SCRIPT_PROJECT_DIR"] = str(project_dir)
    env["SAPNWRFC_HOME"] = sdk_home
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"

    sdk_lib = str(Path(sdk_home) / "lib")
    current_path = env.get("PATH", "")
    if sdk_lib.lower() not in current_path.lower():
        path_entries = [sdk_lib]
        if current_path:
            path_entries.append(current_path)
        env["PATH"] = os.pathsep.join(path_entries)
    return env


def _run_bridge_cli(cli_module: str, args: list[str], *, timeout: int = RFC_TIMEOUT_SECONDS) -> dict[str, Any]:
    project_dir = _find_project_root()
    rfc_python = (project_dir / RFC_VENV_RELATIVE_PYTHON).resolve()
    if not rfc_python.exists():
        raise PfcgCreateRfcBridgeError(f"Python RFC não encontrado: {rfc_python}")

    env = _build_bridge_env(project_dir)
    command = [str(rfc_python), "-m", cli_module, *args]

    try:
        run = subprocess.run(
            command,
            cwd=str(project_dir),
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
            check=False,
            shell=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise PfcgCreateRfcBridgeError(f"Timeout ao executar {cli_module}.") from exc

    stdout = str(run.stdout or "").strip()
    stderr = str(run.stderr or "").strip()

    if run.returncode not in RFC_ALLOWED_EXIT_CODES:
        raise PfcgCreateRfcBridgeError(
            f"Bridge RFC ({cli_module}) falhou com exit code {run.returncode}. stderr={stderr[:500]}"
        )
    if not stdout:
        raise PfcgCreateRfcBridgeError(
            f"Bridge RFC ({cli_module}) não devolveu JSON em stdout. stderr={stderr[:500]}"
        )

    try:
        payload = json.loads(stdout)
    except json.JSONDecodeError as exc:
        raise PfcgCreateRfcBridgeError(f"Bridge RFC ({cli_module}) devolveu JSON inválido.") from exc

    if not isinstance(payload, dict):
        raise PfcgCreateRfcBridgeError(f"Bridge RFC ({cli_module}) devolveu payload inválido.")

    return payload


def _tcode_args(tcodes: list[str]) -> list[str]:
    args: list[str] = []
    for tcode in tcodes:
        args.extend(["--tcode", str(tcode)])
    return args


def preview_pfcg_role_create_rfc(
    environment: str,
    role_name: str,
    description: str,
    tcodes: list[str],
    transport_mode: str = "LOCAL",
    request_number: str = "",
    request_description: str = "",
) -> dict[str, Any]:
    """Bridge de leitura (preview) para `sap_rfc.pfcg_role_create_service.preview_pfcg_role_create`.

    Executa no subprocesso isolado `.venv-rfc`; nunca escreve em SAP.
    """
    args = [
        "--environment",
        str(environment or "").strip().upper(),
        "--role-name",
        str(role_name or "").strip(),
        "--description",
        str(description or ""),
        *_tcode_args(tcodes),
        "--transport-mode",
        str(transport_mode or "LOCAL").strip().upper(),
        "--request",
        str(request_number or "").strip(),
        "--request-description",
        str(request_description or ""),
    ]
    return _run_bridge_cli("sap_rfc.pfcg_role_create_preview_cli", args)


def create_pfcg_role_rfc(
    environment: str,
    role_name: str,
    description: str,
    tcodes: list[str],
    transport_mode: str = "LOCAL",
    request_number: str = "",
    request_description: str = "",
) -> dict[str, Any]:
    """Bridge de ESCRITA para `sap_rfc.pfcg_role_create_service.create_pfcg_role_rfc`.

    Único ponto de entrada de escrita RFC para a criação individual de função PFCG,
    usado tanto pelo fluxo Web (worker) como pelo modo `metodo="RFC"` de
    `Processos/Funções PFCG/A. PFCG_CREATE.py`, para não duplicar a lógica de
    chamada SAP em mais do que um sítio.
    """
    args = [
        "--environment",
        str(environment or "").strip().upper(),
        "--role-name",
        str(role_name or "").strip(),
        "--description",
        str(description or ""),
        *_tcode_args(tcodes),
        "--transport-mode",
        str(transport_mode or "LOCAL").strip().upper(),
        "--request",
        str(request_number or "").strip(),
        "--request-description",
        str(request_description or ""),
        "--confirm",
    ]
    return _run_bridge_cli("sap_rfc.pfcg_role_create_cli", args)


def _role_args(roles: list[str]) -> list[str]:
    args: list[str] = []
    for role in roles:
        args.extend(["--role", str(role)])
    return args


def preview_user_create_rfc(
    environment: str,
    username: str,
    first_name: str,
    last_name: str,
    email: str,
    ustyp: str,
    group: str,
    valid_from: str,
    valid_to: str,
    password: str,
    roles: list[str],
    department: str = "",
    function: str = "",
) -> dict[str, Any]:
    """Bridge de leitura (preview) para `sap_rfc.user_create_service.preview_user_create`.

    Executa no subprocesso isolado `.venv-rfc`; nunca escreve em SAP.
    """
    args = [
        "--environment", str(environment or "").strip().upper(),
        "--username", str(username or "").strip(),
        "--first-name", str(first_name or ""),
        "--last-name", str(last_name or ""),
        "--email", str(email or ""),
        "--ustyp", str(ustyp or "A"),
        "--group", str(group or ""),
        "--valid-from", str(valid_from or ""),
        "--valid-to", str(valid_to or ""),
        "--password", str(password or ""),
        *_role_args(roles),
        "--department", str(department or ""),
        "--function", str(function or ""),
    ]
    return _run_bridge_cli("sap_rfc.user_create_preview_cli", args)


def create_user_via_rfc(
    environment: str,
    username: str,
    first_name: str,
    last_name: str,
    email: str,
    ustyp: str,
    group: str,
    valid_from: str,
    valid_to: str,
    password: str,
    roles: list[str],
    department: str = "",
    function: str = "",
) -> dict[str, Any]:
    """Bridge de ESCRITA para `sap_rfc.user_create_service.create_user_rfc`.

    Único ponto de entrada de escrita RFC para a criação de utilizador, usado pelo
    fluxo Web (worker) do Agente Salsa IT.
    """
    args = [
        "--environment", str(environment or "").strip().upper(),
        "--username", str(username or "").strip(),
        "--first-name", str(first_name or ""),
        "--last-name", str(last_name or ""),
        "--email", str(email or ""),
        "--ustyp", str(ustyp or "A"),
        "--group", str(group or ""),
        "--valid-from", str(valid_from or ""),
        "--valid-to", str(valid_to or ""),
        "--password", str(password or ""),
        *_role_args(roles),
        "--department", str(department or ""),
        "--function", str(function or ""),
        "--confirm",
    ]
    return _run_bridge_cli("sap_rfc.user_create_cli", args)


def change_password_via_rfc(environment: str, username: str, password: str = "") -> dict[str, Any]:
    """Bridge de ESCRITA para `sap_rfc.user_create_service.change_password_rfc`.

    Único ponto de entrada de escrita RFC para redefinir a password de um
    utilizador SAP já existente (BAPI_USER_CHANGE), usado pelo fluxo Web
    (worker) do Agente Salsa IT.
    """
    args = [
        "--environment", str(environment or "").strip().upper(),
        "--username", str(username or "").strip(),
        "--password", str(password or ""),
        "--confirm",
    ]
    return _run_bridge_cli("sap_rfc.user_password_change_cli", args)


def unlock_user_via_rfc(environment: str, username: str) -> dict[str, Any]:
    """Bridge de ESCRITA para `sap_rfc.user_create_service.unlock_user_rfc`.

    Único ponto de entrada de escrita RFC para desbloquear um utilizador SAP,
    usado pelo fluxo Web (worker) do Agente Salsa IT.
    """
    args = [
        "--environment", str(environment or "").strip().upper(),
        "--username", str(username or "").strip(),
        "--confirm",
    ]
    return _run_bridge_cli("sap_rfc.user_unlock_cli", args)


def lookup_hr_data_rfc(pernr: str) -> dict[str, Any]:
    """Bridge de leitura (read-only) para `sap_rfc.hr_lookup_service.lookup_hr_data`.

    Executa no subprocesso isolado `.venv-rfc`; le sempre contra PRD, porque os
    dados de RH (PA0002/PA0105) so existem la, independentemente do ambiente
    onde o utilizador SAP vai ser criado.
    """
    args = ["--pernr", str(pernr or "").strip()]
    return _run_bridge_cli("sap_rfc.hr_lookup_cli", args)


def lookup_hr_by_name_rfc(name: str) -> dict[str, Any]:
    """Bridge de leitura (read-only) para `sap_rfc.hr_lookup_service.lookup_hr_by_name` (PA0002, PRD)."""
    args = ["--name", str(name or "").strip()]
    return _run_bridge_cli("sap_rfc.hr_lookup_cli", args)


def validate_otpm_excel_rfc(file_path: str, environment: str = "DEV") -> dict[str, Any]:
    """Bridge de leitura (read-only) para `sap_rfc.otpm_service.validate_otpm_excel_via_rfc`.

    Corre no subprocesso `.venv-rfc` (o worker não tem pyrfc). Nunca escreve em SAP.
    """
    args = ["--file-path", str(file_path or ""), "--environment", str(environment or "DEV").strip().upper()]
    return _run_bridge_cli("sap_rfc.otpm_validate_cli", args, timeout=300)


def validate_ob74_excel_rfc(file_path: str, environment: str = "DEV") -> dict[str, Any]:
    """Bridge de leitura (read-only) para `sap_rfc.ob74_validation_service.validate_ob74_excel_via_rfc`.

    Corre no subprocesso `.venv-rfc` (o worker não tem pyrfc). Nunca escreve em SAP.
    """
    args = ["--file-path", str(file_path or ""), "--environment", str(environment or "DEV").strip().upper()]
    return _run_bridge_cli("sap_rfc.ob74_validate_cli", args, timeout=180)


def search_transport_requests_rfc(environment: str) -> dict[str, Any]:
    """Bridge de leitura para `sap_rfc.pfcg_transport_service.search_open_transport_requests`.

    Executa no subprocesso isolado `.venv-rfc`; nunca escreve em SAP.
    """
    args = ["--environment", str(environment or "").strip().upper()]
    return _run_bridge_cli("sap_rfc.pfcg_transport_search_cli", args)


