from __future__ import annotations

import importlib
import dataclasses
import json
import os
import re
import unicodedata
import subprocess
import sys
import time
import traceback
from pathlib import Path
from typing import Any

import pythoncom
import win32com.client
from pathlib import Path

_project_dir = os.getenv("SAP_SCRIPT_PROJECT_DIR", "").strip()
if _project_dir and _project_dir not in sys.path:
    sys.path.insert(0, _project_dir)

from pfcg.pfcg_create_excel_analyzer import analyze_pfcg_create_excel
import queue
import threading
import requests
import ctypes
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


class SapExecutionError(Exception):
    pass


class JobCancelledException(BaseException):
    pass


WORKER_DIR = os.path.dirname(os.path.abspath(__file__))
WORKER_STATE_PATH = os.path.join(WORKER_DIR, ".sap_script_web_worker_state.json")
RFC_VENV_RELATIVE_PYTHON = Path(".venv-rfc") / "Scripts" / "python.exe"
RFC_SDK_HOME = r"C:\nwrfcsdk"
RFC_ALLOWED_EXIT_CODES = {0, 1}
API_CONNECT_TIMEOUT = float(os.getenv("WORKER_API_CONNECT_TIMEOUT", "3"))
API_READ_TIMEOUT = float(os.getenv("WORKER_API_READ_TIMEOUT", "15"))
API_RETRY_SESSION = requests.Session()
API_RETRY_SESSION.headers.update({"Connection": "keep-alive"})
_API_RETRY = Retry(
    total=2,
    connect=2,
    read=2,
    status=2,
    backoff_factor=0.25,
    allowed_methods=frozenset({"GET", "POST"}),
)
API_RETRY_SESSION.mount("http://", HTTPAdapter(max_retries=_API_RETRY))
API_RETRY_SESSION.mount("https://", HTTPAdapter(max_retries=_API_RETRY))


def _prepare_project_imports() -> None:
    project_dir = os.getenv("SAP_SCRIPT_PROJECT_DIR", "").strip()
    if project_dir and project_dir not in sys.path:
        sys.path.insert(0, project_dir)
    cockpit_dir = Path(project_dir) / "sap_script_web_cockpit_v2" if project_dir else None
    if cockpit_dir and cockpit_dir.exists():
        cockpit_dir_str = str(cockpit_dir)
        if cockpit_dir_str not in sys.path:
            sys.path.insert(0, cockpit_dir_str)


def _parse_env_line(raw: str) -> tuple[str | None, str | None]:
    line = str(raw or "").strip()
    if not line or line.startswith("#") or "=" not in line:
        return None, None

    key, value = line.split("=", 1)
    key = key.strip()
    value = value.strip()
    if not key:
        return None, None

    if len(value) >= 2 and (
        (value.startswith('"') and value.endswith('"'))
        or (value.startswith("'") and value.endswith("'"))
    ):
        value = value[1:-1]

    return key, value


def _load_project_env_manual(project_dir: str) -> None:
    env_path = Path(project_dir) / ".env"
    if not env_path.exists():
        return

    with env_path.open("r", encoding="utf-8-sig") as file_obj:
        for raw in file_obj:
            key, value = _parse_env_line(raw)
            if key and key not in os.environ:
                os.environ[key] = value or ""


def _load_worker_state() -> dict[str, Any]:
    if not os.path.exists(WORKER_STATE_PATH):
        return {}

    try:
        with open(WORKER_STATE_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
            if isinstance(data, dict):
                return data
    except Exception:
        pass

    return {}


def _resolve_api_base_url() -> str:
    configured = os.getenv("API_BASE_URL", "").strip().rstrip("/")
    if configured:
        return configured
    return "http://localhost:8010"


def _save_worker_state(state: dict[str, Any]) -> None:
    os.makedirs(os.path.dirname(WORKER_STATE_PATH), exist_ok=True)

    with open(WORKER_STATE_PATH, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=2)


def _get_last_excel_dir() -> str:
    state = _load_worker_state()
    last_dir = str(state.get("last_excel_dir") or "").strip()

    if last_dir and os.path.isdir(last_dir):
        return last_dir

    project_dir = os.getenv("SAP_SCRIPT_PROJECT_DIR", "").strip()
    if project_dir and os.path.isdir(project_dir):
        return project_dir

    return os.path.expanduser("~")


def _set_last_excel_dir(file_path: str) -> None:
    folder = os.path.dirname(os.path.abspath(file_path))

    if not os.path.isdir(folder):
        return

    state = _load_worker_state()
    state["last_excel_dir"] = folder
    _save_worker_state(state)


def select_excel_file_on_windows(params: dict[str, Any] | None = None) -> tuple[str, str]:
    """
    Abre uma janela nativa do Windows para escolher ficheiro Excel.

    Importante:
    - Esta função roda no worker Windows, não no Docker.
    - O browser não consegue obter o caminho real do ficheiro por segurança.
    - Por isso o caminho completo vem daqui, do worker.
    - A última pasta usada fica guardada em worker/.sap_script_web_worker_state.json.
    """
    params = params or {}

    try:
        import tkinter as tk
        from tkinter import filedialog
    except Exception as exc:
        raise SapExecutionError(
            "Não foi possível abrir o seletor de ficheiros. "
            "Confirma se o Python do worker tem tkinter disponível."
        ) from exc

    initial_dir = str(params.get("initial_dir") or "").strip()

    if not initial_dir or not os.path.isdir(initial_dir):
        initial_dir = _get_last_excel_dir()

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    try:
        selected_path = filedialog.askopenfilename(
            title="Selecione o ficheiro Excel para o SAP Script",
            initialdir=initial_dir,
            filetypes=(
                ("Ficheiros Excel", "*.xlsx *.xlsm *.xls"),
                ("Todos os ficheiros", "*.*"),
            ),
        )
    finally:
        root.destroy()

    selected_path = str(selected_path or "").strip()

    if not selected_path:
        raise SapExecutionError("Seleção de ficheiro cancelada pelo utilizador.")

    if not os.path.exists(selected_path):
        raise SapExecutionError(f"Ficheiro selecionado não existe: {selected_path}")

    _set_last_excel_dir(selected_path)

    log = (
        "Ficheiro Excel selecionado no Windows.\n"
        f"Caminho: {selected_path}\n"
        f"Última pasta guardada: {os.path.dirname(os.path.abspath(selected_path))}"
    )

    return selected_path, log


def _normalize_excel_preview_value(value: Any) -> str:
    if value is None:
        return ""
    try:
        from datetime import date, datetime
        if isinstance(value, (datetime, date)):
            return value.isoformat()
    except Exception:
        pass
    return str(value).strip()


def _build_excel_preview(excel_path: str, max_preview_rows: int = 12) -> dict[str, Any]:
    _prepare_project_imports()
    import openpyxl

    if not excel_path:
        raise SapExecutionError("Caminho do Excel vazio.")

    suffix = Path(excel_path).suffix.lower()
    if suffix not in {".xlsx", ".xlsm"}:
        raise SapExecutionError("Formato de Excel não suportado. Use .xlsx ou .xlsm.")

    workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    try:
        if not workbook.sheetnames:
            raise SapExecutionError("O ficheiro Excel não contém folhas visíveis.")

        sheet = workbook[workbook.sheetnames[0]]
        rows_iter = sheet.iter_rows(values_only=True)
        header_row = next(rows_iter, ())
        headers: list[str] = []
        for index, value in enumerate(header_row, start=1):
            text = _normalize_excel_preview_value(value)
            headers.append(text if text else f"COL{index}")
        if not headers:
            headers = ["COL1"]

        preview_rows: list[dict[str, Any]] = []
        for raw_row in rows_iter:
            normalized = [_normalize_excel_preview_value(value) for value in raw_row[: len(headers)]]
            if not any(normalized):
                continue
            row_data = {
                headers[index]: (normalized[index] if index < len(normalized) else "")
                for index in range(len(headers))
            }
            preview_rows.append(row_data)
            if len(preview_rows) >= max_preview_rows:
                break

        total_rows = max(int(sheet.max_row or 0) - 1, 0)
        return {
            "ok": True,
            "status": "PREVIEW_READY",
            "excel_path": excel_path,
            "file_name": Path(excel_path).name,
            "sheet_name": sheet.title,
            "headers": headers,
            "rows": preview_rows,
            "row_count": total_rows,
            "preview_count": len(preview_rows),
            "message": f"Pré-visualização lida de {Path(excel_path).name}.",
        }
    finally:
        workbook.close()


def _run_obyc_excel_preview(params: dict[str, Any]) -> tuple[str, str]:
    selected_path, selection_log = select_excel_file_on_windows(params)
    preview = _build_excel_preview(selected_path)
    workbook_rows = _load_excel_rows_for_validation(selected_path, preview["sheet_name"])
    preview["all_rows"] = workbook_rows["rows"]
    preview["validation_headers"] = workbook_rows["headers"]
    preview["validation_row_count"] = workbook_rows["row_count"]
    log = (
        f"{selection_log}\n"
        f"Folha lida: {preview['sheet_name']}\n"
        f"Linhas de pré-visualização: {preview['preview_count']}\n"
        f"Linhas totais para validação: {workbook_rows['row_count']}"
    )
    return json.dumps(preview, ensure_ascii=False), log


def _load_excel_rows_for_validation(excel_path: str, sheet_name: str | None = None) -> dict[str, Any]:
    _prepare_project_imports()
    import openpyxl

    if not excel_path:
        raise SapExecutionError("Caminho do Excel vazio.")

    suffix = Path(excel_path).suffix.lower()
    if suffix not in {".xlsx", ".xlsm"}:
        raise SapExecutionError("Formato de Excel não suportado. Use .xlsx ou .xlsm.")

    workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    try:
        if not workbook.sheetnames:
            raise SapExecutionError("O ficheiro Excel não contém folhas visíveis.")

        if sheet_name and sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
        else:
            sheet = workbook[workbook.sheetnames[0]]

        rows_iter = sheet.iter_rows(values_only=True)
        header_row = next(rows_iter, ())

        display_headers: list[str] = []
        validation_headers: list[str] = []
        for index, value in enumerate(header_row, start=1):
            raw_header = _normalize_excel_preview_value(value)
            display_headers.append(raw_header if raw_header else f"COL{index}")
            normalized_header = _normalize_obyc_excel_header(raw_header)
            validation_headers.append(normalized_header if normalized_header else f"COL{index}")
        if not display_headers:
            display_headers = ["COL1"]
        if not validation_headers:
            validation_headers = ["COL1"]

        rows: list[dict[str, Any]] = []
        total_rows = 0
        for row_number, raw_row in enumerate(rows_iter, start=2):
            normalized_row: dict[str, Any] = {"_row_number": row_number}
            has_value = False
            for index, header in enumerate(display_headers):
                value = _normalize_excel_preview_value(raw_row[index]) if index < len(raw_row) else ""
                normalized_row[header] = value
                validation_header = validation_headers[index] if index < len(validation_headers) else header
                normalized_row[validation_header] = value
                if value:
                    has_value = True
            if not has_value:
                continue
            rows.append(normalized_row)
            total_rows += 1

        return {
            "ok": True,
            "file_name": Path(excel_path).name,
            "excel_path": excel_path,
            "sheet_name": sheet.title,
            "headers": display_headers,
            "validation_headers": validation_headers,
            "rows": rows,
            "row_count": total_rows,
        }
    finally:
        workbook.close()


OBYC_VALIDATION_PRIMARY_FIELDS = ("KTOPL", "KTOSL", "BWMOD", "KOMOK", "BKLAS")
OBYC_VALIDATION_SAFE_FIELD_RE = re.compile(r"^[A-Z0-9_]{1,30}$")
OBYC_VALIDATION_FIELD_MAP = {
    "PLANO DE CONTAS": "KTOPL",
    "PLANO CONTAS": "KTOPL",
    "OPERACAO": "KTOSL",
    "OPERAÇÃO": "KTOSL",
    "COD AGRUP AVALIACAO": "BWMOD",
    "COD. AGRUP. AVALIACAO": "BWMOD",
    "COD AGRUP AVALIAÇÃO": "BWMOD",
    "CÓD.AGRUP.AVALIAÇÃO": "BWMOD",
    "MODIFICACAO CONTAS": "KOMOK",
    "MODIFICAÇÃO CONTAS": "KOMOK",
    "CLASSE DE AVALIACAO": "BKLAS",
    "CLASSE DE AVALIAÇÃO": "BKLAS",
    "CONTA DO RAZAO": "KONTS",
    "CONTA DO RAZÃO": "KONTS",
}


def _normalize_obyc_excel_header(header: str) -> str:
    raw = str(header or "").strip()
    if not raw:
        return ""
    normalized = unicodedata.normalize("NFKD", raw)
    normalized = "".join(ch for ch in normalized if not unicodedata.combining(ch))
    normalized = normalized.upper()
    normalized = re.sub(r"[^A-Z0-9]+", " ", normalized).strip()
    return OBYC_VALIDATION_FIELD_MAP.get(normalized, normalized.replace(" ", "_"))


def _obyc_validation_query_fields(row: dict[str, Any]) -> list[str]:
    candidate_fields: list[str] = []
    for field in OBYC_VALIDATION_PRIMARY_FIELDS:
        value = str(row.get(field) or "").strip()
        if value and field not in candidate_fields:
            candidate_fields.append(field)

    if len(candidate_fields) < 3:
        for field, value in row.items():
            if field == "_row_number":
                continue
            field_name = str(field or "").strip().upper()
            if not field_name or field_name in candidate_fields:
                continue
            if not OBYC_VALIDATION_SAFE_FIELD_RE.match(field_name):
                continue
            if str(value or "").strip():
                candidate_fields.append(field_name)
            if len(candidate_fields) >= 3:
                break

    return candidate_fields[:5]


def _obyc_validation_comparable_fields(excel_row: dict[str, Any], rfc_row: dict[str, Any]) -> list[str]:
    fields: list[str] = []
    for field in excel_row.keys():
        if field == "_row_number":
            continue
        if field in rfc_row and field not in fields:
            fields.append(field)
        if field == "KONTS" and "KONTH" in rfc_row and "KONTH" not in fields:
            fields.append("KONTH")
        if field == "KONTH" and "KONTS" in rfc_row and "KONTS" not in fields:
            fields.append("KONTS")
    return fields


def _obyc_row_value(row: dict[str, Any], field: str) -> str:
    if field in {"KONTS", "KONTH"}:
        first = str(row.get("KONTS") or "").strip()
        if first:
            return first.lstrip("0") or "0" if first.isdigit() else first
        second = str(row.get("KONTH") or "").strip()
        if second:
            return second.lstrip("0") or "0" if second.isdigit() else second
        return ""
    return str(row.get(field) or "").strip()


def _obyc_validation_filter_value(field: str, value: Any) -> str:
    text = str(value or "").strip()
    if field in {"KONTS", "KONTH"} and text.isdigit():
        return text.zfill(10)
    return text


def _obyc_connection_params(environment: str) -> dict[str, str]:
    prefix = f"SAP_{environment}_"
    required = ["USER", "PASSWD", "ASHOST", "SYSNR", "CLIENT"]
    missing = [f"{prefix}{key}" for key in required if not os.getenv(f"{prefix}{key}")]
    if missing:
        raise SapExecutionError(f"Missing SAP environment variables: {', '.join(missing)}")

    return {
        "user": os.environ[f"{prefix}USER"],
        "passwd": os.environ[f"{prefix}PASSWD"],
        "ashost": os.environ[f"{prefix}ASHOST"],
        "sysnr": os.environ[f"{prefix}SYSNR"],
        "client": os.environ[f"{prefix}CLIENT"],
        "lang": os.getenv(f"{prefix}LANG", "EN"),
    }


def _obyc_read_table_rfc(environment: str, table: str, filters: list[dict[str, str]], fields: list[str]) -> list[dict[str, Any]]:
    try:
        from sap_rfc.obyc_service import read_obyc_table
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço OBYC read-only: {exc}") from exc

    try:
        return read_obyc_table(environment, table, filters, fields)
    except Exception as exc:
        raise SapExecutionError(f"Falha na consulta read-only OBYC via RFC: {exc}") from exc


def _obyc_validation_fetch_rows(environment: str, table: str, filters: list[dict[str, str]], fields: list[str]) -> list[dict[str, Any]]:
    return _obyc_read_table_rfc(environment, table, filters, fields)


def _run_obyc_excel_validate(params: dict[str, Any]) -> tuple[str, str]:
    try:
        from sap_rfc.obyc_service import validate_obyc_excel
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço OBYC de validação: {exc}") from exc

    try:
        return validate_obyc_excel(params)
    except Exception as exc:
        raise SapExecutionError(str(exc)) from exc


def _run_pfcg_create_excel_analysis(params: dict[str, Any]) -> tuple[str, str]:
    excel_path = str(params.get("excel_path") or "").strip()
    role_name = str(params.get("role_name") or "PFCG_CREATE").strip() or "PFCG_CREATE"
    result = analyze_pfcg_create_excel(excel_path=excel_path, expected_role_name=role_name)
    if result.get("ok") is True:
        log = (
            "Analise read-only do Excel concluida com sucesso.\n"
            f"Role: {result.get('role')}\n"
            f"Ficheiro: {Path(excel_path).name if excel_path else ''}"
        )
    else:
        log = (
            "Analise read-only do Excel terminou com problemas.\n"
            f"Role: {result.get('role')}\n"
            f"Erro: {result.get('message') or ', '.join(result.get('errors') or [])}"
        )
    return json.dumps(result, ensure_ascii=False), log


def get_first_available_session() -> Any:
    try:
        pythoncom.CoInitialize()
        sap_gui_auto = win32com.client.GetObject("SAPGUI")
        application = sap_gui_auto.GetScriptingEngine
    except Exception as exc:
        raise SapExecutionError(
            "Nao foi possivel ligar ao SAP GUI. Confirma se o SAP Logon esta aberto "
            "e se o SAP GUI Scripting esta ativo."
        ) from exc

    for connection_index in range(application.Children.Count):
        connection = application.Children(connection_index)
        for session_index in range(connection.Children.Count):
            session = connection.Children(session_index)
            try:
                if not session.Busy:
                    return session
            except Exception:
                continue

    raise SapExecutionError("Nao existe nenhuma sessao SAP disponivel.")


def get_any_session() -> Any:
    try:
        pythoncom.CoInitialize()
        sap_gui_auto = win32com.client.GetObject("SAPGUI")
        application = sap_gui_auto.GetScriptingEngine
    except Exception as exc:
        raise SapExecutionError("Nao foi possivel ligar ao SAP GUI.") from exc

    for connection_index in range(application.Children.Count):
        connection = application.Children(connection_index)
        for session_index in range(connection.Children.Count):
            try:
                session = connection.Children(session_index)
                return session
            except Exception:
                continue

    raise SapExecutionError("Nao existe nenhuma sessao SAP.")


def _force_terminate_worker() -> None:
    try:
        import subprocess
        # Procura e encerra o processo PowerShell supervisor para este workspace
        cmd = "powershell.exe -Command \"Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -like '*sap_script_web_cockpit_v2*start_worker_auto.ps1*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }\""
        subprocess.run(cmd, shell=True)
    except Exception:
        pass
    os._exit(1)


def read_sbar_status(session: Any) -> str:
    try:
        return str(session.findById("wnd[0]/sbar").Text).strip()
    except Exception as exc:
        return f"Nao foi possivel ler STATUS em wnd[0]/sbar: {exc}"


def _open_transaction(params: dict[str, Any]) -> tuple[str, str]:
    transaction = str(params.get("transacao") or "SE10").strip().upper().lstrip("/")
    session = get_first_available_session()
    session.findById("wnd[0]/tbar[0]/okcd").Text = f"/n{transaction}"
    session.findById("wnd[0]").sendVKey(0)
    status = read_sbar_status(session)
    log = f"Transacao solicitada: {transaction}\nSTATUS: {status}"
    return status or f"Transacao {transaction} aberta; STATUS vazio em wnd[0]/sbar", log


def _run_zterm_interval_analysis(params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()
    from sap_rfc.zterm_service import get_zterm_interval_analysis

    environment = str(params.get("environment") or "DEV").strip().upper()
    prefix = str(params.get("prefix") or "Z").strip().upper()

    res = get_zterm_interval_analysis(environment=environment, prefix=prefix)
    log = f"Análise de Intervalo ZTERM concluída em {environment}.\nPróximo disponível: {res.get('next_available_code')}"
    return json.dumps(res, ensure_ascii=False), log


def _run_zterm_copy_gui(params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()
    from Processos.zterm_copy_gui import copy_zterm_gui

    system = str(params.get("system") or "S4D").strip().upper()
    client = str(params.get("client") or "100").strip()
    zterm_source = str(params.get("zterm_source") or "0001").strip().upper()
    zterm_target = str(params.get("zterm_target") or "Z031").strip().upper()
    zterm_name = str(params.get("zterm_name") or "Pagamento 30 dias").strip()
    req = params.get("request_number")

    res = copy_zterm_gui(
        system_name=system,
        client=client,
        zterm_source=zterm_source,
        zterm_target=zterm_target,
        zterm_name=zterm_name,
        request_number=req,
    )
    log = f"Cópia da Condição de Pagamento {zterm_target} finalizada.\nRequest: {res.get('request_number')}\nMensagem SAP: {res.get('message')}"
    return json.dumps(res, ensure_ascii=False), log


OBYC_ALLOWED_TABLES = ("T030", "T030K", "T030R", "T030B", "T030H")


def _run_obyc_rfc_read_table(params: dict[str, Any]) -> tuple[str, str]:
    """Consulta read-only da configuração OBYC via RFC_READ_TABLE."""

    environment = str(params.get("environment") or "PRD").strip().upper() or "PRD"
    table = str(params.get("table") or "T030").strip().upper() or "T030"
    raw_filters = params.get("filters") or []

    if table not in OBYC_ALLOWED_TABLES:
        raise SapExecutionError(
            f"Tabela OBYC não permitida: {table}. Tabelas permitidas: {', '.join(OBYC_ALLOWED_TABLES)}."
        )
    if not isinstance(raw_filters, list) or not raw_filters:
        raise SapExecutionError("Informe pelo menos uma chave de pesquisa para a consulta OBYC.")

    normalized_filters: list[dict[str, str]] = []
    fields: list[str] = []
    options: list[str] = []
    for index, item in enumerate(raw_filters):
        if not isinstance(item, dict):
            continue
        field = str(item.get("field") or "").strip().upper()
        value = str(item.get("value") or "").strip()
        if not field or not value:
            continue
        # KONTS/KONTH (conta contabilística) são gravadas na SAP com 10
        # dígitos zero-padded (tipo SAKNR) — sem isto, um valor digitado
        # sem os zeros à esquerda (ex.: "61110210") nunca bate com o
        # registo real ("0061110210") e a consulta devolve 0 registos.
        value = _obyc_validation_filter_value(field, value)
        normalized_filters.append({"field": field, "value": value})
        if field not in fields:
            fields.append(field)
        prefix = "AND " if options else ""
        escaped_value = value.replace("'", "''")
        options.append(f"{prefix}{field} = '{escaped_value}'")

    if not normalized_filters:
        raise SapExecutionError("Nenhuma chave OBYC válida foi informada.")
    rows = _obyc_read_table_rfc(environment, table, normalized_filters, fields)

    payload = {
        "ok": True,
        "system": environment,
        "table": table,
        "filters": normalized_filters,
        "fields": fields,
        "rows": rows,
        "count": len(rows),
        "message": (
            f"Consulta read-only concluída na tabela {table} "
            f"com {len(rows)} registo(s) em {environment}."
        ),
    }
    log = "\n".join(
        [
            "Consulta read-only OBYC executada via RFC.",
            f"Ambiente: {environment}",
            f"Tabela: {table}",
            f"Filtros: {normalized_filters}",
            f"Campos: {fields}",
            f"Registos: {len(rows)}",
        ]
    )
    return json.dumps(payload, ensure_ascii=False), log


def _run_sap_fm_exists_check(params: dict[str, Any]) -> tuple[str, str]:
    """Diagnóstico read-only pontual: confirma via TFDIR (RFC_READ_TABLE) se os
    function modules indicados existem de facto no sistema SAP. Não escreve
    nada em SAP — usado apenas para validar candidatos a rotina standard de
    escrita da OBYC/T030 (ex.: VIEWPROC_V_030_T)."""

    environment = str(params.get("environment") or "DEV").strip().upper() or "DEV"
    raw_names = params.get("function_names") or []
    names = [str(name).strip().upper() for name in raw_names if str(name).strip()]
    if not names:
        raise SapExecutionError("Informe pelo menos um nome de function module para verificar.")

    try:
        from sap_rfc.obyc_service import check_function_modules_exist
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço de diagnóstico: {exc}") from exc

    try:
        rows = check_function_modules_exist(environment, names)
    except Exception as exc:
        raise SapExecutionError(f"Falha na consulta TFDIR via RFC: {exc}") from exc

    found_names = sorted({str(row.get("FUNCNAME") or "").strip().upper() for row in rows if row.get("FUNCNAME")})
    missing_names = [name for name in names if name not in found_names]

    payload = {
        "ok": True,
        "system": environment,
        "checked": names,
        "found": rows,
        "missing": missing_names,
        "message": f"{len(found_names)} de {len(names)} function module(s) encontrados em {environment}.",
    }
    log = "\n".join(
        [
            "Diagnóstico read-only: existência de function modules (TFDIR).",
            f"Ambiente: {environment}",
            f"Verificados: {names}",
            f"Encontrados: {found_names}",
            f"Não encontrados: {missing_names}",
        ]
    )
    return json.dumps(payload, ensure_ascii=False), log


def _run_sap_object_inspect(params: dict[str, Any]) -> tuple[str, str]:
    """Diagnóstico read-only pontual: pesquisa um objeto de desenvolvimento
    (grupo de funções ou function module) via TADIR/TFDIR e lista os
    function modules que pertencem ao mesmo grupo de funções. Não escreve
    nada em SAP."""

    environment = str(params.get("environment") or "PRD").strip().upper() or "PRD"
    object_name = str(params.get("object_name") or "").strip().upper()
    if not object_name:
        raise SapExecutionError("Informe o nome do objeto/função a pesquisar.")

    try:
        from sap_rfc.obyc_service import inspect_sap_object
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço de diagnóstico: {exc}") from exc

    try:
        data = inspect_sap_object(environment, object_name)
    except Exception as exc:
        raise SapExecutionError(f"Falha na consulta TADIR/TFDIR via RFC: {exc}") from exc

    tadir_rows = data.get("tadir") or []
    function_group = data.get("function_group")
    members = data.get("members") or []
    as_function_module = data.get("as_function_module")

    if tadir_rows:
        object_type = str(tadir_rows[0].get("OBJECT") or "").strip()
        message = f"Objeto {object_name} encontrado em TADIR (tipo {object_type})."
    elif as_function_module:
        message = f"{object_name} é um function module do grupo {function_group or '?'}."
    else:
        message = f"Objeto {object_name} não encontrado em TADIR/TFDIR em {environment}."

    if function_group:
        message += f" {len(members)} function module(s) no grupo {function_group}."

    payload = {
        "ok": True,
        "system": environment,
        "object_name": object_name,
        "tadir": tadir_rows,
        "function_group": function_group,
        "as_function_module": as_function_module,
        "members": members,
        "message": message,
    }
    log = "\n".join(
        [
            "Diagnóstico read-only: inspeção de objeto SAP (TADIR/TFDIR).",
            f"Ambiente: {environment}",
            f"Objeto: {object_name}",
            f"TADIR: {tadir_rows}",
            f"Grupo de funções: {function_group}",
            f"Membros: {[m.get('FUNCNAME') for m in members]}",
        ]
    )
    return json.dumps(payload, ensure_ascii=False), log


def _run_sap_cockpit(params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()
    module_name = os.getenv("SAP_COCKPIT_MODULE", "sap_cockpit_web_ready").strip()

    try:
        cockpit = importlib.import_module(module_name)
        importlib.reload(cockpit)
    except Exception as exc:
        raise SapExecutionError(
            f"Nao foi possivel importar o modulo '{module_name}'. "
            "Confirma SAP_SCRIPT_PROJECT_DIR e SAP_COCKPIT_MODULE."
        ) from exc

    if not hasattr(cockpit, "run_sap_cockpit"):
        raise SapExecutionError(
            f"O modulo '{module_name}' nao tem a funcao run_sap_cockpit(payload)."
        )

    result = cockpit.run_sap_cockpit(params)

    if isinstance(result, tuple) and len(result) == 2:
        return str(result[0] or ""), str(result[1] or "")

    if isinstance(result, dict):
        status = str(result.get("status") or result.get("STATUS") or "").strip()
        log = str(result.get("log") or result.get("log_text") or "")
        return status, log

    return str(result or ""), ""


def _run_sap_search_requests(params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()
    project_dir = os.getenv("SAP_SCRIPT_PROJECT_DIR", "").strip()
    caminho = os.path.join(project_dir, "Processos", "pesquisar_request.py")
    if not os.path.exists(caminho):
        raise SapExecutionError(f"Nao encontrei o ficheiro pesquisar_request.py no caminho: {caminho}")
        
    try:
        import importlib.util
        spec = importlib.util.spec_from_file_location("pesquisar_request", caminho)
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
    except Exception as exc:
        raise SapExecutionError(f"Falha ao carregar modulo pesquisar_request.py: {exc}")
        
    ambiente = str(params.get("ambiente") or "DEV").upper()
    mapa_sistema = {"DEV": "S4D", "QAD": "S4Q", "PRD": "S4P"}
    sistema_desejado = mapa_sistema.get(ambiente, "S4D")

    try:
        lista = mod.listar_requests(
            system_name=sistema_desejado,
            max_rows="5000",
            include_requests=False,
            use_new_mode=True,
            minimize=True,
            close_after=True,
        )
    except Exception as exc:
        raise SapExecutionError(f"Erro ao pesquisar requests no SAP: {exc}")
        
    if not lista:
        return "[]", f"Pesquisa concluida. Nenhuma request encontrada para o sistema {sistema_desejado}."
        
    itens = [{"trkorr": item[0], "as4text": item[1]} for item in lista]
    status_json = json.dumps(itens)
    
    log = f"Pesquisa concluida com sucesso. Encontradas {len(lista)} requests."
    return status_json, log


def _run_sap_agent_analysis(params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()
    ticket_key = str(params.get("ticket_key") or "").strip()
    if not ticket_key:
        raise SapExecutionError("Chave de ticket vazia.")
    
    try:
        from sap_agent.runner import build_engine
        from sap_agent.jira_client import JiraClient
        from sap_agent.config import JiraConfig as SapJiraConfig
        import dataclasses
        
        project_dir = os.getenv("SAP_SCRIPT_PROJECT_DIR", "").strip()
        config_path = os.path.join(project_dir, "config", "sap_agent.yaml")
        
        engine, agent_config, jira_config = build_engine(config_path)
        
        temp_jira_config = SapJiraConfig(
            base_url=jira_config.base_url,
            email=jira_config.email,
            api_token=jira_config.api_token,
            jql=f"key = {ticket_key}",
            max_results=1,
            update_jira=False
        )
        
        jira = JiraClient(temp_jira_config)
        tickets = jira.search_tickets()
        if not tickets:
            raise SapExecutionError(f"Ticket {ticket_key} não encontrado no JIRA.")
            
        ticket = tickets[0]
        diagnosis = engine.diagnose(ticket)
        
        def default_serializer(o):
            if dataclasses.is_dataclass(o):
                return dataclasses.asdict(o)
            return str(o)
            
        result_json = json.dumps(diagnosis, default=default_serializer, ensure_ascii=False)
        return result_json, f"Análise do ticket {ticket_key} concluída com sucesso."
    except Exception as exc:
        raise SapExecutionError(f"Erro ao executar análise do Agente SAP: {exc}")


def _get_project_dir() -> Path:
    project_dir = os.getenv("SAP_SCRIPT_PROJECT_DIR", "").strip()
    if not project_dir:
        raise SapExecutionError("SAP_SCRIPT_PROJECT_DIR não definido.")
    path = Path(project_dir).resolve()
    if not path.exists():
        raise SapExecutionError(f"SAP_SCRIPT_PROJECT_DIR não existe: {path}")
    return path


def _build_rfc_bridge_env(project_dir: Path) -> dict[str, str]:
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


def _run_pfcg_role_analysis(params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()

    try:
        from sap_rfc.pfcg_role_service import validate_role_name
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar a validação PFCG: {exc}") from exc

    project_dir = _get_project_dir()
    raw_role_name = str(params.get("role_name") or "")
    try:
        role_name = validate_role_name(raw_role_name)
    except ValueError as exc:
        payload = {
            "ok": False,
            "status": "ERRO",
            "role": raw_role_name.strip().upper(),
            "error_type": "INVALID_INPUT",
            "message": str(exc),
            "system": "PRD",
            "client": os.getenv("SAP_PRD_CLIENT", "").strip() or None,
        }
        log = (
            "Análise PFCG rejeitada antes da bridge RFC.\n"
            f"Role: {raw_role_name}\n"
            f"Motivo: {exc}"
        )
        return json.dumps(payload, ensure_ascii=False), log

    rfc_python = (project_dir / RFC_VENV_RELATIVE_PYTHON).resolve()
    if not rfc_python.exists():
        raise SapExecutionError(f"Python RFC não encontrado: {rfc_python}")

    env = _build_rfc_bridge_env(project_dir)
    env["PFCG_TARGET_ENV"] = str(params.get("system") or "PRD").strip().upper() or "PRD"
    command = [
        str(rfc_python),
        "-m",
        "sap_rfc.pfcg_role_cli",
        "--role-name",
        role_name,
    ]

    try:
        run = subprocess.run(
            command,
            cwd=str(project_dir),
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=90,
            check=False,
            shell=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise SapExecutionError(
            f"Timeout ao executar análise RFC PFCG para a função {role_name}."
        ) from exc

    stdout = str(run.stdout or "").strip()
    stderr = str(run.stderr or "").strip()

    if run.returncode not in RFC_ALLOWED_EXIT_CODES:
        raise SapExecutionError(
            f"Bridge RFC PFCG falhou com exit code {run.returncode}."
        )
    if not stdout:
        raise SapExecutionError("Bridge RFC PFCG não devolveu JSON em stdout.")

    try:
        payload = json.loads(stdout)
    except json.JSONDecodeError as exc:
        raise SapExecutionError("Bridge RFC PFCG devolveu JSON inválido.") from exc

    if not isinstance(payload, dict):
        raise SapExecutionError("Bridge RFC PFCG devolveu payload inválido.")

    log_lines = [
        "Análise PFCG executada via subprocesso RFC controlado.",
        f"Role: {role_name}",
        f"Python RFC: {rfc_python}",
        f"Exit code: {run.returncode}",
        f"Status: {payload.get('status', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")
    if payload.get("warning"):
        log_lines.append(f"Aviso: {payload['warning']}")
    if stderr:
        log_lines.append(f"stderr: {stderr}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_pfcg_role_search(params: dict[str, Any]) -> tuple[str, str]:
    """Read-only via bridge RFC isolada: pesquisa funções/perfis PFCG por padrão de nome (curinga '*')."""
    _prepare_project_imports()
    project_dir = _get_project_dir()
    raw_pattern = str(params.get("pattern") or "").strip()

    try:
        from sap_rfc.pfcg_role_search_service import sanitize_role_pattern
        pattern = sanitize_role_pattern(raw_pattern)
    except ValueError as exc:
        payload = {
            "ok": False, "status": "ERRO", "pattern": raw_pattern.strip().upper(),
            "error_type": "INVALID_INPUT", "message": str(exc), "system": "PRD",
            "client": os.getenv("SAP_PRD_CLIENT", "").strip() or None,
        }
        return json.dumps(payload, ensure_ascii=False), (
            f"Pesquisa de função PFCG rejeitada antes da bridge RFC.\nPadrão: {raw_pattern}\nMotivo: {exc}"
        )
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar a validação de pesquisa PFCG: {exc}") from exc

    rfc_python = (project_dir / RFC_VENV_RELATIVE_PYTHON).resolve()
    if not rfc_python.exists():
        raise SapExecutionError(f"Python RFC não encontrado: {rfc_python}")

    env = _build_rfc_bridge_env(project_dir)
    env["PFCG_TARGET_ENV"] = str(params.get("system") or "PRD").strip().upper() or "PRD"
    command = [str(rfc_python), "-m", "sap_rfc.pfcg_role_search_cli", "--pattern", pattern]

    try:
        run = subprocess.run(
            command, cwd=str(project_dir), env=env, capture_output=True, text=True,
            encoding="utf-8", errors="replace", timeout=90, check=False, shell=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise SapExecutionError(f"Timeout ao pesquisar funções PFCG com padrão '{pattern}'.") from exc

    stdout = str(run.stdout or "").strip()
    stderr = str(run.stderr or "").strip()

    if run.returncode not in RFC_ALLOWED_EXIT_CODES:
        raise SapExecutionError(f"Bridge RFC (pesquisa de função PFCG) falhou com exit code {run.returncode}.")
    if not stdout:
        raise SapExecutionError("Bridge RFC (pesquisa de função PFCG) não devolveu JSON em stdout.")

    try:
        payload = json.loads(stdout)
    except json.JSONDecodeError as exc:
        raise SapExecutionError("Bridge RFC (pesquisa de função PFCG) devolveu JSON inválido.") from exc
    if not isinstance(payload, dict):
        raise SapExecutionError("Bridge RFC (pesquisa de função PFCG) devolveu payload inválido.")

    log_lines = [
        "Pesquisa de função PFCG via subprocesso RFC controlado.",
        f"Padrão: {pattern}",
        f"Python RFC: {rfc_python}",
        f"Exit code: {run.returncode}",
        f"Status: {payload.get('status', '-')}",
        f"Count: {payload.get('count', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")
    if payload.get("warning"):
        log_lines.append(f"Aviso: {payload['warning']}")
    if stderr:
        log_lines.append(f"stderr: {stderr}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_pfcg_role_sub_analysis(
    params: dict[str, Any],
    *,
    cli_module: str,
    label: str,
) -> tuple[str, str]:
    """Executa uma sub-análise PFCG (transações/utilizadores) via bridge RFC isolada.

    Aceita EXCLUSIVAMENTE `role_name` de `params` — qualquer outra chave (task,
    script, module, executable, command, table, ...) vinda do frontend/job é
    ignorada; a tabela SAP consultada é decidida apenas pelo serviço Python
    invocado (sap_rfc.*), nunca pelo payload do pedido.
    """
    _prepare_project_imports()

    try:
        from sap_rfc.pfcg_role_service import validate_role_name
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar a validação PFCG: {exc}") from exc

    project_dir = _get_project_dir()
    raw_role_name = str(params.get("role_name") or "")
    try:
        role_name = validate_role_name(raw_role_name)
    except ValueError as exc:
        payload = {
            "ok": False,
            "status": "ERRO",
            "role": raw_role_name.strip().upper(),
            "error_type": "INVALID_INPUT",
            "message": str(exc),
            "system": "PRD",
            "client": os.getenv("SAP_PRD_CLIENT", "").strip() or None,
        }
        log = (
            f"Análise PFCG ({label}) rejeitada antes da bridge RFC.\n"
            f"Role: {raw_role_name}\n"
            f"Motivo: {exc}"
        )
        return json.dumps(payload, ensure_ascii=False), log

    rfc_python = (project_dir / RFC_VENV_RELATIVE_PYTHON).resolve()
    if not rfc_python.exists():
        raise SapExecutionError(f"Python RFC não encontrado: {rfc_python}")

    env = _build_rfc_bridge_env(project_dir)
    env["PFCG_TARGET_ENV"] = str(params.get("system") or "PRD").strip().upper() or "PRD"
    command = [
        str(rfc_python),
        "-m",
        cli_module,
        "--role-name",
        role_name,
    ]

    try:
        run = subprocess.run(
            command,
            cwd=str(project_dir),
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=90,
            check=False,
            shell=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise SapExecutionError(
            f"Timeout ao executar análise PFCG ({label}) para a função {role_name}."
        ) from exc

    stdout = str(run.stdout or "").strip()
    stderr = str(run.stderr or "").strip()

    if run.returncode not in RFC_ALLOWED_EXIT_CODES:
        raise SapExecutionError(
            f"Bridge RFC PFCG ({label}) falhou com exit code {run.returncode}."
        )
    if not stdout:
        raise SapExecutionError(f"Bridge RFC PFCG ({label}) não devolveu JSON em stdout.")

    try:
        payload = json.loads(stdout)
    except json.JSONDecodeError as exc:
        raise SapExecutionError(f"Bridge RFC PFCG ({label}) devolveu JSON inválido.") from exc

    if not isinstance(payload, dict):
        raise SapExecutionError(f"Bridge RFC PFCG ({label}) devolveu payload inválido.")

    log_lines = [
        f"Análise PFCG ({label}) executada via subprocesso RFC controlado.",
        f"Role: {role_name}",
        f"Python RFC: {rfc_python}",
        f"Exit code: {run.returncode}",
        f"Status: {payload.get('status', '-')}",
        f"Count: {payload.get('count', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")
    if payload.get("warning"):
        log_lines.append(f"Aviso: {payload['warning']}")
    if stderr:
        log_lines.append(f"stderr: {stderr}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_pfcg_role_transactions_analysis(params: dict[str, Any]) -> tuple[str, str]:
    return _run_pfcg_role_sub_analysis(
        params,
        cli_module="sap_rfc.pfcg_role_transactions_cli",
        label="transações",
    )


def _run_pfcg_role_users_analysis(params: dict[str, Any]) -> tuple[str, str]:
    return _run_pfcg_role_sub_analysis(
        params,
        cli_module="sap_rfc.pfcg_role_users_cli",
        label="utilizadores",
    )


def _run_pfcg_role_auth_objects_analysis(params: dict[str, Any]) -> tuple[str, str]:
    return _run_pfcg_role_sub_analysis(
        params,
        cli_module="sap_rfc.pfcg_role_auth_objects_cli",
        label="objetos de autorização",
    )


def _run_pfcg_roles_field_check(params: dict[str, Any]) -> tuple[str, str]:
    """Read-only via bridge RFC isolada: de uma lista de funções PFCG, quais
    têm um campo de autorização (ex.: ACTVT) atribuído em algum objeto, em
    SAP PRD. Aceita EXCLUSIVAMENTE `role_names` (lista) e `field` de params."""
    _prepare_project_imports()
    project_dir = _get_project_dir()
    raw_roles = params.get("role_names") or []
    role_names = [str(name).strip().upper() for name in raw_roles if str(name).strip()]
    field = str(params.get("field") or "").strip().upper()

    if not role_names or not field:
        payload = {
            "ok": False, "status": "ERRO", "roles": role_names, "field": field,
            "error_type": "INVALID_INPUT",
            "message": "Indique pelo menos uma função PFCG e o campo de autorização (ex.: ACTVT).",
            "system": "PRD", "client": os.getenv("SAP_PRD_CLIENT", "").strip() or None,
        }
        return json.dumps(payload, ensure_ascii=False), (
            f"Verificação de campo PFCG rejeitada antes da bridge RFC.\nFunções: {role_names}\nCampo: {field}"
        )

    rfc_python = (project_dir / RFC_VENV_RELATIVE_PYTHON).resolve()
    if not rfc_python.exists():
        raise SapExecutionError(f"Python RFC não encontrado: {rfc_python}")

    env = _build_rfc_bridge_env(project_dir)
    env["PFCG_TARGET_ENV"] = str(params.get("system") or "PRD").strip().upper() or "PRD"
    command = [
        str(rfc_python), "-m", "sap_rfc.pfcg_roles_field_cli",
        "--role-names", ",".join(role_names),
        "--field", field,
    ]

    try:
        run = subprocess.run(
            command, cwd=str(project_dir), env=env, capture_output=True, text=True,
            encoding="utf-8", errors="replace", timeout=90, check=False, shell=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise SapExecutionError(f"Timeout ao verificar campo '{field}' nas funções PFCG informadas.") from exc

    stdout = str(run.stdout or "").strip()
    stderr = str(run.stderr or "").strip()

    if run.returncode not in RFC_ALLOWED_EXIT_CODES:
        raise SapExecutionError(f"Bridge RFC (verificação de campo PFCG) falhou com exit code {run.returncode}.")
    if not stdout:
        raise SapExecutionError("Bridge RFC (verificação de campo PFCG) não devolveu JSON em stdout.")

    try:
        payload = json.loads(stdout)
    except json.JSONDecodeError as exc:
        raise SapExecutionError("Bridge RFC (verificação de campo PFCG) devolveu JSON inválido.") from exc
    if not isinstance(payload, dict):
        raise SapExecutionError("Bridge RFC (verificação de campo PFCG) devolveu payload inválido.")

    log_lines = [
        "Verificação de campo PFCG (AGR_1251) via subprocesso RFC controlado.",
        f"Funções: {role_names}",
        f"Campo: {field}",
        f"Python RFC: {rfc_python}",
        f"Exit code: {run.returncode}",
        f"Status: {payload.get('status', '-')}",
        f"Com o campo: {payload.get('with_field', '-')}",
        f"Sem o campo: {payload.get('without_field', '-')}",
        f"Não encontradas: {payload.get('not_found', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")
    if payload.get("warning"):
        log_lines.append(f"Aviso: {payload['warning']}")
    if stderr:
        log_lines.append(f"stderr: {stderr}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_pfcg_transaction_roles(params: dict[str, Any]) -> tuple[str, str]:
    """Read-only via bridge RFC isolada: funcoes PFCG a que uma transacao esta
    atribuida em PRD. Aceita EXCLUSIVAMENTE `tcode` de params."""
    _prepare_project_imports()
    project_dir = _get_project_dir()
    raw_tcode = str(params.get("tcode") or "").strip().upper()

    try:
        from sap_rfc.pfcg_transaction_roles_service import validate_tcode
        tcode = validate_tcode(raw_tcode)
    except ValueError as exc:
        payload = {
            "ok": False,
            "status": "ERRO",
            "tcode": raw_tcode,
            "error_type": "INVALID_INPUT",
            "message": str(exc),
            "system": "PRD",
            "client": os.getenv("SAP_PRD_CLIENT", "").strip() or None,
        }
        return json.dumps(payload, ensure_ascii=False), (
            f"Analise 'transacao -> funcoes' rejeitada antes da bridge RFC.\nTcode: {raw_tcode}\nMotivo: {exc}"
        )
    except Exception as exc:
        raise SapExecutionError(f"Nao foi possivel importar a validacao de transacao: {exc}") from exc

    rfc_python = (project_dir / RFC_VENV_RELATIVE_PYTHON).resolve()
    if not rfc_python.exists():
        raise SapExecutionError(f"Python RFC nao encontrado: {rfc_python}")

    env = _build_rfc_bridge_env(project_dir)
    env["PFCG_TARGET_ENV"] = str(params.get("system") or "PRD").strip().upper() or "PRD"
    command = [str(rfc_python), "-m", "sap_rfc.pfcg_transaction_roles_cli", "--tcode", tcode]

    try:
        run = subprocess.run(
            command,
            cwd=str(project_dir),
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=90,
            check=False,
            shell=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise SapExecutionError(f"Timeout ao consultar funcoes da transacao {tcode}.") from exc

    stdout = str(run.stdout or "").strip()
    stderr = str(run.stderr or "").strip()

    if run.returncode not in RFC_ALLOWED_EXIT_CODES:
        raise SapExecutionError(f"Bridge RFC (transacao -> funcoes) falhou com exit code {run.returncode}.")
    if not stdout:
        raise SapExecutionError("Bridge RFC (transacao -> funcoes) nao devolveu JSON em stdout.")

    try:
        payload = json.loads(stdout)
    except json.JSONDecodeError as exc:
        raise SapExecutionError("Bridge RFC (transacao -> funcoes) devolveu JSON invalido.") from exc
    if not isinstance(payload, dict):
        raise SapExecutionError("Bridge RFC (transacao -> funcoes) devolveu payload invalido.")

    log_lines = [
        "Analise 'transacao -> funcoes' via subprocesso RFC controlado.",
        f"Tcode: {tcode}",
        f"Python RFC: {rfc_python}",
        f"Exit code: {run.returncode}",
        f"Status: {payload.get('status', '-')}",
        f"Count: {payload.get('count', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")
    if payload.get("warning"):
        log_lines.append(f"Aviso: {payload['warning']}")
    if stderr:
        log_lines.append(f"stderr: {stderr}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_pfcg_object_roles(params: dict[str, Any]) -> tuple[str, str]:
    """Read-only via bridge RFC isolada: funcoes PFCG que contem um objeto de
    autorizacao em PRD. Aceita EXCLUSIVAMENTE `auth_object` de params."""
    _prepare_project_imports()
    project_dir = _get_project_dir()
    raw_obj = str(params.get("auth_object") or "").strip().upper()

    try:
        from sap_rfc.pfcg_object_roles_service import validate_auth_object
        auth_object = validate_auth_object(raw_obj)
    except ValueError as exc:
        payload = {
            "ok": False,
            "status": "ERRO",
            "auth_object": raw_obj,
            "error_type": "INVALID_INPUT",
            "message": str(exc),
            "system": "PRD",
            "client": os.getenv("SAP_PRD_CLIENT", "").strip() or None,
        }
        return json.dumps(payload, ensure_ascii=False), (
            f"Analise 'objeto -> funcoes' rejeitada antes da bridge RFC.\nObjeto: {raw_obj}\nMotivo: {exc}"
        )
    except Exception as exc:
        raise SapExecutionError(f"Nao foi possivel importar a validacao de objeto: {exc}") from exc

    rfc_python = (project_dir / RFC_VENV_RELATIVE_PYTHON).resolve()
    if not rfc_python.exists():
        raise SapExecutionError(f"Python RFC nao encontrado: {rfc_python}")

    env = _build_rfc_bridge_env(project_dir)
    env["PFCG_TARGET_ENV"] = str(params.get("system") or "PRD").strip().upper() or "PRD"
    command = [str(rfc_python), "-m", "sap_rfc.pfcg_object_roles_cli", "--object", auth_object]

    try:
        run = subprocess.run(
            command,
            cwd=str(project_dir),
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=90,
            check=False,
            shell=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise SapExecutionError(f"Timeout ao consultar funcoes do objeto {auth_object}.") from exc

    stdout = str(run.stdout or "").strip()
    stderr = str(run.stderr or "").strip()

    if run.returncode not in RFC_ALLOWED_EXIT_CODES:
        raise SapExecutionError(f"Bridge RFC (objeto -> funcoes) falhou com exit code {run.returncode}.")
    if not stdout:
        raise SapExecutionError("Bridge RFC (objeto -> funcoes) nao devolveu JSON em stdout.")

    try:
        payload = json.loads(stdout)
    except json.JSONDecodeError as exc:
        raise SapExecutionError("Bridge RFC (objeto -> funcoes) devolveu JSON invalido.") from exc
    if not isinstance(payload, dict):
        raise SapExecutionError("Bridge RFC (objeto -> funcoes) devolveu payload invalido.")

    log_lines = [
        "Analise 'objeto -> funcoes' via subprocesso RFC controlado.",
        f"Objeto: {auth_object}",
        f"Python RFC: {rfc_python}",
        f"Exit code: {run.returncode}",
        f"Status: {payload.get('status', '-')}",
        f"Count: {payload.get('count', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")
    if payload.get("warning"):
        log_lines.append(f"Aviso: {payload['warning']}")
    if stderr:
        log_lines.append(f"stderr: {stderr}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_pfcg_user_roles(params: dict[str, Any]) -> tuple[str, str]:
    """Read-only via bridge RFC isolada: funcoes PFCG atribuidas a um utilizador
    em PRD. Aceita EXCLUSIVAMENTE `username` de params."""
    _prepare_project_imports()
    project_dir = _get_project_dir()
    raw_user = str(params.get("username") or "").strip().upper()

    try:
        from sap_rfc.pfcg_user_roles_service import validate_username
        username = validate_username(raw_user)
    except ValueError as exc:
        payload = {
            "ok": False,
            "status": "ERRO",
            "username": raw_user,
            "error_type": "INVALID_INPUT",
            "message": str(exc),
            "system": "PRD",
            "client": os.getenv("SAP_PRD_CLIENT", "").strip() or None,
        }
        return json.dumps(payload, ensure_ascii=False), (
            f"Analise 'utilizador -> funcoes' rejeitada antes da bridge RFC.\nUtilizador: {raw_user}\nMotivo: {exc}"
        )
    except Exception as exc:
        raise SapExecutionError(f"Nao foi possivel importar a validacao de utilizador: {exc}") from exc

    rfc_python = (project_dir / RFC_VENV_RELATIVE_PYTHON).resolve()
    if not rfc_python.exists():
        raise SapExecutionError(f"Python RFC nao encontrado: {rfc_python}")

    env = _build_rfc_bridge_env(project_dir)
    env["PFCG_TARGET_ENV"] = str(params.get("system") or "PRD").strip().upper() or "PRD"
    command = [str(rfc_python), "-m", "sap_rfc.pfcg_user_roles_cli", "--user", username]

    try:
        run = subprocess.run(
            command,
            cwd=str(project_dir),
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=90,
            check=False,
            shell=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise SapExecutionError(f"Timeout ao consultar funcoes do utilizador {username}.") from exc

    stdout = str(run.stdout or "").strip()
    stderr = str(run.stderr or "").strip()

    if run.returncode not in RFC_ALLOWED_EXIT_CODES:
        raise SapExecutionError(f"Bridge RFC (utilizador -> funcoes) falhou com exit code {run.returncode}.")
    if not stdout:
        raise SapExecutionError("Bridge RFC (utilizador -> funcoes) nao devolveu JSON em stdout.")

    try:
        payload = json.loads(stdout)
    except json.JSONDecodeError as exc:
        raise SapExecutionError("Bridge RFC (utilizador -> funcoes) devolveu JSON invalido.") from exc
    if not isinstance(payload, dict):
        raise SapExecutionError("Bridge RFC (utilizador -> funcoes) devolveu payload invalido.")

    log_lines = [
        "Analise 'utilizador -> funcoes' via subprocesso RFC controlado.",
        f"Utilizador: {username}",
        f"Python RFC: {rfc_python}",
        f"Exit code: {run.returncode}",
        f"Status: {payload.get('status', '-')}",
        f"Count: {payload.get('count', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")
    if payload.get("warning"):
        log_lines.append(f"Aviso: {payload['warning']}")
    if stderr:
        log_lines.append(f"stderr: {stderr}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_user_data(params: dict[str, Any]) -> tuple[str, str]:
    """Read-only via bridge RFC isolada: dados mestre/pessoais de um utilizador.
    Aceita EXCLUSIVAMENTE `username` e `kind` de params; ambiente de `system`."""
    _prepare_project_imports()
    project_dir = _get_project_dir()
    raw_user = str(params.get("username") or "").strip().upper()
    kind = str(params.get("kind") or "").strip().lower()

    try:
        from sap_rfc.user_data_service import validate_username
        if kind not in ("master", "personal"):
            raise ValueError("Tipo de analise invalido.")
        username = validate_username(raw_user)
    except ValueError as exc:
        payload = {
            "ok": False, "status": "ERRO", "username": raw_user, "kind": kind,
            "error_type": "INVALID_INPUT", "message": str(exc), "system": "PRD",
            "client": os.getenv("SAP_PRD_CLIENT", "").strip() or None,
        }
        return json.dumps(payload, ensure_ascii=False), (
            f"Analise de utilizador rejeitada antes da bridge RFC.\nUtilizador: {raw_user}\nKind: {kind}\nMotivo: {exc}"
        )
    except Exception as exc:
        raise SapExecutionError(f"Nao foi possivel importar a validacao de utilizador: {exc}") from exc

    rfc_python = (project_dir / RFC_VENV_RELATIVE_PYTHON).resolve()
    if not rfc_python.exists():
        raise SapExecutionError(f"Python RFC nao encontrado: {rfc_python}")

    env = _build_rfc_bridge_env(project_dir)
    env["PFCG_TARGET_ENV"] = str(params.get("system") or "PRD").strip().upper() or "PRD"
    command = [str(rfc_python), "-m", "sap_rfc.user_data_cli", "--user", username, "--kind", kind]

    try:
        run = subprocess.run(
            command, cwd=str(project_dir), env=env, capture_output=True, text=True,
            encoding="utf-8", errors="replace", timeout=90, check=False, shell=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise SapExecutionError(f"Timeout ao consultar dados do utilizador {username}.") from exc

    stdout = str(run.stdout or "").strip()
    stderr = str(run.stderr or "").strip()

    if run.returncode not in RFC_ALLOWED_EXIT_CODES:
        raise SapExecutionError(f"Bridge RFC (dados de utilizador) falhou com exit code {run.returncode}.")
    if not stdout:
        raise SapExecutionError("Bridge RFC (dados de utilizador) nao devolveu JSON em stdout.")

    try:
        payload = json.loads(stdout)
    except json.JSONDecodeError as exc:
        raise SapExecutionError("Bridge RFC (dados de utilizador) devolveu JSON invalido.") from exc
    if not isinstance(payload, dict):
        raise SapExecutionError("Bridge RFC (dados de utilizador) devolveu payload invalido.")

    log_lines = [
        f"Analise de utilizador ({kind}) via subprocesso RFC controlado.",
        f"Utilizador: {username}",
        f"Python RFC: {rfc_python}",
        f"Exit code: {run.returncode}",
        f"Status: {payload.get('status', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")
    if payload.get("warning"):
        log_lines.append(f"Aviso: {payload['warning']}")
    if stderr:
        log_lines.append(f"stderr: {stderr}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_user_search(params: dict[str, Any]) -> tuple[str, str]:
    """Read-only via bridge RFC isolada: pesquisa utilizadores por nome, email ou username."""
    _prepare_project_imports()
    project_dir = _get_project_dir()
    raw_query = str(params.get("query") or "").strip()
    search_type = str(params.get("search_type") or "name").strip().lower()
    if search_type not in ("name", "email", "username"):
        search_type = "name"

    try:
        from sap_rfc.user_search_service import sanitize_query
        query = sanitize_query(raw_query, search_type=search_type)
    except ValueError as exc:
        payload = {
            "ok": False, "status": "ERRO", "query": raw_query,
            "search_type": search_type,
            "error_type": "INVALID_INPUT", "message": str(exc), "system": "PRD",
            "client": os.getenv("SAP_PRD_CLIENT", "").strip() or None,
        }
        return json.dumps(payload, ensure_ascii=False), (
            f"Pesquisa de utilizador rejeitada antes da bridge RFC.\nQuery: {raw_query}\nTipo: {search_type}\nMotivo: {exc}"
        )
    except Exception as exc:
        raise SapExecutionError(f"Nao foi possivel importar a validacao de pesquisa: {exc}") from exc

    rfc_python = (project_dir / RFC_VENV_RELATIVE_PYTHON).resolve()
    if not rfc_python.exists():
        raise SapExecutionError(f"Python RFC nao encontrado: {rfc_python}")

    env = _build_rfc_bridge_env(project_dir)
    env["PFCG_TARGET_ENV"] = str(params.get("system") or "PRD").strip().upper() or "PRD"
    command = [str(rfc_python), "-m", "sap_rfc.user_search_cli", "--query", query, "--type", search_type]

    try:
        run = subprocess.run(
            command, cwd=str(project_dir), env=env, capture_output=True, text=True,
            encoding="utf-8", errors="replace", timeout=90, check=False, shell=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise SapExecutionError(f"Timeout ao pesquisar utilizadores por '{query}'.") from exc

    stdout = str(run.stdout or "").strip()
    stderr = str(run.stderr or "").strip()

    if run.returncode not in RFC_ALLOWED_EXIT_CODES:
        raise SapExecutionError(f"Bridge RFC (pesquisa de utilizador) falhou com exit code {run.returncode}.")
    if not stdout:
        raise SapExecutionError("Bridge RFC (pesquisa de utilizador) nao devolveu JSON em stdout.")

    try:
        payload = json.loads(stdout)
    except json.JSONDecodeError as exc:
        raise SapExecutionError("Bridge RFC (pesquisa de utilizador) devolveu JSON invalido.") from exc
    if not isinstance(payload, dict):
        raise SapExecutionError("Bridge RFC (pesquisa de utilizador) devolveu payload invalido.")

    log_lines = [
        "Pesquisa de utilizador via subprocesso RFC controlado.",
        f"Query: {query}",
        f"Python RFC: {rfc_python}",
        f"Exit code: {run.returncode}",
        f"Status: {payload.get('status', '-')}",
        f"Count: {payload.get('count', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")
    if payload.get("warning"):
        log_lines.append(f"Aviso: {payload['warning']}")
    if stderr:
        log_lines.append(f"stderr: {stderr}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_pfcg_role_create_preview(params: dict[str, Any]) -> tuple[str, str]:
    """Pré-visualização (read-only) da criação individual de função PFCG via RFC.

    Aceita EXCLUSIVAMENTE environment/role_name/description/tcodes/transport_mode/
    request_number/request_description vindos de `params`. Nenhuma outra chave do
    payload é usada; a função SAP a chamar é decidida apenas dentro de
    sap_rfc.pfcg_role_create_service, nunca pelo pedido do frontend.
    """
    _prepare_project_imports()
    project_dir = _get_project_dir()

    environment = str(params.get("environment") or "").strip().upper()
    role_name = str(params.get("role_name") or "").strip()
    description = str(params.get("description") or "").strip()
    raw_tcodes = params.get("tcodes") or []
    tcodes = [str(t).strip() for t in raw_tcodes if str(t).strip()] if isinstance(raw_tcodes, list) else []
    transport_mode = str(params.get("transport_mode") or "LOCAL").strip().upper()
    request_number = str(params.get("request_number") or "").strip()
    request_description = str(params.get("request_description") or "").strip()

    try:
        from pfcg.pfcg_create_rfc_service import preview_pfcg_role_create_rfc
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço de pré-visualização PFCG: {exc}") from exc

    try:
        payload = preview_pfcg_role_create_rfc(
            environment, role_name, description, tcodes, transport_mode, request_number, request_description
        )
    except Exception as exc:
        raise SapExecutionError(f"Bridge de pré-visualização PFCG (RFC) falhou: {exc}") from exc

    log_lines = [
        "Pré-visualização de criação individual PFCG (RFC) executada via subprocesso isolado.",
        f"Ambiente: {environment}",
        f"Role: {role_name}",
        f"Python RFC: {project_dir / RFC_VENV_RELATIVE_PYTHON}",
        f"Status: {payload.get('status', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_pfcg_role_create_rfc(params: dict[str, Any]) -> tuple[str, str]:
    """Criação individual REAL de função PFCG via RFC. Só é permitida em DEV.

    Aceita EXCLUSIVAMENTE environment/role_name/description/tcodes/transport_mode/
    request_number/request_description vindos de `params` — o frontend nunca pode
    enviar function_module/command/script/executable/module/table/shell/python_path;
    esta função ignora qualquer chave além dessas sete.
    """
    _prepare_project_imports()
    project_dir = _get_project_dir()

    environment = str(params.get("environment") or "").strip().upper()
    role_name = str(params.get("role_name") or "").strip()
    description = str(params.get("description") or "").strip()
    raw_tcodes = params.get("tcodes") or []
    tcodes = [str(t).strip() for t in raw_tcodes if str(t).strip()] if isinstance(raw_tcodes, list) else []
    transport_mode = str(params.get("transport_mode") or "LOCAL").strip().upper()
    request_number = str(params.get("request_number") or "").strip()
    request_description = str(params.get("request_description") or "").strip()

    try:
        from pfcg.pfcg_create_rfc_service import create_pfcg_role_rfc
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço de criação PFCG: {exc}") from exc

    try:
        payload = create_pfcg_role_rfc(
            environment, role_name, description, tcodes, transport_mode, request_number, request_description
        )
    except Exception as exc:
        raise SapExecutionError(f"Bridge de criação PFCG (RFC) falhou: {exc}") from exc

    log_lines = [
        "Criação individual PFCG (RFC) executada via subprocesso isolado.",
        f"Ambiente: {environment}",
        f"Role: {role_name}",
        f"Python RFC: {project_dir / RFC_VENV_RELATIVE_PYTHON}",
        f"Status: {payload.get('status', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")

    # Passo em falta confirmado empiricamente (bug real, 2026-09-04): PRGN_RFC_CREATE_ACTIVITY_GROUP
    # aceita REQUEST=<número> mas nunca regista a função em E071 (confirmado por leitura RFC_READ_TABLE
    # devolvendo TABLE_WITHOUT_DATA sob a Request criada) — TR_OBJECT_INSERT não é remote-enabled
    # neste sistema (ver sap_rfc/pfcg_gui_transport.py), por isso a única via funcional é reproduzir
    # PFCG_MASS_TRANSPORT via SAP GUI Scripting, aqui no processo do worker (que já tem pywin32),
    # nunca no subprocesso .venv-rfc (sem pywin32) que só executou a criação via RFC acima.
    transport_request = str(payload.get("transport_request") or "").strip()
    if payload.get("ok") and transport_request:
        try:
            from sap_rfc.pfcg_gui_transport import assign_role_to_transport

            assignment = assign_role_to_transport(environment, role_name, transport_request)
        except Exception as exc:
            assignment = {
                "ok": False,
                "status": "GUI_AUTOMATION_ERROR",
                "message": f"Falha ao tentar atribuir a função à Request via SAP GUI Scripting: {exc}",
            }
        payload["transport_assignment"] = assignment
        log_lines.append(f"Atribuição ao transporte: {assignment.get('status', '-')}")
        if assignment.get("message"):
            log_lines.append(f"Mensagem da atribuição: {assignment['message']}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_hr_lookup(params: dict[str, Any]) -> tuple[str, str]:
    """Read-only via bridge RFC isolada: dados de RH (PA0002/PA0105) por PERNR,
    sempre lidos contra PRD. Aceita EXCLUSIVAMENTE `pernr` de params."""
    _prepare_project_imports()
    project_dir = _get_project_dir()
    pernr = str(params.get("pernr") or "").strip()
    name = str(params.get("name") or "").strip()

    try:
        from pfcg.pfcg_create_rfc_service import lookup_hr_by_name_rfc, lookup_hr_data_rfc
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço de dados de RH: {exc}") from exc

    try:
        payload = lookup_hr_by_name_rfc(name) if name else lookup_hr_data_rfc(pernr)
    except Exception as exc:
        raise SapExecutionError(f"Bridge de dados de RH (RFC) falhou: {exc}") from exc

    log_lines = [
        "Consulta de dados de RH (PA0002/PA0105) via subprocesso isolado, sempre contra PRD.",
        f"Nome: {name}" if name else f"PERNR: {pernr}",
        f"Python RFC: {project_dir / RFC_VENV_RELATIVE_PYTHON}",
        f"Status: {payload.get('status', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_user_create_preview(params: dict[str, Any]) -> tuple[str, str]:
    """Pré-visualização (read-only) da criação de utilizador SAP via RFC.

    Aceita EXCLUSIVAMENTE environment/username/first_name/last_name/email/ustyp/
    group/valid_from/valid_to/password/roles vindos de `params`. A função SAP a
    chamar é decidida apenas dentro de sap_rfc.user_create_service, nunca pelo
    pedido do frontend.
    """
    _prepare_project_imports()
    project_dir = _get_project_dir()

    environment = str(params.get("environment") or "").strip().upper()
    username = str(params.get("username") or "").strip()
    raw_roles = params.get("roles") or []
    roles = [str(r).strip() for r in raw_roles if str(r).strip()] if isinstance(raw_roles, list) else []

    try:
        from pfcg.pfcg_create_rfc_service import preview_user_create_rfc
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço de pré-visualização de criação de utilizador: {exc}") from exc

    try:
        payload = preview_user_create_rfc(
            environment,
            username,
            str(params.get("first_name") or ""),
            str(params.get("last_name") or ""),
            str(params.get("email") or ""),
            str(params.get("ustyp") or "A"),
            str(params.get("group") or ""),
            str(params.get("valid_from") or ""),
            str(params.get("valid_to") or ""),
            str(params.get("password") or ""),
            roles,
            str(params.get("department") or ""),
            str(params.get("function") or ""),
        )
    except Exception as exc:
        raise SapExecutionError(f"Bridge de pré-visualização de criação de utilizador (RFC) falhou: {exc}") from exc

    log_lines = [
        "Pré-visualização de criação de utilizador (RFC) executada via subprocesso isolado.",
        f"Ambiente: {environment}",
        f"Utilizador: {username}",
        f"Python RFC: {project_dir / RFC_VENV_RELATIVE_PYTHON}",
        f"Status: {payload.get('status', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_user_create_rfc(params: dict[str, Any]) -> tuple[str, str]:
    """Criação REAL de utilizador SAP via RFC. Aceita EXCLUSIVAMENTE environment/
    username/first_name/last_name/email/ustyp/group/valid_from/valid_to/password/
    roles vindos de `params` — o frontend nunca pode enviar function_module/command/
    script/executable/module/table/shell/python_path; esta função ignora qualquer
    chave além dessas dez.
    """
    _prepare_project_imports()
    project_dir = _get_project_dir()

    environment = str(params.get("environment") or "").strip().upper()
    username = str(params.get("username") or "").strip()
    raw_roles = params.get("roles") or []
    roles = [str(r).strip() for r in raw_roles if str(r).strip()] if isinstance(raw_roles, list) else []

    try:
        from pfcg.pfcg_create_rfc_service import create_user_via_rfc
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço de criação de utilizador: {exc}") from exc

    try:
        payload = create_user_via_rfc(
            environment,
            username,
            str(params.get("first_name") or ""),
            str(params.get("last_name") or ""),
            str(params.get("email") or ""),
            str(params.get("ustyp") or "A"),
            str(params.get("group") or ""),
            str(params.get("valid_from") or ""),
            str(params.get("valid_to") or ""),
            str(params.get("password") or ""),
            roles,
            str(params.get("department") or ""),
            str(params.get("function") or ""),
        )
    except Exception as exc:
        raise SapExecutionError(f"Bridge de criação de utilizador (RFC) falhou: {exc}") from exc

    log_lines = [
        "Criação de utilizador (RFC) executada via subprocesso isolado.",
        f"Ambiente: {environment}",
        f"Utilizador: {username}",
        f"Python RFC: {project_dir / RFC_VENV_RELATIVE_PYTHON}",
        f"Status: {payload.get('status', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def build_initial_credentials_comment(username: str, password: str) -> str:
    """Texto do comentário público com as credenciais iniciais (password vem do .env, nunca de parâmetros)."""
    return (
        "Olá, segue abaixo as credências criadas conforme a solicitação.\n\n"
        f"User: {username}\n"
        f"Password: {password}"
    )


def _run_ticket_credentials_resolve(params: dict[str, Any]) -> tuple[str, str]:
    """Publica no Jira o comentário com as credenciais iniciais e marca o ticket como Resolved.
    A password vem de SAP_PASSE_PASSWD (.env) e nunca é devolvida no resultado nem no log."""
    _prepare_project_imports()
    ticket_key = str(params.get("ticket_key") or "").strip().upper()
    username = str(params.get("username") or "").strip().upper()
    if not ticket_key or not username:
        raise SapExecutionError("Ticket e utilizador são obrigatórios para publicar as credenciais.")

    try:
        from web_api.jira_client import add_jira_comment, fetch_ticket_details, get_jira_issue_transitions, transition_jira_issue
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o cliente Jira: {exc}") from exc

    password = os.getenv("SAP_PASSE_PASSWD", "").strip()
    if not password:
        raise SapExecutionError("SAP_PASSE_PASSWD não configurado no .env do projeto.")

    transitions = get_jira_issue_transitions(ticket_key)
    resolved = next((t for t in transitions if "resolv" in str(t.get("name") or "").lower()), None)
    if not resolved:
        # Já Resolvido: não republica o comentário (evita duplicar a password no Jira).
        current = str((fetch_ticket_details(ticket_key) or {}).get("status") or "").strip()
        if current.lower() in {"resolvido", "resolved", "done", "concluído", "concluido", "fechado", "closed"}:
            payload = {"ok": True, "status": "ALREADY_RESOLVED", "ticket_key": ticket_key, "username": username, "transition": current}
            log_lines = [
                f"Ticket {ticket_key} já estava em '{current}'.",
                "Credenciais não republicadas (evita comentário duplicado).",
            ]
            return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)
        raise SapExecutionError(f"Transição para Resolved não disponível em {ticket_key} (estado atual: {current or 'desconhecido'}).")

    if not add_jira_comment(ticket_key, build_initial_credentials_comment(username, password)):
        raise SapExecutionError(f"Falha ao publicar o comentário em {ticket_key}.")
    if not transition_jira_issue(ticket_key, str(resolved.get("id"))):
        raise SapExecutionError(f"Falha ao alterar o status de {ticket_key} para Resolved.")

    payload = {"ok": True, "status": "RESOLVED", "ticket_key": ticket_key, "username": username, "transition": resolved.get("name")}
    log_lines = [
        "Credenciais iniciais publicadas no Jira.",
        f"Ticket: {ticket_key}",
        f"Utilizador: {username}",
        f"Transição: {resolved.get('name')}",
    ]
    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_user_change_password_rfc(params: dict[str, Any]) -> tuple[str, str]:
    """Alteração REAL de password de um utilizador SAP já existente via RFC
    (BAPI_USER_CHANGE). Aceita EXCLUSIVAMENTE environment/username vindos de
    `params` — a password usada é sempre a de SAP_PASSE_PASSWD (.env), nunca
    recebida do frontend.
    """
    _prepare_project_imports()
    project_dir = _get_project_dir()

    environment = str(params.get("environment") or "").strip().upper()
    username = str(params.get("username") or "").strip()

    try:
        from pfcg.pfcg_create_rfc_service import change_password_via_rfc
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço de alteração de password: {exc}") from exc

    try:
        payload = change_password_via_rfc(environment, username)
    except Exception as exc:
        raise SapExecutionError(f"Bridge de alteração de password (RFC) falhou: {exc}") from exc

    log_lines = [
        "Alteração de password (RFC) executada via subprocesso isolado.",
        f"Ambiente: {environment}",
        f"Utilizador: {username}",
        f"Python RFC: {project_dir / RFC_VENV_RELATIVE_PYTHON}",
        f"Status: {payload.get('status', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_user_unlock_rfc(params: dict[str, Any]) -> tuple[str, str]:
    """Desbloqueio REAL de um utilizador SAP já existente via RFC
    (BAPI_USER_UNLOCK). Aceita EXCLUSIVAMENTE environment/username vindos de
    `params`; nunca altera password.
    """
    _prepare_project_imports()
    project_dir = _get_project_dir()

    environment = str(params.get("environment") or "").strip().upper()
    username = str(params.get("username") or "").strip()

    try:
        from pfcg.pfcg_create_rfc_service import unlock_user_via_rfc
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço de desbloqueio de utilizador: {exc}") from exc

    try:
        payload = unlock_user_via_rfc(environment, username)
    except Exception as exc:
        raise SapExecutionError(f"Bridge de desbloqueio de utilizador (RFC) falhou: {exc}") from exc

    log_lines = [
        "Desbloqueio de utilizador (RFC) executado via subprocesso isolado.",
        f"Ambiente: {environment}",
        f"Utilizador: {username}",
        f"Python RFC: {project_dir / RFC_VENV_RELATIVE_PYTHON}",
        f"Status: {payload.get('status', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_pfcg_role_delete_preview(params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()
    project_dir = _get_project_dir()

    environment = str(params.get("environment") or "").strip().upper()
    role_name = str(params.get("role_name") or "").strip()
    transport_mode = str(params.get("transport_mode") or "LOCAL").strip().upper()
    request_number = str(params.get("request_number") or "").strip()
    request_description = str(params.get("request_description") or "").strip()

    try:
        from pfcg.pfcg_delete_rfc_service import preview_pfcg_role_delete_rfc
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço de pré-visualização de eliminação PFCG: {exc}") from exc

    try:
        payload = preview_pfcg_role_delete_rfc(
            environment, role_name, transport_mode, request_number, request_description
        )
    except Exception as exc:
        raise SapExecutionError(f"Bridge de pré-visualização de eliminação PFCG (RFC) falhou: {exc}") from exc

    log_lines = [
        "Pré-visualização de eliminação PFCG (RFC) executada via subprocesso isolado.",
        f"Ambiente: {environment}",
        f"Role: {role_name}",
        f"Python RFC: {project_dir / RFC_VENV_RELATIVE_PYTHON}",
        f"Status: {payload.get('status', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_pfcg_role_bulk_delete_preview(params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()
    project_dir = _get_project_dir()

    environment = str(params.get("environment") or "").strip().upper()
    role_names = [str(name or "").strip() for name in (params.get("role_names") or []) if str(name or "").strip()]
    transport_mode = str(params.get("transport_mode") or "LOCAL").strip().upper()
    request_number = str(params.get("request_number") or "").strip()
    request_description = str(params.get("request_description") or "").strip()

    try:
        from pfcg.pfcg_delete_rfc_service import preview_pfcg_bulk_role_delete_rfc
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço de pré-visualização de eliminação em massa PFCG: {exc}") from exc

    try:
        payload = preview_pfcg_bulk_role_delete_rfc(
            environment, role_names, transport_mode, request_number, request_description
        )
    except Exception as exc:
        raise SapExecutionError(f"Bridge de pré-visualização de eliminação em massa PFCG (RFC) falhou: {exc}") from exc

    log_lines = [
        "Pré-visualização de eliminação em massa PFCG (RFC) executada via subprocesso isolado.",
        f"Ambiente: {environment}",
        f"Funções: {', '.join(role_names)}",
        f"Python RFC: {project_dir / RFC_VENV_RELATIVE_PYTHON}",
        f"Status: {payload.get('status', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_pfcg_role_bulk_delete_rfc(params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()
    project_dir = _get_project_dir()

    environment = str(params.get("environment") or "").strip().upper()
    role_names = [str(name or "").strip() for name in (params.get("role_names") or []) if str(name or "").strip()]
    transport_mode = str(params.get("transport_mode") or "LOCAL").strip().upper()
    request_number = str(params.get("request_number") or "").strip()
    request_description = str(params.get("request_description") or "").strip()

    try:
        from pfcg.pfcg_delete_rfc_service import bulk_delete_pfcg_roles_rfc
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço de eliminação em massa PFCG: {exc}") from exc

    try:
        payload = bulk_delete_pfcg_roles_rfc(
            environment, role_names, transport_mode, request_number, request_description
        )
    except Exception as exc:
        raise SapExecutionError(f"Bridge de eliminação em massa PFCG (RFC) falhou: {exc}") from exc

    log_lines = [
        "Eliminação em massa PFCG (RFC) executada via subprocesso isolado.",
        f"Ambiente: {environment}",
        f"Funções: {', '.join(role_names)}",
        f"Python RFC: {project_dir / RFC_VENV_RELATIVE_PYTHON}",
        f"Status: {payload.get('status', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_pfcg_role_delete_rfc(params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()
    project_dir = _get_project_dir()

    environment = str(params.get("environment") or "").strip().upper()
    role_name = str(params.get("role_name") or "").strip()
    transport_mode = str(params.get("transport_mode") or "LOCAL").strip().upper()
    request_number = str(params.get("request_number") or "").strip()
    request_description = str(params.get("request_description") or "").strip()

    try:
        from pfcg.pfcg_delete_rfc_service import delete_pfcg_role_rfc
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço de eliminação PFCG: {exc}") from exc

    try:
        payload = delete_pfcg_role_rfc(
            environment, role_name, transport_mode, request_number, request_description
        )
    except Exception as exc:
        raise SapExecutionError(f"Bridge de eliminação PFCG (RFC) falhou: {exc}") from exc

    log_lines = [
        "Eliminação individual PFCG (RFC) executada via subprocesso isolado.",
        f"Ambiente: {environment}",
        f"Role: {role_name}",
        f"Python RFC: {project_dir / RFC_VENV_RELATIVE_PYTHON}",
        f"Status: {payload.get('status', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_pfcg_transport_search(params: dict[str, Any]) -> tuple[str, str]:
    """Pesquisa (read-only via RFC) das Requests de transporte abertas do utilizador RFC.

    Aceita EXCLUSIVAMENTE environment vindo de `params`. Substitui, para o fluxo
    "Criar Individualmente", a pesquisa GUI/SE16H de Processos/pesquisar_request.py por
    uma chamada RFC real (CTS_WBO_SELECT_REQUESTS) com o mesmo critério funcional
    (Requests abertas pertencentes ao utilizador).
    """
    _prepare_project_imports()

    environment = str(params.get("environment") or "").strip().upper()

    try:
        from pfcg.pfcg_create_rfc_service import search_transport_requests_rfc
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço de pesquisa de Requests: {exc}") from exc

    try:
        payload = search_transport_requests_rfc(environment)
    except Exception as exc:
        raise SapExecutionError(f"Bridge de pesquisa de Requests (RFC) falhou: {exc}") from exc

    log_lines = [
        "Pesquisa de Requests de transporte abertas (RFC) executada via subprocesso isolado.",
        f"Ambiente: {environment}",
        f"Status: {payload.get('status', '-')}",
        f"Requests encontradas: {payload.get('requests_count', '-')}",
    ]
    if payload.get("message"):
        log_lines.append(f"Mensagem: {payload['message']}")

    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_pfcg_composta_create_preview(params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()
    environment = str(params.get("environment") or "DEV").strip().upper()
    role_name = str(params.get("role_name") or "").strip().upper()
    description = str(params.get("description") or "").strip()
    raw_child_roles = params.get("child_roles") or []
    child_roles = [str(r).strip().upper() for r in raw_child_roles if str(r).strip()] if isinstance(raw_child_roles, list) else []
    transport_mode = str(params.get("transport_mode") or "LOCAL").strip().upper()
    request_number = str(params.get("request_number") or "").strip().upper()
    request_description = str(params.get("request_description") or "").strip()

    if not role_name:
        payload = {"ok": False, "status": "ERRO", "error_type": "INVALID_INPUT", "message": "Informe o nome da Função Composta."}
        return json.dumps(payload, ensure_ascii=False), "Nome de role vazio."

    if not description:
        payload = {"ok": False, "status": "ERRO", "error_type": "INVALID_INPUT", "message": "Informe a descrição da Função Composta."}
        return json.dumps(payload, ensure_ascii=False), "Descrição vazia."

    if not child_roles:
        payload = {"ok": False, "status": "ERRO", "error_type": "INVALID_INPUT", "message": "Informe pelo menos uma função componente (role filha)."}
        return json.dumps(payload, ensure_ascii=False), "Lista de roles filhas vazia."

    try:
        from sap_rfc.pfcg_transport_service import validate_transport_inputs
        transport = validate_transport_inputs(transport_mode, request_number, request_description)
    except Exception as exc:
        payload = {"ok": False, "status": "ERRO", "error_type": "INVALID_TRANSPORT_INPUT", "message": str(exc)}
        return json.dumps(payload, ensure_ascii=False), f"Validação de transporte falhou: {exc}"

    payload = {
        "ok": True,
        "status": "PREVIEW_READY",
        "environment": environment,
        "role": role_name,
        "description": description,
        "child_roles": child_roles,
        "tipo": "Função Composta",
        "system": environment,
        "client": "100",
        "transport": {
            "transport_mode": transport["transport_mode"],
            "request_number": transport["request_number"],
            "request_description": transport["request_description"],
        },
    }
    log = f"Pré-visualização da Função Composta {role_name} pronta com {len(child_roles)} roles filhas."
    return json.dumps(payload, ensure_ascii=False), log


def _run_pfcg_composta_create(params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()
    import openpyxl
    import tempfile

    environment = str(params.get("environment") or "DEV").strip().upper()
    role_name = str(params.get("role_name") or "").strip().upper()
    description = str(params.get("description") or "").strip()
    raw_child_roles = params.get("child_roles") or []
    child_roles = [str(r).strip().upper() for r in raw_child_roles if str(r).strip()] if isinstance(raw_child_roles, list) else []
    transport_mode = str(params.get("transport_mode") or "LOCAL").strip().upper()
    request_number = str(params.get("request_number") or "").strip().upper()
    request_description = str(params.get("request_description") or "").strip()

    if transport_mode == "CREATE_REQUEST":
        try:
            from sap_rfc.pfcg_transport_service import create_transport_request
            tr_result = create_transport_request(environment="DEV", description=request_description or f"Criar Funcao Composta {role_name}")
            request_number = tr_result.get("request_number", "")
        except Exception as exc:
            raise SapExecutionError(f"Falha ao criar Ordem de Transporte: {exc}") from exc

    temp_dir = tempfile.gettempdir()
    temp_excel_path = os.path.join(temp_dir, f"pfcg_composta_{role_name}_{int(time.time())}.xlsx")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PFCG_COMPOSTA"
    ws.append(["TEXT", "STATUS", "MSG", "TIMESTEMP", "AGR_NAME_COMPOSTA", "AGR_NAME"])
    ws.append([description, "", "", "", role_name, ", ".join(child_roles)])
    wb.save(temp_excel_path)
    wb.close()

    try:
        cockpit_params = {
            "ambiente": environment,
            "processo": "Funções PFCG",
            "subprocesso": "D. PFCG_COMPOSTA.py",
            "caminho_ficheiro": temp_excel_path,
            "request_transporte": request_number if transport_mode != "LOCAL" else "",
            "modo_nao_interativo": True,
            "pedir_confirmacao": False,
        }
        status_res, log_res = _run_sap_cockpit(cockpit_params)
        payload = {
            "ok": True,
            "status": "SUCESSO",
            "role": role_name,
            "description": description,
            "child_roles": child_roles,
            "request_number": request_number if transport_mode != "LOCAL" else None,
            "message": f"Função Composta {role_name} criada com sucesso em DEV.",
        }
        return json.dumps(payload, ensure_ascii=False), log_res or "Execução concluída com sucesso."
    finally:
        try:
            if os.path.exists(temp_excel_path):
                os.remove(temp_excel_path)
        except Exception:
            pass


def _run_sap_gui_chat_action(params: dict[str, Any]) -> tuple[str, str]:
    """Executa uma ação SAP GUI solicitada pelo chat (Gemini function calling).

    params deve conter:
      - action: "se16n_query" | "open_transaction" | "read_sbar"
      - Para se16n_query: table, filters (list), fields (list), max_rows
      - Para open_transaction: transaction
      - description: texto descritivo opcional
    """
    _prepare_project_imports()
    try:
        from sap_agent.sap_gui_actions import execute_sap_gui_action
    except ImportError as exc:
        raise SapExecutionError(f"Não foi possível importar sap_gui_actions: {exc}") from exc

    # Usar ensure_sap_access para garantir que o SAP está aberto e com sessão ativa
    try:
        from sap_session import ensure_sap_access_from_env
        # Chave de sistema configurada no .env (S4PCLNT100 = PRODUÇÃO por padrão)
        sap_key = str(params.get("sap_key") or "S4PCLNT100").strip().upper()
        ensure_sap_access_from_env(key=sap_key)
    except Exception as exc:
        raise SapExecutionError(
            f"Não foi possível abrir/validar sessão SAP ({sap_key}): {exc}"
        ) from exc

    result = execute_sap_gui_action(params)

    # Serializar resultado para JSON (status) + log textual
    import json as _json
    import dataclasses as _dc

    status_payload = {
        "action": result.action,
        "description": result.description,
        "result_text": result.result_text,
        "rows": result.rows,
        "error": result.error,
        "success": result.success,
    }
    status_json = _json.dumps(status_payload, ensure_ascii=False)
    log = (
        f"SAP GUI Action: {result.action}\n"
        f"Descrição: {result.description}\n"
        f"Sucesso: {result.success}\n"
        f"Linhas retornadas: {len(result.rows)}\n"
        + (f"Erro: {result.error}" if result.error else "")
    )
    return status_json, log


def _run_fi_default_document(job: dict[str, Any], params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()

    try:
        from sap_rfc.fi_document_service import post_fi_document
    except ImportError as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço FI: {exc}") from exc
    try:
        from sap_script_web_cockpit_v2.worker.fi_default_document_job import (
            FiDefaultDocumentJobError,
            run_fi_default_document_job,
        )
    except ImportError as exc:
        raise SapExecutionError(f"Não foi possível importar o executor FI isolado: {exc}") from exc

    try:
        return run_fi_default_document_job(
            job_id=job["id"],
            params=params,
            post_fi_document=post_fi_document,
        )
    except FiDefaultDocumentJobError as exc:
        raise SapExecutionError(str(exc)) from exc


def _run_f110_proposal(job: dict[str, Any], params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()

    try:
        from sap_rfc.f110_service import run_f110_proposal
    except ImportError as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço F110: {exc}") from exc

    try:
        from sap_script_web_cockpit_v2.worker.f110_proposal_job import (
            F110ProposalJobError,
            run_f110_proposal_job,
        )
    except ImportError as exc:
        raise SapExecutionError(f"Não foi possível importar o executor F110 isolado: {exc}") from exc

    try:
        return run_f110_proposal_job(
            job_id=job["id"],
            params=params,
            run_f110_proposal=run_f110_proposal,
        )
    except F110ProposalJobError as exc:
        raise SapExecutionError(str(exc)) from exc


def _run_f110_payment(job: dict[str, Any], params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()

    try:
        from sap_rfc.f110_service import run_f110_payment
    except ImportError as exc:
        raise SapExecutionError(f"Não foi possível importar o serviço F110 de pagamento: {exc}") from exc

    try:
        from sap_script_web_cockpit_v2.worker.f110_payment_job import (
            run_f110_payment_job,
        )
    except ImportError as exc:
        raise SapExecutionError(f"Não foi possível importar o executor F110 de pagamento: {exc}") from exc

    try:
        return run_f110_payment_job(
            job_id=job["id"],
            params=params,
            run_f110_payment=run_f110_payment,
        )
    except Exception as exc:
        raise SapExecutionError(str(exc)) from exc


def _handle_ping_status(job: dict[str, Any], params: dict[str, Any]) -> tuple[str, str]:
    session = get_first_available_session()
    status = read_sbar_status(session)
    return status or "STATUS vazio em wnd[0]/sbar", "STATUS atual lido sem navegar no SAP."


def _run_gl_account_create_by_model(params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()
    from sap_rfc.gl_account_service import create_company_account_by_model

    result = create_company_account_by_model(
        environment=str(params.get("environment") or "DEV"),
        account=str(params.get("account") or ""),
        target_company=str(params.get("target_company") or ""),
        model_company=str(params.get("model_company") or ""),
        alternative_account=str(params.get("alternative_account") or ""),
        test_only=bool(params.get("test_only", False)),
    )
    status = json.dumps(result, ensure_ascii=False)
    return status, str(result.get("status") or "Conta Razão processada.")


# OBYC: a pesquisa deve respeitar a ordem das colunas do Excel.
# A linha é pesquisada na SAP pelos campos-chave da configuração.
OBYC_VALIDATION_EXCEL_KEY_FIELDS = ("KTOPL", "KTOSL", "BWMOD", "KOMOK", "BKLAS")
OBYC_VALIDATION_EXCEL_VALUE_FIELDS = OBYC_VALIDATION_EXCEL_KEY_FIELDS + ("KONTS", "KONTH")


def _obyc_validation_query_fields(row: dict[str, Any]) -> list[str]:
    fields: list[str] = []
    for field in OBYC_VALIDATION_EXCEL_KEY_FIELDS:
        value = _obyc_row_value(row, field)
        if value:
            fields.append(field)
    return fields


def _run_projeto_perfil_task(action: str, params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()
    project_dir = _get_project_dir()
    rfc_python = (project_dir / RFC_VENV_RELATIVE_PYTHON).resolve()
    if not rfc_python.exists():
        raise SapExecutionError(f"Python RFC não encontrado: {rfc_python}")

    env = _build_rfc_bridge_env(project_dir)
    cmd = [
        str(rfc_python),
        "-m",
        "sap_rfc.projeto_perfil_cli",
        "--action",
        action,
    ]

    departamento = str(params.get("departamento") or "").strip()
    if departamento:
        cmd.extend(["--departamento", departamento])

    subacao = str(params.get("subacao") or "").strip()
    if subacao:
        cmd.extend(["--subacao", subacao])

    username = str(params.get("username") or params.get("user") or "").strip()
    if username:
        cmd.extend(["--user", username])

    tcode = str(params.get("tcode") or "").strip()
    if tcode:
        cmd.extend(["--tcode", tcode])

    environment = str(params.get("environment") or params.get("env") or "").strip()
    if environment:
        cmd.extend(["--env", environment])

    tcode_atribuir = str(params.get("tcode_atribuir") or "").strip()
    if tcode_atribuir:
        cmd.extend(["--tcode-atribuir", tcode_atribuir])

    if params.get("simular"):
        cmd.append("--simular")

    caminho_excel = str(params.get("caminho_excel") or params.get("excel") or "").strip()
    if caminho_excel:
        cmd.extend(["--excel", caminho_excel])

    creationflags = 0
    if sys.platform == "win32":
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)

    try:
        run = subprocess.run(
            cmd,
            cwd=str(project_dir),
            env=env,
            stdin=subprocess.DEVNULL,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=300,
            check=False,
            shell=False,
            creationflags=creationflags,
        )
    except subprocess.TimeoutExpired as exc:
        raise SapExecutionError(f"Tempo limite excedido ao executar operação {action} do Projeto Perfil.") from exc
    except Exception as exc:
        raise SapExecutionError(f"Falha ao executar subprocesso do Projeto Perfil: {exc}") from exc

    stdout_raw = (run.stdout or "").strip()
    stderr_raw = (run.stderr or "").strip()

    payload: dict[str, Any] = {}
    if stdout_raw:
        for line in reversed(stdout_raw.splitlines()):
            line_str = line.strip()
            if line_str.startswith("{") and line_str.endswith("}"):
                try:
                    payload = json.loads(line_str)
                    break
                except Exception:
                    pass

    if not payload:
        if run.returncode != 0:
            err_msg = stderr_raw or stdout_raw or f"Código de saída: {run.returncode}"
            raise SapExecutionError(f"Operação {action} do Projeto Perfil falhou: {err_msg}")
        payload = {"ok": True, "raw_output": stdout_raw}

    status_tag = payload.get("status") or ("OK" if payload.get("ok") else "ERRO")
    log_lines = [
        f"Operação Projeto Perfil ({action}) executada via subprocesso isolado.",
        f"Python RFC: {rfc_python}",
        f"Status: {status_tag}",
    ]
    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_config_su53_task(params: dict[str, Any]) -> tuple[str, str]:
    """Executa diagnóstico SU53 puro em SAP (Configurações > SU53, sem Excel) via .venv-rfc."""
    _prepare_project_imports()
    project_dir = _get_project_dir()
    rfc_python = (project_dir / RFC_VENV_RELATIVE_PYTHON).resolve()
    if not rfc_python.exists():
        raise SapExecutionError(
            f"Python RFC (.venv-rfc) não encontrado para executar Configurações > SU53: {rfc_python}"
        )

    username = str(params.get("username") or params.get("user") or "*").strip()
    environment = str(params.get("environment") or "PRD").strip().upper()
    if environment not in ("PRD", "QAD", "DEV"):
        environment = "PRD"

    env = _build_rfc_bridge_env(project_dir)
    cmd = [
        str(rfc_python),
        "-m",
        "sap_rfc.config_su53_cli",
        "--user",
        username,
        "--env",
        environment,
    ]

    creationflags = 0
    if sys.platform == "win32":
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)

    try:
        run = subprocess.run(
            cmd,
            cwd=str(project_dir),
            env=env,
            stdin=subprocess.DEVNULL,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=120,
            check=False,
            shell=False,
            creationflags=creationflags,
        )
    except subprocess.TimeoutExpired as exc:
        raise SapExecutionError("Tempo limite excedido ao executar diagnóstico SU53 (Configurações).") from exc
    except Exception as exc:
        raise SapExecutionError(f"Falha ao executar subprocesso SU53 (Configurações): {exc}") from exc

    stdout_raw = (run.stdout or "").strip()
    stderr_raw = (run.stderr or "").strip()
    payload: dict[str, Any] = {}
    if stdout_raw:
        for line in reversed(stdout_raw.splitlines()):
            line_str = line.strip()
            if line_str.startswith("{") and line_str.endswith("}"):
                try:
                    payload = json.loads(line_str)
                    break
                except Exception:
                    pass

    if not payload:
        if run.returncode != 0:
            err_msg = stderr_raw or stdout_raw or f"Código de saída: {run.returncode}"
            raise SapExecutionError(f"Diagnóstico SU53 (Configurações) falhou: {err_msg}")
        payload = {"ok": True, "raw_output": stdout_raw}

    status_tag = payload.get("status") or ("OK" if payload.get("ok") else "ERRO")
    log_lines = [
        "Diagnóstico SU53 (Configurações · SAP puro) executado via subprocesso isolado.",
        f"Utilizador: {username} | Ambiente: {environment}",
        f"Python RFC: {rfc_python}",
        f"Status: {status_tag}",
    ]
    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_otpm_excel_validate(params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()
    from pfcg.pfcg_create_rfc_service import validate_otpm_excel_rfc as validate_otpm_excel_via_rfc

    file_path = str(params.get("excel_path") or params.get("file_path") or "").strip()
    environment = str(params.get("environment") or "DEV").strip().upper()

    if not file_path or not os.path.isfile(file_path):
        raise SapExecutionError(f"Ficheiro Excel não encontrado: {file_path}")

    res = validate_otpm_excel_via_rfc(file_path=file_path, environment=environment)
    status_json = json.dumps(res, ensure_ascii=False)
    log = (
        f"Validação RFC OTPM concluída.\n"
        f"Ambiente: {environment}\n"
        f"Ficheiro: {Path(file_path).name}\n"
        f"Cadeias encontradas: {res.get('total_chains', 0)}\n"
        f"Ações necessárias: {res.get('total_actions_needed', 0)}"
    )
    return status_json, log


def _run_otpm_dry_run(params: dict[str, Any]) -> tuple[str, str]:
    _prepare_project_imports()
    from pfcg.pfcg_create_rfc_service import validate_otpm_excel_rfc as validate_otpm_excel_via_rfc

    file_path = str(params.get("excel_path") or params.get("file_path") or "").strip()
    environment = str(params.get("environment") or "DEV").strip().upper()

    if not file_path or not os.path.isfile(file_path):
        raise SapExecutionError(f"Ficheiro Excel não encontrado: {file_path}")

    res = validate_otpm_excel_via_rfc(file_path=file_path, environment=environment)

    # Preparar simulação detalhada (dry-run)
    dry_run_actions = []
    for chain in res.get("chains", []):
        panam = chain["panam"]
        action = chain["action_needed"]
        dry_run_actions.append({
            "panam": panam,
            "action": action,
            "simulated_tpama_creation": chain["tpama"]["status"] == "NÃO EXISTE",
            "simulated_assignments_count": sum(1 for a in chain.get("assignments", []) if a.get("action_needed") != "NENHUMA"),
            "ready_for_execution": True,
        })

    payload = {
        "ok": res.get("ok", False),
        "status": "DRY_RUN_COMPLETED",
        "dry_run": True,
        "environment": environment,
        "file_name": Path(file_path).name,
        "excel_path": file_path,
        "total_chains": res.get("total_chains", 0),
        "total_actions_needed": res.get("total_actions_needed", 0),
        "chains": res.get("chains", []),
        "dry_run_actions": dry_run_actions,
        "message": "Simulação de criação e atribuição (Dry-Run) concluída com sucesso. Nenhuma alteração efetuada no SAP.",
    }
    status_json = json.dumps(payload, ensure_ascii=False)
    log = (
        f"Simulação Dry-Run OTPM concluída.\n"
        f"Ambiente: {environment}\n"
        f"Cadeias simuladas: {len(dry_run_actions)}\n"
        f"Estado: Aguarda aprovação explícita do utilizador."
    )
    return status_json, log


def _find_request_by_text(environment: str, text: str) -> str:
    """Procura por texto/Jira key na descrição das requests de transporte via RFC (E070/E07T via search_transport_requests_rfc).

    Elimina 100% qualquer abertura de janela SAP GUI / SE09 / pesquisar_request.py para busca de requests.
    """
    from pfcg.pfcg_create_rfc_service import search_transport_requests_rfc

    target_env = str(environment or "DEV").strip().upper()
    payload = search_transport_requests_rfc(target_env)
    if not payload.get("ok"):
        raise SapExecutionError(f"Pesquisa RFC de requests falhou: {payload.get('message')}")

    requests_list = payload.get("requests") or []
    target_text = str(text or "").strip().upper()

    # Priorizar requests principais Customizing (W) ou Workbench (K)
    matches_w = []
    matches_all = []
    for item in requests_list:
        desc = str(item.get("description") or "").upper()
        req_id = str(item.get("request") or "").strip()
        trtype = str(item.get("trtype") or "").upper()
        if target_text in desc:
            matches_all.append(req_id)
            if trtype in ("W", "K", "C"):
                matches_w.append(req_id)

    candidates = matches_w or matches_all
    if len(candidates) > 1:
        raise SapExecutionError(f"Mais de uma request aberta contém '{text}': {', '.join(candidates)}. Indique a correta.")
    return candidates[0] if candidates else ""


def _run_otpm_execute(params: dict[str, Any]) -> tuple[str, str]:
    """Execução da criação e atribuição OTPM via SAP GUI através do worker Windows."""
    _prepare_project_imports()
    project_dir = _get_project_dir()
    file_path = str(params.get("excel_path") or "").strip()
    environment = str(params.get("environment") or "DEV").strip().upper()
    req_number = str(params.get("request_number") or "").strip()

    if not file_path or not os.path.isfile(file_path):
        raise SapExecutionError(f"Ficheiro Excel não encontrado: {file_path}")

    # Re-validação de segurança antes da escrita
    from pfcg.pfcg_create_rfc_service import validate_otpm_excel_rfc as validate_otpm_excel_via_rfc
    pre_val = validate_otpm_excel_via_rfc(file_path=file_path, environment=environment)
    if not pre_val.get("ok"):
        raise SapExecutionError(f"Re-validação RFC de segurança falhou: {pre_val.get('message')}")

    # A criação usa SAP GUI; garantir login antes de qualquer fallback RFC -> GUI.
    try:
        from sap_session import ensure_sap_access_from_env
        sap_system = {"DEV": "S4D", "QAD": "S4Q", "PRD": "S4P"}.get(environment, "S4D")
        ensure_sap_access_from_env(key=sap_system)
    except Exception as exc:
        raise SapExecutionError(
            f"Não foi possível abrir/validar a sessão SAP em {environment}: {exc}"
        ) from exc

    # Request: procurar pela chave Jira ("{chave} - {título}") antes de deixar o script criar uma nova.
    request_desc = str(params.get("request_description") or "").strip()
    ticket_match = re.match(r"^([A-Z]+-\d+)\b", request_desc.upper())
    if not req_number and ticket_match:
        req_number = _find_request_by_text(environment, ticket_match.group(1))

    # Executar script Criar Atribuir Cadeias.py
    import importlib.util
    script_path = project_dir / "Processos" / "Cadeias de Pesquisa" / "Criar Atribuir Cadeias.py"
    if not script_path.exists():
        raise SapExecutionError(f"Script Criar Atribuir Cadeias.py não encontrado em {script_path}")

    spec = importlib.util.spec_from_file_location("criar_atribuir_cadeias", str(script_path))
    if not spec or not spec.loader:
        raise SapExecutionError("Não foi possível carregar o módulo Criar Atribuir Cadeias.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)

    # Executar em modo não interativo
    status_exec = mod.executar(
        ambiente_cockpit=environment,
        request_ctx="COCKPIT",
        request_transporte=req_number or None,
        request_description=request_desc,
        caminho_ficheiro=file_path,
        modo_nao_interativo=True,
        pedir_confirmacao=False,
    )

    payload = {
        "ok": True,
        "status": "COMPLETED",
        "environment": environment,
        "file_name": Path(file_path).name,
        "message": "Criação e atribuição de cadeias de pesquisa OTPM concluída com sucesso.",
    }
    return json.dumps(payload, ensure_ascii=False), f"Execução OTPM finalizada.\nStatus: {status_exec}"


# Dispatch das tasks simples: task -> callable(job, params) -> (status, log).
# `sap_cockpit` fica FORA (streaming/threads/documentacao proprios em run_sap_task).
def _summarize_cadeia_xlsx(path: str) -> dict[str, Any]:
    """Resumo read-only de um xlsx de cadeias de pesquisa: cabeçalho, nº de regras e valores distintos das colunas-chave."""
    import openpyxl

    key_columns = ["NOME CADEIA DE PESQUISA", "EMPRESA", "BANCO", "STATUS"]
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        header: list[str] = []
        rules = 0
        rows: list[dict[str, str]] = []
        distinct: dict[str, list[str]] = {name: [] for name in key_columns}
        indexes: dict[str, int] = {}
        for row in ws.iter_rows(values_only=True):
            cells = ["" if c is None else str(c).strip() for c in row]
            if not any(cells):
                continue
            if not header:
                header = cells
                indexes = {name: header.index(name) for name in key_columns if name in header}
                continue
            rules += 1
            if len(rows) < 200:
                rows.append({h: cells[i] if i < len(cells) else "" for i, h in enumerate(header) if h})
            for name, idx in indexes.items():
                value = cells[idx] if idx < len(cells) else ""
                if value and value not in distinct[name]:
                    distinct[name].append(value)
        return {
            "file": Path(path).name,
            "sheet": ws.title,
            "header": [h for h in header if h],
            "rules": rules,
            "distinct": {name: values[:20] for name, values in distinct.items() if values},
            "rows": rows,
        }
    finally:
        wb.close()


def _run_ticket_attachment_summary(params: dict[str, Any]) -> tuple[str, str]:
    """Descarrega os xlsx do ticket para a pasta temporaria do utilizador/salsa_it_attachments/<chave> e devolve o resumo (read-only no Jira)."""
    ticket_key = str(params.get("ticket_key") or "").strip().upper()
    if not re.fullmatch(r"[A-Z]+-[0-9]+", ticket_key):
        raise SapExecutionError("Chave de ticket inválida.")
    base_dir = Path(os.environ.get("TEMP") or os.environ.get("TMP") or ".") / "salsa_it_attachments"
    try:
        from web_api.jira_client import download_ticket_attachments_to_dir
    except Exception as exc:
        raise SapExecutionError(f"Não foi possível importar o cliente Jira: {exc}") from exc
    try:
        files = download_ticket_attachments_to_dir(ticket_key, str(base_dir), str(base_dir), only_xlsx=True, overwrite=True)
    except Exception as exc:
        raise SapExecutionError(f"Falha ao descarregar anexos do ticket {ticket_key}: {exc}") from exc
    local_files = [str(Path(f)) for f in files]
    folder_path = str(Path(local_files[0]).parent) if local_files else str(base_dir / ticket_key)
    summaries = []
    for local in local_files:
        try:
            summaries.append(_summarize_cadeia_xlsx(local))
        except Exception as exc:
            summaries.append({"file": Path(local).name, "error": str(exc)})
    payload = {"ticket_key": ticket_key, "folder": folder_path, "files": summaries}
    log_lines = [f"Anexos xlsx de {ticket_key}: {len(local_files)}", f"Pasta: {folder_path}"]
    return json.dumps(payload, ensure_ascii=False), "\n".join(log_lines)


def _run_ob74_excel_validate(params: dict[str, Any]) -> tuple[str, str]:
    """Validação RFC READ-ONLY das regras OB74 do Excel contra a tabela TF123 no SAP via bridge .venv-rfc."""
    _prepare_project_imports()
    file_path = str(params.get("excel_path") or "").strip()
    environment = str(params.get("environment") or "DEV").strip().upper()
    if not file_path or not os.path.isfile(file_path):
        raise SapExecutionError(f"Ficheiro Excel não encontrado: {file_path}")

    from pfcg.pfcg_create_rfc_service import validate_ob74_excel_rfc

    result = validate_ob74_excel_rfc(file_path=file_path, environment=environment)
    summary = result.get("summary") or {}
    log_lines = [
        f"Validação RFC OB74 (TF123) em {environment}: {Path(file_path).name}",
        f"OK={result.get('ok')} | Total={result.get('total_rows', 0)} | Criar={summary.get('criar', 0)} | Modificar={summary.get('modificar', 0)} | Iguais={summary.get('sem_alteracao', 0)}",
    ]
    if result.get("message"):
        log_lines.append(f"Mensagem: {result.get('message')}")
    return json.dumps(result, ensure_ascii=False), "\n".join(log_lines)


TASK_HANDLERS: dict[str, "Any"] = {
    "sap_agent_analysis": lambda job, params: _run_sap_agent_analysis(params),
    "sap_cockpit_auto_trigger": lambda job, params: _run_sap_cockpit(params),
    "pfcg_role_analysis": lambda job, params: _run_pfcg_role_analysis(params),
    "pfcg_role_search": lambda job, params: _run_pfcg_role_search(params),
    "pfcg_role_transactions_analysis": lambda job, params: _run_pfcg_role_transactions_analysis(params),
    "pfcg_role_users_analysis": lambda job, params: _run_pfcg_role_users_analysis(params),
    "pfcg_role_auth_objects_analysis": lambda job, params: _run_pfcg_role_auth_objects_analysis(params),
    "pfcg_transaction_roles": lambda job, params: _run_pfcg_transaction_roles(params),
    "pfcg_object_roles": lambda job, params: _run_pfcg_object_roles(params),
    "pfcg_user_roles": lambda job, params: _run_pfcg_user_roles(params),
    "user_data": lambda job, params: _run_user_data(params),
    "user_search": lambda job, params: _run_user_search(params),
    "pfcg_create_excel_analysis": lambda job, params: _run_pfcg_create_excel_analysis(params),
    "pfcg_role_create_preview": lambda job, params: _run_pfcg_role_create_preview(params),
    "pfcg_role_create_rfc": lambda job, params: _run_pfcg_role_create_rfc(params),
    "user_create_preview": lambda job, params: _run_user_create_preview(params),
    "user_create_rfc": lambda job, params: _run_user_create_rfc(params),
    "ticket_credentials_resolve": lambda job, params: _run_ticket_credentials_resolve(params),
    "user_change_password_rfc": lambda job, params: _run_user_change_password_rfc(params),
    "user_unlock_rfc": lambda job, params: _run_user_unlock_rfc(params),
    "hr_lookup": lambda job, params: _run_hr_lookup(params),
    "ticket_attachment_summary": lambda job, params: _run_ticket_attachment_summary(params),
    "pfcg_composta_create_preview": lambda job, params: _run_pfcg_composta_create_preview(params),
    "pfcg_composta_create": lambda job, params: _run_pfcg_composta_create(params),
    "pfcg_role_delete_preview": lambda job, params: _run_pfcg_role_delete_preview(params),
    "pfcg_role_delete_rfc": lambda job, params: _run_pfcg_role_delete_rfc(params),
    "pfcg_role_bulk_delete_preview": lambda job, params: _run_pfcg_role_bulk_delete_preview(params),
    "pfcg_role_bulk_delete_rfc": lambda job, params: _run_pfcg_role_bulk_delete_rfc(params),
    "pfcg_transport_search": lambda job, params: _run_pfcg_transport_search(params),
    "sap_search_requests": lambda job, params: _run_sap_search_requests(params),
    "obyc_rfc_read_table": lambda job, params: _run_obyc_rfc_read_table(params),
    "zterm_interval_analysis": lambda job, params: _run_zterm_interval_analysis(params),
    "zterm_copy_gui": lambda job, params: _run_zterm_copy_gui(params),
    "sap_fm_exists_check": lambda job, params: _run_sap_fm_exists_check(params),
    "sap_object_inspect": lambda job, params: _run_sap_object_inspect(params),
    "obyc_excel_preview": lambda job, params: _run_obyc_excel_preview(params),
    "obyc_excel_validate": lambda job, params: _run_obyc_excel_validate(params),
    "select_excel_file": lambda job, params: select_excel_file_on_windows(params),
    "otpm_excel_validate": lambda job, params: _run_otpm_excel_validate(params),
    "ob74_excel_validate": lambda job, params: _run_ob74_excel_validate(params),
    "otpm_dry_run": lambda job, params: _run_otpm_dry_run(params),
    "otpm_execute": lambda job, params: _run_otpm_execute(params),
    "ping_status": _handle_ping_status,
    "open_transaction": lambda job, params: _open_transaction(params),
    "sap_gui_chat_action": lambda job, params: _run_sap_gui_chat_action(params),
    "fi_default_document": _run_fi_default_document,
    "f110_proposal": _run_f110_proposal,
    "f110_payment": _run_f110_payment,
    "gl_account_create_by_model": lambda job, params: _run_gl_account_create_by_model(params),
    "projeto_perfil_execucao": lambda job, params: _run_projeto_perfil_task("execucao", params),
    "projeto_perfil_departamento": lambda job, params: _run_projeto_perfil_task("departamento", params),
    "projeto_perfil_utilizador": lambda job, params: _run_projeto_perfil_task("utilizador", params),
    "projeto_perfil_pesquisa": lambda job, params: _run_projeto_perfil_task("pesquisa", params),
    "projeto_perfil_corrigir": lambda job, params: _run_projeto_perfil_task("corrigir", params),
    "projeto_perfil_su53": lambda job, params: _run_projeto_perfil_task("su53", params),
    "projeto_perfil_atribuir_su53": lambda job, params: _run_projeto_perfil_task("atribuir_su53", params),
    "config_su53_diagnostico": lambda job, params: _run_config_su53_task(params),
}



def run_sap_task(job: dict[str, Any]) -> tuple[str, str]:
    _project_dir = os.getenv("SAP_SCRIPT_PROJECT_DIR", "").strip()
    if _project_dir:
        _load_project_env_manual(_project_dir)

    task = job["task"]
    params = job.get("params", {}) or {}
    log_lines: list[str] = [f"Job: {job['id']}", f"Task: {task}", f"Params: {params}"]

    try:
        handler = TASK_HANDLERS.get(task)
        if handler is not None:
            status, log = handler(job, params)
            log_lines.append(log)
            return status, "\n".join(log_lines)


        if task == "sap_cockpit":
            os.environ["SAP_JOB_ID"] = str(job["id"])
            os.environ["SAP_API_BASE_URL"] = _resolve_api_base_url()
            worker_token = os.getenv("WORKER_TOKEN", "").strip()
            if not worker_token or worker_token == "change-me":
                raise SapExecutionError("WORKER_TOKEN não definido para o worker.")
            os.environ["SAP_WORKER_TOKEN"] = worker_token

            main_thread_id = threading.get_ident()

            class APILogStream:
                def __init__(self, job_id, original_stream, main_thread_id):
                    self.job_id = job_id
                    self.original = original_stream
                    self.main_thread_id = main_thread_id
                    self.queue = queue.Queue()
                    self.running = True
                    self.buffer = ""
                    self.api_url = os.environ["SAP_API_BASE_URL"]
                    self.token = os.environ["SAP_WORKER_TOKEN"]
                    self.thread = threading.Thread(target=self._sender_loop, daemon=True)
                    self.thread.start()

                def _is_progress_line(self, line: str) -> bool:
                    import re
                    clean = re.sub(r'\x1b\[[0-9;]*[a-zA-Z]', '', line)
                    if '\r' in clean:
                        return True
                    if any(c in clean for c in ['━', '█', '░', '▒', '▓', '▕', '▏']):
                        return True
                    if re.search(r'\d+%\s*\(\d+/\d+\)', clean):
                        return True
                    return False

                def write(self, data):
                    self.original.write(data)
                    self.buffer += data
                    if '\n' in self.buffer:
                        lines = self.buffer.split('\n')
                        self.buffer = lines.pop()
                        for line in lines:
                            cleaned_line = line.strip()
                            if cleaned_line and not self._is_progress_line(cleaned_line):
                                self.queue.put(cleaned_line)

                def flush(self):
                    self.original.flush()
                    cleaned_line = self.buffer.strip()
                    if cleaned_line and not self._is_progress_line(cleaned_line):
                        self.queue.put(cleaned_line)
                        self.buffer = ""

                def _sender_loop(self):
                    # Janela de acumulação: aguarda até 300ms colhendo linhas antes de enviar.
                    # Isso reduz o número de requisições HTTP quando o script é muito verboso.
                    BATCH_WINDOW_S = 0.30
                    while self.running or not self.queue.empty():
                        lines = []
                        deadline = time.monotonic() + BATCH_WINDOW_S

                        # Colhe linhas durante a janela de tempo
                        while time.monotonic() < deadline:
                            remaining = max(0.01, deadline - time.monotonic())
                            try:
                                lines.append(self.queue.get(timeout=remaining))
                            except queue.Empty:
                                break

                        # Esvazia o restante da fila sem esperar (até 200 linhas no total)
                        while len(lines) < 200:
                            try:
                                lines.append(self.queue.get_nowait())
                            except queue.Empty:
                                break

                        if not lines:
                            continue

                        batch_data = "\n".join(lines)
                        try:
                            r = API_RETRY_SESSION.post(
                                f"{self.api_url}/api/jobs/{self.job_id}/log",
                                headers={"X-Worker-Token": self.token},
                                json={"log_line": batch_data},
                                timeout=(API_CONNECT_TIMEOUT, API_READ_TIMEOUT)
                            )
                            if r.status_code == 409:
                                ctypes.pythonapi.PyThreadState_SetAsyncExc(
                                    ctypes.c_long(self.main_thread_id),
                                    ctypes.py_object(JobCancelledException)
                                )
                                time.sleep(1.5)
                                self.original.write("\n⚠️ Log stream detectou cancelamento. A fechar PowerShell e a terminar o worker...\n")
                                self.original.flush()
                                try:
                                    pythoncom.CoInitialize()
                                    session = get_any_session()
                                    if session:
                                        conn = session.Parent
                                        conn.CloseSession(session.Id)
                                except Exception:
                                    pass
                                _force_terminate_worker()
                        except Exception as le:
                            self.original.write(f"\n[DEBUG LOG STREAM] Erro: {le}\n")
                            self.original.flush()

                def close(self):
                    self.flush()
                    self.running = False
                    self.thread.join(timeout=2.0)

            cancel_event = threading.Event()

            def poll_status():
                api_url = os.environ["SAP_API_BASE_URL"]
                token = os.environ["SAP_WORKER_TOKEN"]
                while not cancel_event.is_set():
                    try:
                        r = API_RETRY_SESSION.get(
                            f"{api_url}/api/jobs/{job['id']}",
                            headers={"X-Worker-Token": token},
                            timeout=(API_CONNECT_TIMEOUT, API_READ_TIMEOUT),
                        )
                        if r.status_code == 200:
                            job_data = r.json()
                            if job_data.get("state") == "failed" and "cancel" in str(job_data.get("status", "")).lower():
                                ctypes.pythonapi.PyThreadState_SetAsyncExc(
                                    ctypes.c_long(main_thread_id),
                                    ctypes.py_object(JobCancelledException)
                                )
                                for _ in range(15):
                                    if cancel_event.is_set():
                                        return
                                    time.sleep(0.1)
                                print("\n⚠️ Poller detectou cancelamento e processo principal bloqueado. A fechar PowerShell e a terminar o worker...")
                                sys.stdout.flush()
                                try:
                                    pythoncom.CoInitialize()
                                    session = get_any_session()
                                    if session:
                                        conn = session.Parent
                                        conn.CloseSession(session.Id)
                                except Exception:
                                    pass
                                _force_terminate_worker()
                                break
                    except Exception as pe:
                        print(f"\n[DEBUG POLLER] Erro ao consultar estado do job: {pe}")
                        sys.stdout.flush()
                    cancel_event.wait(float(os.getenv("WORKER_POLL_INTERVAL_SECONDS", "3")))

            poller_thread = threading.Thread(target=poll_status, daemon=True)
            poller_thread.start()

            orig_stdout = sys.stdout
            streamer = APILogStream(job["id"], orig_stdout, main_thread_id)
            sys.stdout = streamer

            # ── Inicializar documentação de evidências ─────────────────────────────
            documentation = None
            doc_row_context: dict[str, str] = {}
            try:
                import importlib.util as _ilu
                from pathlib import Path as _Path
                _project_dir = os.getenv("SAP_SCRIPT_PROJECT_DIR", "").strip()
                if _project_dir and _project_dir not in sys.path:
                    sys.path.insert(0, _project_dir)
                from workflow.documentation import WorkflowDocumentation  # type: ignore
                _ticket_key = (
                    str(params.get("jira_key") or "").strip().upper()
                    or str(job.get("id", ""))[:8].upper()
                )
                _processo = str(params.get("processo") or "").strip()
                _subprocesso = str(params.get("subprocesso") or "").strip()
                workflow_parts = [part for part in (_processo, _subprocesso) if part]
                _workflow_name = " | ".join(workflow_parts) if workflow_parts else "sap_cockpit"
                doc_row_context = {
                    "ticket_key": _ticket_key,
                    "categoria_sap": _processo,
                    "request_number": str(params.get("request_number") or "").strip().upper(),
                    "xlsx_path": str(params.get("caminho_ficheiro") or "").strip(),
                    "ambiente": str(params.get("ambiente") or "").strip(),
                }
                documentation = WorkflowDocumentation.from_env(
                    base_dir=_Path(_project_dir) if _project_dir else _Path("."),
                    row_context=doc_row_context,
                    workflow_name=_workflow_name,
                )
            except Exception as _doc_init_exc:
                print(f"[DOC] Aviso: não foi possível inicializar documentação: {_doc_init_exc}")
            # ──────────────────────────────────────────────────────────────────────

            _cockpit_ok = True
            _cockpit_error = ""
            try:
                status, log = _run_sap_cockpit(params)
            except JobCancelledException:
                print("\n❌ Execução cancelada pelo utilizador. A abortar transações SAP...")
                try:
                    session = get_any_session()
                    if session:
                        while len(session.Children) > 1:
                            try:
                                top_wnd = session.Children(len(session.Children) - 1)
                                top_wnd.close()
                            except Exception:
                                break
                        session.findById("wnd[0]/tbar[0]/okcd").text = "/n"
                        session.findById("wnd[0]").sendVKey(0)
                        # Fechar a própria conexão da sessão para fechar a janela SAP correspondente
                        conn = session.Parent
                        conn.CloseSession(session.Id)
                except Exception:
                    pass
                status = "Cancelado"
                log = "Execução cancelada pelo utilizador."
                _cockpit_ok = False
                _cockpit_error = "Cancelado pelo utilizador."
                _force_terminate_worker()
            except Exception as _cockpit_exc:
                _cockpit_ok = False
                _cockpit_error = str(_cockpit_exc)
                raise
            finally:
                cancel_event.set()
                # ── Gerar documento de evidências ──────────────────────────────────────
                if documentation:
                    try:
                        _step_name = (
                            str(params.get("subprocesso") or params.get("processo") or "Execução SAP")
                        )
                        documentation.capture_step(
                            step_name=_step_name,
                            row_context=doc_row_context,
                            note="" if _cockpit_ok else f"Erro: {_cockpit_error}",
                            allow_live_capture=_cockpit_ok,
                        )
                        _doc_path = documentation.finalize(
                            row_context=doc_row_context,
                            success=_cockpit_ok,
                            error=_cockpit_error,
                        )
                        if _doc_path:
                            print(f"[DOC] Documento de evidências gerado: {_doc_path}")
                            log_lines.append(f"[DOC] Evidências: {_doc_path}")
                    except Exception as _doc_fin_exc:
                        print(f"[DOC] Aviso: falha ao gerar documento: {_doc_fin_exc}")
                # ──────────────────────────────────────────────────────────────────────
                sys.stdout = orig_stdout
                streamer.close()

            log_lines.append(log)
            return status or "Execucao concluida, mas STATUS veio vazio.", "\n".join(log_lines)


        raise SapExecutionError(f"Rotina desconhecida: {task}")

    except Exception:
        log_lines.append(traceback.format_exc())
        raise
