import ast
import dataclasses
import importlib
import json
import os
import re
from contextlib import asynccontextmanager
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
import sys
import requests

from uuid import uuid4
from typing import Any, Literal, Optional
from urllib.parse import urlsplit
import time

from dotenv import load_dotenv

last_worker_ping: float = 0.0
_COCKPIT_DIR = Path(__file__).resolve().parent.parent
PROJECT_DIR = Path(os.getenv("SAP_SCRIPT_PROJECT_DIR", str(_COCKPIT_DIR.parent)))
WORKER_HEARTBEAT_PATH = _COCKPIT_DIR / "worker" / ".sap_script_web_worker_heartbeat.txt"
_JIRA_ENV_SOURCE = "process environment"
_JIRA_ENV_KEYS = (
    "JIRA_DADOS_COMP_HASH",
    "JIRA_BASE_URL",
    "JIRA_EMAIL",
    "JIRA_TOKEN",
    "JIRA_DADOS_HASH",
    "JIRA_SYNC_PROJECTS",
)


def _load_project_env() -> None:
    global _JIRA_ENV_SOURCE
    module_dir = Path(__file__).resolve().parent
    project_root = module_dir.parent
    candidate_paths = [
        project_root / ".env",
        project_root.parent / ".env",
        Path("/sap-script/.env"),
        Path("/srv/sap-script-web/.env"),
    ]

    for env_path in candidate_paths:
        try:
            if env_path.is_file():
                load_dotenv(dotenv_path=env_path, override=True)
                _JIRA_ENV_SOURCE = str(env_path)
                return
        except Exception:
            continue

    load_dotenv(override=True)
    _JIRA_ENV_SOURCE = "process environment / fallback .env"


def _log_jira_env_boot_status() -> None:
    present = [key for key in _JIRA_ENV_KEYS if os.getenv(key, "").strip()]
    missing = [key for key in _JIRA_ENV_KEYS if not os.getenv(key, "").strip()]
    print(
        "[JIRA ENV BOOT] source="
        f"{_JIRA_ENV_SOURCE} "
        f"present={present or '[]'} "
        f"missing={missing or '[]'}"
    )


def _get_jira_base_url() -> str:
    return (
        os.getenv("JIRA_DADOS_COMP_HASH", "").strip()
        or os.getenv("JIRA_BASE_URL", "").strip()
        or "https://salsajeans.atlassian.net"
    )


_load_project_env()

from fastapi import FastAPI, File, Header, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel

from web_api.store import append_job_log, cancel_job, claim_next_job, complete_job, create_job, get_job, init_db, list_jobs, archive_job, unarchive_job, delete_job, update_job_params, reap_orphan_running_jobs, save_jira_tickets_to_db, list_jira_tickets, update_jira_ticket_assignee, update_jira_ticket_type_db, update_jira_ticket_status_db, update_jira_ticket_supplier_db, log_auto_trigger_entry, list_auto_trigger_log, has_active_job_for_ticket, clear_auto_trigger_log, delete_auto_trigger_log_entry, get_latest_sap_agent_analysis, save_jira_ticket_batch_only, create_agent_rule, list_agent_rules, update_agent_rule, delete_agent_rule, get_agent_rules_for_ticket, get_transacao_by_processo
from web_api.store import (
    cancel_worker_command,
    claim_worker_command,
    complete_worker_command,
    create_worker_command,
    get_connection,
    get_worker_poll_control,
    get_worker_control,
    record_controller_heartbeat,
)
from web_api.jira_client import (
    fetch_jira_tickets_from_api,
    fetch_closed_jira_tickets,
    assign_jira_ticket,
    update_jira_ticket_type,
    get_jira_issue_transitions,
    transition_jira_issue,
    update_jira_ticket_supplier,
    fetch_ticket_details,
    add_jira_comment,
    clean_excel_leading_spaces,
)
from web_api.common import _json_no_store
from web_api.pfcg_common import (
    PFCG_EXCEL_SELECTIONS,
    PFCG_RFC_CREATE_PREVIEWS,
    PFCG_COMPOSTA_CREATE_PREVIEWS,
    PFCG_RFC_DELETE_PREVIEWS,
    PFCG_RFC_BULK_DELETE_PREVIEWS,
    PFCG_RFC_CREATE_ENVIRONMENT,
    PFCG_RFC_DELETE_ENVIRONMENT,
    _validate_pfcg_role_name_or_400,
    _validate_pfcg_system_or_400,
    _safe_pfcg_failed_message,
    _safe_pfcg_sub_result,
    _safe_pfcg_role_search_result,
    _safe_pfcg_rfc_create_result,
    _safe_pfcg_rfc_delete_result,
    _safe_pfcg_rfc_bulk_delete_result,
    _safe_pfcg_transport_search_result,
)
from web_api.user_create_common import (
    USER_CREATE_PREVIEWS,
    _validate_user_create_system_or_400,
    _validate_username_or_400,
    _validate_pernr_or_400,
    _validate_hr_name_or_400,
    _safe_user_create_failed_message,
    _safe_user_password_change_failed_message,
    _safe_user_unlock_failed_message,
    _safe_user_create_result,
    _safe_hr_lookup_failed_message,
    _safe_hr_lookup_result,
)
from web_api.otpm_common import (
    OTPM_EXCEL_SELECTIONS,
    OTPM_DRY_RUN_PREVIEWS,
    OtpmValidateRequest,
    OtpmDryRunRequest,
    OtpmConfirmRequest,
    validate_otpm_environment_or_400,
    safe_otpm_failed_message,
)
import asyncio

WORKER_TOKEN = os.getenv("WORKER_TOKEN", "").strip()
if not WORKER_TOKEN or WORKER_TOKEN == "change-me":
    raise RuntimeError("WORKER_TOKEN não configurado no ambiente da API.")
CONTROLLED_WORKER_NAME = os.getenv("CONTROLLED_WORKER_NAME", "SLS-PC11JSVQ").strip() or "SLS-PC11JSVQ"
SAP_SCRIPT_PROJECT_DIR = os.getenv("SAP_SCRIPT_PROJECT_DIR", "").strip()
UPLOADS_DIR = Path(os.getenv("UPLOADS_DIR", "/uploads"))
UPLOADS_WINDOWS_DIR = os.getenv("UPLOADS_WINDOWS_DIR", "").strip()

# Intervalo do loop de sincronização JIRA em segundo plano.
POLL_SECONDS = max(1, int(os.getenv("POLL_SECONDS", "60")))

# Diretório de download de anexos JIRA
# No container Docker: /data/jira  (montado a partir de C:\Jira no host Windows)
JIRA_DOWNLOAD_DIR_CONTAINER = os.getenv("JIRA_DOWNLOAD_DIR_CONTAINER", "/data/jira").strip()
JIRA_DOWNLOAD_DIR_WINDOWS = os.getenv("JIRA_DOWNLOAD_DIR_WINDOWS", r"C:\Jira").strip()

async def auto_purge_jobs_loop():
    """Executa expurgo automático de jobs antigos uma vez por dia."""
    while True:
        try:
            await asyncio.sleep(86400) # 24 horas
            from web_api.store import purge_old_jobs
            deleted = await asyncio.to_thread(purge_old_jobs, days=30, keep_last=500)
            if deleted > 0:
                print(f"[AUTO-PURGE] {deleted} jobs antigos expurgados com sucesso.")
        except asyncio.CancelledError:
            break
        except Exception as exc:
            print(f"[AUTO-PURGE ERRO] {exc}")


@asynccontextmanager
async def lifespan(app: FastAPI):
    init_db()
    _log_jira_env_boot_status()
    background_tasks = [
        asyncio.create_task(sync_jira_tickets_loop()),
        asyncio.create_task(auto_purge_jobs_loop()),
    ]
    try:
        yield
    finally:
        for task in background_tasks:
            task.cancel()
        await asyncio.gather(*background_tasks, return_exceptions=True)


app = FastAPI(title="SAP Script Web", lifespan=lifespan)
app.mount("/static", StaticFiles(directory="web_api/static"), name="static")
templates = Jinja2Templates(directory="web_api/templates")

try:
    from web_api.sap_debug_routes import router as sap_debug_router
    app.include_router(sap_debug_router)
except ImportError:
    pass


@app.get("/favicon.ico", include_in_schema=False)
def favicon() -> FileResponse:
    return FileResponse("web_api/static/favicon.ico")


@app.get("/health")
def api_health() -> dict[str, Any]:
    db_ok = False
    try:
        from web_api.store import get_connection
        with get_connection() as conn:
            cur = conn.cursor()
            cur.execute("SELECT count(*) FROM jobs")
            job_count = cur.fetchone()[0]
            db_ok = True
    except Exception as exc:
        return {"status": "unhealthy", "database": False, "error": str(exc)}
    return {"status": "healthy", "database": db_ok, "jobs_count": job_count}


@app.post("/api/admin/purge_jobs")
def api_purge_jobs(days: int = 30, keep_last: int = 500) -> dict[str, Any]:
    """Expurga jobs antigos e executa VACUUM no SQLite."""
    from web_api.store import purge_old_jobs
    deleted = purge_old_jobs(days=days, keep_last=keep_last)
    return {"status": "success", "deleted_count": deleted}


class CompleteJobRequest(BaseModel):
    state: str
    status: str
    log: str = ""


class WorkerControlCommandRequest(BaseModel):
    action: Literal["start", "stop", "restart"]


class WorkerControllerHeartbeatRequest(BaseModel):
    controller_name: str
    worker_pid: int | None = None
    worker_running: bool = False


class WorkerControllerResultRequest(BaseModel):
    outcome: Literal["succeeded", "failed", "reconciling"]
    message: str = ""


def _prepare_project_imports() -> None:
    if SAP_SCRIPT_PROJECT_DIR and SAP_SCRIPT_PROJECT_DIR not in sys.path:
        sys.path.insert(0, SAP_SCRIPT_PROJECT_DIR)


# Preparar sys.path já no arranque do módulo, para que validações que importam
# `sap_rfc.*` diretamente (ex.: `user_create_common._validate_username_or_400`)
# funcionem mesmo no primeiro pedido a seguir a um restart do container, sem
# dependerem de outro endpoint ter chamado `_prepare_project_imports()` antes.
_prepare_project_imports()


def _load_project_config():
    _prepare_project_imports()
    return importlib.import_module("app.config")


def get_available_environments() -> list[dict[str, str]]:
    try:
        config = _load_project_config()

        ambientes = getattr(config, "AMBIENTES", {})
        mapa_sistema = getattr(config, "MAPA_SISTEMA", {})
        clientes = getattr(config, "CLIENTES_POR_AMBIENTE", {})

    except Exception:
        ambientes = {
            "1": ("DEV", "DESENVOLVIMENTO (S4H)"),
            "2": ("QAD", "QUALIDADE (S4H)"),
            "3": ("PRD", "PRODUÇÃO (S4H)"),
        }

        mapa_sistema = {
            "DEV": "S4D",
            "QAD": "S4Q",
            "PRD": "S4P",
        }

        clientes = {
            "DEV": "100",
            "QAD": "100",
            "PRD": "100",
        }

    def sort_key(item):
        numero, valores = item
        try:
            return int(numero), valores[0]
        except Exception:
            return 9999, str(numero)

    result = []

    for _numero, valores in sorted(ambientes.items(), key=sort_key):
        codigo = str(valores[0]).strip().upper()
        nome = str(valores[1]).strip()

        sistema = str(mapa_sistema.get(codigo, "")).strip().upper()
        cliente = str(clientes.get(codigo, "")).strip()

        label = f"{codigo} - {nome}"

        result.append({
            "codigo": codigo,
            "nome": nome,
            "label": label,
        })

    return result


def _get_fi_default_context() -> dict[str, Any]:
    try:
        from sap_rfc.fi_config import get_fi_default_context
        return get_fi_default_context()
    except Exception:
        def _env(name: str, default: str = "") -> str:
            return str(os.getenv(name, default) or default).strip()

        default_user = _env("SAP_FI_USERNAME", "")
        return {
            "common": {
                "company_code": _env("SAP_FI_COMPANY_CODE", "2010"),
                "posting_date": _env("SAP_FI_POSTING_DATE"),
                "document_date": _env("SAP_FI_DOCUMENT_DATE"),
                "currency": _env("SAP_FI_CURRENCY", "EUR"),
                "username": default_user,
                "payment_method": _env("SAP_FI_FORM_PAGTO", _env("SAP_F110_PAYMENT_METHOD")),
                "amount": _env("SAP_FI_AMOUNT", "1.00"),
                "header_text": _env("SAP_FI_HEADER_TEXT", "RFC-TEST"),
                "item_text": _env("SAP_FI_ITEM_TEXT", "RFC-TEST"),
                "reference_prefix": _env("SAP_FI_REFERENCE_PREFIX", "RFC-TEST"),
                "tax_code": _env("SAP_FI_TAX_CODE"),
                "tax_amount": _env("SAP_FI_TAX_AMOUNT", "0.00"),
                "tax_rate": _env("SAP_FI_TAX_RATE"),
                "tax_gl_account": _env("SAP_FI_TAX_GL_ACCOUNT"),
                "tax_direction": _env("SAP_FI_TAX_DIRECTION", "credit"),
            },
            "branches": {
                "cliente": {
                    "doc_type": _env("SAP_FI_DOC_TYPE_CLIENTE", "DR"),
                    "account": _env("SAP_FI_CUSTOMER_ACCOUNT", "0010002949"),
                    "counterparty": _env("SAP_FI_REVENUE_GL_ACCOUNT", "0012990100"),
                    "username": default_user,
                    "payment_method": _env(
                        "SAP_FI_FORM_PAGTO_CLIENTE",
                        _env("SAP_F110_PAYMENT_METHOD_CLIENTE", _env("SAP_FI_FORM_PAGTO", _env("SAP_F110_PAYMENT_METHOD", "Q"))),
                    ),
                },
                "fornecedor": {
                    "doc_type": _env("SAP_FI_DOC_TYPE_FORNECEDOR", "KR"),
                    "account": _env("SAP_FI_VENDOR_ACCOUNT", "0010000040"),
                    "counterparty": _env("SAP_FI_EXPENSE_GL_ACCOUNT", "0012010731"),
                    "username": default_user,
                    "payment_method": _env(
                        "SAP_FI_FORM_PAGTO_FORNECEDOR",
                        _env("SAP_F110_PAYMENT_METHOD_FORNECEDOR", _env("SAP_FI_FORM_PAGTO", _env("SAP_F110_PAYMENT_METHOD", "S"))),
                    ),
                },
                "razao": {
                    "doc_type": _env("SAP_FI_DOC_TYPE_RAZAO", "SA"),
                    "debit_gl_account": _env("SAP_FI_DEBIT_GL_ACCOUNT", "0012010741"),
                    "credit_gl_account": _env("SAP_FI_CREDIT_GL_ACCOUNT", "0012010741"),
                    "username": default_user,
                },
            },
        }


def _default_f110_next_due_date() -> str:
    return (date.today() + timedelta(days=1)).isoformat()


def _candidate_process_dirs() -> list[str]:
    candidatos: list[str] = []

    try:
        config = _load_project_config()
        processos_dir_config = str(getattr(config, "PROCESSOS_DIR", "") or "").strip()
        if processos_dir_config:
            candidatos.append(processos_dir_config)
    except Exception:
        pass

    if SAP_SCRIPT_PROJECT_DIR:
        candidatos.append(os.path.join(SAP_SCRIPT_PROJECT_DIR, "Processos"))
        candidatos.append(os.path.join(SAP_SCRIPT_PROJECT_DIR, "processos"))

    candidatos.append(os.path.abspath(os.path.join(os.getcwd(), "..", "Processos")))
    candidatos.append(os.path.abspath(os.path.join(os.getcwd(), "..", "processos")))

    result: list[str] = []
    vistos: set[str] = set()

    for caminho in candidatos:
        if not caminho:
            continue

        caminho_abs = os.path.abspath(caminho)

        if caminho_abs in vistos:
            continue

        vistos.add(caminho_abs)
        result.append(caminho_abs)

    return result


def _resolve_processes_dir() -> str | None:
    for caminho in _candidate_process_dirs():
        if os.path.isdir(caminho):
            return caminho
    return None


def _resolve_process_path(processo: str) -> str | None:
    processo = str(processo or "").strip()

    if not processo:
        return None

    if os.path.isabs(processo):
        return None

    processo_normalizado = os.path.normpath(processo)

    if processo_normalizado.startswith(".."):
        return None

    if processo_normalizado in (".", ""):
        return None

    processos_dir = _resolve_processes_dir()

    if not processos_dir:
        return None

    processos_dir_abs = os.path.abspath(processos_dir)
    caminho = os.path.abspath(os.path.join(processos_dir_abs, processo_normalizado))

    if caminho != processos_dir_abs and not caminho.startswith(processos_dir_abs + os.sep):
        return None

    if not os.path.isdir(caminho):
        return None

    return caminho


def get_available_processes() -> list[dict[str, str]]:
    processos_dir = _resolve_processes_dir()

    if not processos_dir:
        return []

    processos: list[dict[str, str]] = []

    for nome in sorted(os.listdir(processos_dir), key=str.casefold):
        if nome.startswith("~$"):
            continue

        if nome == "__pycache__":
            continue

        caminho = os.path.join(processos_dir, nome)

        if not os.path.isdir(caminho):
            continue

        processos.append({
            "nome": nome,
            "label": nome,
            "path": caminho,
        })

    return processos


def get_available_subprocesses(processo: str) -> list[dict[str, str]]:
    caminho_processo = _resolve_process_path(processo)

    if not caminho_processo:
        return []

    subprocessos: list[dict[str, str]] = []

    for nome in sorted(os.listdir(caminho_processo), key=str.casefold):
        if nome.startswith("~$"):
            continue

        if not nome.lower().endswith(".py"):
            continue

        caminho = os.path.join(caminho_processo, nome)

        if not os.path.isfile(caminho):
            continue

        if _extract_ast_var(caminho, "WEB_HIDDEN") is True:
            continue

        subprocessos.append({
            "nome": nome,
            "label": nome,
            "path": caminho,
        })

    return subprocessos


def _extract_ast_var(script_path: str, var_name: str):
    """
    Extrai o valor de uma variável de módulo de um ficheiro .py via AST,
    sem executar o código (evita side-effects como logging, SAP, etc.).
    Suporta apenas literais Python (listas, dicts, strings, bools, None).
    """
    try:
        with open(script_path, "r", encoding="utf-8") as f:
            source = f.read()
        tree = ast.parse(source, filename=script_path)
        for node in ast.walk(tree):
            if isinstance(node, ast.Assign):
                for target in node.targets:
                    if isinstance(target, ast.Name) and target.id == var_name:
                        return ast.literal_eval(node.value)
    except Exception:
        pass
    return None


@app.get("/api/subprocess-web-params")
def api_subprocess_web_params(processo: str = "", subprocesso: str = "") -> dict[str, Any]:
    """
    Retorna WEB_PARAMS e WEB_CONFIG definidos num subprocess .py via análise AST.
    Usado pelo frontend para construir o popup dinamicamente por processo.
    """
    process_path = _resolve_process_path(processo)
    if not process_path:
        return {"params": None, "config": None}

    nome = str(subprocesso).strip()
    if not nome.lower().endswith(".py"):
        nome = f"{nome}.py"

    script_path = os.path.join(process_path, nome)
    if not os.path.isfile(script_path):
        return {"params": None, "config": None}

    return {
        "params": _extract_ast_var(script_path, "WEB_PARAMS"),
        "config": _extract_ast_var(script_path, "WEB_CONFIG"),
    }


def _safe_upload_filename(filename: str) -> str:
    """
    Gera um nome seguro para guardar ficheiros enviados pelo browser.
    Mantém apenas caracteres simples e prefixa com um ID único.
    """
    raw_name = Path(filename or "ficheiro").name.strip() or "ficheiro"
    safe_chars = []

    for char in raw_name:
        if char.isalnum() or char in {".", "-", "_", " "}:
            safe_chars.append(char)
        else:
            safe_chars.append("_")

    safe_name = "".join(safe_chars).strip(" .") or "ficheiro"
    return f"{uuid4().hex}_{safe_name}"


def _windows_upload_path(saved_name: str) -> str:
    """
    Converte o nome guardado no container para um caminho Windows acessível ao worker.
    """
    if UPLOADS_WINDOWS_DIR:
        return str(Path(UPLOADS_WINDOWS_DIR) / saved_name)

    return str(UPLOADS_DIR / saved_name)

def _fetch_all_sync_tickets() -> list[dict]:
    # Importação ampla: apenas tickets ativos dos projetos configurados.
    # Tickets resolvidos/concluídos ficam fora da sync e não são preservados na BD.
    return fetch_jira_tickets_from_api()


async def sync_jira_tickets_loop() -> None:
    """
    Loop em segundo plano que roda a cada 60 segundos buscando os tickets JIRA.
    """
    while True:
        try:
            # Executa a busca HTTP em thread pool para evitar travar o event loop do FastAPI
            tickets = await asyncio.to_thread(_fetch_all_sync_tickets)
            # Guarda na BD local e remove tickets que deixaram de existir/estar ativos no Jira (só se a sync trouxe resultados).
            await asyncio.to_thread(save_jira_tickets_to_db, tickets, bool(tickets))
        except Exception as exc:
            print(f"[JIRA SYNC LOOP ERROR]: {exc}")
        await asyncio.sleep(POLL_SECONDS)


async def historical_jira_sync() -> None:
    """
    Sincronização histórica desativada.
    Tickets resolvidos/concluídos não são importados pelo cockpit.
    """
    print("[JIRA HISTORICAL SYNC] Desativada: apenas tickets ativos são importados.")
    return


@app.get("/", response_class=HTMLResponse)
def index(request: Request) -> HTMLResponse:
    response = templates.TemplateResponse(
        "index.html",
        {
            "request": request,
            "ambientes": get_available_environments(),
            "processos": get_available_processes(),
            "fi_defaults": _get_fi_default_context(),
            "jira_base": _get_jira_base_url(),
            "poll_seconds": POLL_SECONDS,
        },
    )
    response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    response.headers["Pragma"] = "no-cache"
    response.headers["Expires"] = "0"
    return response


@app.get("/api/jira/tickets")
def api_list_jira_tickets(limit: int = 50, exclude_closed: bool = True) -> dict[str, Any]:
    try:
        return {"tickets": list_jira_tickets(limit=limit, exclude_closed=exclude_closed)}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.get("/api/jira/tickets/closed")
async def api_fetch_closed_jira_tickets(team: str, assignee: str, limit: int = 50) -> dict[str, Any]:
    clean_team = (team or "").strip()
    clean_assignee = (assignee or "").strip()

    if not clean_team or clean_team.lower() == "todas as equipas":
        raise HTTPException(
            status_code=400,
            detail="Filtro de Equipa obrigatório para consultar tickets concluídos."
        )
    if not clean_assignee or clean_assignee.lower() in ("todos os responsáveis", "todos os responsaveis"):
        raise HTTPException(
            status_code=400,
            detail="Filtro de Responsável obrigatório para consultar tickets concluídos."
        )

    try:
        tickets = await asyncio.to_thread(fetch_closed_jira_tickets, clean_team, clean_assignee, limit)
        return {"tickets": tickets, "count": len(tickets)}
    except ValueError as val_err:
        raise HTTPException(status_code=400, detail=str(val_err))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Erro ao consultar tickets concluídos no Jira: {str(exc)}")


@app.post("/api/jira/sync")
async def api_force_jira_sync() -> dict[str, Any]:
    try:
        tickets = await asyncio.to_thread(_fetch_all_sync_tickets)
        await asyncio.to_thread(save_jira_tickets_to_db, tickets, bool(tickets))
        # Dispara sincronização histórica se necessário
        asyncio.create_task(historical_jira_sync())
        return {"status": "success", "synced_count": len(tickets)}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Erro ao sincronizar com JIRA: {str(exc)}")


class AssigneeRequest(BaseModel):
    assignee: str


@app.post("/api/jira/tickets/{ticket_key}/assign")
async def api_assign_jira_ticket(ticket_key: str, payload: AssigneeRequest) -> dict[str, Any]:
    try:
        # Update locally in SQLite first
        await asyncio.to_thread(update_jira_ticket_assignee, ticket_key, payload.assignee)
        
        # Try to sync with Jira API
        success = await asyncio.to_thread(assign_jira_ticket, ticket_key, payload.assignee)
        
        return {"status": "success", "jira_updated": success}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


class TicketTypeRequest(BaseModel):
    ticket_type: str


@app.post("/api/jira/tickets/{ticket_key}/type")
async def api_update_jira_ticket_type(ticket_key: str, payload: TicketTypeRequest) -> dict[str, Any]:
    try:
        # Update locally in SQLite first
        await asyncio.to_thread(update_jira_ticket_type_db, ticket_key, payload.ticket_type)
        
        # Try to sync with Jira API
        success = await asyncio.to_thread(update_jira_ticket_type, ticket_key, payload.ticket_type)
        
        return {"status": "success", "jira_updated": success}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.get("/api/jira/tickets/{ticket_key}/transitions")
async def api_get_jira_transitions(ticket_key: str) -> dict[str, Any]:
    try:
        transitions = await asyncio.to_thread(get_jira_issue_transitions, ticket_key)
        return {"transitions": transitions}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


class TransitionRequest(BaseModel):
    transition_id: str
    status_name: str


@app.post("/api/jira/tickets/{ticket_key}/transition")
async def api_transition_jira_ticket(ticket_key: str, payload: TransitionRequest) -> dict[str, Any]:
    try:
        # Try to transition with Jira API
        success = await asyncio.to_thread(transition_jira_issue, ticket_key, payload.transition_id)
        
        # If success, update locally in SQLite
        if success:
            await asyncio.to_thread(update_jira_ticket_status_db, ticket_key, payload.status_name)
        
        return {"status": "success", "jira_updated": success}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


class SupplierRequest(BaseModel):
    supplier: str


@app.post("/api/jira/tickets/{ticket_key}/supplier")
async def api_update_jira_ticket_supplier(ticket_key: str, payload: SupplierRequest) -> dict[str, Any]:
    try:
        # Update locally in SQLite first
        await asyncio.to_thread(update_jira_ticket_supplier_db, ticket_key, payload.supplier)
        
        # Try to sync with Jira API
        success = await asyncio.to_thread(update_jira_ticket_supplier, ticket_key, payload.supplier)
        
        return {"status": "success", "jira_updated": success}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


class CommentRequest(BaseModel):
    comment: str


@app.post("/api/jira/tickets/{ticket_key}/comment")
async def api_add_jira_comment(ticket_key: str, payload: CommentRequest) -> dict[str, Any]:
    """Adiciona um comentário 'Reply to customer' ao ticket JIRA."""
    try:
        if not payload.comment or not payload.comment.strip():
            raise HTTPException(status_code=400, detail="O comentário não pode estar vazio.")
        success = await asyncio.to_thread(add_jira_comment, ticket_key, payload.comment.strip())
        return {"status": "success", "jira_updated": success}
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


class CreateSapDevTicketRequest(BaseModel):
    summary: str
    description: str = ""
    issue_type_id: str = "13345"
    assignee_account_id: str | None = None


@app.post("/api/jira/tickets/{ticket_key}/create-dev-ticket")
async def api_create_sap_dev_ticket(ticket_key: str, payload: CreateSapDevTicketRequest) -> dict[str, Any]:
    """Cria um ticket no projeto SAP - Desenvolvimento e liga-o ao ticket IZ de origem."""
    from web_api.jira_client import create_sap_dev_ticket
    from web_api.store import append_jira_ticket_linked_key

    try:
        clean_summary = (payload.summary or "").strip()
        if not clean_summary:
            raise HTTPException(status_code=400, detail="O sumário não pode estar vazio.")
        result = await asyncio.to_thread(
            create_sap_dev_ticket,
            source_ticket_key=ticket_key,
            summary=clean_summary,
            description=payload.description or "",
            issue_type_id=payload.issue_type_id or "13345",
            assignee_account_id=payload.assignee_account_id,
        )
        new_key = result.get("key") or ""
        if new_key:
            result["linked_keys"] = append_jira_ticket_linked_key(ticket_key, new_key)
        return result
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.get("/api/jira/tickets/{ticket_key}/details")
async def api_get_ticket_details(ticket_key: str) -> dict[str, Any]:
    """Retorna o sumário, descrição e comentários de um ticket JIRA."""
    try:
        details = await asyncio.to_thread(fetch_ticket_details, ticket_key)
        signal_preview: dict[str, Any] = {}
        context_matches: list[dict[str, Any]] = []

        try:
            from sap_agent.extractor import extract_signal
            from sap_agent.models import TicketContext

            preview_ticket = TicketContext(
                key=str(ticket_key or "").strip().upper(),
                summary=str(details.get("summary") or ""),
                description=str(details.get("description") or ""),
                comments=list(details.get("comments") or []),
            )
            signal = extract_signal(preview_ticket)
            context_matches = get_agent_rules_for_ticket(
                processo=str(details.get("categoria_sap") or ""),
            )

            # ------------------------------------------------------------------
            # 1ª prioridade: IT SALSA - Categoria SAP → coluna Processo nas
            # Definições → Transação SAP (preenchimento automático principal).
            # Quando o utilizador clica em "Analisar", a primeira pesquisa é:
            # - Ler o valor do campo "IT SALSA - Categoria SAP" do ticket
            # - Encontrar a regra nas Definições onde Processo == esse valor
            # - Preencher automaticamente o campo Transação com transacao_sap
            # ------------------------------------------------------------------
            categoria_sap_val = str(details.get("categoria_sap") or "").strip()
            if categoria_sap_val and not signal.transaction:
                transacao_por_processo = get_transacao_by_processo(categoria_sap_val)
                if transacao_por_processo:
                    signal.transaction = transacao_por_processo

            # ------------------------------------------------------------------
            # 2ª prioridade: campo+valor (context_matches) — fallback se o
            # lookup por Processo não encontrou transação.
            # ------------------------------------------------------------------
            first_rule_with_transaction = next(
                (rule for rule in context_matches if rule.get("transacao_sap")),
                None,
            )
            if first_rule_with_transaction and not signal.transaction:
                signal.transaction = first_rule_with_transaction["transacao_sap"]

            signal_preview = dataclasses.asdict(signal)
        except Exception as preview_exc:
            print(
                f"[SAP AGENT PREVIEW] Falha ao extrair sinais do ticket {ticket_key}: {preview_exc}"
            )

        return {
            "status": "success",
            **details,
            "signal_preview": signal_preview,
            "context_matches": context_matches,
        }
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


# ===========================================================================
# SALSA IT AGENT - ROTAS DE ANÁLISE DE TICKETS (FASE 1)
# ===========================================================================

@app.get("/api/salsa-it-agent/tickets/{ticket_key}/eligibility")
async def api_salsa_it_ticket_eligibility(ticket_key: str) -> dict[str, Any]:
    """Consulta a elegibilidade de um ticket para o Agente Salsa IT."""
    from salsa_agent.orchestrator import SalsaAgentOrchestrator
    from web_api.jira_client import fetch_ticket_details
    from web_api.store import get_connection

    clean_key = ticket_key.strip().upper()
    try:
        # Tenta obter do SQLite
        ticket_record = None
        with get_connection() as conn:
            cur = conn.execute("SELECT * FROM jira_tickets WHERE key = ?", (clean_key,))
            row = cur.fetchone()
            if row:
                ticket_record = dict(row)

        details = {}
        try:
            details = await asyncio.to_thread(fetch_ticket_details, clean_key)
        except Exception:
            pass

        summary = str(details.get("summary") or (ticket_record.get("summary") if ticket_record else "") or "")
        description = str(details.get("description") or "")
        process = str(details.get("categoria_sap") or (ticket_record.get("process") if ticket_record else "") or "")
        assignee = str(ticket_record.get("assignee") if ticket_record else "Clayton Lopes")
        project = str(ticket_record.get("project") if ticket_record else "IZ")
        supplier = str((ticket_record.get("supplier") if ticket_record is not None else details.get("supplier") or "") or "")
        status = str(ticket_record.get("status") if ticket_record else "Open")

        ticket_context = {
            "key": clean_key,
            "summary": summary,
            "description": description,
            "project": project,
            "assignee": assignee,
            "process": process,
            "supplier": supplier,
            "status": status,
        }

        orchestrator = SalsaAgentOrchestrator()
        is_eligible, reason = orchestrator.check_eligibility(ticket_context)
        return {
            "ticket_key": clean_key,
            "eligible": is_eligible,
            "reason": reason,
        }
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


class SalsaAnalyzeRequest(BaseModel):
    force_reanalyze: bool = False
    attachment_job_id: Optional[str] = None


def _salsa_attachment_summary_from_job(job_id: str, ticket_key: str) -> Optional[dict[str, Any]]:
    """Resumo do anexo produzido pelo worker (job ticket_attachment_summary concluído para este ticket)."""
    from web_api.store import get_job
    job = get_job(str(job_id or "").strip())
    if not job or job.get("task") != "ticket_attachment_summary" or job.get("state") != "succeeded":
        return None
    if str((job.get("params") or {}).get("ticket_key") or "").upper() != ticket_key:
        return None
    try:
        data = json.loads(str(job.get("status") or ""))
    except (TypeError, ValueError):
        return None
    return data if isinstance(data, dict) else None


@app.post("/api/salsa-it-agent/tickets/{ticket_key}/analyze")
async def api_salsa_it_analyze_ticket(ticket_key: str, payload: SalsaAnalyzeRequest = None) -> dict[str, Any]:
    """Executa a análise de um ticket Jira via Agente Salsa IT (Fase 1: passiva, sem SAP nem escrita Jira)."""
    from salsa_agent.orchestrator import SalsaAgentOrchestrator

    clean_key = ticket_key.strip().upper()
    force = payload.force_reanalyze if payload else False
    attachment_summary = None
    if payload and payload.attachment_job_id:
        attachment_summary = _salsa_attachment_summary_from_job(payload.attachment_job_id, clean_key)
    orchestrator = SalsaAgentOrchestrator()

    try:
        result = await asyncio.to_thread(orchestrator.analyze_ticket_by_key, clean_key, force, attachment_summary)
        return {"status": "success", "analysis": result.to_dict()}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Erro ao analisar ticket: {str(exc)}")


@app.post("/api/salsa-it-agent/tickets/{ticket_key}/attachment-summary")
def api_salsa_it_attachment_summary_start(ticket_key: str) -> dict[str, Any]:
    """Pede ao worker o resumo dos xlsx do anexo do ticket (descarregados para a pasta temporária do utilizador)."""
    clean_key = ticket_key.strip().upper()
    if not re.fullmatch(r"[A-Z]+-[0-9]+", clean_key):
        raise HTTPException(status_code=400, detail="Chave de ticket inválida.")
    try:
        job = create_job("ticket_attachment_summary", {"ticket_key": clean_key})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc
    return {"job_id": job["id"], "state": job["state"], "ticket_key": clean_key}


@app.get("/api/salsa-it-agent/tickets/{ticket_key}/attachment-summary/{job_id}")
def api_salsa_it_attachment_summary_status(ticket_key: str, job_id: str) -> dict[str, Any]:
    from web_api.store import get_job
    clean_key = ticket_key.strip().upper()
    job = get_job(job_id)
    if not job or job.get("task") != "ticket_attachment_summary":
        raise HTTPException(status_code=404, detail="Job de anexo não encontrado.")
    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return {"state": state}
    if state != "succeeded":
        return {"state": "failed", "message": "Não foi possível ler o anexo do ticket."}
    summary = _salsa_attachment_summary_from_job(job_id, clean_key)
    if summary is None:
        return {"state": "failed", "message": "Resumo do anexo indisponível."}
    return {"state": "succeeded", "job_id": job_id, "summary": summary}


@app.get("/api/salsa-it-agent/tickets/{ticket_key}/analysis")
def api_salsa_it_get_ticket_analysis(ticket_key: str) -> dict[str, Any]:
    """Obtém a análise mais recente guardada para o ticket especificado."""
    from salsa_agent.orchestrator import SalsaAgentOrchestrator

    clean_key = ticket_key.strip().upper()
    orchestrator = SalsaAgentOrchestrator()
    analysis = orchestrator.get_analysis_for_ticket(clean_key)
    if not analysis:
        raise HTTPException(status_code=404, detail="Análise não encontrada para este ticket.")
    return {"status": "success", "analysis": analysis}


@app.get("/api/salsa-it-agent/tickets/{ticket_key}/history")
def api_salsa_it_get_ticket_history(ticket_key: str) -> dict[str, Any]:
    """Obtém o histórico de análises passadas para o ticket especificado."""
    from salsa_agent.orchestrator import SalsaAgentOrchestrator

    clean_key = ticket_key.strip().upper()
    orchestrator = SalsaAgentOrchestrator()
    history = orchestrator.get_history_for_ticket(clean_key)
    return {"status": "success", "ticket_key": clean_key, "history": history}


class SalsaEnvironmentUpdateRequest(BaseModel):
    environments: list[str] = []


@app.patch("/api/salsa-it-agent/tickets/{ticket_key}/environments")
def api_salsa_it_update_ticket_environments(
    ticket_key: str, payload: SalsaEnvironmentUpdateRequest
) -> dict[str, Any]:
    """Permite ao utilizador definir ou alterar manualmente o(s) ambiente(s) SAP (PRD, QAD, DEV)."""
    from web_api.store import update_salsa_ticket_environment

    clean_key = ticket_key.strip().upper()
    valid_envs = {"PRD", "QAD", "DEV"}
    normalized = [e.upper().strip() for e in payload.environments if e.upper().strip() in valid_envs]

    updated = update_salsa_ticket_environment(clean_key, normalized)
    if not updated:
        raise HTTPException(status_code=404, detail="Ticket não encontrado para atualização de ambiente.")
    return {"status": "success", "analysis": updated}


class SalsaExtractedDataUpdateRequest(BaseModel):
    field: str
    value: Optional[str] = None


class SalsaHrDataUpdateRequest(BaseModel):
    job_id: str


class SalsaClassificationUpdateRequest(BaseModel):
    classification: str


@app.patch("/api/salsa-it-agent/tickets/{ticket_key}/classification")
def api_salsa_it_update_ticket_classification(
    ticket_key: str, payload: SalsaClassificationUpdateRequest
) -> dict[str, Any]:
    """Permite ao utilizador definir ou alterar manualmente a classificação do ticket."""
    from salsa_agent.models import ClassificationCode
    from web_api.store import update_salsa_ticket_classification

    clean_key = ticket_key.strip().upper()
    clean_class = payload.classification.strip().upper()
    valid_codes = {c.value for c in ClassificationCode}
    if clean_class not in valid_codes:
        raise HTTPException(status_code=400, detail=f"Classificação '{clean_class}' inválida.")

    updated = update_salsa_ticket_classification(clean_key, clean_class)
    if not updated:
        raise HTTPException(status_code=404, detail="Ticket não encontrado para atualização de classificação.")
    return {"status": "success", "analysis": updated}


class SalsaAttachmentSummaryUpdateRequest(BaseModel):
    job_id: str


@app.patch("/api/salsa-it-agent/tickets/{ticket_key}/attachment-summary")
def api_salsa_it_update_ticket_attachment_summary(
    ticket_key: str, payload: SalsaAttachmentSummaryUpdateRequest
) -> dict[str, Any]:
    """Guarda o resumo dos anexos (xlsx) e regista evidência sem sobrescrever a classificação manual."""
    from web_api.store import update_salsa_ticket_attachment_summary

    clean_key = ticket_key.strip().upper()
    summary = _salsa_attachment_summary_from_job(payload.job_id.strip(), clean_key)
    if summary is None:
        raise HTTPException(status_code=404, detail="Resumo do anexo não encontrado para este ticket.")
    updated = update_salsa_ticket_attachment_summary(clean_key, summary)
    if not updated:
        raise HTTPException(status_code=404, detail="Ticket não encontrado para atualização de anexo.")
    return {"status": "success", "analysis": updated}


@app.patch("/api/salsa-it-agent/tickets/{ticket_key}/extracted-data")
def api_salsa_it_update_ticket_extracted_data(
    ticket_key: str, payload: SalsaExtractedDataUpdateRequest
) -> dict[str, Any]:
    """Permite ao utilizador definir ou alterar manualmente campos extraídos (sap_user_id, reference_user)."""
    from web_api.store import update_salsa_ticket_extracted_field

    clean_key = ticket_key.strip().upper()
    allowed_fields = {"sap_user_id", "reference_user", "cargo", "departamento"}
    if payload.field not in allowed_fields:
        raise HTTPException(status_code=400, detail=f"Campo '{payload.field}' não editável.")

    updated = update_salsa_ticket_extracted_field(clean_key, payload.field, payload.value)
    if not updated:
        raise HTTPException(status_code=404, detail="Ticket não encontrado para atualização.")
    return {"status": "success", "analysis": updated}


@app.patch("/api/salsa-it-agent/tickets/{ticket_key}/hr-data")
def api_salsa_it_update_ticket_hr_data(
    ticket_key: str, payload: SalsaHrDataUpdateRequest
) -> dict[str, Any]:
    """Guarda no diagnóstico o resultado validado da consulta RH."""
    from web_api.store import get_job, update_salsa_ticket_hr_data

    job = get_job(payload.job_id.strip())
    if not job:
        raise HTTPException(status_code=404, detail="Consulta RH não encontrada.")
    if job.get("task") != "hr_lookup":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à consulta de dados de RH.")
    if job.get("state") != "succeeded":
        raise HTTPException(status_code=409, detail="A consulta RH ainda não foi concluída com sucesso.")
    try:
        result = json.loads(str(job.get("status") or ""))
    except (TypeError, ValueError, json.JSONDecodeError):
        result = None
    if not isinstance(result, dict) or result.get("ok") is not True:
        raise HTTPException(status_code=400, detail="A consulta RH não devolveu dados válidos.")

    pernr = _validate_pernr_or_400(str(result.get("pernr") or ""))
    job_pernr_raw = str((job.get("params") or {}).get("pernr") or "")
    if job_pernr_raw and pernr != _validate_pernr_or_400(job_pernr_raw):
        raise HTTPException(status_code=400, detail="O resultado RH não corresponde ao PERNR consultado.")
    username = _validate_username_or_400(str(result.get("username") or ""))
    updated = update_salsa_ticket_hr_data(ticket_key, {
        "hr_pernr": pernr,
        "sap_user_id": username,
        "hr_first_name": str(result.get("first_name") or "").strip(),
        "hr_last_name": str(result.get("last_name") or "").strip(),
        "hr_email": str(result.get("email") or "").strip().lower(),
    })
    if not updated:
        raise HTTPException(status_code=404, detail="Ticket não encontrado para atualização.")
    return {"status": "success", "analysis": updated}



@app.get("/api/salsa-it-agent/analyses")
def api_salsa_it_list_analyses(
    classification: Optional[str] = None,
    level: Optional[str] = None,
    status: Optional[str] = None,
    limit: int = 100,
) -> dict[str, Any]:
    """Lista as análises persistidas com filtros opcionais."""
    from web_api.store import list_salsa_ticket_analyses
    try:
        results = list_salsa_ticket_analyses(classification, level, status, limit)
        return {"status": "success", "total": len(results), "analyses": results}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))



@app.post("/api/sap-agent/analyze/{ticket_key}")
def api_sap_agent_analyze(ticket_key: str) -> dict[str, Any]:
    """Cria um job técnico para o worker Windows executar a análise do Agente SAP no ticket indicado."""
    try:
        job = create_job("sap_agent_analysis", {"ticket_key": ticket_key})
        return {"job_id": job["id"], "state": job["state"]}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


class SapAgentChatRequest(BaseModel):
    ticket_key: str
    message: str
    history: list[dict[str, str]] = []
    company_code: str = ""
    sap_query_enabled: bool = True


class SapQueryRequest(BaseModel):
    object_type: str  # 'internal_order', 'po', 'fi_doc', 'wbs', 'asset'
    object_number: str
    company_code: str = ""


class SalsaItPfcgAnalyzeRequest(BaseModel):
    role_name: str
    system: str = "PRD"


class SalsaItPfcgSearchRequest(BaseModel):
    pattern: str
    system: str = "PRD"


class SalsaItPfcgCreateAnalyzeRequest(BaseModel):
    selection_id: str
    role_name: str = ""


class SalsaItPfcgCreateRfcPreviewRequest(BaseModel):
    role_name: str
    system: str = "DEV"
    description: str
    tcodes: list[str] = []
    transport_mode: str = "LOCAL"
    request_number: str = ""
    request_description: str = ""


class SalsaItPfcgCreateRfcConfirmRequest(BaseModel):
    preview_job_id: str


class SalsaItUserCreateRfcPreviewRequest(BaseModel):
    system: str = "DEV"
    username: str
    first_name: str
    last_name: str
    email: str = ""
    ustyp: str = "A"
    group: str = ""
    valid_from: str = ""
    valid_to: str = ""
    password: str = ""
    roles: list[str] = []
    department: str = ""
    function: str = ""


class SalsaItUserCreateRfcConfirmRequest(BaseModel):
    preview_job_id: str


class SalsaItHrLookupRequest(BaseModel):
    pernr: Optional[str] = None
    name: Optional[str] = None


class SalsaItUserPasswordChangeRfcRequest(BaseModel):
    system: str = "PRD"
    username: str


class SalsaItUserUnlockRfcRequest(BaseModel):
    system: str = "PRD"
    username: str


class SalsaItPfcgDeleteRfcPreviewRequest(BaseModel):
    role_name: str
    system: str = "DEV"
    transport_mode: str = "LOCAL"
    request_number: str = ""
    request_description: str = ""


class SalsaItPfcgDeleteRfcConfirmRequest(BaseModel):
    preview_job_id: str


class SalsaItPfcgBulkDeleteRfcPreviewRequest(BaseModel):
    role_names: list[str]
    system: str = "DEV"
    transport_mode: str = "LOCAL"
    request_number: str = ""
    request_description: str = ""


class SalsaItPfcgBulkDeleteRfcConfirmRequest(BaseModel):
    preview_job_id: str


class SalsaItPfcgCompostaPreviewRequest(BaseModel):
    role_name: str
    system: str = "DEV"
    description: str
    child_roles: list[str] = []
    transport_mode: str = "LOCAL"
    request_number: str = ""
    request_description: str = ""


class SalsaItPfcgCompostaConfirmRequest(BaseModel):
    preview_job_id: str


class SalsaItPfcgTransactionRolesRequest(BaseModel):
    tcode: str
    system: str = "PRD"


class SalsaItPfcgObjectRolesRequest(BaseModel):
    auth_object: str
    system: str = "PRD"


class SalsaItPfcgUserRolesRequest(BaseModel):
    username: str
    system: str = "PRD"


class SalsaItUserDataRequest(BaseModel):
    username: str
    kind: str  # "master" | "personal"
    system: str = "PRD"


class SalsaItUserSearchRequest(BaseModel):
    query: str
    search_type: str = "name"
    system: str = "PRD"


class SalsaItCuaAdicionarRequest(BaseModel):
    mode: str  # "excel" | "individual"
    system: str = "DEV"
    selection_id: str = ""
    username: str = ""
    agr_name: str = ""
    subsystem: str = ""

class SalsaItProjetoPerfilRequest(BaseModel):
    action: str = ""
    departamento: str = ""
    subacao: str = ""
    username: str = ""
    tcode: str = ""
    environment: str = "PRD"
    tcode_atribuir: str = ""
    assumir_sim: bool = False
    caminho_excel: str | None = None



@app.post("/api/salsa-it-agent/pfcg/analyze")
def api_salsa_it_pfcg_analyze(payload: SalsaItPfcgAnalyzeRequest) -> JSONResponse:
    role_name = _validate_pfcg_role_name_or_400(payload.role_name)
    system = _validate_pfcg_system_or_400(payload.system)

    try:
        job = create_job("pfcg_role_analysis", {"role_name": role_name, "system": system})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store(
        {
            "job_id": job["id"],
            "state": job["state"],
            "role_name": role_name,
        }
    )


@app.get("/api/salsa-it-agent/pfcg/analyze/{job_id}")
def api_salsa_it_pfcg_analyze_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "pfcg_role_analysis":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à análise PFCG.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state == "failed":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    if state != "succeeded":
        return _json_no_store({"state": state, "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    if not status_raw:
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    try:
        result = json.loads(status_raw)
    except Exception:
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    safe_result: dict[str, Any] = {
        "ok": bool(result.get("ok")),
        "status": str(result.get("status") or ""),
        "role": str(result.get("role") or ""),
        "description": result.get("description"),
        "language": result.get("language"),
        "system": result.get("system"),
        "client": result.get("client"),
    }

    if not safe_result["ok"]:
        safe_result["error_type"] = result.get("error_type")
        safe_result["message"] = result.get("message")

    return _json_no_store({"state": "succeeded", "result": safe_result})




@app.post("/api/salsa-it-agent/pfcg/search")
def api_salsa_it_pfcg_search(payload: SalsaItPfcgSearchRequest) -> JSONResponse:
    raw_pattern = str(payload.pattern or "").strip().upper()
    if len(raw_pattern.replace("*", "")) < 2:
        raise HTTPException(status_code=400, detail="Indique pelo menos 2 caracteres fora dos curingas (*).")
    system = _validate_pfcg_system_or_400(payload.system)

    try:
        job = create_job("pfcg_role_search", {"pattern": raw_pattern, "system": system})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({"job_id": job["id"], "state": job["state"], "pattern": raw_pattern})


@app.get("/api/salsa-it-agent/pfcg/search/{job_id}")
def api_salsa_it_pfcg_search_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "pfcg_role_search":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à pesquisa de funções PFCG.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})
    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None
    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    return _json_no_store({"state": "succeeded", "result": _safe_pfcg_role_search_result(result)})


@app.post("/api/salsa-it-agent/pfcg/transactions/analyze")
def api_salsa_it_pfcg_transactions_analyze(payload: SalsaItPfcgAnalyzeRequest) -> JSONResponse:
    role_name = _validate_pfcg_role_name_or_400(payload.role_name)
    system = _validate_pfcg_system_or_400(payload.system)

    try:
        job = create_job("pfcg_role_transactions_analysis", {"role_name": role_name, "system": system})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store(
        {
            "job_id": job["id"],
            "state": job["state"],
            "role_name": role_name,
        }
    )


@app.get("/api/salsa-it-agent/pfcg/transactions/analyze/{job_id}")
def api_salsa_it_pfcg_transactions_analyze_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "pfcg_role_transactions_analysis":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à análise de transações PFCG.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state == "failed":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    if state != "succeeded":
        return _json_no_store({"state": state, "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    if not status_raw:
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    try:
        result = json.loads(status_raw)
    except Exception:
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    safe_result = _safe_pfcg_sub_result(result, items_key="transactions", item_fields=("tcode", "description"))
    return _json_no_store({"state": "succeeded", "result": safe_result})


@app.post("/api/salsa-it-agent/pfcg/users/analyze")
def api_salsa_it_pfcg_users_analyze(payload: SalsaItPfcgAnalyzeRequest) -> JSONResponse:
    role_name = _validate_pfcg_role_name_or_400(payload.role_name)
    system = _validate_pfcg_system_or_400(payload.system)

    try:
        job = create_job("pfcg_role_users_analysis", {"role_name": role_name, "system": system})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store(
        {
            "job_id": job["id"],
            "state": job["state"],
            "role_name": role_name,
        }
    )


@app.get("/api/salsa-it-agent/pfcg/users/analyze/{job_id}")
def api_salsa_it_pfcg_users_analyze_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "pfcg_role_users_analysis":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à análise de utilizadores PFCG.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state == "failed":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    if state != "succeeded":
        return _json_no_store({"state": state, "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    if not status_raw:
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    try:
        result = json.loads(status_raw)
    except Exception:
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    safe_result = _safe_pfcg_sub_result(
        result,
        items_key="users",
        item_fields=("username", "valid_from", "valid_to", "assignment_status"),
    )
    return _json_no_store({"state": "succeeded", "result": safe_result})


@app.post("/api/salsa-it-agent/pfcg/transaction/roles")
def api_salsa_it_pfcg_transaction_roles(payload: SalsaItPfcgTransactionRolesRequest) -> JSONResponse:
    tcode = str(payload.tcode or "").strip().upper()
    if not tcode or len(tcode) > 40:
        raise HTTPException(status_code=400, detail="Indique um código de transação válido.")
    system = _validate_pfcg_system_or_400(payload.system)

    try:
        job = create_job("pfcg_transaction_roles", {"tcode": tcode, "system": system})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({"job_id": job["id"], "state": job["state"], "tcode": tcode})


@app.get("/api/salsa-it-agent/pfcg/transaction/roles/{job_id}")
def api_salsa_it_pfcg_transaction_roles_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "pfcg_transaction_roles":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à análise de transação PFCG.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})
    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None
    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    raw_roles = result.get("roles") if isinstance(result.get("roles"), list) else []
    safe_result = {
        "ok": bool(result.get("ok")),
        "status": str(result.get("status") or ""),
        "tcode": str(result.get("tcode") or ""),
        "tcode_description": result.get("tcode_description"),
        "count": result.get("count"),
        "system": result.get("system"),
        "client": result.get("client"),
        "roles": [
            {
                "role": str(item.get("role") or ""),
                "description": item.get("description"),
                "composite_parents": item.get("composite_parents") or [],
            }
            for item in raw_roles
            if isinstance(item, dict)
        ],
    }
    if not safe_result["ok"]:
        safe_result["error_type"] = result.get("error_type")
        safe_result["message"] = result.get("message")
    if result.get("warning"):
        safe_result["warning"] = result.get("warning")

    return _json_no_store({"state": "succeeded", "result": safe_result})


@app.post("/api/salsa-it-agent/pfcg/object/roles")
def api_salsa_it_pfcg_object_roles(payload: SalsaItPfcgObjectRolesRequest) -> JSONResponse:
    auth_object = str(payload.auth_object or "").strip().upper()
    if not auth_object or len(auth_object) > 40:
        raise HTTPException(status_code=400, detail="Indique um objeto de autorização válido.")
    system = _validate_pfcg_system_or_400(payload.system)

    try:
        job = create_job("pfcg_object_roles", {"auth_object": auth_object, "system": system})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({"job_id": job["id"], "state": job["state"], "auth_object": auth_object})


@app.get("/api/salsa-it-agent/pfcg/object/roles/{job_id}")
def api_salsa_it_pfcg_object_roles_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "pfcg_object_roles":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à análise de objeto de autorização PFCG.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})
    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None
    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    raw_roles = result.get("roles") if isinstance(result.get("roles"), list) else []
    safe_result = {
        "ok": bool(result.get("ok")),
        "status": str(result.get("status") or ""),
        "auth_object": str(result.get("auth_object") or ""),
        "auth_object_text": result.get("auth_object_text"),
        "count": result.get("count"),
        "system": result.get("system"),
        "client": result.get("client"),
        "roles": [
            {
                "role": str(item.get("role") or ""),
                "description": item.get("description"),
                "composite_parents": item.get("composite_parents") or [],
            }
            for item in raw_roles
            if isinstance(item, dict)
        ],
    }
    if not safe_result["ok"]:
        safe_result["error_type"] = result.get("error_type")
        safe_result["message"] = result.get("message")
    if result.get("warning"):
        safe_result["warning"] = result.get("warning")

    return _json_no_store({"state": "succeeded", "result": safe_result})


@app.post("/api/salsa-it-agent/pfcg/user/roles")
def api_salsa_it_pfcg_user_roles(payload: SalsaItPfcgUserRolesRequest) -> JSONResponse:
    username = str(payload.username or "").strip().upper()
    if not username or len(username) > 12:
        raise HTTPException(status_code=400, detail="Indique um utilizador SAP válido.")
    system = _validate_pfcg_system_or_400(payload.system)

    try:
        job = create_job("pfcg_user_roles", {"username": username, "system": system})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({"job_id": job["id"], "state": job["state"], "username": username})


@app.get("/api/salsa-it-agent/pfcg/user/roles/{job_id}")
def api_salsa_it_pfcg_user_roles_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "pfcg_user_roles":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à análise de utilizador PFCG.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})
    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None
    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    raw_roles = result.get("roles") if isinstance(result.get("roles"), list) else []
    safe_result = {
        "ok": bool(result.get("ok")),
        "status": str(result.get("status") or ""),
        "username": str(result.get("username") or ""),
        "count": result.get("count"),
        "system": result.get("system"),
        "client": result.get("client"),
        "roles": [
            {
                "role": str(item.get("role") or ""),
                "description": item.get("description"),
                "valid_from": item.get("valid_from"),
                "valid_to": item.get("valid_to"),
                "assignment_status": item.get("assignment_status"),
            }
            for item in raw_roles
            if isinstance(item, dict)
        ],
    }
    if not safe_result["ok"]:
        safe_result["error_type"] = result.get("error_type")
        safe_result["message"] = result.get("message")
    if result.get("warning"):
        safe_result["warning"] = result.get("warning")

    return _json_no_store({"state": "succeeded", "result": safe_result})


@app.post("/api/salsa-it-agent/user/data")
def api_salsa_it_user_data(payload: SalsaItUserDataRequest) -> JSONResponse:
    username = str(payload.username or "").strip().upper()
    if not username or len(username) > 12:
        raise HTTPException(status_code=400, detail="Indique um utilizador SAP válido.")
    kind = str(payload.kind or "").strip().lower()
    if kind not in {"master", "personal"}:
        raise HTTPException(status_code=400, detail="Tipo de análise inválido (use master ou personal).")
    system = _validate_pfcg_system_or_400(payload.system)

    try:
        job = create_job("user_data", {"username": username, "kind": kind, "system": system})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({"job_id": job["id"], "state": job["state"], "username": username, "kind": kind})


@app.get("/api/salsa-it-agent/user/data/{job_id}")
def api_salsa_it_user_data_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "user_data":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à análise de utilizador.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})
    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None
    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    raw_fields = result.get("fields") if isinstance(result.get("fields"), list) else []
    safe_result = {
        "ok": bool(result.get("ok")),
        "status": str(result.get("status") or ""),
        "username": str(result.get("username") or ""),
        "kind": str(result.get("kind") or ""),
        "system": result.get("system"),
        "client": result.get("client"),
        "fields": [
            {"label": str(f.get("label") or ""), "value": str(f.get("value") or "")}
            for f in raw_fields
            if isinstance(f, dict)
        ],
    }
    if not safe_result["ok"]:
        safe_result["error_type"] = result.get("error_type")
        safe_result["message"] = result.get("message")
    if result.get("warning"):
        safe_result["warning"] = result.get("warning")

    return _json_no_store({"state": "succeeded", "result": safe_result})


@app.post("/api/salsa-it-agent/user/search")
def api_salsa_it_user_search(payload: SalsaItUserSearchRequest) -> JSONResponse:
    query = str(payload.query or "").strip()
    search_type = str(payload.search_type or "name").strip().lower()
    if search_type not in ("name", "email", "username"):
        search_type = "name"
    if search_type == "email":
        if len(query) < 3 or "@" not in query:
            raise HTTPException(status_code=400, detail="Indique um email válido para pesquisar (mínimo 3 caracteres, incluindo '@').")
    elif search_type == "username":
        if not query:
            raise HTTPException(status_code=400, detail="Indique o utilizador SAP a pesquisar.")
    else:
        if len(query) < 2:
            raise HTTPException(status_code=400, detail="Indique pelo menos 2 caracteres do nome a pesquisar.")
    system = _validate_pfcg_system_or_400(payload.system)

    try:
        job = create_job("user_search", {"query": query, "search_type": search_type, "system": system})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({"job_id": job["id"], "state": job["state"], "query": query, "search_type": search_type})


@app.get("/api/salsa-it-agent/user/search/{job_id}")
def api_salsa_it_user_search_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "user_search":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à pesquisa de utilizador.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})
    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None
    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    raw_users = result.get("users") if isinstance(result.get("users"), list) else []
    safe_result = {
        "ok": bool(result.get("ok")),
        "status": str(result.get("status") or ""),
        "query": str(result.get("query") or ""),
        "search_type": str(result.get("search_type") or "name"),
        "count": result.get("count"),
        "system": result.get("system"),
        "client": result.get("client"),
        "users": [
            {
                "username": str(u.get("username") or ""),
                "full_name": str(u.get("full_name") or ""),
                "email": str(u.get("email") or ""),
            }
            for u in raw_users
            if isinstance(u, dict)
        ],
    }
    if not safe_result["ok"]:
        safe_result["error_type"] = result.get("error_type")
        safe_result["message"] = result.get("message")
    if result.get("warning"):
        safe_result["warning"] = result.get("warning")

    return _json_no_store({"state": "succeeded", "result": safe_result})


def _cua_criar_job(subprocesso: str, payload: SalsaItCuaAdicionarRequest) -> JSONResponse:
    """Cria um job sap_cockpit para um script CUA_*_WEB.py (Excel ou individual)."""
    system = _validate_pfcg_system_or_400(payload.system)
    mode = str(payload.mode or "").strip().lower()
    base = {
        "processo": "Funções PFCG",
        "subprocesso": subprocesso,
        "ambiente": system,
        "environment": system,
    }

    if mode == "excel":
        selection_id = str(payload.selection_id or "").strip()
        selection = PFCG_EXCEL_SELECTIONS.get(selection_id)
        if not selection or not selection.get("excel_path"):
            raise HTTPException(status_code=404, detail="Seleção de Excel não encontrada ou expirada.")
        base["caminho_ficheiro"] = selection["excel_path"]
    elif mode == "individual":
        username = str(payload.username or "").strip().upper()
        agr_name = str(payload.agr_name or "").strip().upper()
        subsystem = str(payload.subsystem or "").strip().upper()
        if not (username and agr_name and subsystem):
            raise HTTPException(status_code=400, detail="Modo individual: indique utilizador, função (AGR_NAME) e subsistema.")
        base.update({"utilizador": username, "agr_name": agr_name, "subsystem": subsystem})
    else:
        raise HTTPException(status_code=400, detail="mode inválido (use 'excel' ou 'individual').")

    try:
        job = create_job("sap_cockpit", base)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({"job_id": job["id"], "state": job["state"], "mode": mode, "system": system})


@app.post("/api/salsa-it-agent/cua/adicionar")
def api_salsa_it_cua_adicionar(payload: SalsaItCuaAdicionarRequest) -> JSONResponse:
    return _cua_criar_job("CUA_ADICIONAR_WEB.py", payload)


@app.post("/api/salsa-it-agent/cua/remover")
def api_salsa_it_cua_remover(payload: SalsaItCuaAdicionarRequest) -> JSONResponse:
    return _cua_criar_job("CUA_REMOVE_WEB.py", payload)


def _obyc_criar_job(payload: dict[str, Any] | None = None) -> JSONResponse:
    """Cria um job sap_cockpit para abrir a transação OBYC no sistema escolhido."""
    payload = payload or {}
    system = _validate_pfcg_system_or_400(str(payload.get("system") or "DEV"))

    try:
        job = create_job(
            "open_transaction",
            {
                "processo": "Configurações",
                "subprocesso": "OBYC.py",
                "ambiente": system,
                "environment": system,
                "transacao": "OBYC",
            },
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({"job_id": job["id"], "state": job["state"], "system": system})


@app.post("/api/salsa-it-agent/configuracoes/obyc")
def api_salsa_it_configuracoes_obyc(payload: dict[str, Any] | None = None) -> JSONResponse:
    return _obyc_criar_job(payload)


def _obyc_analisar_criar_job(payload: dict[str, Any] | None = None) -> JSONResponse:
    """Cria um job read-only para consultar tabelas OBYC via RFC_READ_TABLE."""
    payload = payload or {}
    system = _validate_pfcg_system_or_400(str(payload.get("system") or "DEV"))
    table = str(payload.get("table") or "T030").strip().upper()
    filters = payload.get("filters") or []
    if not table:
        raise HTTPException(status_code=400, detail="Informe a tabela OBYC a consultar.")
    if not isinstance(filters, list):
        raise HTTPException(status_code=400, detail="Os filtros devem ser enviados como lista.")

    try:
        job = create_job(
            "obyc_rfc_read_table",
            {
                "environment": system,
                "table": table,
                "filters": filters,
            },
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({"job_id": job["id"], "state": job["state"], "system": system, "table": table})


@app.post("/api/salsa-it-agent/configuracoes/obyc/analisar")
def api_salsa_it_configuracoes_obyc_analisar(payload: dict[str, Any] | None = None) -> JSONResponse:
    return _obyc_analisar_criar_job(payload)


@app.post("/api/salsa-it-agent/configuracoes/zterm/interval")
def api_salsa_it_configuracoes_zterm_interval(payload: dict[str, Any] | None = None) -> JSONResponse:
    payload = payload or {}
    system = _validate_pfcg_system_or_400(str(payload.get("system") or "DEV"))
    prefix = str(payload.get("prefix") or "Z").strip().upper()
    try:
        job = create_job(
            "zterm_interval_analysis",
            {
                "environment": system,
                "prefix": prefix,
            },
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({"job_id": job["id"], "state": job["state"], "system": system, "prefix": prefix})


@app.post("/api/salsa-it-agent/configuracoes/zterm/copy")
def api_salsa_it_configuracoes_zterm_copy(payload: dict[str, Any] | None = None) -> JSONResponse:
    payload = payload or {}
    system = _validate_pfcg_system_or_400(str(payload.get("system") or "DEV"))
    zterm_source = str(payload.get("zterm_source") or "").strip().upper()
    zterm_target = str(payload.get("zterm_target") or "").strip().upper()
    zterm_name = str(payload.get("zterm_name") or "").strip()
    request_number = str(payload.get("request_number") or "").strip().upper() or None

    if not zterm_source or not zterm_target or not zterm_name:
        raise HTTPException(status_code=400, detail="Informe zterm_source, zterm_target e zterm_name.")

    try:
        job = create_job(
            "zterm_copy_gui",
            {
                "system": system,
                "client": "100",
                "zterm_source": zterm_source,
                "zterm_target": zterm_target,
                "zterm_name": zterm_name,
                "request_number": request_number,
            },
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "system": system,
        "zterm_source": zterm_source,
        "zterm_target": zterm_target,
    })



@app.post("/api/salsa-it-agent/configuracoes/obyc/excel/preview")
def api_salsa_it_configuracoes_obyc_excel_preview() -> JSONResponse:
    try:
        job = create_job("obyc_excel_preview", {})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Erro ao criar job de pré-visualização do Excel OBYC: {str(exc)}")

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
    })


@app.get("/api/salsa-it-agent/configuracoes/obyc/excel/preview/{job_id}")
def api_salsa_it_configuracoes_obyc_excel_preview_job(job_id: str) -> JSONResponse:
    job = get_job(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Job não encontrado.")

    if job.get("task") != "obyc_excel_preview":
        raise HTTPException(status_code=400, detail="O job não pertence ao fluxo de pré-visualização do Excel OBYC.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        failure_message = str(job.get("status") or "Não foi possível ler o ficheiro Excel OBYC.").strip()
        return _json_no_store({
            "state": "failed",
            "message": failure_message,
        })

    raw_status = job.get("status")
    try:
        result = json.loads(raw_status) if isinstance(raw_status, str) else raw_status
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({
            "state": "failed",
            "message": "Resultado de pré-visualização inválido.",
        })

    safe_result: dict[str, Any] = {
        "ok": bool(result.get("ok")),
        "status": result.get("status"),
        "file_name": result.get("file_name"),
        "sheet_name": result.get("sheet_name"),
        "headers": result.get("headers") or [],
        "rows": result.get("rows") or [],
        "all_rows": result.get("all_rows") or [],
        "validation_headers": result.get("validation_headers") or [],
        "validation_row_count": result.get("validation_row_count"),
        "row_count": result.get("row_count"),
        "preview_count": result.get("preview_count"),
        "message": result.get("message"),
    }
    return _json_no_store({
        "state": "succeeded",
        "result": safe_result,
    })


@app.post("/api/salsa-it-agent/configuracoes/obyc/excel/validate")
def api_salsa_it_configuracoes_obyc_excel_validate(payload: dict[str, Any] | None = None) -> JSONResponse:
    payload = payload or {}
    preview_job_id = str(payload.get("preview_job_id") or "").strip()
    system = _validate_pfcg_system_or_400(str(payload.get("system") or "DEV"))
    table = str(payload.get("table") or "T030").strip().upper() or "T030"
    preview_data = payload.get("preview_data")
    if not preview_job_id and not isinstance(preview_data, dict):
        raise HTTPException(status_code=400, detail="Informe o job de pré-visualização do Excel OBYC.")

    try:
        job = create_job(
            "obyc_excel_validate",
            {
                "preview_job_id": preview_job_id,
                "preview_data": preview_data if isinstance(preview_data, dict) else {},
                "system": system,
                "table": table,
            },
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Erro ao criar job de validação do Excel OBYC: {str(exc)}")

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "preview_job_id": preview_job_id,
        "has_preview_data": isinstance(preview_data, dict),
        "system": system,
        "table": table,
    })


@app.get("/api/salsa-it-agent/configuracoes/obyc/excel/validate/{job_id}")
def api_salsa_it_configuracoes_obyc_excel_validate_job(job_id: str) -> JSONResponse:
    job = get_job(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Job não encontrado.")

    if job.get("task") != "obyc_excel_validate":
        raise HTTPException(status_code=400, detail="O job não pertence ao fluxo de validação do Excel OBYC.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        failure_message = str(job.get("status") or "Não foi possível validar o ficheiro Excel OBYC.").strip()
        return _json_no_store({
            "state": "failed",
            "message": failure_message,
        })

    raw_status = job.get("status")
    try:
        result = json.loads(raw_status) if isinstance(raw_status, str) else raw_status
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({
            "state": "failed",
            "message": "Resultado de validação inválido.",
        })

    safe_result: dict[str, Any] = {
        "ok": bool(result.get("ok")),
        "status": result.get("status"),
        "system": result.get("system"),
        "table": result.get("table"),
        "file_name": result.get("file_name"),
        "sheet_name": result.get("sheet_name"),
        "headers": result.get("headers") or [],
        "total_rows": result.get("total_rows"),
        "validated_rows": result.get("validated_rows"),
        "matched_rows": result.get("matched_rows"),
        "optional_rows": result.get("optional_rows"),
        "missing_rows": result.get("missing_rows"),
        "mismatched_rows": result.get("mismatched_rows"),
        "skipped_rows": result.get("skipped_rows"),
        "issues": result.get("issues") or [],
        "message": result.get("message"),
    }
    return _json_no_store({
        "state": "succeeded",
        "result": safe_result,
    })


@app.post("/api/salsa-it-agent/pfcg/create/select-excel")
def api_salsa_it_pfcg_create_select_excel() -> JSONResponse:
    try:
        job = create_job("select_excel_file", {})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Erro ao criar job de seleção de Excel: {str(exc)}")

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
    })


@app.get("/api/salsa-it-agent/pfcg/create/select-excel/{job_id}")
def api_salsa_it_pfcg_create_select_excel_job(job_id: str) -> JSONResponse:
    job = get_job(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Job não encontrado.")

    if job.get("task") != "select_excel_file":
        raise HTTPException(status_code=400, detail="O job não pertence ao fluxo de seleção de Excel.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        failure_message = str(job.get("status") or "Não foi possível selecionar o ficheiro Excel.").strip()
        return _json_no_store({
            "state": "failed",
            "message": failure_message,
        })

    selected_path = str(job.get("status") or "").strip()
    if not selected_path:
        return _json_no_store({
            "state": "failed",
            "message": "Seleção de ficheiro Excel cancelada ou vazia.",
        })

    selection_id = job_id
    PFCG_EXCEL_SELECTIONS[selection_id] = {
        "excel_path": selected_path,
        "file_name": Path(selected_path).name,
    }
    return _json_no_store({
        "state": "succeeded",
        "selection_id": selection_id,
        "file_name": Path(selected_path).name,
    })


@app.post("/api/salsa-it-agent/pfcg/create/analyze")
def api_salsa_it_pfcg_create_analyze(payload: SalsaItPfcgCreateAnalyzeRequest) -> JSONResponse:
    role_name = str(payload.role_name or "PFCG_CREATE").strip().upper() or "PFCG_CREATE"
    selection_id = str(payload.selection_id or "").strip()
    if not selection_id:
        raise HTTPException(status_code=400, detail="Seleção de Excel inválida.")

    selection = PFCG_EXCEL_SELECTIONS.get(selection_id)
    if not selection:
        raise HTTPException(status_code=404, detail="Seleção de Excel não encontrada.")

    excel_path = selection.get("excel_path", "")
    if not excel_path:
        raise HTTPException(status_code=400, detail="Caminho do Excel indisponível.")

    try:
        job = create_job(
            "pfcg_create_excel_analysis",
            {
                "excel_path": excel_path,
                "role_name": role_name,
            },
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Erro ao criar job de análise do Excel: {str(exc)}")

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "role_name": role_name,
        "file_name": selection.get("file_name") or Path(excel_path).name,
    })


@app.get("/api/salsa-it-agent/pfcg/create/analyze/{job_id}")
def api_salsa_it_pfcg_create_analyze_job(job_id: str) -> JSONResponse:
    job = get_job(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Job não encontrado.")

    if job.get("task") != "pfcg_create_excel_analysis":
        raise HTTPException(status_code=400, detail="O job não pertence ao fluxo de preparação do Excel.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        failure_message = str(job.get("status") or "Não foi possível concluir a preparação do Perfil de Autorização.").strip()
        return _json_no_store({
            "state": "failed",
            "message": failure_message,
        })

    raw_status = job.get("status")
    try:
        result = json.loads(raw_status) if isinstance(raw_status, str) else raw_status
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({
            "state": "failed",
            "message": "Resultado de análise inválido.",
        })

    safe_result: dict[str, Any] = {
        "ok": bool(result.get("ok")),
        "status": result.get("status"),
        "role": result.get("role"),
        "description": result.get("description"),
        "language": result.get("language"),
        "system": result.get("system"),
        "client": result.get("client"),
        "sheet": result.get("sheet"),
        "summary": result.get("summary"),
        "warnings": result.get("warnings") or [],
        "errors": result.get("errors") or [],
    }
    if result.get("layout_mode") is not None:
        safe_result["layout_mode"] = result.get("layout_mode")
    if result.get("filled_rows") is not None:
        safe_result["filled_rows"] = result.get("filled_rows")
    if result.get("groups") is not None:
        safe_result["groups"] = result.get("groups")
    if result.get("role_in_excel") is not None:
        safe_result["role_in_excel"] = result.get("role_in_excel")
    return _json_no_store({
        "state": "succeeded",
        "result": safe_result,
    })











# ==============================================================================
# FLUXO CADEIAS DE PESQUISA (OTPM) - AGENTE SALSA IT
# ==============================================================================

@app.post("/api/salsa-it-agent/otpm/upload")
async def api_salsa_it_otpm_upload(file: UploadFile = File(...)) -> JSONResponse:
    """Upload seguro de ficheiro Excel para validação e execução OTPM."""
    if not file.filename:
        raise HTTPException(status_code=400, detail="Ficheiro sem nome.")

    ext = Path(file.filename).suffix.lower()
    if ext not in {".xlsx", ".xlsm"}:
        raise HTTPException(status_code=400, detail="Apenas ficheiros Excel (.xlsx, .xlsm) são suportados.")

    saved_name = _safe_upload_filename(file.filename)
    container_path = UPLOADS_DIR / saved_name
    UPLOADS_DIR.mkdir(parents=True, exist_ok=True)

    try:
        content = await file.read()
        with open(container_path, "wb") as f:
            f.write(content)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Erro ao guardar ficheiro: {exc}")

    # Determinar caminho para o worker Windows
    worker_path = _windows_upload_path(saved_name)
    selection_id = uuid4().hex
    OTPM_EXCEL_SELECTIONS[selection_id] = {
        "excel_path": worker_path,
        "container_path": str(container_path),
        "file_name": file.filename,
    }

    return _json_no_store({
        "ok": True,
        "selection_id": selection_id,
        "file_name": file.filename,
        "excel_path": worker_path,
    })


@app.post("/api/salsa-it-agent/otpm/validate")
def api_salsa_it_otpm_validate(payload: OtpmValidateRequest) -> JSONResponse:
    """Inicia a validação RFC das cadeias de pesquisa do Excel."""
    env = validate_otpm_environment_or_400(payload.environment)

    excel_path = ""
    file_name = ""
    if payload.selection_id:
        selection = OTPM_EXCEL_SELECTIONS.get(payload.selection_id)
        if not selection:
            raise HTTPException(status_code=404, detail="Sessão de upload não encontrada.")
        excel_path = selection["excel_path"]
        file_name = selection["file_name"]
    elif payload.excel_path:
        excel_path = str(payload.excel_path).strip()
        file_name = Path(excel_path).name
    else:
        raise HTTPException(status_code=400, detail="Informe selection_id ou excel_path.")

    try:
        job = create_job("otpm_excel_validate", {"excel_path": excel_path, "environment": env, "file_name": file_name})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Erro ao criar job de validação: {exc}")

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "file_name": file_name,
        "environment": env,
    })


@app.get("/api/salsa-it-agent/otpm/validate/{job_id}")
def api_salsa_it_otpm_validate_job(job_id: str) -> JSONResponse:
    """Consulta o progresso e resultado da validação RFC."""
    job = get_job(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Job não encontrado.")
    if job.get("task") != "otpm_excel_validate":
        raise HTTPException(status_code=400, detail="Job não pertence à validação OTPM.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        failure_msg = str(job.get("status") or safe_otpm_failed_message()).strip()
        return _json_no_store({"state": "failed", "message": failure_msg})

    status_raw = job.get("status")
    try:
        result = json.loads(status_raw) if isinstance(status_raw, str) else status_raw
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": "Resultado inválido recebido do worker."})

    return _json_no_store({"state": "succeeded", "result": result})


class Ob74ValidateRequest(BaseModel):
    environment: str = "DEV"
    excel_path: str


@app.post("/api/salsa-it-agent/ob74/validate")
def api_salsa_it_ob74_validate(payload: Ob74ValidateRequest) -> JSONResponse:
    """Inicia a validação RFC (READ-ONLY) das regras OB74 do Excel contra a tabela TF123."""
    env = (payload.environment or "DEV").strip().upper()
    if env not in {"DEV", "QAD", "PRD"}:
        raise HTTPException(status_code=400, detail=f"Ambiente inválido: {env}")
    excel_path = str(payload.excel_path or "").strip()
    if not excel_path:
        raise HTTPException(status_code=400, detail="Informe excel_path.")
    file_name = Path(excel_path).name
    try:
        job = create_job("ob74_excel_validate", {"excel_path": excel_path, "environment": env, "file_name": file_name})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Erro ao criar job de validação OB74: {exc}")
    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "file_name": file_name,
        "environment": env,
    })


@app.get("/api/salsa-it-agent/ob74/validate/{job_id}")
def api_salsa_it_ob74_validate_job(job_id: str) -> JSONResponse:
    """Consulta o progresso e resultado da validação RFC OB74 (TF123)."""
    job = get_job(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Job não encontrado.")
    if job.get("task") != "ob74_excel_validate":
        raise HTTPException(status_code=400, detail="Job não pertence à validação OB74.")
    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})
    if state != "succeeded":
        failure_msg = str(job.get("status") or "Falha na validação OB74 (TF123).").strip()
        return _json_no_store({"state": "failed", "message": failure_msg})
    status_raw = job.get("status")
    try:
        result = json.loads(status_raw) if isinstance(status_raw, str) else status_raw
    except Exception:
        result = None
    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": "Resultado inválido recebido do worker."})
    return _json_no_store({"state": "succeeded", "result": result})


@app.post("/api/salsa-it-agent/otpm/dry-run")
def api_salsa_it_otpm_dry_run(payload: OtpmDryRunRequest) -> JSONResponse:
    """Executa a simulação (Dry-Run) sem alterações no SAP."""
    env = validate_otpm_environment_or_400(payload.environment)

    excel_path = ""
    file_name = ""
    if payload.selection_id:
        selection = OTPM_EXCEL_SELECTIONS.get(payload.selection_id)
        if not selection:
            raise HTTPException(status_code=404, detail="Sessão de upload não encontrada.")
        excel_path = selection["excel_path"]
        file_name = selection["file_name"]
    elif payload.excel_path:
        excel_path = str(payload.excel_path).strip()
        file_name = Path(excel_path).name
    else:
        raise HTTPException(status_code=400, detail="Informe selection_id ou excel_path.")

    try:
        job = create_job("otpm_dry_run", {"excel_path": excel_path, "environment": env, "file_name": file_name})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Erro ao criar job de dry-run: {exc}")

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "file_name": file_name,
        "environment": env,
    })


@app.get("/api/salsa-it-agent/otpm/dry-run/{job_id}")
def api_salsa_it_otpm_dry_run_job(job_id: str) -> JSONResponse:
    """Consulta o resultado da simulação Dry-Run."""
    job = get_job(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Job não encontrado.")
    if job.get("task") != "otpm_dry_run":
        raise HTTPException(status_code=400, detail="Job não pertence ao dry-run OTPM.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        failure_msg = str(job.get("status") or safe_otpm_failed_message()).strip()
        return _json_no_store({"state": "failed", "message": failure_msg})

    status_raw = job.get("status")
    try:
        result = json.loads(status_raw) if isinstance(status_raw, str) else status_raw
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": "Resultado de dry-run inválido."})

    # Guardar no mapa de dry-runs aprováveis
    if result.get("ok"):
        OTPM_DRY_RUN_PREVIEWS[job_id] = {
            "environment": result.get("environment") or "DEV",
            "excel_path": result.get("excel_path"),
            "file_name": result.get("file_name"),
            "total_actions_needed": result.get("total_actions_needed", 0),
        }

    return _json_no_store({"state": "succeeded", "result": result})


@app.post("/api/salsa-it-agent/otpm/confirm")
def api_salsa_it_otpm_confirm(payload: OtpmConfirmRequest) -> JSONResponse:
    """Submete a criação aprovada via worker Windows (SAP GUI)."""
    dry_run_job_id = str(payload.dry_run_job_id or "").strip()
    preview = OTPM_DRY_RUN_PREVIEWS.get(dry_run_job_id)
    if not preview:
        raise HTTPException(
            status_code=404,
            detail="Simulação Dry-Run não encontrada ou expirada. Execute a simulação antes de confirmar.",
        )

    env = validate_otpm_environment_or_400(preview.get("environment", "DEV"))
    excel_path = preview.get("excel_path")
    if not excel_path:
        raise HTTPException(status_code=400, detail="Caminho do Excel indisponível na simulação.")

    try:
        job = create_job("otpm_execute", {
            "excel_path": excel_path,
            "environment": env,
            "request_number": str(payload.request_number or "").strip(),
            "request_description": str(payload.request_description or "").strip(),
        })
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Erro ao despachar job de criação OTPM: {exc}")

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "file_name": preview.get("file_name"),
        "environment": env,
    })


@app.get("/api/salsa-it-agent/otpm/confirm/{job_id}")
def api_salsa_it_otpm_confirm_job(job_id: str) -> JSONResponse:
    """Consulta o resultado final da execução de criação e atribuição OTPM."""
    job = get_job(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Job não encontrado.")
    if job.get("task") != "otpm_execute":
        raise HTTPException(status_code=400, detail="Job não pertence à execução OTPM.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        failure_msg = str(job.get("status") or safe_otpm_failed_message()).strip()
        return _json_no_store({"state": "failed", "message": failure_msg})

    status_raw = job.get("status")
    try:
        result = json.loads(status_raw) if isinstance(status_raw, str) else status_raw
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": "Resultado de execução inválido."})

    return _json_no_store({"state": "succeeded", "result": result})


@app.post("/api/salsa-it-agent/pfcg/delete/rfc/preview")
def api_salsa_it_pfcg_delete_rfc_preview(payload: SalsaItPfcgDeleteRfcPreviewRequest) -> JSONResponse:
    role_name = _validate_pfcg_role_name_or_400(payload.role_name)
    system = _validate_pfcg_system_or_400(payload.system)

    try:
        job = create_job(
            "pfcg_role_delete_preview",
            {
                "environment": system,
                "role_name": role_name,
                "transport_mode": str(payload.transport_mode or "LOCAL").strip().upper(),
                "request_number": str(payload.request_number or "").strip(),
                "request_description": str(payload.request_description or "").strip(),
            },
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "role_name": role_name,
    })


@app.get("/api/salsa-it-agent/pfcg/delete/rfc/preview/{job_id}")
def api_salsa_it_pfcg_delete_rfc_preview_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "pfcg_role_delete_preview":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à pré-visualização de eliminação PFCG.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    safe_result = _safe_pfcg_rfc_delete_result(result)

    if safe_result.get("ok") and safe_result.get("status") == "PREVIEW_READY":
        transport_preview = result.get("transport") or {}
        PFCG_RFC_DELETE_PREVIEWS[job_id] = {
            "environment": result.get("environment"),
            "role_name": result.get("role"),
            "transport_mode": str(transport_preview.get("transport_mode") or "LOCAL"),
            "request_number": str(transport_preview.get("request_number") or ""),
            "request_description": str(transport_preview.get("request_description") or ""),
        }

    return _json_no_store({"state": "succeeded", "result": safe_result})


@app.post("/api/salsa-it-agent/pfcg/delete/rfc/confirm")
def api_salsa_it_pfcg_delete_rfc_confirm(payload: SalsaItPfcgDeleteRfcConfirmRequest) -> JSONResponse:
    preview_job_id = str(payload.preview_job_id or "").strip()
    if not preview_job_id:
        raise HTTPException(status_code=400, detail="Identificador da pré-visualização em falta.")

    validated = PFCG_RFC_DELETE_PREVIEWS.get(preview_job_id)
    if not validated:
        raise HTTPException(
            status_code=404,
            detail="Pré-visualização não encontrada ou expirada. Repita a preparação antes de confirmar.",
        )

    try:
        job = create_job("pfcg_role_delete_rfc", dict(validated))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "role_name": validated.get("role_name"),
    })


@app.get("/api/salsa-it-agent/pfcg/delete/rfc/confirm/{job_id}")
def api_salsa_it_pfcg_delete_rfc_confirm_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "pfcg_role_delete_rfc":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à confirmação de eliminação PFCG.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    return _json_no_store({"state": "succeeded", "result": _safe_pfcg_rfc_delete_result(result)})


@app.post("/api/salsa-it-agent/pfcg/delete/rfc/bulk/preview")
def api_salsa_it_pfcg_bulk_delete_rfc_preview(payload: SalsaItPfcgBulkDeleteRfcPreviewRequest) -> JSONResponse:
    role_names = [_validate_pfcg_role_name_or_400(name) for name in (payload.role_names or [])]
    if not role_names:
        raise HTTPException(status_code=400, detail="Selecione pelo menos uma função para eliminar.")
    system = _validate_pfcg_system_or_400(payload.system)

    try:
        job = create_job(
            "pfcg_role_bulk_delete_preview",
            {
                "environment": system,
                "role_names": role_names,
                "transport_mode": str(payload.transport_mode or "LOCAL").strip().upper(),
                "request_number": str(payload.request_number or "").strip(),
                "request_description": str(payload.request_description or "").strip(),
            },
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "role_names": role_names,
    })


@app.get("/api/salsa-it-agent/pfcg/delete/rfc/bulk/preview/{job_id}")
def api_salsa_it_pfcg_bulk_delete_rfc_preview_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "pfcg_role_bulk_delete_preview":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à pré-visualização de eliminação em massa PFCG.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    safe_result = _safe_pfcg_rfc_bulk_delete_result(result)

    if safe_result.get("ok") and safe_result.get("status") == "PREVIEW_READY":
        transport_preview = result.get("transport") or {}
        PFCG_RFC_BULK_DELETE_PREVIEWS[job_id] = {
            "environment": result.get("environment"),
            "role_names": result.get("roles") or [],
            "transport_mode": str(transport_preview.get("transport_mode") or "LOCAL"),
            "request_number": str(transport_preview.get("request_number") or ""),
            "request_description": str(transport_preview.get("request_description") or ""),
        }

    return _json_no_store({"state": "succeeded", "result": safe_result})


@app.post("/api/salsa-it-agent/pfcg/delete/rfc/bulk/confirm")
def api_salsa_it_pfcg_bulk_delete_rfc_confirm(payload: SalsaItPfcgBulkDeleteRfcConfirmRequest) -> JSONResponse:
    preview_job_id = str(payload.preview_job_id or "").strip()
    if not preview_job_id:
        raise HTTPException(status_code=400, detail="Identificador da pré-visualização em falta.")

    validated = PFCG_RFC_BULK_DELETE_PREVIEWS.get(preview_job_id)
    if not validated:
        raise HTTPException(
            status_code=404,
            detail="Pré-visualização não encontrada ou expirada. Repita a preparação antes de confirmar.",
        )

    try:
        job = create_job("pfcg_role_bulk_delete_rfc", dict(validated))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "role_names": validated.get("role_names"),
    })


@app.get("/api/salsa-it-agent/pfcg/delete/rfc/bulk/confirm/{job_id}")
def api_salsa_it_pfcg_bulk_delete_rfc_confirm_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "pfcg_role_bulk_delete_rfc":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à confirmação de eliminação em massa PFCG.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    return _json_no_store({"state": "succeeded", "result": _safe_pfcg_rfc_bulk_delete_result(result)})


@app.post("/api/salsa-it-agent/pfcg/create/rfc/preview")
def api_salsa_it_pfcg_create_rfc_preview(payload: SalsaItPfcgCreateRfcPreviewRequest) -> JSONResponse:
    role_name = _validate_pfcg_role_name_or_400(payload.role_name)
    system = _validate_pfcg_system_or_400(payload.system)
    description = str(payload.description or "").strip()
    if not description:
        raise HTTPException(status_code=400, detail="Informe uma descrição para o Perfil de Autorização.")

    try:
        job = create_job(
            "pfcg_role_create_preview",
            {
                "environment": system,
                "role_name": role_name,
                "description": description,
                "tcodes": list(payload.tcodes or []),
                "transport_mode": str(payload.transport_mode or "LOCAL").strip().upper(),
                "request_number": str(payload.request_number or "").strip(),
                "request_description": str(payload.request_description or "").strip(),
            },
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "role_name": role_name,
    })


@app.get("/api/salsa-it-agent/pfcg/create/rfc/preview/{job_id}")
def api_salsa_it_pfcg_create_rfc_preview_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "pfcg_role_create_preview":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à pré-visualização de criação PFCG.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    safe_result = _safe_pfcg_rfc_create_result(result)

    if safe_result.get("ok") and safe_result.get("status") == "PREVIEW_READY":
        transport_preview = result.get("transport") or {}
        PFCG_RFC_CREATE_PREVIEWS[job_id] = {
            "environment": result.get("environment"),
            "role_name": result.get("role"),
            "description": result.get("description"),
            "tcodes": list(result.get("tcodes") or []),
            "transport_mode": str(transport_preview.get("transport_mode") or "LOCAL"),
            "request_number": str(transport_preview.get("request_number") or ""),
            "request_description": str(transport_preview.get("request_description") or ""),
        }

    return _json_no_store({"state": "succeeded", "result": safe_result})


@app.post("/api/salsa-it-agent/pfcg/create/rfc/confirm")
def api_salsa_it_pfcg_create_rfc_confirm(payload: SalsaItPfcgCreateRfcConfirmRequest) -> JSONResponse:
    preview_job_id = str(payload.preview_job_id or "").strip()
    if not preview_job_id:
        raise HTTPException(status_code=400, detail="Identificador da pré-visualização em falta.")

    validated = PFCG_RFC_CREATE_PREVIEWS.get(preview_job_id)
    if not validated:
        raise HTTPException(
            status_code=404,
            detail="Pré-visualização não encontrada ou expirada. Repita a preparação antes de confirmar.",
        )

    try:
        job = create_job("pfcg_role_create_rfc", dict(validated))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "role_name": validated.get("role_name"),
    })


@app.get("/api/salsa-it-agent/pfcg/create/rfc/confirm/{job_id}")
def api_salsa_it_pfcg_create_rfc_confirm_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "pfcg_role_create_rfc":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à criação individual PFCG (RFC).")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    safe_result = _safe_pfcg_rfc_create_result(result)
    return _json_no_store({"state": "succeeded", "result": safe_result})


@app.post("/api/salsa-it-agent/user/create/rfc/preview")
def api_salsa_it_user_create_rfc_preview(payload: SalsaItUserCreateRfcPreviewRequest) -> JSONResponse:
    username = _validate_username_or_400(payload.username)
    system = _validate_user_create_system_or_400(payload.system)
    first_name = str(payload.first_name or "").strip()
    last_name = str(payload.last_name or "").strip()
    if not first_name or not last_name:
        raise HTTPException(status_code=400, detail="Informe o nome e o apelido do utilizador.")

    try:
        job = create_job(
            "user_create_preview",
            {
                "environment": system,
                "username": username,
                "first_name": first_name,
                "last_name": last_name,
                "email": str(payload.email or "").strip(),
                "ustyp": str(payload.ustyp or "A").strip().upper(),
                "group": str(payload.group or "").strip().upper(),
                "valid_from": str(payload.valid_from or "").strip(),
                "valid_to": str(payload.valid_to or "").strip(),
                "password": str(payload.password or ""),
                "roles": list(payload.roles or []),
                "department": str(payload.department or "").strip(),
                "function": str(payload.function or "").strip(),
            },
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "username": username,
    })


@app.get("/api/salsa-it-agent/user/create/rfc/preview/{job_id}")
def api_salsa_it_user_create_rfc_preview_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "user_create_preview":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à pré-visualização de criação de utilizador.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_user_create_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_user_create_failed_message()})

    safe_result = _safe_user_create_result(result)

    if safe_result.get("ok") and safe_result.get("status") == "PREVIEW_READY":
        params = dict(job.get("params") or {})
        USER_CREATE_PREVIEWS[job_id] = {
            "environment": result.get("environment"),
            "username": result.get("username"),
            "first_name": result.get("first_name"),
            "last_name": result.get("last_name"),
            "email": params.get("email", ""),
            "ustyp": result.get("ustyp"),
            "group": params.get("group", ""),
            "valid_from": result.get("valid_from"),
            "valid_to": str(params.get("valid_to") or ""),
            "password": params.get("password", ""),
            "roles": list(result.get("roles") or []),
            "department": result.get("department", ""),
            "function": result.get("function", ""),
        }

    return _json_no_store({"state": "succeeded", "result": safe_result})


@app.post("/api/salsa-it-agent/user/create/rfc/confirm")
def api_salsa_it_user_create_rfc_confirm(payload: SalsaItUserCreateRfcConfirmRequest) -> JSONResponse:
    preview_job_id = str(payload.preview_job_id or "").strip()
    if not preview_job_id:
        raise HTTPException(status_code=400, detail="Identificador da pré-visualização em falta.")

    validated = USER_CREATE_PREVIEWS.get(preview_job_id)
    if not validated:
        raise HTTPException(
            status_code=404,
            detail="Pré-visualização não encontrada ou expirada. Repita a preparação antes de confirmar.",
        )

    try:
        job = create_job("user_create_rfc", dict(validated))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "username": validated.get("username"),
    })


@app.get("/api/salsa-it-agent/user/create/rfc/confirm/{job_id}")
def api_salsa_it_user_create_rfc_confirm_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "user_create_rfc":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à criação de utilizador (RFC).")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_user_create_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_user_create_failed_message()})

    safe_result = _safe_user_create_result(result)
    return _json_no_store({"state": "succeeded", "result": safe_result})


class SalsaTicketCredentialsRequest(BaseModel):
    username: str


@app.post("/api/salsa-it-agent/tickets/{ticket_key}/credentials/resolve")
def api_salsa_it_ticket_credentials_resolve(ticket_key: str, payload: SalsaTicketCredentialsRequest) -> JSONResponse:
    """Publica no Jira as credenciais iniciais e marca o ticket como Resolved (executado pelo worker, onde está o .env)."""
    username = _validate_username_or_400(payload.username)
    clean_key = ticket_key.strip().upper()
    try:
        job = create_job("ticket_credentials_resolve", {"ticket_key": clean_key, "username": username})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc
    return _json_no_store({"job_id": job["id"], "state": job["state"]})


@app.get("/api/salsa-it-agent/tickets/credentials/resolve/{job_id}")
def api_salsa_it_ticket_credentials_resolve_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc
    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "ticket_credentials_resolve":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à publicação de credenciais.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})
    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": "Falha ao publicar as credenciais no Jira."})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None
    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": "Resposta inválida do worker."})
    return _json_no_store({"state": "succeeded", "result": {
        "ok": bool(result.get("ok")),
        "status": str(result.get("status") or ""),
        "message": str(result.get("message") or ""),
    }})


class SalsaClientLogRequest(BaseModel):
    ticket: str = ""
    event: str
    detail: str = ""


def _salsa_log_path() -> Path:
    return Path(os.getenv("SALSA_LOG_DIR", "/data/logs")) / "salsa_create_user.log"


@app.post("/api/salsa-it-agent/client-log")
def api_salsa_it_client_log(payload: SalsaClientLogRequest) -> JSONResponse:
    """Regista no ficheiro salsa_create_user.log as etapas e erros do fluxo de criação (sem passwords)."""
    from datetime import datetime

    line = json.dumps({
        "ts": datetime.now().isoformat(timespec="seconds"),
        "ticket": str(payload.ticket or "")[:20],
        "event": str(payload.event or "")[:60],
        "detail": str(payload.detail or "")[:2000],
    }, ensure_ascii=False)
    try:
        path = _salsa_log_path()
        path.parent.mkdir(parents=True, exist_ok=True)
        # Só o momento atual: um novo início de criação/reset substitui o conteúdo anterior.
        new_flow = str(payload.event or "") in {"create_start", "reset_start", "cadeia_start"}
        with path.open("w" if new_flow else "a", encoding="utf-8") as fh:
            fh.write(line + "\n")
    except OSError as exc:
        print(f"[salsa-log] falha ao gravar log: {exc}", file=sys.stderr)
    return _json_no_store({"status": "ok"})


@app.get("/api/salsa-it-agent/client-log")
def api_salsa_it_client_log_download():
    """Devolve o log de criação de utilizador como ficheiro para transferir."""
    from fastapi.responses import PlainTextResponse

    path = _salsa_log_path()
    if not path.exists():
        return PlainTextResponse("Sem registos ainda.\n", media_type="text/plain; charset=utf-8")
    return PlainTextResponse(
        path.read_text(encoding="utf-8"),
        media_type="text/plain; charset=utf-8",
        headers={"Content-Disposition": 'attachment; filename="salsa_create_user.log"'},
    )


@app.post("/api/salsa-it-agent/user/password/change")
def api_salsa_it_user_password_change(payload: SalsaItUserPasswordChangeRfcRequest) -> JSONResponse:
    username = _validate_username_or_400(payload.username)
    system = _validate_user_create_system_or_400(payload.system)

    try:
        job = create_job("user_change_password_rfc", {"environment": system, "username": username})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "username": username,
    })


@app.get("/api/salsa-it-agent/user/password/change/{job_id}")
def api_salsa_it_user_password_change_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "user_change_password_rfc":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à alteração de password de utilizador.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_user_create_failed_message()})
        return _json_no_store({"state": "failed", "message": _safe_user_password_change_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_user_create_failed_message()})
        return _json_no_store({"state": "failed", "message": _safe_user_password_change_failed_message()})

    safe_result = _safe_user_create_result(result)
    return _json_no_store({"state": "succeeded", "result": safe_result})


@app.post("/api/salsa-it-agent/user/unlock")
def api_salsa_it_user_unlock(payload: SalsaItUserUnlockRfcRequest) -> JSONResponse:
    username = _validate_username_or_400(payload.username)
    system = _validate_user_create_system_or_400(payload.system)

    try:
        job = create_job("user_unlock_rfc", {"environment": system, "username": username})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "username": username,
    })


@app.get("/api/salsa-it-agent/user/unlock/{job_id}")
def api_salsa_it_user_unlock_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "user_unlock_rfc":
        raise HTTPException(status_code=400, detail="O job indicado não pertence ao desbloqueio de utilizador.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_user_create_failed_message()})
        return _json_no_store({"state": "failed", "message": _safe_user_unlock_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_user_create_failed_message()})
        return _json_no_store({"state": "failed", "message": _safe_user_unlock_failed_message()})

    safe_result = _safe_user_create_result(result)
    return _json_no_store({"state": "succeeded", "result": safe_result})


@app.post("/api/salsa-it-agent/user/create/hr-lookup")
def api_salsa_it_user_create_hr_lookup(payload: SalsaItHrLookupRequest) -> JSONResponse:
    # "S5887" (utilizador SAP) é convertido para PERNR 5887; texto é pesquisa por nome.
    raw_pernr = str(payload.pernr or "").strip()
    sap_user_match = re.fullmatch(r"[Ss]([0-9]{1,8})", raw_pernr)
    if sap_user_match:
        raw_pernr = sap_user_match.group(1)
    if raw_pernr or not str(payload.name or "").strip():
        params = {"pernr": _validate_pernr_or_400(raw_pernr)}
    else:
        params = {"name": _validate_hr_name_or_400(payload.name)}
    try:
        job = create_job("hr_lookup", params)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc
    return _json_no_store({"job_id": job["id"], "state": job["state"], "pernr": params.get("pernr")})


@app.get("/api/salsa-it-agent/user/create/hr-lookup/{job_id}")
def api_salsa_it_user_create_hr_lookup_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "hr_lookup":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à consulta de dados de RH.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})
    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_hr_lookup_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None
    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_hr_lookup_failed_message()})

    safe_result = _safe_hr_lookup_result(result)
    return _json_no_store({"state": "succeeded", "result": safe_result})


@app.post("/api/salsa-it-agent/pfcg/composta/preview")
def api_salsa_it_pfcg_composta_preview(payload: SalsaItPfcgCompostaPreviewRequest) -> JSONResponse:
    role_name = _validate_pfcg_role_name_or_400(payload.role_name)
    system = _validate_pfcg_system_or_400(payload.system)
    description = str(payload.description or "").strip()
    if not description:
        raise HTTPException(status_code=400, detail="Informe uma descrição para a Função Composta.")
    if not payload.child_roles:
        raise HTTPException(status_code=400, detail="Informe pelo menos uma função componente (role filha).")

    try:
        job = create_job(
            "pfcg_composta_create_preview",
            {
                "environment": system,
                "role_name": role_name,
                "description": description,
                "child_roles": [str(r).strip().upper() for r in payload.child_roles if str(r).strip()],
                "transport_mode": str(payload.transport_mode or "LOCAL").strip().upper(),
                "request_number": str(payload.request_number or "").strip(),
                "request_description": str(payload.request_description or "").strip(),
            },
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "role_name": role_name,
    })


@app.get("/api/salsa-it-agent/pfcg/composta/preview/{job_id}")
def api_salsa_it_pfcg_composta_preview_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "pfcg_composta_create_preview":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à pré-visualização de Função Composta.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    if result.get("ok") and result.get("status") == "PREVIEW_READY":
        transport_preview = result.get("transport") or {}
        PFCG_COMPOSTA_CREATE_PREVIEWS[job_id] = {
            "environment": result.get("environment") or "DEV",
            "role_name": result.get("role"),
            "description": result.get("description"),
            "child_roles": list(result.get("child_roles") or []),
            "transport_mode": str(transport_preview.get("transport_mode") or "LOCAL"),
            "request_number": str(transport_preview.get("request_number") or ""),
            "request_description": str(transport_preview.get("request_description") or ""),
        }

    return _json_no_store({"state": "succeeded", "result": result})


@app.post("/api/salsa-it-agent/pfcg/composta/confirm")
def api_salsa_it_pfcg_composta_confirm(payload: SalsaItPfcgCompostaConfirmRequest) -> JSONResponse:
    preview_job_id = str(payload.preview_job_id or "").strip()
    if not preview_job_id:
        raise HTTPException(status_code=400, detail="Identificador da pré-visualização em falta.")

    validated = PFCG_COMPOSTA_CREATE_PREVIEWS.get(preview_job_id)
    if not validated:
        raise HTTPException(
            status_code=404,
            detail="Pré-visualização não encontrada ou expirada. Repita a preparação antes de confirmar.",
        )

    try:
        job = create_job("pfcg_composta_create", dict(validated))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({
        "job_id": job["id"],
        "state": job["state"],
        "role_name": validated.get("role_name"),
    })


@app.get("/api/salsa-it-agent/pfcg/composta/confirm/{job_id}")
def api_salsa_it_pfcg_composta_confirm_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "pfcg_composta_create":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à criação de Função Composta.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "succeeded", "result": {"ok": True, "status": "SUCESSO", "message": "Função Composta criada com sucesso em DEV."}})

    return _json_no_store({"state": "succeeded", "result": result})


class SalsaItPfcgTransportSearchRequest(BaseModel):
    system: str = "DEV"


@app.post("/api/salsa-it-agent/pfcg/transport/search")
def api_salsa_it_pfcg_transport_search(payload: SalsaItPfcgTransportSearchRequest | None = None) -> JSONResponse:
    """Pesquisa (read-only via RFC) das Requests de transporte abertas do utilizador RFC.

    O ambiente e o escolhido no menu do Perfil de Autorizacao (default DEV); a
    funcao RFC a chamar e decidida dentro de sap_rfc.pfcg_transport_service.
    """
    system = _validate_pfcg_system_or_400((payload.system if payload else "DEV"))
    try:
        job = create_job("pfcg_transport_search", {"environment": system})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({"job_id": job["id"], "state": job["state"]})


@app.get("/api/salsa-it-agent/pfcg/transport/search/{job_id}")
def api_salsa_it_pfcg_transport_search_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "pfcg_transport_search":
        raise HTTPException(status_code=400, detail="O job indicado não pertence à pesquisa de Requests PFCG.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": _safe_pfcg_failed_message()})

    safe_result = _safe_pfcg_transport_search_result(result)
    return _json_no_store({"state": "succeeded", "result": safe_result})


PROJETO_PERFIL_ACTIONS = frozenset({"execucao", "departamento", "utilizador", "pesquisa", "corrigir", "su53", "atribuir_su53"})


@app.post("/api/salsa-it-agent/projeto-perfil/{action}")
def api_salsa_it_projeto_perfil(action: str, payload: SalsaItProjetoPerfilRequest | None = None) -> JSONResponse:
    action_clean = str(action or "").strip().lower()
    if action_clean not in PROJETO_PERFIL_ACTIONS:
        raise HTTPException(status_code=400, detail=f"Ação do Projeto Perfil inválida: {action}")

    task_name = f"projeto_perfil_{action_clean}"
    p_dict = payload.model_dump() if payload else {}
    p_dict["action"] = action_clean
    p_dict["environment"] = _validate_pfcg_system_or_400(p_dict.get("environment") or "PRD")

    try:
        job = create_job(task_name, p_dict)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    return _json_no_store({"job_id": job["id"], "state": job["state"]})


@app.get("/api/salsa-it-agent/projeto-perfil/{action}/{job_id}")
def api_salsa_it_projeto_perfil_job(action: str, job_id: str) -> JSONResponse:
    action_clean = str(action or "").strip().lower()
    if action_clean not in PROJETO_PERFIL_ACTIONS:
        raise HTTPException(status_code=400, detail=f"Ação do Projeto Perfil inválida: {action}")

    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")

    expected_task = f"projeto_perfil_{action_clean}"
    if job.get("task") != expected_task:
        raise HTTPException(status_code=400, detail=f"O job {job_id} não pertence à tarefa {expected_task}.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})

    if state != "succeeded":
        err_msg = str(job.get("status") or job.get("log") or "Operação do Projeto Perfil falhou.")
        return _json_no_store({"state": "failed", "message": err_msg})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": "Resultado retornado não é um objeto JSON válido."})

    return _json_no_store({"state": "succeeded", "result": result})


class SalsaItConfigSu53Request(BaseModel):
    username: str = "*"
    environment: str = "PRD"


@app.post("/api/salsa-it-agent/config-su53")
def api_salsa_it_config_su53(payload: SalsaItConfigSu53Request | None = None) -> JSONResponse:
    req = payload or SalsaItConfigSu53Request()
    env_clean = str(req.environment or "PRD").strip().upper()
    if env_clean not in ("PRD", "QAD", "DEV"):
        env_clean = "PRD"
    job_params = {
        "username": str(req.username or "*").strip(),
        "environment": env_clean,
    }
    try:
        job = create_job("config_su53_diagnostico", job_params)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc
    return _json_no_store({"job_id": job["id"], "state": job["state"]})


@app.get("/api/salsa-it-agent/config-su53/{job_id}")
def api_salsa_it_config_su53_job(job_id: str) -> JSONResponse:
    try:
        job = get_job(job_id)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc

    if not job:
        raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")
    if job.get("task") != "config_su53_diagnostico":
        raise HTTPException(status_code=400, detail=f"O job {job_id} não pertence a config_su53_diagnostico.")

    state = str(job.get("state") or "pending")
    if state in {"pending", "running"}:
        return _json_no_store({"state": state})
    if state != "succeeded":
        err_msg = str(job.get("status") or job.get("log") or "Diagnóstico SU53 (Configurações) falhou.")
        return _json_no_store({"state": "failed", "message": err_msg})

    status_raw = str(job.get("status") or "").strip()
    try:
        result = json.loads(status_raw) if status_raw else None
    except Exception:
        result = None

    if not isinstance(result, dict):
        return _json_no_store({"state": "failed", "message": "Resultado retornado não é um objeto JSON válido."})
    return _json_no_store({"state": "succeeded", "result": result})


@app.post("/api/sap-agent/chat")
def api_sap_agent_chat(request: SapAgentChatRequest) -> dict[str, Any]:
    """Conversação interativa com o Gemini com base no contexto do ticket e nos sinais SAP extraídos."""
    api_key = os.getenv("GEMINI_API_KEY")
    if not api_key:
        raise HTTPException(
            status_code=400,
            detail="GEMINI_API_KEY não configurada no ficheiro .env. Por favor, adicione a chave e reinicie o cockpit.",
        )

    # 1. Obter detalhes do ticket no JIRA
    ticket_info = fetch_ticket_details(request.ticket_key)
    summary = ticket_info.get("summary") or "Sem sumário"
    description = ticket_info.get("description") or "Sem descrição"
    comments_list = ticket_info.get("comments") or []
    comments_text = "\n".join(comments_list) if comments_list else "Sem comentários"

    # 2. Obter análise do Agente SAP da base de dados
    analysis_job = get_latest_sap_agent_analysis(request.ticket_key)

    signals_str = "Sem sinais identificados."
    evidences_str = "Sem evidências recolhidas."
    probable_cause = "Sem causa provável diagnosticada."
    proposed_solution = "Sem solução proposta."
    tests_str = "Sem testes sugeridos."

    if analysis_job and analysis_job.get("status"):
        try:
            report = json.loads(analysis_job["status"])
            sig = report.get("signal") or {}
            sig_fields = []
            if sig.get("transaction"): sig_fields.append(f"- Transação: {sig['transaction']}")
            if sig.get("program"): sig_fields.append(f"- Programa/Classe: {sig['program']}")
            if sig.get("message_id"): sig_fields.append(f"- Mensagem SAP: {sig['message_id']} {sig.get('message_number') or ''}")
            if sig.get("company_code"): sig_fields.append(f"- Empresa: {sig['company_code']}")
            if sig.get("document_number"): sig_fields.append(f"- Documento: {sig['document_number']}")
            if sig.get("fiscal_year"): sig_fields.append(f"- Exercício: {sig['fiscal_year']}")
            if sig.get("job_name"): sig_fields.append(f"- Job: {sig['job_name']}")
            if sig.get("user"): sig_fields.append(f"- Utilizador: {sig['user']}")
            if sig_fields:
                signals_str = "\n".join(sig_fields)

            evs = report.get("evidences") or []
            ev_list = []
            for e in evs:
                status_icon = "🟢" if e.get("status") == "ok" else ("🟡" if e.get("status") == "warning" else "🔴")
                ev_list.append(f"- {status_icon} {e.get('name')}: {e.get('details')}")
            if ev_list:
                evidences_str = "\n".join(ev_list)

            probable_cause = report.get("probable_cause") or probable_cause
            proposed_solution = report.get("proposed_solution") or proposed_solution

            tests = report.get("tests_to_execute") or []
            if tests:
                tests_str = "\n".join(f"- {t}" for t in tests)
        except Exception as e:
            print(f"[CHAT ERROR] Erro ao decodificar status do job de análise: {e}")

    # 3. Formular prompt do sistema
    system_prompt = f"""Você é o Assistente Especialista em SAP da Evolutive. Você está inserido no cockpit web para ajudar o Clayton a analisar e resolver um erro específico no ticket JIRA {request.ticket_key}.

Abaixo está o contexto do ticket JIRA:
- Chave: {request.ticket_key}
- Sumário: {summary}
- Descrição:
{description}
- Comentários:
{comments_text}

Abaixo estão as evidências recolhidas pelo Agente SAP (no worker Windows local):
- Sinais Identificados:
{signals_str}
- Evidências recolhidas em SAP:
{evidences_str}
- Possível Causa diagnosticada:
{probable_cause}
- Prévia de Solução:
{proposed_solution}
- Testes sugeridos:
{tests_str}

O utilizador Clayton Lopes (consultor SAP) está a conversar contigo para explorar este ticket, sugerir novas soluções ou analisar erros adicionais. Responde de forma profissional, direta e técnica. Dá recomendações de tabelas SAP, transações (SM30, SM37, SE16N, etc.) e à análise funcional e técnica. Responde no mesmo idioma do utilizador (português).

Tens acesso a uma ferramenta especial: `sap_gui_action`. Quando o utilizador pedir para "abrir", "entrar", "pesquisar" ou "analisar" algo no SAP, usa esta ferramenta para executar a ação directamente no SAP GUI da máquina Windows.
Ações disponíveis:
- se16n_query: Pesquisar numa tabela SAP (EKKO, AUFK, BKPF, EKPO, etc.)
- open_transaction: Abrir qualquer transação SAP
- read_sbar: Ler o status bar da sessão SAP actual
"""

    # 3.5 Detetar intenção de consulta SAP na mensagem do utilizador
    sap_data_context = ""
    sap_query_badge = False
    if request.sap_query_enabled:
        try:
            import sys as _sys
            _project_dir = os.getenv("SAP_SCRIPT_PROJECT_DIR", "").strip()
            if _project_dir and _project_dir not in _sys.path:
                _sys.path.insert(0, _project_dir)
            from sap_agent.sap_chat_tools import detect_sap_intent, query_sap_object
            obj_type, obj_number = detect_sap_intent(request.message)
            if obj_type and obj_number:
                sap_result = query_sap_object(
                    obj_type,
                    obj_number,
                    company_code=request.company_code or None,
                )
                if sap_result.data_blocks:
                    header = (
                        f"\n\n**📊 Dados reais lidos do SAP (objeto: {sap_result.object_type} — {sap_result.object_number}):**"
                        if sap_result.is_real_data
                        else f"\n\n**📌 Orientação de consulta SAP (objeto: {sap_result.object_type} — {sap_result.object_number}):**"
                    )
                    sap_data_context = header + "\n" + "\n\n".join(sap_result.data_blocks)
                    sap_query_badge = sap_result.is_real_data
        except Exception as _sap_exc:
            print(f"[CHAT SAP QUERY] Aviso ao tentar consultar SAP: {_sap_exc}")

    # 3.6 Actualizar prompt do sistema com os dados SAP detetados
    if sap_data_context:
        system_prompt += sap_data_context
        system_prompt += "\n\nCom base nos dados reais acima lidos do SAP, responde à mensagem do utilizador de forma técnica e precisa."

    # 4. Formular histórico para a chamada da API do Gemini
    contents = []
    for h in request.history:
        role = h.get("role")
        text = h.get("text")
        if role and text:
            contents.append({
                "role": "user" if role == "user" else "model",
                "parts": [{"text": text}]
            })

    # Adicionar mensagem atual do utilizador
    contents.append({
        "role": "user",
        "parts": [{"text": request.message}]
    })

    # 5. Definir as ferramentas SAP GUI para o Gemini (Function Calling)
    sap_gui_tools = [
        {
            "functionDeclarations": [
                {
                    "name": "sap_gui_action",
                    "description": (
                        "Executa uma ação directamente no SAP GUI aberto na máquina Windows. "
                        "Usa para pesquisar tabelas (SE16N), abrir transações, ler status bar."
                    ),
                    "parameters": {
                        "type": "OBJECT",
                        "properties": {
                            "action": {
                                "type": "STRING",
                                "enum": ["se16n_query", "open_transaction", "read_sbar"],
                                "description": "Ação a executar no SAP GUI."
                            },
                            "table": {
                                "type": "STRING",
                                "description": "Nome da tabela SAP (para se16n_query). Ex: EKKO, AUFK, BKPF."
                            },
                            "filters": {
                                "type": "ARRAY",
                                "items": {
                                    "type": "OBJECT",
                                    "properties": {
                                        "field": {"type": "STRING", "description": "Nome do campo SAP"},
                                        "value": {"type": "STRING", "description": "Valor do filtro"}
                                    }
                                },
                                "description": "Filtros a aplicar na pesquisa. Ex: [{\"field\": \"EBELN\", \"value\": \"4500123456\"}]"
                            },
                            "fields": {
                                "type": "ARRAY",
                                "items": {"type": "STRING"},
                                "description": "Campos a mostrar no resultado. Vazio = todos."
                            },
                            "transaction": {
                                "type": "STRING",
                                "description": "Código da transação SAP (para open_transaction). Ex: SE16N, KO03, ME23N."
                            },
                            "max_rows": {
                                "type": "INTEGER",
                                "description": "Número máximo de linhas a retornar (por defeito: 20)."
                            },
                            "description": {
                                "type": "STRING",
                                "description": "Descrição legível da ação para mostrar no chat."
                            }
                        },
                        "required": ["action"]
                    }
                }
            ]
        }
    ]

    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={api_key}"
    headers = {"Content-Type": "application/json"}
    payload = {
        "contents": contents,
        "systemInstruction": {
            "parts": [{"text": system_prompt}]
        },
        "tools": sap_gui_tools,
    }

    # Retry com backoff exponencial para erros 503/429 (Gemini sobrecarregado)
    MAX_RETRIES = 3
    RETRY_DELAYS = [2, 4, 8]  # segundos
    response = None

    for attempt in range(MAX_RETRIES):
        try:
            response = requests.post(url, headers=headers, json=payload, timeout=45)

            # Se 503 ou 429, tentar novamente após backoff
            if response.status_code in (503, 429) and attempt < MAX_RETRIES - 1:
                import time as _time
                wait = RETRY_DELAYS[attempt]
                print(f"[GEMINI] Erro {response.status_code} na tentativa {attempt + 1}/{MAX_RETRIES}. A aguardar {wait}s...")
                _time.sleep(wait)
                continue

            response.raise_for_status()
            res_data = response.json()

            candidates = res_data.get("candidates", [])
            if not candidates:
                return {"reply": "Não foi possível obter uma resposta válida do assistente."}

            candidate = candidates[0]
            content = candidate.get("content", {})
            parts = content.get("parts", [])

            # Verificar se o Gemini retornou uma function call (SAP GUI action)
            for part in parts:
                fc = part.get("functionCall")
                if fc and fc.get("name") == "sap_gui_action":
                    fc_args = fc.get("args", {})
                    action_desc = fc_args.get("description") or _build_sap_action_description(fc_args)

                    # Criar job no worker Windows para executar a ação SAP GUI
                    try:
                        job = create_job("sap_gui_chat_action", {
                            **fc_args,
                            "ticket_key": request.ticket_key,
                            "sap_key": "S4PCLNT100",
                        })
                        return {
                            "reply": f"⚙️ A executar no SAP GUI: **{action_desc}**\n\nAguarda enquanto o worker Windows acede ao SAP...",
                            "waiting_sap": True,
                            "job_id": job["id"],
                            "sap_action": fc_args,
                        }
                    except Exception as job_exc:
                        return {
                            "reply": f"❌ Não foi possível criar job SAP: {job_exc}\n\nAcesso manual: {action_desc}"
                        }

            # Resposta de texto normal
            if parts:
                reply = parts[0].get("text", "")
                return {"reply": reply}

            return {"reply": "Não foi possível obter uma resposta válida do assistente."}

        except Exception as e:
            if attempt < MAX_RETRIES - 1 and response is not None and response.status_code in (503, 429):
                continue
            detail_msg = str(e)
            if response is not None:
                try:
                    detail_msg = f"{response.status_code} - {response.text}"
                except Exception:
                    pass
            raise HTTPException(
                status_code=500,
                detail=f"Erro ao comunicar com a API do Gemini: {detail_msg}"
            )

    # Esgotadas as tentativas
    detail_msg = ""
    if response is not None:
        try:
            detail_msg = f"{response.status_code} - {response.text}"
        except Exception:
            pass
    raise HTTPException(
        status_code=503,
        detail=f"A API do Gemini está temporariamente indisponível (503). Por favor, tente novamente em alguns segundos. Detalhes: {detail_msg}"
    )


def _build_sap_action_description(fc_args: dict) -> str:
    """Gera descrição legível para uma sap_gui_action."""
    action = fc_args.get("action", "")
    if action == "se16n_query":
        table = fc_args.get("table", "")
        filters = fc_args.get("filters") or []
        filter_str = ", ".join(f"{f.get('field')}={f.get('value')}" for f in filters if f.get("field"))
        return f"SE16N → Tabela {table}" + (f" | Filtros: {filter_str}" if filter_str else "")
    elif action == "open_transaction":
        return f"Abrir transação {fc_args.get('transaction', '')}"
    elif action == "read_sbar":
        return "Ler status bar SAP"
    return str(fc_args)


@app.get("/api/sap-agent/chat-job/{job_id}")
def api_sap_agent_chat_job(job_id: str) -> dict[str, Any]:
    """Polling endpoint: retorna o estado e resultado de um job SAP GUI iniciado pelo chat."""
    try:
        job = get_job(job_id)
        if not job:
            raise HTTPException(status_code=404, detail=f"Job {job_id} não encontrado.")

        state = job.get("state", "pending")
        status_raw = job.get("status") or ""

        # Tentar desserializar o resultado JSON do worker
        sap_result = None
        result_text = ""
        rows: list = []
        if state == "succeeded" and status_raw:
            try:
                sap_result = json.loads(status_raw)
                result_text = sap_result.get("result_text", "")
                rows = sap_result.get("rows", [])
            except Exception:
                result_text = status_raw

        return {
            "job_id": job_id,
            "state": state,
            "result_text": result_text,
            "rows": rows,
            "error": sap_result.get("error") if sap_result else None,
            "success": sap_result.get("success", False) if sap_result else False,
        }
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/api/sap-agent/sap-query")
def api_sap_agent_sap_query(req: SapQueryRequest) -> dict[str, Any]:
    """Consulta direta ao SAP via RFC. Usa as credenciais do .env.
    Retorna os dados brutos do SAP para debug ou uso direto no frontend."""
    try:
        import sys as _sys
        _project_dir = os.getenv("SAP_SCRIPT_PROJECT_DIR", "").strip()
        if _project_dir and _project_dir not in _sys.path:
            _sys.path.insert(0, _project_dir)
        from sap_agent.sap_chat_tools import query_sap_object
        result = query_sap_object(
            req.object_type,
            req.object_number,
            company_code=req.company_code or None,
        )
        return {
            "object_type": result.object_type,
            "object_number": result.object_number,
            "is_real_data": result.is_real_data,
            "data_blocks": result.data_blocks,
            "error": result.error,
        }
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))

@app.get("/api/environments")
def api_environments() -> dict[str, Any]:
    return {
        "environments": get_available_environments()
    }

@app.get("/api/worker/status")
def api_worker_status() -> dict[str, Any]:
    global last_worker_ping
    now = time.time()

    try:
        control = get_worker_control(CONTROLLED_WORKER_NAME)
        if _worker_timestamp_is_recent(control.get("worker_last_seen"), now):
            return {"status": "online"}
    except Exception:
        pass

    # 1. Comunicação HTTP recente com a API (< 15s)
    if (now - last_worker_ping) < 15.0:
        return {"status": "online"}

    # 2. Heartbeat em ficheiro atualizado recentemente (< 15s)
    try:
        if WORKER_HEARTBEAT_PATH.exists():
            content = WORKER_HEARTBEAT_PATH.read_text(encoding="utf-8").strip()
            if content and (now - float(content)) < 15.0:
                return {"status": "online"}
    except Exception:
        pass

    return {"status": "offline"}


def _worker_timestamp_is_recent(value: str | None, now: float | None = None) -> bool:
    if not value:
        return False
    try:
        parsed = datetime.fromisoformat(value)
        if parsed.tzinfo is None:
            parsed = parsed.replace(tzinfo=timezone.utc)
        current = datetime.fromtimestamp(now, tz=timezone.utc) if now is not None else datetime.now(timezone.utc)
        return (current - parsed).total_seconds() < 15.0
    except (TypeError, ValueError, OSError):
        return False


def _worker_has_active_job(worker_name: str) -> bool:
    with get_connection() as conn:
        return conn.execute(
            "SELECT 1 FROM jobs WHERE state = 'running' AND worker_name = ? LIMIT 1",
            (worker_name,),
        ).fetchone() is not None


def _validate_worker_control_origin(request: Request) -> None:
    if request.headers.get("sec-fetch-site", "").lower() == "cross-site":
        raise HTTPException(status_code=403, detail="Pedido cross-site recusado.")
    origin = request.headers.get("origin", "").strip()
    if not origin:
        return
    origin_host = urlsplit(origin).netloc.lower()
    request_host = request.headers.get("host", "").lower()
    if not origin_host or origin_host != request_host:
        raise HTTPException(status_code=403, detail="Origem do pedido inválida.")


def _safe_worker_control_message(message: str) -> str:
    safe = re.sub(r"\s+", " ", str(message or "")).strip()[:300]
    if WORKER_TOKEN:
        safe = safe.replace(WORKER_TOKEN, "[redacted]")
    return safe


def _public_worker_control_state() -> dict[str, Any]:
    control = get_worker_control(CONTROLLED_WORKER_NAME)
    return {
        **control,
        "controller_online": _worker_timestamp_is_recent(control.get("controller_last_seen")),
        "worker_online": _worker_timestamp_is_recent(control.get("worker_last_seen")),
        "active_job": _worker_has_active_job(CONTROLLED_WORKER_NAME),
    }


@app.get("/api/worker/control/status")
def api_worker_control_status() -> dict[str, Any]:
    return _public_worker_control_state()


@app.post("/api/worker/control/commands")
def api_worker_control_command(
    payload: WorkerControlCommandRequest,
    request: Request,
) -> dict[str, Any]:
    _validate_worker_control_origin(request)
    try:
        return create_worker_command(CONTROLLED_WORKER_NAME, payload.action)
    except ValueError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except RuntimeError as exc:
        raise HTTPException(status_code=409, detail=str(exc)) from exc


@app.post("/api/worker/control/commands/{command_id}/cancel")
def api_worker_control_cancel(command_id: int, request: Request) -> dict[str, Any]:
    _validate_worker_control_origin(request)
    try:
        return cancel_worker_command(CONTROLLED_WORKER_NAME, command_id)
    except RuntimeError as exc:
        raise HTTPException(status_code=409, detail=str(exc)) from exc


@app.get("/api/worker/controller/command")
def api_worker_controller_command(x_worker_token: str = Header(default="")) -> dict[str, Any]:
    validate_worker_token(x_worker_token)
    get_worker_poll_control(CONTROLLED_WORKER_NAME)
    control = get_worker_control(CONTROLLED_WORKER_NAME)
    command = control if control["command_state"] == "pending_controller" else None
    return {"command": command}


@app.post("/api/worker/controller/heartbeat")
def api_worker_controller_heartbeat(
    payload: WorkerControllerHeartbeatRequest,
    x_worker_token: str = Header(default=""),
) -> dict[str, Any]:
    validate_worker_token(x_worker_token)
    try:
        record_controller_heartbeat(
            CONTROLLED_WORKER_NAME,
            payload.controller_name,
            payload.worker_pid,
            payload.worker_running,
        )
        return _public_worker_control_state()
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/worker/controller/commands/{command_id}/claim")
def api_worker_controller_claim(
    command_id: int,
    x_worker_token: str = Header(default=""),
) -> dict[str, Any]:
    validate_worker_token(x_worker_token)
    try:
        return claim_worker_command(CONTROLLED_WORKER_NAME, command_id)
    except RuntimeError as exc:
        raise HTTPException(status_code=409, detail=str(exc)) from exc


@app.post("/api/worker/controller/commands/{command_id}/result")
def api_worker_controller_result(
    command_id: int,
    payload: WorkerControllerResultRequest,
    x_worker_token: str = Header(default=""),
) -> dict[str, Any]:
    validate_worker_token(x_worker_token)
    try:
        return complete_worker_command(
            CONTROLLED_WORKER_NAME,
            command_id,
            payload.outcome,
            _safe_worker_control_message(payload.message),
        )
    except (ValueError, RuntimeError) as exc:
        status_code = 422 if isinstance(exc, ValueError) else 409
        raise HTTPException(status_code=status_code, detail=str(exc)) from exc


@app.get("/api/processes")
def api_processes() -> dict[str, Any]:
    return {
        "processes": get_available_processes()
    }


@app.get("/api/subprocesses")
def api_subprocesses(processo: str = "") -> dict[str, Any]:
    return {
        "processo": processo,
        "subprocesses": get_available_subprocesses(processo)
    }



@app.post("/api/upload-file")
async def api_upload_file(file: UploadFile = File(...)) -> dict[str, Any]:
    """
    Recebe ficheiro selecionado diretamente no browser.

    O ficheiro é guardado numa pasta montada no Windows:
      host:   C:\\workspace\\sap-script\\sap_script_uploads
      docker: /uploads

    A resposta devolve windows_path, que é o caminho usado pelo worker SAP.
    """
    UPLOADS_DIR.mkdir(parents=True, exist_ok=True)

    saved_name = _safe_upload_filename(file.filename or "ficheiro")
    target_path = UPLOADS_DIR / saved_name

    content = await file.read()

    if not content:
        raise HTTPException(status_code=400, detail="Ficheiro vazio ou inválido.")

    target_path.write_bytes(content)

    # Clean excel file leading spaces right after upload!
    if saved_name.lower().endswith(".xlsx"):
        try:
            clean_excel_leading_spaces(str(target_path))
        except Exception as exc:
            print(f"[UPLOAD] Erro ao limpar espaços do excel: {exc}")

    return {
        "filename": file.filename,
        "saved_name": saved_name,
        "container_path": str(target_path),
        "windows_path": _windows_upload_path(saved_name),
        "size": len(content),
    }

_KNOWN_JOB_FORM_FIELDS = {
    "task", "ambiente", "processo", "subprocesso",
    "request_option", "request_number", "request_desc",
    "request_type", "caminho_ficheiro", "transacao",
    "nome_pasta",
}

@app.post("/jobs")
async def create_job_from_form(request: Request) -> dict[str, Any]:
    form = await request.form()
    task = str(form.get("task") or "").strip()
    ambiente = str(form.get("ambiente") or "").strip().upper()
    processo = str(form.get("processo") or "").strip()
    subprocesso = str(form.get("subprocesso") or "").strip()
    request_option = str(form.get("request_option") or "4").strip() or "4"
    request_number = str(form.get("request_number") or "").strip().upper()
    request_desc = str(form.get("request_desc") or "").strip()
    request_type = str(form.get("request_type") or "1").strip() or "1"
    caminho_ficheiro = str(form.get("caminho_ficheiro") or "").strip()
    transacao = str(form.get("transacao") or "").strip()
    nome_pasta = str(form.get("nome_pasta") or "").strip()

    params = {
        "ambiente": ambiente,
        "processo": processo,
        "subprocesso": subprocesso,
        "request_option": request_option,
        "request_number": request_number,
        "request_desc": request_desc,
        "request_type": request_type,
        "caminho_ficheiro": caminho_ficheiro,
        "transacao": transacao,
        "nome_pasta": nome_pasta,
    }

    for key, value in form.multi_items():
        if key not in _KNOWN_JOB_FORM_FIELDS:
            params[key] = str(value).strip()

    return create_job(task=task, params=params)


@app.get("/api/jobs")
def api_list_jobs(limit: int = 50, include_archived: bool = False) -> dict[str, Any]:
    return {"jobs": list_jobs(limit=limit, include_archived=include_archived)}


####################################################################################
# IMPORTANTE:
# Esta rota tem de vir ANTES de /api/jobs/{job_id}
# senão o FastAPI interpreta "next" como job_id e devolve 404.
####################################################################################


@app.get("/api/worker/jobs/next")
def api_worker_claim_next_job(
    worker_name: str = "sap-worker",
    x_worker_token: str = Header(default=""),
) -> dict[str, Any]:
    global last_worker_ping
    validate_worker_token(x_worker_token)
    last_worker_ping = time.time()
    job = claim_next_job(worker_name=worker_name)
    control = get_worker_poll_control(worker_name)
    return {"job": job, "control": control}

@app.get("/api/jobs/next")
def api_claim_next_job(
    worker_name: str = "sap-worker",
    x_worker_token: str = Header(default=""),
) -> dict[str, Any]:
    global last_worker_ping
    validate_worker_token(x_worker_token)
    last_worker_ping = time.time()
    job = claim_next_job(worker_name=worker_name)
    control = get_worker_poll_control(worker_name)
    return {"job": job, "control": control}


@app.post("/api/worker/jobs/reap-orphans")
def api_worker_reap_orphans(
    worker_name: str = "sap-worker",
    x_worker_token: str = Header(default=""),
) -> dict[str, Any]:
    """Chamado pelo worker no arranque: marca como failed os jobs presos em
    'running' com este worker (o processo anterior morreu sem reportar fim)."""
    validate_worker_token(x_worker_token)
    reaped = reap_orphan_running_jobs(worker_name)
    return {"reaped": reaped, "count": len(reaped)}


@app.get("/api/jobs/{job_id}")
def api_get_job(job_id: str) -> dict[str, Any]:
    job = get_job(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Job não encontrado")
    return job


class UpdateJobParamsRequest(BaseModel):
    params: dict[str, Any]


@app.post("/api/jobs/{job_id}/params")
def api_update_job_params(
    job_id: str,
    payload: UpdateJobParamsRequest,
    x_worker_token: str = Header(default=""),
) -> dict[str, Any]:
    validate_worker_token(x_worker_token)
    global last_worker_ping
    last_worker_ping = time.time()
    try:
        return update_job_params(job_id=job_id, new_params=payload.params)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/jobs/{job_id}/complete")
def api_complete_job(
    job_id: str,
    payload: CompleteJobRequest,
    x_worker_token: str = Header(default=""),
) -> dict[str, Any]:
    validate_worker_token(x_worker_token)
    global last_worker_ping
    last_worker_ping = time.time()
    try:
        return complete_job(
            job_id=job_id,
            state=payload.state,
            status=payload.status,
            log=payload.log,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc

@app.post("/api/jobs/{job_id}/cancel")
def api_cancel_job(job_id: str) -> dict[str, Any]:
    try:
        return cancel_job(job_id=job_id)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc

@app.post("/api/jobs/{job_id}/archive")
def api_archive_job(job_id: str) -> dict[str, Any]:
    try:
        return archive_job(job_id=job_id)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc

@app.post("/api/jobs/{job_id}/unarchive")
def api_unarchive_job(job_id: str) -> dict[str, Any]:
    try:
        return unarchive_job(job_id=job_id)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc

@app.delete("/api/jobs/{job_id}")
def api_delete_job(job_id: str) -> dict[str, Any]:
    try:
        delete_job(job_id=job_id)
        return {"status": "success", "message": "Job eliminado com sucesso."}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc

class AppendLogRequest(BaseModel):
    log_line: str

@app.post("/api/jobs/{job_id}/log")
def api_append_job_log(
    job_id: str,
    payload: AppendLogRequest,
    x_worker_token: str = Header(default=""),
) -> dict[str, Any]:
    validate_worker_token(x_worker_token)
    global last_worker_ping
    last_worker_ping = time.time()
    try:
        job = get_job(job_id)
        if job and job["state"] == "failed":
            raise HTTPException(status_code=409, detail="Job has been cancelled or failed.")
        return append_job_log(job_id=job_id, log_line=payload.log_line)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


class SapMetadataRequest(BaseModel):
    sap_system: str
    sap_client: str
    sap_user: str

@app.post("/api/jobs/{job_id}/sap-metadata")
def api_update_sap_metadata(
    job_id: str,
    payload: SapMetadataRequest,
    x_worker_token: str = Header(default=""),
) -> dict[str, Any]:
    validate_worker_token(x_worker_token)
    global last_worker_ping
    last_worker_ping = time.time()
    try:
        new_params = {
            "sap_system": payload.sap_system,
            "sap_client": payload.sap_client,
            "sap_user": payload.sap_user,
        }
        return update_job_params(job_id=job_id, new_params=new_params)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


class CreateJobRequest(BaseModel):
    task: str
    params: dict[str, Any] = None

@app.post("/api/jobs")
def api_create_job(payload: CreateJobRequest) -> dict[str, Any]:
    try:
        return create_job(task=payload.task, params=payload.params or {})
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


class FiDefaultDocumentRequest(BaseModel):
    environment: str
    branch: str
    payload: dict[str, Any] = None


async def _wait_for_job_terminal_state(job_id: str, timeout_seconds: int) -> dict[str, Any]:
    deadline = time.monotonic() + max(1, int(timeout_seconds))
    while time.monotonic() < deadline:
        job = await asyncio.to_thread(get_job, job_id)
        if job and str(job.get("state") or "").strip() in {"succeeded", "failed"}:
            return job
        await asyncio.sleep(1.0)
    raise TimeoutError(
        f"Timeout a aguardar o job {job_id} terminar no worker Windows."
    )


@app.post("/api/fi/default-document")
async def api_create_fi_default_document(payload: FiDefaultDocumentRequest) -> JSONResponse:
    try:
        fi_payload = dict(payload.payload or {"data_mode": "default"})
        fi_payload.setdefault("data_mode", "default")
        fi_payload.setdefault("environment", payload.environment)
        fi_payload.setdefault("branch", payload.branch)

        job = create_job(
            task="fi_default_document",
            params={
                "environment": payload.environment,
                "branch": payload.branch,
                "payload": fi_payload,
            },
        )

        timeout_seconds = int(os.getenv("FI_DEFAULT_DOCUMENT_TIMEOUT_SECONDS", "900"))
        finished_job = await _wait_for_job_terminal_state(job["id"], timeout_seconds)
        if str(finished_job.get("state") or "").strip() != "succeeded":
            raise HTTPException(
                status_code=400,
                detail=(
                    str(finished_job.get("status") or "Falha ao executar o documento FI.")
                    + (
                        f"\n{finished_job.get('log')}"
                        if str(finished_job.get("log") or "").strip()
                        else ""
                    )
                ),
            )

        result = (finished_job.get("params") or {}).get("fi_document_result")
        if not isinstance(result, dict):
            raise HTTPException(
                status_code=500,
                detail="Worker Windows concluiu o job, mas não devolveu o resultado FI.",
            )

        return _json_no_store(result)
    except TimeoutError as exc:
        raise HTTPException(status_code=504, detail=str(exc)) from exc
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


class F110ProposalRequest(BaseModel):
    environment: str
    operation_type: str
    company_code: str
    payment_method: str
    account_number: str
    posting_date: str
    next_due_date: str = ""
    document_number: str = ""
    source_payload: dict[str, Any] | None = None


@app.post("/api/f110/payment")
async def api_run_f110_payment(payload: F110ProposalRequest) -> JSONResponse:
    """Executa o ciclo de pagamento do F110 via RFF110S."""
    try:
        _prepare_project_imports()

        job = create_job(
            task="f110_payment",
            params={
                "environment": payload.environment,
                "operation_type": payload.operation_type,
                "company_code": payload.company_code,
                "payment_method": payload.payment_method,
                "account_number": payload.account_number,
                "posting_date": payload.posting_date,
                "next_due_date": payload.next_due_date,
                "document_number": payload.document_number,
                "source_payload": payload.source_payload or {},
            },
        )

        timeout_seconds = int(os.getenv("FI_PAYMENT_RUN_TIMEOUT_SECONDS", "900"))
        finished_job = await _wait_for_job_terminal_state(job["id"], timeout_seconds)
        if str(finished_job.get("state") or "").strip() != "succeeded":
            raise HTTPException(
                status_code=400,
                detail=(
                    str(finished_job.get("status") or "Falha ao executar o pagamento F110.")
                    + (
                        f"\n{finished_job.get('log')}"
                        if str(finished_job.get("log") or "").strip()
                        else ""
                    )
                ),
            )

        result = (finished_job.get("params") or {}).get("f110_payment_result")
        if not isinstance(result, dict):
            raise HTTPException(
                status_code=500,
                detail="Worker Windows concluiu o job, mas não devolveu o resultado do pagamento F110.",
            )

        return _json_no_store(result)
    except TimeoutError as exc:
        raise HTTPException(status_code=504, detail=str(exc)) from exc
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/f110/proposal")
async def api_run_f110_proposal(payload: F110ProposalRequest) -> JSONResponse:
    """Executa apenas a PROPOSTA (Vorlauf) do F110 via RFF110S. Nunca dispara o pagamento/cobrança real."""
    try:
        _prepare_project_imports()

        next_due_date = str(payload.next_due_date or "").strip() or _default_f110_next_due_date()

        job = create_job(
            task="f110_proposal",
            params={
                "environment": payload.environment,
                "operation_type": payload.operation_type,
                "company_code": payload.company_code,
                "payment_method": payload.payment_method,
                "account_number": payload.account_number,
                "posting_date": payload.posting_date,
                "next_due_date": next_due_date,
                "document_number": payload.document_number,
                "source_payload": payload.source_payload or {},
            },
        )

        timeout_seconds = int(os.getenv("F110_PROPOSAL_TIMEOUT_SECONDS", "900"))
        finished_job = await _wait_for_job_terminal_state(job["id"], timeout_seconds)
        if str(finished_job.get("state") or "").strip() != "succeeded":
            raise HTTPException(
                status_code=400,
                detail=(
                    str(finished_job.get("status") or "Falha ao executar a proposta F110.")
                    + (
                        f"\n{finished_job.get('log')}"
                        if str(finished_job.get("log") or "").strip()
                        else ""
                    )
                ),
            )

        result = (finished_job.get("params") or {}).get("f110_proposal_result")
        if not isinstance(result, dict):
            raise HTTPException(
                status_code=500,
                detail="Worker Windows concluiu o job, mas não devolveu o resultado F110.",
            )

        return _json_no_store(result)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


def validate_worker_token(token: str) -> None:
    if token != WORKER_TOKEN:
        raise HTTPException(status_code=401, detail="Worker token inválido")


# ---------------------------------------------------------------------------
# Agent Context Rules endpoints
# ---------------------------------------------------------------------------

class AgentRuleRequest(BaseModel):
    campo: str
    valor: str
    nome_parametro: str = ""
    processo: str = ""
    subprocesso: str = ""
    transacao_sap: str = ""
    notas: str = ""
    tags: str = ""




@app.get("/api/agent/rules")
def api_list_agent_rules() -> JSONResponse:
    """Lista todas as regras de contexto do Agente SAP."""
    try:
        return _json_no_store({"rules": list_agent_rules()})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/api/agent/rules")
def api_create_agent_rule(payload: AgentRuleRequest) -> JSONResponse:
    """Cria uma nova regra de contexto."""
    try:
        if (
            not payload.nome_parametro.strip()
            or not payload.campo.strip()
            or not payload.valor.strip()
        ):
            raise HTTPException(
                status_code=400,
                detail="Nome do parametro, Campo e Valor sao obrigatorios.",
            )
        rule = create_agent_rule(
            campo=payload.campo,
            valor=payload.valor,
            nome_parametro=payload.nome_parametro,
            processo=payload.processo,
            subprocesso=payload.subprocesso,
            transacao_sap=payload.transacao_sap,
            notas=payload.notas,
            tags=payload.tags,
        )
        return _json_no_store({"status": "success", "rule": rule})
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.put("/api/agent/rules/{rule_id}")
def api_update_agent_rule(rule_id: str, payload: AgentRuleRequest) -> JSONResponse:
    """Actualiza uma regra de contexto existente."""
    try:
        if (
            not payload.nome_parametro.strip()
            or not payload.campo.strip()
            or not payload.valor.strip()
        ):
            raise HTTPException(
                status_code=400,
                detail="Nome do parametro, Campo e Valor sao obrigatorios.",
            )
        rule = update_agent_rule(
            rule_id=rule_id,
            campo=payload.campo,
            valor=payload.valor,
            nome_parametro=payload.nome_parametro,
            processo=payload.processo,
            subprocesso=payload.subprocesso,
            transacao_sap=payload.transacao_sap,
            notas=payload.notas,
            tags=payload.tags,
        )
        if not rule:
            raise HTTPException(status_code=404, detail="Regra não encontrada.")
        return _json_no_store({"status": "success", "rule": rule})
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.delete("/api/agent/rules/{rule_id}")
def api_delete_agent_rule(rule_id: str) -> JSONResponse:
    """Elimina uma regra de contexto."""
    try:
        delete_agent_rule(rule_id)
        return _json_no_store({"status": "success"})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.get("/api/agent/rules/match")
def api_match_agent_rules(
    processo: str = "",
    ticket_type: str = "",
    stream: str = "",
) -> JSONResponse:
    """Retorna regras que correspondem aos metadados do ticket."""
    try:
        rules = get_agent_rules_for_ticket(
            processo=processo,
            ticket_type=ticket_type,
            stream=stream,
        )
        return _json_no_store({"rules": rules})
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))
