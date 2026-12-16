# -*- coding: utf-8 -*-
"""
Serviço autónomo SU53_AGENT (SAP PRD — Somente Leitura).

Características obrigatórias:
  - Sempre todos os departamentos (carregados dinamicamente da folha CONTROLO)
  - Sempre sistema produtivo (PRD)
  - Exclusivamente leitura via RFC com SafetyGuard (zero escrita SAP, zero SAP GUI)
  - Sem menus, sem input(), sem confirmações interativas
  - Bloqueio contra execuções simultâneas (lock atómico com deteção de PID)
  - Histórico persistente e controlo de duplicados (SQLite)
  - Relatórios automáticos em Markdown e JSON
  - Processo original (Pesquisa_Erros_SU53.py) preservado integralmente
"""

from __future__ import annotations

import ctypes
import importlib.util
import json
import logging
import os
import re
import socket
import time
import uuid
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from decimal import Decimal
from functools import lru_cache
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

from sap_agent.safety import SafetyGuard
from sap_rfc._rfc_common import (
    build_connection_params_for,
    classify_rfc_error,
    find_project_root,
    load_project_env,
    parse_rfc_table_rows,
)
from sap_rfc.su53_agent_history import (
    CLASSIFICACAO_NOVA,
    CLASSIFICACAO_RECORRENTE,
    CLASSIFICACAO_SEM_ALTERACAO,
    Su53HistoryStore,
)
from sap_rfc.su53_agent_notifications import (
    Su53NotificationConfig,
    evaluate_and_notify,
)
from sap_rfc.su53_agent_report import MENSAGEM_NENHUMA_NOVA_FALHA, write_reports


TARGET_SYSTEM_FIXED = "PRD"

ESTADO_SUCESSO = "SUCESSO"
ESTADO_CONCLUIDO_COM_ERROS = "CONCLUIDO_COM_ERROS"
ESTADO_FALHA = "FALHA"
ESTADO_BLOQUEADO = "BLOQUEADO_EXECUCAO_SIMULTANEA"

EXIT_SUCCESS = 0
EXIT_FAILURE = 1
EXIT_PARTIAL_ERRORS = 2
EXIT_LOCKED = 3

ALLOWED_RFC_FUNCTIONS = (
    "RFC_PING",
    "RFC_SYSTEM_INFO",
    "SUSR_USER_SU53_READ",
    "BAPI_USER_GET_DETAIL",
    "RFC_READ_TABLE",
)

ALLOWED_RFC_TABLES = (
    "AGR_AGRS",
    "AGR_TCODES",
    "AGR_1251",
    "AGR_1252",
    "TOBJT",
    "TSTCT",
)

_SECRET_PATTERN = re.compile(
    r"(passwd|password|senha|token|secret|apikey|api_key)\s*[=:]\s*([^\s,;'\"]+)",
    re.IGNORECASE,
)


def make_su53_readonly_guard() -> SafetyGuard:
    """Cria o SafetyGuard estritamente somente leitura para o SU53_AGENT."""
    return SafetyGuard.build(
        allow_write_operations=False,
        allowed_functions=ALLOWED_RFC_FUNCTIONS,
        allowed_tables=ALLOWED_RFC_TABLES,
    )


def sanitize_message(text: Any, secrets: Tuple[str, ...] = ()) -> str:
    """Remove qualquer password/token de mensagens de erro ou log."""
    msg = str(text or "")
    for secret in secrets:
        if secret and len(secret) >= 3:
            msg = msg.replace(secret, "***")
    msg = _SECRET_PATTERN.sub(r"\1=***", msg)
    return msg


@lru_cache(maxsize=1)
def load_original_su53_module():
    """
    Carrega o módulo original Pesquisa_Erros_SU53.py apenas para reutilizar
    as funções puras de leitura/normalização/Excel sem modificar o original.
    """
    project_root = find_project_root()
    script_path = project_root / "Processos" / "Projeto Autorizações" / "Pesquisa_Erros_SU53.py"
    if not script_path.exists():
        raise FileNotFoundError(f"Módulo original SU53 não encontrado: {script_path}")
    spec = importlib.util.spec_from_file_location("pesquisa_erros_su53_original", script_path)
    if not spec or not spec.loader:
        raise RuntimeError(f"Não foi possível carregar especificação do módulo: {script_path}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def _is_pid_running(pid: int) -> bool:
    """Verifica se um PID ainda está ativo no sistema operativo."""
    if pid <= 0:
        return False
    if os.name == "nt":
        PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
        STILL_ACTIVE = 259
        handle = ctypes.windll.kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
        if not handle:
            return False
        try:
            exit_code = ctypes.c_ulong()
            if ctypes.windll.kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code)):
                return exit_code.value == STILL_ACTIVE
            return False
        finally:
            ctypes.windll.kernel32.CloseHandle(handle)
    try:
        os.kill(pid, 0)
        return True
    except OSError:
        return False


class Su53ExecutionLock:
    """Lock exclusivo em ficheiro para impedir execuções simultâneas do SU53_AGENT."""

    def __init__(self, lock_path: Path | str):
        self.lock_path = Path(lock_path)
        self._acquired = False

    def acquire(self) -> Tuple[bool, Optional[Dict[str, Any]]]:
        """
        Tenta adquirir o lock atomicamente.
        Retorna (True, None) se adquirido, ou (False, info_execucao_ativa) se ocupado.
        """
        self.lock_path.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "pid": os.getpid(),
            "host": socket.gethostname(),
            "started_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        }

        for _ in range(2):
            try:
                fd = os.open(str(self.lock_path), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                with os.fdopen(fd, "w", encoding="utf-8") as handle:
                    json.dump(payload, handle, ensure_ascii=False)
                self._acquired = True
                return True, None
            except FileExistsError:
                existing = self._read_lock_info()
                existing_pid = int(existing.get("pid") or 0) if existing else 0
                if existing_pid and not _is_pid_running(existing_pid):
                    # Lock órfão de processo terminado abruptamente -> limpar e tentar novamente
                    try:
                        self.lock_path.unlink(missing_ok=True)
                        continue
                    except OSError:
                        return False, existing
                return False, existing or {"pid": 0, "motivo": "Ficheiro de lock ativo"}
        return False, self._read_lock_info() or {"pid": 0, "motivo": "Ficheiro de lock ativo"}

    def _read_lock_info(self) -> Optional[Dict[str, Any]]:
        try:
            raw = self.lock_path.read_text(encoding="utf-8").strip()
            if not raw:
                return None
            return json.loads(raw)
        except Exception:
            return None

    def release(self) -> None:
        if self._acquired:
            try:
                self.lock_path.unlink(missing_ok=True)
            finally:
                self._acquired = False


class ReadOnlySu53RfcClient:
    """
    Cliente RFC estritamente somente leitura para o SU53_AGENT em PRD.

    - Protegido por SafetyGuard (zero operações de escrita).
    - Reutiliza a ligação RFC e mantém cache de metadados estáticos (AGR_AGRS, TOBJT, TSTCT)
      durante a execução para reduzir chamadas ao SAP.
    - Fecha sempre a sua própria ligação em close(), sem interferir em sessões SAP GUI.
    """

    def __init__(
        self,
        connection_factory: Optional[Callable[[Dict[str, str]], Any]] = None,
        guard: Optional[SafetyGuard] = None,
        su53_module: Optional[Any] = None,
    ):
        self.guard = guard or make_su53_readonly_guard()
        self._connection_factory = connection_factory
        self._su53_mod = su53_module or load_original_su53_module()
        self._conn: Any = None
        self._secrets: Tuple[str, ...] = ()
        self.sistema = TARGET_SYSTEM_FIXED
        self.sid = ""
        self.mandante = ""
        self._agr_agrs_cache: Optional[Dict[str, Set[str]]] = None
        self._agr_1252_cache: Optional[Dict[str, Dict[str, List[Tuple[str, str]]]]] = None
        self._tobj_desc_cache: Dict[str, str] = {}
        self._tcode_desc_cache: Dict[str, str] = {}
        self._tcode_roles_cache: Dict[str, Set[str]] = {}
        self._obj_1251_cache: Dict[str, Dict[str, Dict[str, Dict[str, Set[str]]]]] = {}

    def connect(self) -> None:
        load_project_env(find_project_root())
        params = build_connection_params_for(TARGET_SYSTEM_FIXED)
        self.mandante = str(params.get("client") or "").strip()
        passwd = str(params.get("passwd") or "")
        self._secrets = (passwd,) if passwd else ()

        if self._connection_factory is not None:
            self._conn = self._connection_factory(params)
        else:
            from pyrfc import Connection
            self._conn = Connection(**params)

        # Validar conectividade inicial com RFC_PING e obter SID efetivo via RFC_SYSTEM_INFO
        self._call("RFC_PING")
        try:
            sysinfo = self._call("RFC_SYSTEM_INFO").get("RFCSI_EXPORT", {}) or {}
            self.sid = str(sysinfo.get("RFCSYSID") or "").strip().upper()
        except Exception:
            self.sid = ""

    def close(self) -> None:
        if self._conn is not None:
            try:
                self._conn.close()
            except Exception:
                pass
            finally:
                self._conn = None

    def sanitize(self, text: Any) -> str:
        return sanitize_message(text, self._secrets)

    def _call(self, function_name: str, **kwargs: Any) -> Dict[str, Any]:
        self.guard.assert_function_allowed(function_name)
        if function_name.upper() == "RFC_READ_TABLE":
            table_name = str(kwargs.get("QUERY_TABLE") or "").strip().upper()
            self.guard.assert_table_allowed(table_name)
        if self._conn is None:
            raise RuntimeError("Ligação RFC não inicializada.")
        return dict(self._conn.call(function_name, **kwargs) or {})

    def consultar_su53_utilizador(
        self,
        usuario: str,
        *,
        window_hours: Optional[int] = 24,
        apenas_dia_atual: bool = False,
        data_referencia: Optional[str] = None,
        now_utc: Optional[datetime] = None,
    ) -> List[Dict[str, Any]]:
        """
        Lê o buffer SU53 via SUSR_USER_SU53_READ em todos os servidores aplicacionais.

        Por padrão usa uma janela móvel sobreposta de `window_hours` horas (24h)
        em UTC, evitando perda de ocorrências em mudanças de dia, quedas de VPN
        ou atrasos entre execuções de 60 minutos. O histórico SQLite garante
        idempotência contra duplicados.
        """
        u_norm = str(usuario or "").strip().upper()
        res = self._call(
            "SUSR_USER_SU53_READ",
            IV_BNAME=u_norm,
            IV_ALL_SERVERS="X",
            IV_FROM=Decimal("0"),
        )
        entries = res.get("ET_USR07_EXT", []) or []
        hoje_local = data_referencia or datetime.now().astimezone().strftime("%d.%m.%Y")
        ref_utc = now_utc or datetime.now(timezone.utc)
        cutoff_utc = (
            ref_utc - timedelta(hours=window_hours)
            if (window_hours is not None and window_hours > 0)
            else None
        )
        erros: List[Dict[str, Any]] = []

        for entry in entries:
            rc = int(entry.get("RC", 0) or 0)
            if rc <= 0:
                continue
            ts_dec = entry.get("TIMESTAMP", 0)
            dt_formatada = self._su53_mod.converter_utc_para_local(ts_dec)

            if cutoff_utc is not None:
                ts_digits = str(ts_dec).replace(".", "").strip()
                if len(ts_digits) >= 14:
                    try:
                        dt_entry_utc = datetime.strptime(ts_digits[:14], "%Y%m%d%H%M%S").replace(tzinfo=timezone.utc)
                        if dt_entry_utc < cutoff_utc:
                            continue
                    except ValueError:
                        pass
            elif apenas_dia_atual and not str(dt_formatada).startswith(hoje_local):
                continue

            campos_valores: List[Tuple[str, str]] = []
            for idx in range(1, 10):
                f_name = str(entry.get(f"FIEL{idx}", "") or "").strip()
                v_val = str(entry.get(f"VAL{idx:02d}", "") or "").strip()
                if f_name:
                    campos_valores.append((f_name, v_val))
            if entry.get("FIEL0"):
                campos_valores.append((
                    str(entry.get("FIEL0", "") or "").strip(),
                    str(entry.get("VAL10", "") or "").strip(),
                ))

            obj = str(entry.get("OBJCT", "") or "").strip().upper()
            tcode_f = next((v for f, v in campos_valores if f.upper() == "TCD"), "")
            if not tcode_f and obj == "S_TCODE":
                tcode_f = str(entry.get("VAL01", "") or "").strip()

            erros.append({
                "timestamp": ts_dec,
                "data_hora": dt_formatada,
                "servidor": str(entry.get("INSTANCE", "") or "").strip(),
                "objeto": obj,
                "rc": rc,
                "programa": str(entry.get("ABAPPROG", "") or "").strip(),
                "linha": int(entry.get("ABAPLINE", 0) or 0),
                "tcode_app": str(entry.get("P_TCODE", "") or "").strip().upper(),
                "nome_servico": str(entry.get("NAME", "") or "").strip().upper(),
                "campos": campos_valores,
                "tcode_falha": str(tcode_f or "").strip().upper(),
            })

        erros.sort(key=lambda x: str(x["timestamp"]), reverse=True)
        return self._su53_mod.desduplicar_erros_su53(erros)

    def _get_agr_agrs(self) -> Dict[str, Set[str]]:
        if self._agr_agrs_cache is None:
            res = self._call(
                "RFC_READ_TABLE",
                QUERY_TABLE="AGR_AGRS",
                DELIMITER="|",
                FIELDS=[{"FIELDNAME": "AGR_NAME"}, {"FIELDNAME": "CHILD_AGR"}],
            )
            mapping: Dict[str, Set[str]] = defaultdict(set)
            for parts in parse_rfc_table_rows(res, expected_columns=2):
                if parts[0] and parts[1]:
                    mapping[parts[0]].add(parts[1])
            self._agr_agrs_cache = mapping
        return self._agr_agrs_cache

    def _get_agr_1252(self) -> Dict[str, Dict[str, List[Tuple[str, str]]]]:
        if self._agr_1252_cache is None:
            res = self._call(
                "RFC_READ_TABLE",
                QUERY_TABLE="AGR_1252",
                DELIMITER="|",
                FIELDS=[
                    {"FIELDNAME": "AGR_NAME"},
                    {"FIELDNAME": "VARBL"},
                    {"FIELDNAME": "LOW"},
                    {"FIELDNAME": "HIGH"},
                ],
            )
            org_map: Dict[str, Dict[str, List[Tuple[str, str]]]] = defaultdict(lambda: defaultdict(list))
            for parts in parse_rfc_table_rows(res, expected_columns=4):
                agr, varbl, low, high = parts[0], parts[1].upper(), parts[2].upper(), parts[3].upper()
                if agr and varbl and low:
                    org_map[agr][varbl].append((low, high))
            self._agr_1252_cache = org_map
        return self._agr_1252_cache

    def obter_roles_ativas_utilizador(self, usuario: str) -> Set[str]:
        """Obtém funções ativas (diretas e herdadas de compostas) na data atual."""
        hoje_sap = datetime.now().strftime("%Y%m%d")
        res_u = self._call("BAPI_USER_GET_DETAIL", USERNAME=str(usuario or "").strip().upper())
        direct_roles: Set[str] = set()
        for row in res_u.get("ACTIVITYGROUPS", []) or []:
            agr = str(row.get("AGR_NAME", "") or "").strip()
            from_dat = str(row.get("FROM_DAT", "") or "").replace("-", "").strip()
            to_dat = str(row.get("TO_DAT", "") or "").replace("-", "").strip()
            if not agr:
                continue
            if from_dat and from_dat > hoje_sap:
                continue
            if to_dat and to_dat < hoje_sap:
                continue
            direct_roles.add(agr)

        comp_children = self._get_agr_agrs()
        all_roles = set(direct_roles)
        for role in list(direct_roles):
            all_roles.update(comp_children.get(role, set()))
        return all_roles

    def verificar_falha_ja_coberta(self, erro: Dict[str, Any], all_roles: Set[str]) -> Tuple[bool, str]:
        """Verifica em modo leitura se a falha já está coberta pelas funções ativas do utilizador."""
        if not all_roles:
            return False, ""

        objeto = str(erro.get("objeto") or "").strip().upper()
        tcode_falha = str(erro.get("tcode_falha") or "").strip().upper()

        if objeto == "S_TCODE" or tcode_falha:
            tc = tcode_falha or next(
                (str(v).strip().upper() for f, v in erro.get("campos", []) if str(f).strip().upper() == "TCD"),
                "",
            )
            if not tc:
                return False, ""
            if tc not in self._tcode_roles_cache:
                res = self._call(
                    "RFC_READ_TABLE",
                    QUERY_TABLE="AGR_TCODES",
                    DELIMITER="|",
                    FIELDS=[{"FIELDNAME": "AGR_NAME"}],
                    OPTIONS=[{"TEXT": f"TCODE = '{tc}'"}],
                )
                self._tcode_roles_cache[tc] = {
                    parts[0] for parts in parse_rfc_table_rows(res, expected_columns=1) if parts[0]
                }
            inter = all_roles.intersection(self._tcode_roles_cache[tc])
            if inter:
                return True, sorted(inter)[0]
            return False, ""

        if objeto not in self._obj_1251_cache:
            res = self._call(
                "RFC_READ_TABLE",
                QUERY_TABLE="AGR_1251",
                DELIMITER="|",
                FIELDS=[
                    {"FIELDNAME": "AGR_NAME"},
                    {"FIELDNAME": "AUTH"},
                    {"FIELDNAME": "FIELD"},
                    {"FIELDNAME": "LOW"},
                ],
                OPTIONS=[{"TEXT": f"OBJECT = '{objeto}' AND DELETED = ' '"}],
            )
            role_auth_map: Dict[str, Dict[str, Dict[str, Set[str]]]] = defaultdict(
                lambda: defaultdict(lambda: defaultdict(set))
            )
            for parts in parse_rfc_table_rows(res, expected_columns=4):
                agr, auth_id, fld, val = parts[0], parts[1].upper(), parts[2].upper(), parts[3].upper()
                if agr and fld:
                    role_auth_map[agr][auth_id][fld].add(val)
            self._obj_1251_cache[objeto] = role_auth_map

        role_auth_instances = self._obj_1251_cache[objeto]
        org_levels = self._get_agr_1252()
        campos = erro.get("campos") or []

        for agr in sorted(all_roles):
            auths_dict = role_auth_instances.get(agr)
            if not auths_dict:
                continue
            org_map_role = org_levels.get(agr, {})
            for fld_map in auths_dict.values():
                cobre_tudo = True
                campos_validos = 0
                for f_req, v_req in campos:
                    f_norm = str(f_req or "").strip().upper()
                    v_norm = str(v_req or "").strip().upper()
                    if not f_norm or f_norm in ("DUMMYFIELD", "TCD"):
                        continue
                    campos_validos += 1
                    vals_role = fld_map.get(f_norm, set())
                    if not vals_role:
                        cobre_tudo = False
                        break
                    if not any(
                        self._su53_mod.valor_autorizacao_cobre(vr, v_norm, org_values=org_map_role.get(vr))
                        for vr in vals_role
                    ):
                        cobre_tudo = False
                        break
                if cobre_tudo and campos_validos > 0:
                    return True, agr
        return False, ""

    def obter_descricao_objeto(self, objeto: str) -> str:
        obj = str(objeto or "").strip().upper()
        if not obj:
            return ""
        if obj not in self._tobj_desc_cache:
            try:
                res = self._call(
                    "RFC_READ_TABLE",
                    QUERY_TABLE="TOBJT",
                    DELIMITER="|",
                    OPTIONS=[{"TEXT": f"OBJECT = '{obj}' AND ( LANGU = 'P' OR LANGU = 'E' )"}],
                    FIELDS=[{"FIELDNAME": "OBJECT"}, {"FIELDNAME": "LANGU"}, {"FIELDNAME": "TTEXT"}],
                    ROWCOUNT=2,
                )
                textos = {
                    parts[1].upper(): parts[2]
                    for parts in parse_rfc_table_rows(res, expected_columns=3)
                    if parts[2]
                }
                self._tobj_desc_cache[obj] = textos.get("P") or textos.get("E") or next(iter(textos.values()), "")
            except Exception:
                self._tobj_desc_cache[obj] = ""
        return self._tobj_desc_cache[obj]

    def obter_descricao_transacao(self, tcode: str) -> str:
        tc = str(tcode or "").strip().upper()
        if not tc:
            return ""
        if tc not in self._tcode_desc_cache:
            try:
                res = self._call(
                    "RFC_READ_TABLE",
                    QUERY_TABLE="TSTCT",
                    DELIMITER="|",
                    OPTIONS=[{"TEXT": f"TCODE = '{tc}'"}],
                    FIELDS=[{"FIELDNAME": "SPRSL"}, {"FIELDNAME": "TCODE"}, {"FIELDNAME": "TTEXT"}],
                    ROWCOUNT=10,
                )
                textos = {
                    parts[0].upper(): parts[2]
                    for parts in parse_rfc_table_rows(res, expected_columns=3)
                    if parts[2]
                }
                self._tcode_desc_cache[tc] = textos.get("P") or textos.get("E") or next(iter(textos.values()), "")
            except Exception:
                self._tcode_desc_cache[tc] = ""
        return self._tcode_desc_cache[tc]


@dataclass
class Su53AgentConfig:
    """Configuração autónoma do SU53_AGENT (sempre PRD, sempre todos os departamentos, somente leitura)."""

    excel_path: Path
    output_dir: Path
    history_db_path: Path
    lock_path: Path
    timeout_seconds: int = 1800
    window_hours: Optional[int] = 24
    apenas_dia_atual: bool = False
    filtrar_ja_resolvidas: bool = True
    notifications: Su53NotificationConfig = field(default_factory=Su53NotificationConfig.from_env)

    @classmethod
    def default(cls) -> "Su53AgentConfig":
        root = find_project_root()
        return cls(
            excel_path=root / "S4H_Perfis de autorização_v1.xlsx",
            output_dir=root / "output" / "su53_agent",
            history_db_path=root / "data" / "su53_agent_history.sqlite3",
            lock_path=root / "data" / "su53_agent.lock",
        )


def _classify_technical_error_bucket(exc: BaseException, su53_mod: Any) -> str:
    """Classifica erro técnico nas categorias exigidas pelo relatório."""
    code, _ = classify_rfc_error(exc)
    if code == "RFC_TIMEOUT":
        return "timeouts"
    if code in ("RFC_LOGON_CLIENT_ERROR", "RFC_LOGON_CREDENTIAL_ERROR", "RFC_LOGON_USER_LOCKED", "RFC_LOGON_ERROR", "RFC_AUTHORIZATION_ERROR"):
        return "erros_autenticacao"
    if code == "RFC_COMMUNICATION_ERROR" or su53_mod.is_erro_comunicacao_vpn(exc):
        return "erros_ligacao"
    return "falhas_tecnicas_recolha"


def _is_fatal_connection_or_auth_error(bucket: str) -> bool:
    return bucket in ("erros_ligacao", "erros_autenticacao")


def _resolve_transaction_for_error(erro: Dict[str, Any]) -> str:
    tcode_falha = str(erro.get("tcode_falha") or "").strip().upper()
    if tcode_falha:
        return tcode_falha
    for candidate in (erro.get("tcode_app"), erro.get("nome_servico")):
        c = str(candidate or "").strip().upper()
        if c and not any(k in c for k in ("SESSION", "B726", "IDOC")) and len(c) <= 20:
            return c
    return ""


def _build_descricao_falha(erro: Dict[str, Any], transacao: str, desc_obj: str, desc_tc: str) -> str:
    obj = str(erro.get("objeto") or "").strip().upper()
    rc = int(erro.get("rc") or 0)
    if obj == "S_TCODE" and transacao:
        extra = f" ({desc_tc})" if desc_tc else ""
        return f"Sem autorização para executar a transação {transacao}{extra} (objeto S_TCODE, RC={rc})."
    campos = [
        f"{f}={v}"
        for f, v in (erro.get("campos") or [])
        if str(f or "").strip() and str(f).strip().upper() != "DUMMYFIELD"
    ]
    campos_txt = ", ".join(campos) if campos else "campos não detalhados na origem"
    extra_obj = f" ({desc_obj})" if desc_obj else ""
    extra_tc = f" na transação {transacao}" if transacao else ""
    return f"Falha no objeto {obj}{extra_obj}{extra_tc} com RC={rc} para [{campos_txt}]."


def _load_departments_and_users_once(
    su53_mod: Any,
    excel_path: Path,
) -> Tuple[List[Dict[str, Any]], Dict[str, List[Dict[str, str]]]]:
    """
    Lê as folhas CONTROLO e Proposta Ativa uma única vez em memória, preservando
    exatamente as mesmas regras de normalização e ordenação do processo original
    sem abrir o workbook repetidamente por departamento.
    """
    import pandas as pd

    xls = pd.ExcelFile(str(excel_path))
    df_controlo = pd.read_excel(xls, sheet_name="CONTROLO")
    df_ativa = pd.read_excel(xls, sheet_name="Proposta Ativa")

    col_ctrl_dep = su53_mod._coluna_por_chave(df_controlo, "DEPARTAMENTO")
    col_ctrl_status = su53_mod._coluna_por_chave(df_controlo, "STATUS")
    if col_ctrl_dep is None:
        raise ValueError("A sheet 'CONTROLO' não contém a coluna DEPARTAMENTO.")

    col_user = su53_mod._coluna_por_chave(df_ativa, "USUARIO", "USER", "USER SAP")
    col_nome = su53_mod._coluna_por_chave(df_ativa, "NOME COMPLETO", "NOME", "COLABORADOR")
    col_ativa_dep = su53_mod._coluna_por_chave(df_ativa, "DEPARTAMENTO")
    if col_user is None or col_nome is None or col_ativa_dep is None:
        raise ValueError("A sheet 'Proposta Ativa' não contém as colunas Utilizador, Nome Completo e Departamento.")

    users_by_dep_norm: Dict[str, List[Dict[str, str]]] = defaultdict(list)
    seen_by_dep_norm: Dict[str, Set[str]] = defaultdict(set)
    for _, row in df_ativa.iterrows():
        dep_norm = su53_mod.normalizar_texto(row.get(col_ativa_dep))
        usuario = su53_mod.normalizar_texto(row.get(col_user))
        if not dep_norm or not usuario or usuario in seen_by_dep_norm[dep_norm]:
            continue
        seen_by_dep_norm[dep_norm].add(usuario)
        users_by_dep_norm[dep_norm].append({
            "usuario": usuario,
            "nome": str(row.get(col_nome) or "").strip(),
        })

    departamentos: List[Dict[str, Any]] = []
    users_by_dep_name: Dict[str, List[Dict[str, str]]] = {}
    vistos_dep: Set[str] = set()
    for _, row in df_controlo.iterrows():
        dep_name = str(row.get(col_ctrl_dep) or "").strip()
        dep_norm = su53_mod.normalizar_texto(dep_name)
        if not dep_norm or dep_norm in vistos_dep:
            continue
        vistos_dep.add(dep_norm)
        u_list = list(users_by_dep_norm.get(dep_norm, []))
        users_by_dep_name[dep_name] = u_list
        departamentos.append({
            "departamento": dep_name,
            "status": str(row.get(col_ctrl_status) or "").strip() if col_ctrl_status is not None else "",
            "utilizadores": len(u_list),
        })

    return departamentos, users_by_dep_name


def _load_excel_reference_catalog_readonly(su53_mod: Any, excel_path: Path) -> Dict[str, Any]:
    """
    Carrega o catálogo de funções de referência exclusivamente do Excel local
    (Proposta / PFCG_CREATE), sem jamais invocar consultas RFC fora do SafetyGuard.
    """
    if not excel_path.exists():
        return {"proposta_roles": {}, "pfcg_create_roles": {}}
    try:
        return su53_mod.carregar_catalogo_completo_excel(str(excel_path))
    except Exception:
        return {"proposta_roles": {}, "pfcg_create_roles": {}}


def _lookup_reference_roles_from_catalog(
    catalog: Dict[str, Any],
    transacao: str,
) -> List[Dict[str, Any]]:
    """Pesquisa pura em memória (Excel) das funções de referência para uma transação."""
    tc_norm = str(transacao or "").strip().upper()
    if not tc_norm:
        return []
    encontradas: List[Dict[str, Any]] = []
    for role, data in (catalog.get("proposta_roles") or {}).items():
        if tc_norm in (data.get("tcodes") or {}):
            encontradas.append({
                "role": role,
                "descricao": data.get("desc", ""),
                "fonte": "Folha 'Proposta'",
            })
    if not encontradas:
        for role, data in (catalog.get("pfcg_create_roles") or {}).items():
            if tc_norm in (data.get("tcodes") or {}):
                encontradas.append({
                    "role": role,
                    "descricao": data.get("desc", ""),
                    "fonte": "Folha 'PFCG_CREATE'",
                })
    return encontradas


def _build_agent_summary(result: Dict[str, Any]) -> Dict[str, Any]:
    """
    Constrói a saída resumida e sanitizada para consumo direto pelo agente.
    Não expõe nomes completos de colaboradores nem valores sensíveis de campos
    de autorização — mantém os detalhes completos estritamente nos ficheiros locais.
    """
    resumo = result["resumo_executivo"]
    falhas = result.get("falhas", [])
    novas = [f for f in falhas if f.get("classificacao") == CLASSIFICACAO_NOVA]
    estado = str(resumo.get("estado_final") or "")
    completa = bool(resumo.get("pesquisa_concluida_integralmente", False))

    dep_novas_map: Dict[str, Dict[str, Any]] = {}
    for nf in novas:
        dep = str(nf.get("departamento") or "N/D")
        bucket = dep_novas_map.setdefault(
            dep,
            {"departamento": dep, "novas_falhas": 0, "objetos": set(), "transacoes": set()},
        )
        bucket["novas_falhas"] += 1
        if nf.get("objeto"):
            bucket["objetos"].add(str(nf["objeto"]))
        if nf.get("transacao"):
            bucket["transacoes"].add(str(nf["transacao"]))

    resumo_dep_novas = [
        {
            "departamento": item["departamento"],
            "novas_falhas": item["novas_falhas"],
            "objetos": sorted(item["objetos"]),
            "transacoes": sorted(item["transacoes"]),
        }
        for item in sorted(dep_novas_map.values(), key=lambda x: (-x["novas_falhas"], x["departamento"]))
    ]

    alerta_tecnico = not completa
    if estado == ESTADO_BLOQUEADO:
        mensagem_agente = "ALERTA TÉCNICO: Execução bloqueada porque já existe outra instância do SU53_AGENT em curso."
    elif not completa:
        mensagem_agente = (
            f"ALERTA TÉCNICO: Execução incompleta ({estado}) — "
            f"{resumo.get('total_departamentos_analisados', 0)}/{resumo.get('total_departamentos_encontrados', 0)} departamentos analisados, "
            f"{resumo.get('total_erros_tecnicos', 0)} erro(s) técnico(s). Consultar o relatório local."
        )
    elif len(novas) == 0:
        mensagem_agente = (
            f"{MENSAGEM_NENHUMA_NOVA_FALHA} "
            f"({resumo.get('total_departamentos_analisados', 0)} departamentos, "
            f"{resumo.get('total_utilizadores_analisados', 0)} utilizadores analisados em "
            f"{resumo.get('sistema', 'PRD')}/{resumo.get('mandante', 'N/D')})."
        )
    else:
        partes_dep = ", ".join(f"{d['departamento']} ({d['novas_falhas']})" for d in resumo_dep_novas)
        mensagem_agente = (
            f"Detetada(s) {len(novas)} nova(s) falha(s) de autorização em "
            f"{resumo.get('sistema', 'PRD')}/{resumo.get('mandante', 'N/D')}: {partes_dep}. "
            f"Detalhes completos guardados localmente no relatório Markdown/JSON."
        )

    return {
        "run_id": result.get("run_id"),
        "sistema": resumo.get("sistema"),
        "sid": resumo.get("sid", ""),
        "mandante": resumo.get("mandante"),
        "estado_final": estado,
        "execucao_completa": completa,
        "alerta_tecnico": alerta_tecnico,
        "departamentos_encontrados": resumo.get("total_departamentos_encontrados", 0),
        "departamentos_analisados": resumo.get("total_departamentos_analisados", 0),
        "utilizadores_analisados": resumo.get("total_utilizadores_analisados", 0),
        "total_falhas": resumo.get("total_falhas_encontradas", 0),
        "novas_falhas": resumo.get("total_novas_falhas", 0),
        "falhas_recorrentes": resumo.get("total_falhas_recorrentes", 0),
        "falhas_sem_alteracao": resumo.get("total_falhas_sem_alteracao", 0),
        "erros_tecnicos": resumo.get("total_erros_tecnicos", 0),
        "tempo_execucao_segundos": resumo.get("tempo_execucao_segundos", 0.0),
        "resumo_por_departamento_novas": resumo_dep_novas,
        "mensagem_agente": mensagem_agente,
        "report_md": None,
        "report_json": None,
        "latest_md": None,
        "latest_json": None,
    }


def run_su53_agent(
    config: Optional[Su53AgentConfig] = None,
    *,
    rfc_client: Optional[ReadOnlySu53RfcClient] = None,
    su53_module: Optional[Any] = None,
    logger: Optional[logging.Logger] = None,
    notification_sender: Optional[Callable[..., None]] = None,
) -> Tuple[Dict[str, Any], int]:
    """
    Executa o ciclo autónomo completo do SU53_AGENT em SAP PRD (somente leitura).

    Retorna (resultado_dict, exit_code).
    """
    cfg = config or Su53AgentConfig.default()
    log = logger or logging.getLogger("su53_agent")
    su53_mod = su53_module or load_original_su53_module()

    started_dt = datetime.now().astimezone()
    started_monotonic = time.monotonic()
    run_timestamp_slug = started_dt.strftime("%Y%m%d_%H%M%S")
    run_id = f"su53_agent_{run_timestamp_slug}_{uuid.uuid4().hex[:8]}"

    erros_execucao: Dict[str, List[Any]] = {
        "departamentos_nao_analisados": [],
        "utilizadores_nao_analisados": [],
        "erros_ligacao": [],
        "erros_autenticacao": [],
        "timeouts": [],
        "falhas_tecnicas_recolha": [],
        "outras_limitacoes": [],
    }

    # 1. Bloqueio de execuções simultâneas
    lock = Su53ExecutionLock(cfg.lock_path)
    acquired, active_lock_info = lock.acquire()
    if not acquired:
        finished_dt = datetime.now().astimezone()
        motivo = (
            f"Execução abortada de forma controlada: já existe uma execução ativa do SU53_AGENT "
            f"(PID={active_lock_info.get('pid') if active_lock_info else 'desconhecido'}, "
            f"iniciada em {active_lock_info.get('started_at') if active_lock_info else 'N/D'})."
        )
        log.warning(motivo)
        erros_execucao["outras_limitacoes"].append({"tipo": "LOCK_ATIVO", "mensagem": motivo})
        result = {
            "run_id": run_id,
            "configuracao": {
                "tipo_pesquisa": "DEPARTAMENTOS",
                "departamentos": "TODOS",
                "sistema": TARGET_SYSTEM_FIXED,
                "modo": "AUTONOMO_SOMENTE_LEITURA",
                "correcoes_habilitadas": False,
            },
            "resumo_executivo": {
                "inicio": started_dt.isoformat(timespec="seconds"),
                "conclusao": finished_dt.isoformat(timespec="seconds"),
                "sistema": TARGET_SYSTEM_FIXED,
                "sid": "",
                "mandante": "N/D",
                "tempo_execucao_segundos": round(time.monotonic() - started_monotonic, 3),
                "total_departamentos_encontrados": 0,
                "total_departamentos_analisados": 0,
                "total_utilizadores_analisados": 0,
                "total_falhas_encontradas": 0,
                "total_novas_falhas": 0,
                "total_falhas_recorrentes": 0,
                "total_falhas_sem_alteracao": 0,
                "total_erros_tecnicos": 1,
                "estado_final": ESTADO_BLOQUEADO,
                "pesquisa_concluida_integralmente": False,
                "primeira_execucao_historico": False,
            },
            "departamentos": [],
            "falhas": [],
            "analise_tecnica": [],
            "erros_execucao": erros_execucao,
        }
        result["agent_summary"] = _build_agent_summary(result)
        write_reports(result, cfg.output_dir, run_timestamp_slug)
        return result, EXIT_LOCKED

    client = rfc_client or ReadOnlySu53RfcClient(su53_module=su53_mod)
    history = Su53HistoryStore(cfg.history_db_path)
    primeira_execucao = not history.has_previous_runs()

    departamentos_relatorio: List[Dict[str, Any]] = []
    falhas_raw: List[Dict[str, Any]] = []
    total_departamentos_encontrados = 0
    total_departamentos_analisados = 0
    total_utilizadores_analisados = 0
    conectado = False
    abortar_por_erro_global = False

    try:
        # 2. Validar Excel e carregar departamentos + utilizadores + catálogo uma única vez em memória
        users_by_dep: Dict[str, List[Dict[str, str]]] = {}
        excel_catalog: Dict[str, Any] = {"proposta_roles": {}, "pfcg_create_roles": {}}
        if not cfg.excel_path.exists():
            msg = f"Ficheiro fonte de departamentos não encontrado: {cfg.excel_path}"
            log.error(msg)
            erros_execucao["falhas_tecnicas_recolha"].append({"etapa": "leitura_excel", "erro": msg})
            departamentos_fonte: List[Dict[str, Any]] = []
        else:
            try:
                departamentos_fonte, users_by_dep = _load_departments_and_users_once(su53_mod, cfg.excel_path)
                excel_catalog = _load_excel_reference_catalog_readonly(su53_mod, cfg.excel_path)
                total_departamentos_encontrados = len(departamentos_fonte)
                log.info("Departamentos carregados dinamicamente da folha CONTROLO: %d", total_departamentos_encontrados)
                if not departamentos_fonte:
                    erros_execucao["outras_limitacoes"].append({
                        "etapa": "leitura_excel",
                        "mensagem": "Nenhum departamento encontrado na folha CONTROLO.",
                    })
            except Exception as exc:
                msg = sanitize_message(f"Falha ao ler departamentos da folha CONTROLO: {exc}")
                log.error(msg)
                erros_execucao["falhas_tecnicas_recolha"].append({"etapa": "listar_departamentos", "erro": msg})
                departamentos_fonte = []

        # 3. Abrir ligação RFC estritamente read-only ao PRD
        if departamentos_fonte:
            try:
                client.connect()
                conectado = True
                log.info("Ligação RFC PRD estabelecida (mandante=%s, modo=READ-ONLY).", client.mandante or "N/D")
            except Exception as exc:
                bucket = _classify_technical_error_bucket(exc, su53_mod)
                msg = client.sanitize(exc)
                log.error("Falha na ligação inicial ao SAP PRD (%s): %s", bucket, msg)
                erros_execucao[bucket].append({
                    "etapa": "conexao_inicial_prd",
                    "sistema": TARGET_SYSTEM_FIXED,
                    "erro": msg,
                })
                for dep_item in departamentos_fonte:
                    dep_name = str(dep_item.get("departamento") or "").strip()
                    erros_execucao["departamentos_nao_analisados"].append({
                        "departamento": dep_name,
                        "motivo": f"Sem ligação SAP PRD ({bucket})",
                    })
                    departamentos_relatorio.append({
                        "departamento": dep_name,
                        "utilizadores_previstos": int(dep_item.get("utilizadores") or 0),
                        "utilizadores_analisados": 0,
                        "falhas": 0,
                        "novas_falhas": 0,
                        "erros_tecnicos": 1,
                        "estado": "NAO_ANALISADO",
                    })

        # 4. Percorrer dinamicamente cada departamento
        if conectado and departamentos_fonte:
            for idx_dep, dep_item in enumerate(departamentos_fonte):
                dep_name = str(dep_item.get("departamento") or "").strip()

                # Verificar timeout global antes de iniciar o departamento
                if (time.monotonic() - started_monotonic) > cfg.timeout_seconds:
                    msg_to = f"Timeout global de {cfg.timeout_seconds}s atingido antes do departamento '{dep_name}'."
                    log.error(msg_to)
                    erros_execucao["timeouts"].append({"departamento": dep_name, "erro": msg_to})
                    for rem in departamentos_fonte[idx_dep:]:
                        rem_name = str(rem.get("departamento") or "").strip()
                        erros_execucao["departamentos_nao_analisados"].append({
                            "departamento": rem_name,
                            "motivo": "Timeout global da execução",
                        })
                        departamentos_relatorio.append({
                            "departamento": rem_name,
                            "utilizadores_previstos": int(rem.get("utilizadores") or 0),
                            "utilizadores_analisados": 0,
                            "falhas": 0,
                            "novas_falhas": 0,
                            "erros_tecnicos": 1,
                            "estado": "NAO_ANALISADO_TIMEOUT",
                        })
                    break

                if abortar_por_erro_global:
                    erros_execucao["departamentos_nao_analisados"].append({
                        "departamento": dep_name,
                        "motivo": "Interrompido após queda de ligação/autenticação SAP PRD",
                    })
                    departamentos_relatorio.append({
                        "departamento": dep_name,
                        "utilizadores_previstos": int(dep_item.get("utilizadores") or 0),
                        "utilizadores_analisados": 0,
                        "falhas": 0,
                        "novas_falhas": 0,
                        "erros_tecnicos": 1,
                        "estado": "NAO_ANALISADO",
                    })
                    continue

                # Identificar utilizadores do departamento (já carregados da Proposta Ativa)
                utilizadores = users_by_dep.get(dep_name, [])

                dep_analisados = 0
                dep_falhas_count = 0
                dep_erros_tecnicos = 0

                for idx_u, pessoa in enumerate(utilizadores):
                    usuario = str(pessoa.get("usuario") or "").strip().upper()
                    nome_user = str(pessoa.get("nome") or "").strip()

                    if (time.monotonic() - started_monotonic) > cfg.timeout_seconds:
                        msg_to = f"Timeout global de {cfg.timeout_seconds}s atingido no departamento '{dep_name}' (utilizador '{usuario}')."
                        log.error(msg_to)
                        erros_execucao["timeouts"].append({
                            "departamento": dep_name,
                            "usuario": usuario,
                            "erro": msg_to,
                        })
                        for rem_u in utilizadores[idx_u:]:
                            erros_execucao["utilizadores_nao_analisados"].append({
                                "departamento": dep_name,
                                "usuario": rem_u.get("usuario", ""),
                                "nome": rem_u.get("nome", ""),
                                "motivo": "Timeout global da execução",
                            })
                        dep_erros_tecnicos += 1
                        break

                    try:
                        erros_user = client.consultar_su53_utilizador(
                            usuario,
                            window_hours=cfg.window_hours,
                            apenas_dia_atual=cfg.apenas_dia_atual,
                        )
                    except Exception as exc:
                        bucket = _classify_technical_error_bucket(exc, su53_mod)
                        msg = client.sanitize(exc)
                        log.error("Erro técnico RFC (%s) em %s/%s: %s", bucket, dep_name, usuario, msg)
                        erros_execucao[bucket].append({
                            "departamento": dep_name,
                            "usuario": usuario,
                            "nome": nome_user,
                            "erro": msg,
                        })
                        erros_execucao["utilizadores_nao_analisados"].append({
                            "departamento": dep_name,
                            "usuario": usuario,
                            "nome": nome_user,
                            "motivo": msg,
                        })
                        dep_erros_tecnicos += 1
                        if _is_fatal_connection_or_auth_error(bucket):
                            for rem_u in utilizadores[idx_u + 1:]:
                                erros_execucao["utilizadores_nao_analisados"].append({
                                    "departamento": dep_name,
                                    "usuario": rem_u.get("usuario", ""),
                                    "nome": rem_u.get("nome", ""),
                                    "motivo": f"Interrompido após {bucket}",
                                })
                            abortar_por_erro_global = True
                            break
                        continue

                    dep_analisados += 1
                    total_utilizadores_analisados += 1

                    if not erros_user:
                        continue

                    try:
                        all_roles: Set[str] = set()
                        if cfg.filtrar_ja_resolvidas:
                            all_roles = client.obter_roles_ativas_utilizador(usuario)

                        for err in erros_user:
                            if cfg.filtrar_ja_resolvidas:
                                ja_coberta, _ = client.verificar_falha_ja_coberta(err, all_roles)
                                if ja_coberta:
                                    continue

                            objeto = str(err.get("objeto") or "").strip().upper()
                            transacao = _resolve_transaction_for_error(err)
                            desc_obj = client.obter_descricao_objeto(objeto) if objeto else ""
                            desc_tc = client.obter_descricao_transacao(transacao) if transacao else ""
                            campos_lista = [
                                {"campo": str(f).strip(), "valor": str(v).strip()}
                                for f, v in (err.get("campos") or [])
                                if str(f or "").strip() and str(f).strip().upper() != "DUMMYFIELD"
                            ]

                            finding = {
                                "sistema": TARGET_SYSTEM_FIXED,
                                "mandante": client.mandante,
                                "departamento": dep_name,
                                "usuario": usuario,
                                "nome_utilizador": nome_user,
                                "data_hora": str(err.get("data_hora") or ""),
                                "timestamp_sap": str(err.get("timestamp") or ""),
                                "servidor": str(err.get("servidor") or ""),
                                "transacao": transacao,
                                "descricao_transacao": desc_tc,
                                "programa": str(err.get("programa") or ""),
                                "linha_abap": int(err.get("linha") or 0),
                                "objeto": objeto,
                                "descricao_objeto": desc_obj,
                                "campos": campos_lista,
                                "rc": int(err.get("rc") or 0),
                                "descricao_falha": _build_descricao_falha(err, transacao, desc_obj, desc_tc),
                                "funcoes_matriz_referencia": _lookup_reference_roles_from_catalog(
                                    excel_catalog, transacao
                                ),
                            }
                            falhas_raw.append(finding)
                            dep_falhas_count += 1
                    except Exception as exc:
                        bucket = _classify_technical_error_bucket(exc, su53_mod)
                        msg = client.sanitize(exc)
                        log.error("Erro técnico na análise de %s/%s: %s", dep_name, usuario, msg)
                        erros_execucao[bucket].append({
                            "departamento": dep_name,
                            "usuario": usuario,
                            "nome": nome_user,
                            "etapa": "analise_autorizacoes",
                            "erro": msg,
                        })
                        erros_execucao["utilizadores_nao_analisados"].append({
                            "departamento": dep_name,
                            "usuario": usuario,
                            "nome": nome_user,
                            "motivo": msg,
                        })
                        dep_erros_tecnicos += 1
                        if _is_fatal_connection_or_auth_error(bucket):
                            abortar_por_erro_global = True
                            break

                # Estado individual do departamento
                if dep_erros_tecnicos == 0:
                    dep_estado = "CONCLUIDO" if utilizadores else "CONCLUIDO_SEM_UTILIZADORES"
                    total_departamentos_analisados += 1
                elif dep_analisados > 0:
                    dep_estado = "PARCIAL_COM_ERROS"
                    total_departamentos_analisados += 1
                else:
                    dep_estado = "ERRO_TECNICO"
                    erros_execucao["departamentos_nao_analisados"].append({
                        "departamento": dep_name,
                        "motivo": "Nenhum utilizador analisado devido a erros técnicos",
                    })

                departamentos_relatorio.append({
                    "departamento": dep_name,
                    "utilizadores_previstos": len(utilizadores),
                    "utilizadores_analisados": dep_analisados,
                    "falhas": dep_falhas_count,
                    "novas_falhas": 0,  # atualizado após classificação no histórico
                    "erros_tecnicos": dep_erros_tecnicos,
                    "estado": dep_estado,
                })
    finally:
        client.close()
        lock.release()

    # 5. Calcular totais de erros técnicos e estado final rigoroso
    total_erros_tecnicos = (
        len(erros_execucao["erros_ligacao"])
        + len(erros_execucao["erros_autenticacao"])
        + len(erros_execucao["timeouts"])
        + len(erros_execucao["falhas_tecnicas_recolha"])
    )
    incompleto = (
        total_erros_tecnicos > 0
        or bool(erros_execucao["departamentos_nao_analisados"])
        or bool(erros_execucao["utilizadores_nao_analisados"])
        or total_departamentos_encontrados == 0
        or total_departamentos_analisados < total_departamentos_encontrados
    )

    if not incompleto:
        estado_final = ESTADO_SUCESSO
        exit_code = EXIT_SUCCESS
    elif conectado and total_departamentos_analisados > 0:
        estado_final = ESTADO_CONCLUIDO_COM_ERROS
        exit_code = EXIT_PARTIAL_ERRORS
    else:
        estado_final = ESTADO_FALHA
        exit_code = EXIT_FAILURE

    finished_dt = datetime.now().astimezone()
    duration_seconds = round(time.monotonic() - started_monotonic, 3)

    # 6. Persistir histórico e classificar falhas (NOVA / RECORRENTE / SEM_ALTERACAO)
    falhas_classificadas = history.register_run_and_classify(
        run_id=run_id,
        started_at=started_dt.isoformat(timespec="seconds"),
        finished_at=finished_dt.isoformat(timespec="seconds"),
        sistema=TARGET_SYSTEM_FIXED,
        mandante=client.mandante or "N/D",
        status=estado_final,
        findings=falhas_raw,
        total_departamentos=total_departamentos_encontrados,
        departamentos_analisados=total_departamentos_analisados,
        utilizadores_analisados=total_utilizadores_analisados,
        total_erros_tecnicos=total_erros_tecnicos,
    )

    # Atualizar contagem de falhas/novas por departamento com os resultados deduplicados
    dep_totais: Dict[str, int] = defaultdict(int)
    dep_novas: Dict[str, int] = defaultdict(int)
    for f in falhas_classificadas:
        dep_key = str(f.get("departamento") or "")
        dep_totais[dep_key] += 1
        if f.get("classificacao") == CLASSIFICACAO_NOVA:
            dep_novas[dep_key] += 1

    for dep_row in departamentos_relatorio:
        dk = dep_row["departamento"]
        dep_row["falhas"] = dep_totais.get(dk, 0)
        dep_row["novas_falhas"] = dep_novas.get(dk, 0)

    total_novas = sum(1 for f in falhas_classificadas if f.get("classificacao") == CLASSIFICACAO_NOVA)
    total_recorrentes = sum(1 for f in falhas_classificadas if f.get("classificacao") == CLASSIFICACAO_RECORRENTE)
    total_sem_alteracao = sum(1 for f in falhas_classificadas if f.get("classificacao") == CLASSIFICACAO_SEM_ALTERACAO)

    pesquisa_concluida_integralmente = not incompleto
    conclusao_texto = (
        MENSAGEM_NENHUMA_NOVA_FALHA
        if (pesquisa_concluida_integralmente and total_novas == 0)
        else (
            f"Foram identificadas {total_novas} nova(s) falha(s) de autorização."
            if total_novas > 0
            else "Pesquisa incompleta devido a erros técnicos; verificar erros_execucao."
        )
    )

    result: Dict[str, Any] = {
        "run_id": run_id,
        "configuracao": {
            "tipo_pesquisa": "DEPARTAMENTOS",
            "departamentos": "TODOS",
            "sistema": TARGET_SYSTEM_FIXED,
            "modo": "AUTONOMO_SOMENTE_LEITURA",
            "correcoes_habilitadas": False,
            "window_hours": cfg.window_hours,
            "apenas_dia_atual": cfg.apenas_dia_atual,
            "filtrar_ja_resolvidas": cfg.filtrar_ja_resolvidas,
            "timeout_seconds": cfg.timeout_seconds,
            "fonte_excel": str(cfg.excel_path),
            "historico_db": str(cfg.history_db_path),
            "limites_fonte_su53": (
                "SUSR_USER_SU53_READ lê o buffer em memória partilhada por servidor aplicacional "
                "(retenção finita em FIFO, reiniciável com restart de instância). "
                "A janela móvel sobreposta de 24h reduz perdas em mudanças de dia/VPN, "
                "mas não garante cobertura absoluta se o buffer for sobrescrito entre execuções."
            ),
        },
        "resumo_executivo": {
            "inicio": started_dt.isoformat(timespec="seconds"),
            "conclusao": finished_dt.isoformat(timespec="seconds"),
            "sistema": TARGET_SYSTEM_FIXED,
            "sid": client.sid or "N/D",
            "mandante": client.mandante or "N/D",
            "tempo_execucao_segundos": duration_seconds,
            "total_departamentos_encontrados": total_departamentos_encontrados,
            "total_departamentos_analisados": total_departamentos_analisados,
            "total_utilizadores_analisados": total_utilizadores_analisados,
            "total_falhas_encontradas": len(falhas_classificadas),
            "total_novas_falhas": total_novas,
            "total_falhas_recorrentes": total_recorrentes,
            "total_falhas_sem_alteracao": total_sem_alteracao,
            "total_erros_tecnicos": total_erros_tecnicos,
            "estado_final": estado_final,
            "pesquisa_concluida_integralmente": pesquisa_concluida_integralmente,
            "primeira_execucao_historico": primeira_execucao,
            "mensagem_conclusao": conclusao_texto,
        },
        "departamentos": departamentos_relatorio,
        "falhas": falhas_classificadas,
        "analise_tecnica": [],
        "erros_execucao": erros_execucao,
    }

    result["agent_summary"] = _build_agent_summary(result)
    md_path, json_path = write_reports(result, cfg.output_dir, run_timestamp_slug)
    history.update_run_report_paths(
        run_id,
        report_md_path=str(md_path),
        report_json_path=str(json_path),
    )

    # Notificação Windows isolada (nunca afeta recolha, relatórios ou código de saída)
    notif_result = evaluate_and_notify(
        result,
        db_path=cfg.history_db_path,
        config=cfg.notifications,
        sender=notification_sender,
        logger=log,
    )
    result["notificacao"] = notif_result
    try:
        json_path.write_text(json.dumps(result, ensure_ascii=False, indent=2, default=str) + "\n", encoding="utf-8")
        latest_json_p = Path(result["artefactos"]["latest_json"])
        latest_json_p.write_text(json.dumps(result, ensure_ascii=False, indent=2, default=str) + "\n", encoding="utf-8")
    except Exception:
        pass

    log.info(
        "SU53_AGENT concluído | estado=%s | deps=%d/%d | users=%d | falhas=%d (novas=%d, recorrentes=%d, sem_alteracao=%d) | erros=%d | md=%s",
        estado_final,
        total_departamentos_analisados,
        total_departamentos_encontrados,
        total_utilizadores_analisados,
        len(falhas_classificadas),
        total_novas,
        total_recorrentes,
        total_sem_alteracao,
        total_erros_tecnicos,
        md_path,
    )
    return result, exit_code
