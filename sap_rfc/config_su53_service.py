# -*- coding: utf-8 -*-
"""
sap_rfc/config_su53_service.py
======================================================================
Serviço isolado para Configurações > SU53 no Agente Salsa IT.
Regras:
  - Apenas análise por utilizador (sem fluxo departamental).
  - ZERO leitura ou escrita em ficheiros Excel.
  - 100% acesso e validações somente leitura via RFC no SAP (PRD/QAD/DEV).
======================================================================
"""

from __future__ import annotations

import importlib.util
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional


_PESQUISA_SU53_MOD = None


def _get_project_root() -> Path:
    return Path(__file__).resolve().parent.parent


def _get_pesquisa_su53_module():
    global _PESQUISA_SU53_MOD
    if _PESQUISA_SU53_MOD is not None:
        return _PESQUISA_SU53_MOD

    root = _get_project_root()
    script_path = root / "Processos" / "Projeto Autorizações" / "Pesquisa_Erros_SU53.py"
    if not script_path.exists():
        raise FileNotFoundError(f"Script Pesquisa_Erros_SU53.py não encontrado em: {script_path}")

    if str(root) not in sys.path:
        sys.path.insert(0, str(root))

    spec = importlib.util.spec_from_file_location("pesquisa_su53_config_engine", script_path)
    if spec is None or spec.loader is None:
        raise ImportError(f"Não foi possível criar spec para {script_path}")

    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    _PESQUISA_SU53_MOD = mod
    return mod


def _normalizar_ambiente(target_env: str) -> str:
    env_up = str(target_env or "PRD").strip().upper()
    if env_up in ("QAS", "QAD"):
        return "QAD"
    if env_up in ("DEV",):
        return "DEV"
    return "PRD"


def _is_valid_tcode_candidate(valor: str) -> bool:
    v = str(valor or "").strip().upper()
    if not v or len(v) > 20:
        return False
    if any(k in v for k in ("SESSION", "B726", "IDOC", " ", "'")):
        return False
    return True


def _coletar_enriquecimento_sap_rfc(
    env_clean: str,
    username: str,
    tcodes: List[str],
) -> Dict[str, Any]:
    """Consulta apenas tabelas SAP via RFC (USR02, AGR_USERS, AGR_TCODES, AGR_TEXTS, TSTCT)."""
    info_sap: Dict[str, Any] = {
        "utilizador_sap": None,
        "roles_utilizador": [],
        "roles_por_tcode": {},
        "descricoes_tcode": {},
    }

    try:
        from pyrfc import Connection
        from sap_rfc._rfc_common import (
            build_connection_params_for,
            find_project_root,
            load_project_env,
            make_read_only_guard,
            read_table,
        )

        load_project_env(find_project_root())
        params = build_connection_params_for(env_clean)
        conn = Connection(**params)
    except Exception:
        return info_sap

    try:
        guard = make_read_only_guard(
            ("USR02", "AGR_USERS", "AGR_TCODES", "AGR_TEXTS", "TSTCT"),
        )

        # 1. Nome completo, estado do utilizador e roles atribuídas no SAP via BAPI_USER_GET_DETAIL
        if username and username != "*":
            try:
                det = conn.call("BAPI_USER_GET_DETAIL", USERNAME=username)
                ret_msgs = det.get("RETURN") or []
                has_err = any(str(m.get("TYPE") or "").upper() in ("E", "A") for m in ret_msgs)
                if not has_err:
                    addr = det.get("ADDRESS") or {}
                    locked = det.get("ISLOCKED") or {}
                    logon = det.get("LOGONDATA") or {}
                    fullname = str(addr.get("FULLNAME") or "").strip()
                    if not fullname:
                        fn = str(addr.get("FIRSTNAME") or "").strip()
                        ln = str(addr.get("LASTNAME") or "").strip()
                        fullname = f"{fn} {ln}".strip()
                    is_locked = any(
                        str(locked.get(k) or "").strip().upper() == "L"
                        for k in ("LOCAL_LOCK", "GLOB_LOCK", "WRNG_LOGON")
                    )
                    info_sap["utilizador_sap"] = {
                        "existe": True,
                        "nome": fullname,
                        "departamento": str(addr.get("DEPARTMENT") or "").strip(),
                        "email": str(addr.get("E_MAIL") or "").strip(),
                        "bloqueado": is_locked,
                        "tipo": str(logon.get("USTYP") or "").strip(),
                    }
                    ags = det.get("ACTIVITYGROUPS") or []
                    roles_u = sorted({
                        str(a.get("AGR_NAME") or "").strip().upper()
                        for a in ags
                        if str(a.get("AGR_NAME") or "").strip()
                    })
                    info_sap["roles_utilizador"] = roles_u
                else:
                    info_sap["utilizador_sap"] = {"existe": False, "nome": "", "bloqueado": False}
            except Exception:
                pass

        # 2. Para cada transação candidata: descrição (TSTCT) e roles SAP (AGR_TCODES)
        tcodes_unicos = sorted({t.strip().upper() for t in tcodes if _is_valid_tcode_candidate(t)})
        roles_para_texto = set()

        for tc in tcodes_unicos[:25]:
            try:
                rows_txt = read_table(
                    conn,
                    guard,
                    table_name="TSTCT",
                    fields=["SPRSL", "TTEXT"],
                    options=[{"TEXT": f"TCODE = '{tc}' AND ( SPRSL = 'P' OR SPRSL = 'E' )"}],
                    rowcount=4,
                )
                desc_pt = ""
                desc_en = ""
                for rt in rows_txt:
                    lang = str(rt[0] or "").strip().upper()
                    txt = str(rt[1] or "").strip()
                    if lang == "P" and txt:
                        desc_pt = txt
                    elif lang == "E" and txt:
                        desc_en = txt
                if desc_pt or desc_en:
                    info_sap["descricoes_tcode"][tc] = desc_pt or desc_en
            except Exception:
                pass

            try:
                rows_agr = read_table(
                    conn,
                    guard,
                    table_name="AGR_TCODES",
                    fields=["AGR_NAME"],
                    options=[{"TEXT": f"TCODE = '{tc}' AND EXCLUDE = ''"}],
                    rowcount=60,
                )
                todas = sorted({str(r[0] or "").strip().upper() for r in rows_agr if r and str(r[0] or "").strip()})
                z_roles = [r for r in todas if r.startswith("Z")]
                selecionadas = (z_roles if z_roles else todas)[:8]
                info_sap["roles_por_tcode"][tc] = selecionadas
                roles_para_texto.update(selecionadas)
            except Exception:
                info_sap["roles_por_tcode"][tc] = []

        # 3. Descrições das roles encontradas (AGR_TEXTS)
        descricoes_role: Dict[str, str] = {}
        for rname in sorted(roles_para_texto)[:40]:
            try:
                rows_rt = read_table(
                    conn,
                    guard,
                    table_name="AGR_TEXTS",
                    fields=["SPRAS", "TEXT"],
                    options=[{"TEXT": f"AGR_NAME = '{rname}' AND LINE = '00000'"}],
                    rowcount=4,
                )
                pt = ""
                en = ""
                other = ""
                for rr in rows_rt:
                    sp = str(rr[0] or "").strip().upper()
                    tx = str(rr[1] or "").strip()
                    if not tx:
                        continue
                    if sp == "P":
                        pt = tx
                    elif sp == "E":
                        en = tx
                    elif not other:
                        other = tx
                if pt or en or other:
                    descricoes_role[rname] = pt or en or other
            except Exception:
                pass

        info_sap["descricoes_role"] = descricoes_role
    finally:
        try:
            conn.close()
        except Exception:
            pass

    return info_sap


def diagnostico_su53_sap_puro(
    username: str,
    target_env: str = "PRD",
) -> Dict[str, Any]:
    """
    Executa diagnóstico SU53 por utilizador 100% via RFC no SAP,
    sem qualquer leitura ou dependência de ficheiro Excel.
    """
    u_clean = str(username or "").strip().upper()
    if not u_clean:
        u_clean = "*"

    env_clean = _normalizar_ambiente(target_env)
    mod_su53 = _get_pesquisa_su53_module()

    try:
        erros = mod_su53.consultar_erros_su53_rfc(u_clean, target_env=env_clean)
    except Exception as exc:
        return {"ok": False, "message": f"Falha ao consultar buffer SU53 via RFC ({env_clean}): {exc}"}

    transacoes, objetos = mod_su53.agrupar_erros_para_analise(erros)

    tcodes_coletar: List[str] = []
    for t in transacoes:
        tc = str(t.get("tcode_falha") or "").strip().upper()
        if tc:
            tcodes_coletar.append(tc)
    for o in objetos:
        app = str(o.get("aplicacao") or "").strip().upper()
        if app:
            tcodes_coletar.append(app)

    sap_info = _coletar_enriquecimento_sap_rfc(env_clean, u_clean, tcodes_coletar)
    roles_user_set = set(sap_info.get("roles_utilizador") or [])
    roles_por_tcode = sap_info.get("roles_por_tcode") or {}
    descricoes_tcode = sap_info.get("descricoes_tcode") or {}
    descricoes_role = sap_info.get("descricoes_role") or {}
    objetos_proibidos = getattr(mod_su53, "OBJETOS_PROIBIDOS_ATUALIZACAO", set()) or set()

    tcodes_detalhes = []
    for t in transacoes:
        tc = str(t.get("tcode_falha") or "").strip().upper()
        roles_sap = [
            {
                "role": r,
                "descricao": descricoes_role.get(r, ""),
                "utilizador_possui": r in roles_user_set,
            }
            for r in (roles_por_tcode.get(tc) or [])
        ]
        tcodes_detalhes.append({
            "tcode": tc,
            "descricao": descricoes_tcode.get(tc, ""),
            "rc": t.get("rc"),
            "data": t.get("data"),
            "hora": t.get("hora"),
            "roles_sap": roles_sap,
        })

    objetos_detalhes = []
    for o in objetos:
        obj_nome = str(o.get("objeto") or "").strip().upper()
        app_nome = str(o.get("aplicacao") or "").strip().upper()
        roles_sap_obj = [
            {
                "role": r,
                "descricao": descricoes_role.get(r, ""),
                "utilizador_possui": r in roles_user_set,
            }
            for r in (roles_por_tcode.get(app_nome) or [])
        ]
        objetos_detalhes.append({
            "aplicacao": app_nome,
            "nome_aplicacao": descricoes_tcode.get(app_nome, ""),
            "objeto": obj_nome,
            "descricao": o.get("descricao") or "",
            "rc": o.get("rc_mais_recente"),
            "data_hora": o.get("data_hora_recente"),
            "programa": o.get("programa") or "",
            "linha": o.get("linha") or 0,
            "total_ocorrencias": o.get("total_ocorrencias") or 1,
            "campos": [
                {"campo": f, "valor": v}
                for f, v in (o.get("campos_relevantes") or [])
            ],
            "campos_formatados": ", ".join([f"{f} = {v}" for f, v in (o.get("campos_relevantes") or [])]),
            "proibido_seguranca": obj_nome in objetos_proibidos,
            "roles_sap": roles_sap_obj,
        })

    user_sap_obj = sap_info.get("utilizador_sap")
    nome_utilizador = str((user_sap_obj or {}).get("nome") or "").strip()

    total_erros_count = len(erros)
    return {
        "ok": True,
        "modo": "config_sap_puro",
        "usuario": u_clean,
        "nome_utilizador": nome_utilizador,
        "target_env": env_clean,
        "utilizador_sap": user_sap_obj,
        "roles_utilizador": sap_info.get("roles_utilizador") or [],
        "total_roles_utilizador": len(sap_info.get("roles_utilizador") or []),
        "total_erros": total_erros_count,
        "total_erros_buffer": total_erros_count,
        "total_transacoes": len(tcodes_detalhes),
        "total_objetos": len(objetos_detalhes),
        "transacoes_bloqueadas": tcodes_detalhes,
        "objetos_em_falta": objetos_detalhes,
        "message": (
            f"Diagnóstico SU53 (SAP puro) concluído para {u_clean} em {env_clean}: "
            f"{len(tcodes_detalhes)} transação(ões) e {len(objetos_detalhes)} objeto(s) com falha."
        ),
    }
