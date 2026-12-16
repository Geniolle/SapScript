# -*- coding: utf-8 -*-
"""
sap_rfc/projeto_perfil_service.py
======================================================================
Serviço bridge para integração das 6 funcionalidades do Projeto Perfil
no Agente Salsa IT:
  1. Execução: Processar departamentos pendentes em sequência e pendências
  2. Departamento: Fluxo departamental de autorizações (matrizes)
  3. Utilizador: Auditoria individual de utilizador
  4. Pesquisa: Pesquisa de transação no catálogo do projeto e atribuição
  5. Corrigir: Correção de sincronização posterior (utilizadores pendentes)
  6. SU53: Diagnóstico SU53 via RFC e fluxo de atribuição
======================================================================
"""

from __future__ import annotations

import importlib.util
import os
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional


def _get_project_root() -> Path:
    return Path(__file__).resolve().parent.parent


_PROJETO_PERFIL_MOD = None
_PESQUISA_SU53_MOD = None


def get_projeto_perfil_module():
    global _PROJETO_PERFIL_MOD
    if _PROJETO_PERFIL_MOD is not None:
        return _PROJETO_PERFIL_MOD

    root = _get_project_root()
    script_path = root / "Processos" / "Projeto Autorizações" / "Projeto Perfil.py"
    if not script_path.exists():
        raise FileNotFoundError(f"Script Projeto Perfil.py não encontrado em: {script_path}")

    if str(root) not in sys.path:
        sys.path.insert(0, str(root))

    spec = importlib.util.spec_from_file_location("projeto_perfil_engine", script_path)
    if spec is None or spec.loader is None:
        raise ImportError(f"Não foi possível criar spec para {script_path}")

    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    _PROJETO_PERFIL_MOD = mod
    return mod


def get_pesquisa_su53_module():
    global _PESQUISA_SU53_MOD
    if _PESQUISA_SU53_MOD is not None:
        return _PESQUISA_SU53_MOD

    root = _get_project_root()
    script_path = root / "Processos" / "Projeto Autorizações" / "Pesquisa_Erros_SU53.py"
    if not script_path.exists():
        raise FileNotFoundError(f"Script Pesquisa_Erros_SU53.py não encontrado em: {script_path}")

    if str(root) not in sys.path:
        sys.path.insert(0, str(root))

    spec = importlib.util.spec_from_file_location("pesquisa_su53_engine", script_path)
    if spec is None or spec.loader is None:
        raise ImportError(f"Não foi possível criar spec para {script_path}")

    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    _PESQUISA_SU53_MOD = mod
    return mod


# =====================================================================
# 1. EXECUÇÃO COMPLETA
# =====================================================================

def executar_processo_completo(caminho_excel: Optional[str] = None, assumir_sim: bool = True) -> Dict[str, Any]:
    """Executa a Opção 1: departamentos pendentes em sequência + pendências operacionais."""
    mod = get_projeto_perfil_module()
    caminho = caminho_excel or mod.encontrar_excel_padrao()
    if not caminho or not os.path.exists(caminho):
        return {"ok": False, "status": "ERRO", "message": f"Ficheiro Excel não encontrado: {caminho}"}

    dados = mod.carregar_projeto_perfil(caminho)
    fila = mod.obter_departamentos_pendentes(dados)
    pendencias = mod.obter_pendencias_status(caminho)

    if not fila and not pendencias:
        return {
            "ok": True,
            "status": "SEM_PENDENCIAS",
            "message": "Todos os departamentos na folha CONTROLO já se encontram processados e não há pendências operacionais.",
            "total_departamentos_processados": 0,
            "fila_processada": [],
            "pendencias_executadas": {},
        }

    sucesso_fila = True
    if fila:
        sucesso_fila = mod.processar_departamentos_pendentes_em_sequencia(dados, assumir_sim=assumir_sim)
        if sucesso_fila:
            dados = mod.carregar_projeto_perfil(caminho)

    sucesso_pend = True
    if pendencias:
        sucesso_pend = mod.verificar_e_perguntar_pendencias(caminho, assumir_sim=assumir_sim)

    ok = bool(sucesso_fila and sucesso_pend)
    return {
        "ok": ok,
        "status": "SUCESSO" if ok else "FALHA_PARCIAL",
        "message": "Processo Completo executado com sucesso." if ok else "Ocorreram falhas durante o processamento da fila ou pendências.",
        "total_departamentos_processados": len(fila),
        "fila_processada": [f"Linha {it.get('linha')}: {it.get('departamento')}" for it in fila],
        "pendencias_executadas": pendencias,
    }


# =====================================================================
# 2. FLUXO DEPARTAMENTAL (MATRIZES)
# =====================================================================

def fluxo_departamento(
    departamento: Optional[str] = None,
    subacao: str = "analisar",
    caminho_excel: Optional[str] = None,
) -> Dict[str, Any]:
    """Executa a Opção 2: seleção e gestão de departamento da folha CONTROLO."""
    mod = get_projeto_perfil_module()
    caminho = caminho_excel or mod.encontrar_excel_padrao()
    if not caminho or not os.path.exists(caminho):
        return {"ok": False, "status": "ERRO", "message": f"Ficheiro Excel não encontrado: {caminho}"}

    # Se não foi indicado departamento ou se a subação é listar -> leitura leve (read_only) apenas da folha CONTROLO
    if not departamento or subacao == "listar":
        try:
            import openpyxl
            wb_ro = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
            if "CONTROLO" in wb_ro.sheetnames:
                ws_ctrl = wb_ro["CONTROLO"]
                lista_ctrl = []
                proximo = None
                for idx, row in enumerate(ws_ctrl.iter_rows(min_row=2, values_only=True), start=2):
                    if not row:
                        continue
                    dep_nome = str(row[0] or "").strip()
                    if not dep_nome:
                        continue
                    st_val = str(row[1] or "").strip() or "PENDENTE"
                    ts_val = str(row[2] or "")[:19]
                    is_pend = st_val.upper() != "PROCESSADO"
                    if is_pend and proximo is None:
                        proximo = dep_nome
                    lista_ctrl.append({
                        "linha": idx,
                        "departamento": dep_nome,
                        "status": st_val,
                        "timestamp": ts_val,
                        "pendente": is_pend,
                    })
                wb_ro.close()
                return {
                    "ok": True,
                    "subacao": "listar",
                    "departamentos": lista_ctrl,
                    "proximo_sugerido": proximo,
                    "total": len(lista_ctrl),
                }
            wb_ro.close()
        except Exception:
            pass

        dados = mod.carregar_projeto_perfil(caminho)
        lista_ctrl = [
            {
                "linha": c.get("linha"),
                "departamento": c.get("departamento"),
                "status": c.get("status") or "PENDENTE",
                "timestamp": str(c.get("timestamp") or "")[:19],
                "pendente": bool(c.get("pendente")),
            }
            for c in dados.controlo
        ]
        proximo = dados.obter_proximo_departamento()
        return {
            "ok": True,
            "subacao": "listar",
            "departamentos": lista_ctrl,
            "proximo_sugerido": proximo,
            "total": len(lista_ctrl),
        }

    dados = mod.carregar_projeto_perfil(caminho)

    dep_alvo = departamento.strip()
    # Permitir selecionar por linha numérica
    if dep_alvo.isdigit():
        item_match = next((c for c in dados.controlo if str(c.get("linha")) == dep_alvo), None)
        if item_match:
            dep_alvo = str(item_match.get("departamento") or dep_alvo)

    if subacao == "analisar":
        analise = mod.analisar_departamento_proposta(dados, dep_alvo)
        if not analise.get("encontrado"):
            return {
                "ok": False,
                "departamento": dep_alvo,
                "message": analise.get("mensagem", f"Departamento '{dep_alvo}' não encontrado na folha Proposta Ativa."),
            }

        compostas = list(analise.get("compostas", []))
        users = analise.get("usuarios", [])
        return {
            "ok": True,
            "subacao": "analisar",
            "departamento": dep_alvo,
            "compostas": compostas,
            "total_compostas": len(compostas),
            "total_usuarios": len(users),
            "total_singles": analise.get("total_singles_distintas", 0),
            "usuarios": [
                {
                    "usuario": u.get("usuario"),
                    "nome": u.get("nome"),
                    "cargo": u.get("cargo"),
                    "composta": u.get("composta") or "SEM_COMPOSTA",
                    "total_singles": u.get("total_singles", 0),
                }
                for u in users[:60]
            ],
        }

    if subacao == "validar_users":
        res_prd = mod.validar_utilizadores_prd(dados, dep_alvo)
        return {"ok": True, "subacao": "validar_users", "departamento": dep_alvo, "resultado": res_prd}

    if subacao == "cruzar_fontes":
        res_cruz = mod.cruzar_fontes_departamento(dados, dep_alvo)
        return {"ok": True, "subacao": "cruzar_fontes", "departamento": dep_alvo, "resultado": res_cruz}

    if subacao == "global":
        item_dep = next((it for it in dados.controlo if str(it.get("departamento", "")).strip().upper() == dep_alvo.upper()), None)
        if not item_dep:
            item_dep = {"departamento": dep_alvo, "status": "", "linha": "?"}

        # 1. Cruzar fontes
        res_cruz = mod.cruzar_fontes_departamento(dados, dep_alvo)
        # 2. Incorporar adicionais
        res_inc = mod.incorporar_adicionais_catalogo_departamento(dados, dep_alvo)
        # 3. Validar PRD
        res_prd = mod.validar_utilizadores_prd(dados, dep_alvo)
        # 4. Sincronizar CUA completo
        sucesso_cua = mod.sincronizar_departamento_cua_completo(dados, item_dep, confirmar_execucao=False)

        return {
            "ok": bool(sucesso_cua),
            "subacao": "global",
            "departamento": dep_alvo,
            "sucesso_cua": sucesso_cua,
            "total_incorporadas": res_inc.get("total_incorporadas", 0) if isinstance(res_inc, dict) else 0,
            "message": f"Execução global do departamento '{dep_alvo}' concluída." if sucesso_cua else f"Falha na sincronização CUA de '{dep_alvo}'.",
        }

    return {"ok": False, "message": f"Subação '{subacao}' desconhecida para departamento."}


# =====================================================================
# 3. AUDITORIA DE UTILIZADOR
# =====================================================================

def auditoria_utilizador(username: str, caminho_excel: Optional[str] = None) -> Dict[str, Any]:
    """Executa a Opção 3: Auditoria detalhada do utilizador."""
    u_norm = username.strip().upper()
    if not u_norm:
        return {"ok": False, "message": "ID do utilizador SAP não pode estar vazio."}

    mod = get_projeto_perfil_module()
    caminho = caminho_excel or mod.encontrar_excel_padrao()
    if not caminho or not os.path.exists(caminho):
        return {"ok": False, "status": "ERRO", "message": f"Ficheiro Excel não encontrado: {caminho}"}

    dados = mod.carregar_projeto_perfil(caminho)
    resultado = mod.auditar_utilizador(dados, u_norm)
    return resultado


# =====================================================================
# 4. PESQUISA E ATRIBUIÇÃO DE TRANSAÇÃO
# =====================================================================

def pesquisa_atribuir_transacao(
    tcode: str,
    username: Optional[str] = None,
    simular: bool = False,
    caminho_excel: Optional[str] = None,
) -> Dict[str, Any]:
    """Executa a Opção 4: Pesquisa transação e opcionalmente atribui a utilizador."""
    tc_clean = tcode.strip().upper()
    if not tc_clean:
        return {"ok": False, "message": "Código de transação não pode estar vazio."}

    mod = get_projeto_perfil_module()
    caminho = caminho_excel or mod.encontrar_excel_padrao()
    if not caminho or not os.path.exists(caminho):
        return {"ok": False, "status": "ERRO", "message": f"Ficheiro Excel não encontrado: {caminho}"}

    dados = mod.carregar_projeto_perfil(caminho)

    # 1. Pesquisa de roles do catálogo para a transação
    roles_projeto = dados.tcode_para_roles.get(tc_clean, [])
    if not roles_projeto:
        roles_projeto = dados.tcode_para_roles.get(mod.normalizar_texto(tc_clean), [])

    if not roles_projeto:
        return {
            "ok": True,
            "encontrado": False,
            "tcode": tc_clean,
            "roles": [],
            "message": f"A transação '{tc_clean}' não pertence ao catálogo oficial de funções do projeto.",
        }

    roles_detalhes = [
        {
            "role": r,
            "descricao": dados.roles_simples.get(r, {}).get("descricao", ""),
        }
        for r in roles_projeto
    ]

    # Se nenhum utilizador foi indicado, retorna apenas a pesquisa
    if not username:
        return {
            "ok": True,
            "encontrado": True,
            "tcode": tc_clean,
            "roles": roles_detalhes,
            "total_roles": len(roles_detalhes),
            "message": f"Transação '{tc_clean}' encontrada no projeto com {len(roles_detalhes)} função(ões) associada(s).",
        }

    # Atribuição ao utilizador
    u_clean = username.strip().upper()
    sucesso = mod.executar_fluxo_pesquisa_atribuir_transacao(
        dados=dados,
        caminho_excel=caminho,
        transacao_alvo=tc_clean,
        user_alvo=u_clean,
        simular=simular,
        assumir_sim=True,
    )

    return {
        "ok": bool(sucesso),
        "encontrado": True,
        "tcode": tc_clean,
        "usuario": u_clean,
        "roles": roles_detalhes,
        "simulacao": simular,
        "message": f"Transação '{tc_clean}' atribuída com sucesso ao utilizador '{u_clean}'." if sucesso else f"Falha na atribuição da transação '{tc_clean}' ao utilizador '{u_clean}'.",
    }


# =====================================================================
# 5. CORREÇÃO DE SINCRONIZAÇÃO POSTERIOR
# =====================================================================

def correcao_sincronizacao_posterior(caminho_excel: Optional[str] = None) -> Dict[str, Any]:
    """Executa a Opção 5: Correção de sincronização CUA posterior para utilizadores pendentes."""
    mod = get_projeto_perfil_module()
    caminho = caminho_excel or mod.encontrar_excel_padrao()
    if not caminho or not os.path.exists(caminho):
        return {"ok": False, "status": "ERRO", "message": f"Ficheiro Excel não encontrado: {caminho}"}

    dados = mod.carregar_projeto_perfil(caminho)
    discrepancias = mod.obter_discrepancias_sincronizacao(dados, caminho)

    if not discrepancias:
        return {
            "ok": True,
            "status": "SINCRONIZADO",
            "total_discrepancias": 0,
            "departamentos_pendentes": [],
            "message": "Não existem discrepâncias ou pendências de sincronização CUA. Todos os utilizadores encontram-se 100% sincronizados!",
        }

    total_u = sum(len(ul) for ul in discrepancias.values())
    res_dados = mod.executar_correcao_sincronizacao_posterior(
        dados=dados,
        caminho_excel=caminho,
        assumir_sim=True,
    )

    sucesso = res_dados is not None
    return {
        "ok": sucesso,
        "status": "SUCESSO" if sucesso else "ERRO",
        "total_discrepancias": total_u,
        "departamentos_corrigidos": list(discrepancias.keys()),
        "message": f"Correção de sincronização posterior concluída com sucesso para {total_u} utilizador(es)." if sucesso else "Ocorreram erros durante a sincronização dos utilizadores.",
    }


# =====================================================================
# 6. DIAGNÓSTICO SU53
# =====================================================================

def diagnostico_su53(
    username: str = "",
    target_env: str = "PRD",
    tcode_atribuir: Optional[str] = None,
    caminho_excel: Optional[str] = None,
    departamento: Optional[str] = None,
    apenas_erros: bool = False,
) -> Dict[str, Any]:
    """Executa a Opção 6: Diagnóstico de buffer SU53 via RFC (por utilizador ou por departamento) e fluxo de atribuição."""
    u_clean = (username or "").strip().upper()
    dep_clean = (departamento or "").strip()
    if not u_clean and not dep_clean:
        return {"ok": False, "message": "Indique o ID do utilizador SAP ou o departamento."}

    env_clean = "QAD" if target_env.strip().upper() in ("QAS", "QAD") else "PRD"
    mod_su53 = get_pesquisa_su53_module()
    caminho = caminho_excel or mod_su53.CAMINHO_EXCEL_PADRAO

    if dep_clean and not u_clean:
        caminho_proj = caminho
        if not caminho_proj or not os.path.exists(caminho_proj):
            mod = get_projeto_perfil_module()
            caminho_proj = mod.encontrar_excel_padrao()
        if not caminho_proj or not os.path.exists(caminho_proj):
            return {"ok": False, "message": f"Ficheiro Excel do projeto não encontrado: {caminho_proj}"}

        is_todos = dep_clean.upper() in ("TODOS", "ALL", "*")
        raw_parts = [] if is_todos else [p.strip() for p in dep_clean.split(",") if p.strip()]
        resolved_deps: list[str] = []
        seen_users: set[str] = set()
        users_to_check: list[dict[str, str]] = []
        norm_fn = getattr(mod_su53, "normalizar_texto", lambda v: str(v or "").strip().upper())

        # Leitura leve (read_only=True) de CONTROLO e Proposta Ativa (evita carregar o livro inteiro e Projeto Perfil.py)
        leitura_rapida_ok = False
        try:
            import openpyxl
            wb_ro = openpyxl.load_workbook(caminho_proj, read_only=True, data_only=True)
            controlo_map: dict[str, str] = {}
            todos_deps_controlo: list[str] = []
            if "CONTROLO" in wb_ro.sheetnames:
                ws_c = wb_ro["CONTROLO"]
                for idx, row in enumerate(ws_c.iter_rows(min_row=2, values_only=True), start=2):
                    if row and row[0]:
                        dep_nome = str(row[0]).strip()
                        controlo_map[str(idx)] = dep_nome
                        if dep_nome:
                            todos_deps_controlo.append(dep_nome)

            if is_todos:
                alvos_norm = list(todos_deps_controlo)
            else:
                alvos_norm = []
                for part in raw_parts:
                    dep_alvo_part = controlo_map.get(part, part) if part.isdigit() else part
                    if dep_alvo_part:
                        alvos_norm.append(dep_alvo_part)

            if "Proposta Ativa" in wb_ro.sheetnames and alvos_norm:
                ws_pa = wb_ro["Proposta Ativa"]
                alvos_by_norm = {norm_fn(a): a for a in alvos_norm if norm_fn(a)}
                encontrados_norm: set[str] = set()
                for row in ws_pa.iter_rows(min_row=2, values_only=True):
                    if not row or not row[0]:
                        continue
                    uid = str(row[0] or "").strip().upper()
                    nome_u = str(row[2] or "").strip() if len(row) > 2 else ""
                    dep4 = str(row[4] or "").strip() if len(row) > 4 else ""
                    dep6 = str(row[6] or "").strip() if len(row) > 6 else ""
                    match_key = None
                    for cand in (dep6, dep4):
                        cn = norm_fn(cand)
                        if cn and cn in alvos_by_norm:
                            match_key = cn
                            break
                    if match_key:
                        encontrados_norm.add(match_key)
                        if uid and uid not in seen_users:
                            seen_users.add(uid)
                            users_to_check.append({"usuario": uid, "nome": nome_u})
                resolved_deps = [alvos_by_norm[k] for k in alvos_by_norm if k in encontrados_norm]
                leitura_rapida_ok = True
            wb_ro.close()
        except Exception:
            leitura_rapida_ok = False

        if not leitura_rapida_ok:
            mod = get_projeto_perfil_module()
            dados = mod.carregar_projeto_perfil(caminho_proj)
            fallback_parts = (
                [str(c.get("departamento") or "").strip() for c in dados.controlo if str(c.get("departamento") or "").strip()]
                if is_todos
                else raw_parts
            )
            for part in fallback_parts:
                dep_alvo = part
                if dep_alvo.isdigit():
                    item_match = next((c for c in dados.controlo if str(c.get("linha")) == dep_alvo), None)
                    if item_match:
                        dep_alvo = str(item_match.get("departamento") or dep_alvo)
                analise = mod.analisar_departamento_proposta(dados, dep_alvo)
                if not analise.get("encontrado"):
                    if len(fallback_parts) == 1:
                        return {
                            "ok": False,
                            "modo": "departamento",
                            "departamento": dep_alvo,
                            "message": analise.get("mensagem", f"Departamento '{dep_alvo}' não encontrado na folha Proposta Ativa."),
                        }
                    continue
                resolved_deps.append(dep_alvo)
                for u_row in (analise.get("usuarios", []) or []):
                    uid = str(u_row.get("usuario") or "").strip().upper()
                    if uid and uid not in seen_users:
                        seen_users.add(uid)
                        users_to_check.append({"usuario": uid, "nome": str(u_row.get("nome") or "").strip()})

        if not resolved_deps:
            return {
                "ok": False,
                "modo": "departamento",
                "departamento": dep_clean,
                "message": f"Nenhum departamento válido encontrado para '{dep_clean}'.",
            }
        dep_alvo = resolved_deps[0] if len(resolved_deps) == 1 else f"{len(resolved_deps)} departamentos ({', '.join(resolved_deps[:3])}{'...' if len(resolved_deps) > 3 else ''})"

        tcodes_all: list[dict[str, Any]] = []
        objetos_all: list[dict[str, Any]] = []
        usuarios_resumo: list[dict[str, Any]] = []
        total_erros_all = 0

        # Pool limitado de conexões RFC (1 conexão por thread) + IV_FROM no início do dia UTC
        from concurrent.futures import ThreadPoolExecutor
        import threading
        from decimal import Decimal
        from datetime import datetime as _dt, timezone as _tz

        hoje_local_str = _dt.now().astimezone().strftime("%d.%m.%Y")
        calc_iv_from = getattr(mod_su53, "calcular_iv_from_hoje_utc", None)
        if callable(calc_iv_from):
            iv_from_hoje = calc_iv_from()
        else:
            inicio_utc = _dt.now().astimezone().replace(hour=0, minute=0, second=0, microsecond=0).astimezone(_tz.utc)
            iv_from_hoje = Decimal(inicio_utc.strftime("%Y%m%d%H%M%S"))

        rfc_params: Optional[dict[str, Any]] = None
        pyrfc_conn_cls = None
        try:
            from pyrfc import Connection as _PyrfcConn
            from sap_rfc._rfc_common import build_connection_params_for as _build_params, find_project_root as _find_root, load_project_env as _load_env
            _load_env(_find_root())
            rfc_params = _build_params(env_clean)
            pyrfc_conn_cls = _PyrfcConn
        except Exception:
            rfc_params = None

        tls = threading.local()
        opened_conns: list[Any] = []
        conns_lock = threading.Lock()

        def _get_thread_conn() -> Any:
            if rfc_params is None or pyrfc_conn_cls is None:
                return None
            conn = getattr(tls, "conn", None)
            if conn is None:
                conn = pyrfc_conn_cls(**rfc_params)
                tls.conn = conn
                with conns_lock:
                    opened_conns.append(conn)
            return conn

        def _consultar_utilizador(u_item: dict[str, str]) -> dict[str, Any]:
            uid = u_item["usuario"]
            try:
                conn_t = _get_thread_conn()
                if conn_t is not None:
                    res_rfc = conn_t.call(
                        "SUSR_USER_SU53_READ",
                        IV_BNAME=uid,
                        IV_ALL_SERVERS="X",
                        IV_FROM=iv_from_hoje,
                    )
                    entries = res_rfc.get("ET_USR07_EXT", []) or []
                    erros_u = []
                    for e in entries:
                        rc = int(e.get("RC", 0))
                        if rc <= 0:
                            continue
                        ts_dec = e.get("TIMESTAMP", 0)
                        dt_fmt = mod_su53.converter_utc_para_local(ts_dec)
                        if not str(dt_fmt).startswith(hoje_local_str):
                            continue
                        campos_valores = []
                        for i in range(1, 10):
                            f_name = str(e.get(f"FIEL{i}", "") or "").strip()
                            v_val = str(e.get(f"VAL{i:02d}", "") or "").strip()
                            if f_name:
                                campos_valores.append((f_name, v_val))
                        if e.get("FIEL0"):
                            campos_valores.append((str(e.get("FIEL0", "") or "").strip(), str(e.get("VAL10", "") or "").strip()))
                        tcode_f = next((v for f, v in campos_valores if f == "TCD"), "")
                        if not tcode_f and str(e.get("OBJCT", "") or "").strip() == "S_TCODE":
                            tcode_f = str(e.get("VAL01", "") or "").strip()
                        erros_u.append({
                            "timestamp": ts_dec,
                            "data_hora": dt_fmt,
                            "servidor": str(e.get("INSTANCE", "") or "").strip(),
                            "objeto": str(e.get("OBJCT", "") or "").strip(),
                            "rc": rc,
                            "programa": str(e.get("ABAPPROG", "") or "").strip(),
                            "linha": e.get("ABAPLINE", 0),
                            "tcode_falha": tcode_f,
                            "aplicacao": str(e.get("APP_NAME", "") or e.get("TCODE", "") or tcode_f or "").strip(),
                            "campos": campos_valores,
                            "descricao": str(e.get("OTEXT", "") or "").strip(),
                        })
                else:
                    erros_u = mod_su53.consultar_erros_su53_rfc(uid, target_env=env_clean, silencioso=True)
                return {"u_item": u_item, "erros": erros_u, "erro_rfc": None}
            except Exception as exc:
                return {"u_item": u_item, "erros": [], "erro_rfc": str(exc)}

        max_workers = min(4, max(1, len(users_to_check)))
        try:
            if max_workers == 1:
                resultados_brutos = [_consultar_utilizador(u) for u in users_to_check]
            else:
                with ThreadPoolExecutor(max_workers=max_workers) as executor:
                    resultados_brutos = list(executor.map(_consultar_utilizador, users_to_check))
        finally:
            for c_open in opened_conns:
                try:
                    c_open.close()
                except Exception:
                    pass

        gov_fn = getattr(mod_su53, "validar_restricao_seguranca_objeto", None)
        for item_res in resultados_brutos:
            u_item = item_res["u_item"]
            uid = u_item["usuario"]
            if item_res["erro_rfc"]:
                usuarios_resumo.append({
                    "usuario": uid,
                    "nome": u_item["nome"],
                    "total_erros": 0,
                    "total_transacoes": 0,
                    "total_objetos": 0,
                    "erro_rfc": item_res["erro_rfc"],
                })
                continue

            erros_u = item_res["erros"]
            total_erros_all += len(erros_u)
            trans_u, objs_u = mod_su53.agrupar_erros_para_analise(erros_u)

            for t in trans_u:
                tc = t.get("tcode_falha")
                tcodes_all.append({
                    "usuario": uid,
                    "tcode": tc,
                    "rc": t.get("rc"),
                    "data": t.get("data"),
                    "hora": t.get("hora"),
                    "sugestao_role": None,
                    "roles_encontradas": [],
                })

            for o in objs_u:
                obj_nome = o.get("objeto")
                motivo_gov = gov_fn(obj_nome) if callable(gov_fn) else None
                objetos_all.append({
                    "usuario": uid,
                    "aplicacao": o.get("aplicacao") or "",
                    "nome_aplicacao": o.get("nome_aplicacao") or "",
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
                    "funcoes_proposta": [],
                    "funcao_proposta": None,
                    "bloqueado_governanca": bool(motivo_gov),
                    "motivo_governanca": motivo_gov,
                })

            usuarios_resumo.append({
                "usuario": uid,
                "nome": u_item["nome"],
                "total_erros": len(erros_u),
                "total_transacoes": len(trans_u),
                "total_objetos": len(objs_u),
            })

        users_with_errors = sum(1 for u in usuarios_resumo if u["total_erros"] > 0)
        resumo_out = (
            [u for u in usuarios_resumo if u["total_erros"] > 0 or u.get("erro_rfc")]
            if apenas_erros
            else usuarios_resumo
        )
        payload: Dict[str, Any] = {
            "ok": True,
            "modo": "departamento",
            "departamento": dep_alvo,
            "usuario": f"Depto: {dep_alvo}",
            "target_env": env_clean,
            "total_usuarios": len(users_to_check),
            "total_usuarios_com_erros": users_with_errors,
            "total_erros": total_erros_all,
            "total_erros_buffer": total_erros_all,
            "total_transacoes": len(tcodes_all),
            "total_objetos": len(objetos_all),
            "usuarios_resumo": resumo_out,
            "transacoes": tcodes_all,
            "objetos": objetos_all,
            "message": f"Diagnóstico SU53 concluído para o departamento '{dep_alvo}' em {env_clean}: {len(users_to_check)} utilizadores analisados, {users_with_errors} com falhas ({len(tcodes_all)} transações e {len(objetos_all)} objetos).",
        }
        if not apenas_erros:
            payload["transacoes_bloqueadas"] = tcodes_all
            payload["objetos_em_falta"] = objetos_all
        return payload

    if tcode_atribuir:
        tc_alvo = tcode_atribuir.strip().upper()
        try:
            mod_su53.executar_atribuicao_transacao(
                caminho_excel=caminho,
                usuario=u_clean,
                tcode_escolhido=tc_alvo,
                target_env=env_clean,
            )
            return {
                "ok": True,
                "usuario": u_clean,
                "target_env": env_clean,
                "tcode_atribuido": tc_alvo,
                "message": f"Transação '{tc_alvo}' atribuída com sucesso ao utilizador '{u_clean}' em {env_clean}.",
            }
        except Exception as exc:
            return {"ok": False, "message": f"Erro ao atribuir transação: {exc}"}

    try:
        erros = mod_su53.consultar_erros_su53_rfc(u_clean, target_env=env_clean)
    except Exception as exc:
        return {"ok": False, "message": f"Falha ao consultar buffer SU53 via RFC: {exc}"}

    transacoes, objetos = mod_su53.agrupar_erros_para_analise(erros)

    # Identificar sugestões do projeto para transações bloqueadas
    tcodes_detalhes = []
    for t in transacoes:
        tc = t.get("tcode_falha")
        sug_role = None
        roles_encontradas = []
        if os.path.exists(caminho):
            try:
                roles_encontradas = mod_su53.buscar_funcao_individual_para_transacao(
                    caminho_excel=caminho,
                    tcode=tc,
                    usuario=u_clean,
                )
                if roles_encontradas:
                    sug_role = roles_encontradas[0].get("role")
            except Exception:
                pass
        tcodes_detalhes.append({
            "tcode": tc,
            "rc": t.get("rc"),
            "data": t.get("data"),
            "hora": t.get("hora"),
            "sugestao_role": sug_role,
            "roles_encontradas": roles_encontradas,
        })

    objetos_enriquecidos = [
        mod_su53.enriquecer_objeto_com_proposta(o, caminho, u_clean)
        for o in objetos
    ]
    gov_fn = getattr(mod_su53, "validar_restricao_seguranca_objeto", None)
    objetos_detalhes = []
    for o in objetos_enriquecidos:
        obj_nome = o.get("objeto")
        motivo_gov = gov_fn(obj_nome) if callable(gov_fn) else None
        objetos_detalhes.append({
            "aplicacao": o.get("aplicacao") or "",
            "nome_aplicacao": o.get("nome_aplicacao") or "",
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
            "funcoes_proposta": o.get("funcoes_proposta") or [],
            "funcao_proposta": o.get("funcao_proposta"),
            "bloqueado_governanca": bool(motivo_gov),
            "motivo_governanca": motivo_gov,
            "relatorio": mod_su53.formatar_relatorio_erro_aplicacao(o),
        })

    total_erros_count = len(erros)
    payload_u: Dict[str, Any] = {
        "ok": True,
        "usuario": u_clean,
        "target_env": env_clean,
        "total_erros": total_erros_count,
        "total_erros_buffer": total_erros_count,
        "total_transacoes": len(tcodes_detalhes),
        "total_objetos": len(objetos_detalhes),
        "transacoes": tcodes_detalhes,
        "objetos": objetos_detalhes,
        "message": f"Diagnóstico SU53 concluído para {u_clean} em {env_clean}. {len(tcodes_detalhes)} transações e {len(objetos_detalhes)} objetos com falha.",
    }
    if not apenas_erros:
        payload_u["transacoes_bloqueadas"] = tcodes_detalhes
        payload_u["objetos_em_falta"] = objetos_detalhes
    return payload_u


def atribuir_objetos_e_funcoes_su53(
    username: str,
    target_env: str = "PRD",
    caminho_excel: Optional[str] = None,
    tipo_atualizacao: str = "ambos",
) -> Dict[str, Any]:
    """Atribui as funções individuais correspondentes às transações bloqueadas na função composta
    do utilizador (no Excel e no SAP via RFC), e/ou registra os objetos de autorização em falta
    na folha PFCG_AUTHORITY vinculados à função sugerida na Proposta.
    tipo_atualizacao: 'transacoes', 'objetos' ou 'ambos'."""
    import openpyxl
    import shutil
    from datetime import datetime

    modo = str(tipo_atualizacao or "ambos").strip().lower()
    if modo not in ("transacoes", "objetos", "ambos"):
        modo = "ambos"
    incluir_transacoes = modo in ("transacoes", "ambos")
    incluir_objetos = modo in ("objetos", "ambos")

    u_clean = username.strip().upper()
    if not u_clean:
        return {"ok": False, "message": "ID do utilizador SAP não pode estar vazio."}

    env_clean = "QAD" if target_env.strip().upper() in ("QAS", "QAD") else "PRD"
    mod_su53 = get_pesquisa_su53_module()
    caminho = caminho_excel or mod_su53.CAMINHO_EXCEL_PADRAO

    if not os.path.exists(caminho):
        return {"ok": False, "message": f"Ficheiro Excel não encontrado: {caminho}"}

    # 1. Obter diagnóstico SU53 mais recente
    try:
        erros = mod_su53.consultar_erros_su53_rfc(u_clean, target_env=env_clean)
    except Exception as exc:
        return {"ok": False, "message": f"Falha ao consultar buffer SU53 via RFC: {exc}"}

    transacoes, objetos = mod_su53.agrupar_erros_para_analise(erros)

    # 2. Localizar dados do utilizador na Proposta Ativa
    dados_user = mod_su53.obter_dados_utilizador_proposta_ativa(caminho, u_clean)
    comp_role = ""
    departamento = ""
    if dados_user:
        comp_role = dados_user.get("composite_role") or ""
        departamento = dados_user.get("departamento") or ""

    # Se não tiver composta na Proposta Ativa, buscar no SAP PRD
    if not comp_role:
        try:
            from sap_rfc.connection import Connection, build_connection_params_for
            from sap_rfc.guards import make_write_guard
            from sap_rfc.table_reader import read_table

            params = build_connection_params_for(env_clean)
            conn = Connection(**params)
            guard = make_write_guard(("RFC_PING", "RFC_READ_TABLE"), ("AGR_USERS",))
            rows = read_table(
                conn, guard, table_name="AGR_USERS", fields=["AGR_NAME"],
                options=[{"TEXT": f"UNAME = '{u_clean}'"}], rowcount=50
            )
            conn.close()
            for r in rows:
                r_name = r[0].strip().upper()
                if r_name.startswith("Z_BR_") or "COMP" in r_name:
                    comp_role = r_name
                    break
            if not comp_role and rows:
                comp_role = rows[0][0].strip().upper()
        except Exception:
            pass

    if not comp_role:
        comp_role = f"Z_COMP_{u_clean}"

    # Fazer backup do Excel antes de quaisquer alterações
    backup_dir = os.path.join(os.path.dirname(caminho), "output")
    os.makedirs(backup_dir, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_file = os.path.join(backup_dir, f"backup_su53_atribuir_{ts}_{os.path.basename(caminho)}")
    try:
        shutil.copy2(caminho, backup_file)
    except Exception:
        pass

    funcoes_atribuidas = []
    roles_mapeadas = []
    roles_associadas_processadas = set()
    nome_sheet_dep = mod_su53.resolver_nome_sheet_departamento(caminho, departamento) if departamento else None

    def _associar_funcao_composta(sgl_role_raw: str, tcode_origem: str = "", mensagem: str = "Atribuída à função composta e ajustada no SAP") -> None:
        sgl_norm = str(sgl_role_raw or "").strip().upper()
        if not sgl_norm:
            return
        if sgl_norm not in roles_mapeadas:
            roles_mapeadas.append(sgl_norm)
        if sgl_norm in roles_associadas_processadas:
            return
        roles_associadas_processadas.add(sgl_norm)

        tc_ref = str(tcode_origem or "").strip().upper()
        res_excel = {"ok": False}
        if dados_user and nome_sheet_dep:
            try:
                res_excel = mod_su53.aplicar_alteracoes_excel(
                    caminho_excel=caminho,
                    dados_user=dados_user,
                    tcode=tc_ref,
                    single_role=sgl_norm,
                    nome_sheet_dep=nome_sheet_dep
                )
            except Exception as exc_ex:
                res_excel = {"ok": False, "erro": str(exc_ex)}

        res_sap = {"ok": False}
        try:
            res_sap = mod_su53.sincronizar_sap_rfc(
                env=env_clean,
                composite_role=comp_role,
                single_role=sgl_norm,
                usuario=u_clean,
                tcode=tc_ref or None,
            )
        except Exception as exc_sap:
            res_sap = {"ok": False, "erro": str(exc_sap)}

        funcoes_atribuidas.append({
            "tcode": tc_ref,
            "role": sgl_norm,
            "composta": comp_role,
            "excel": res_excel.get("ok", False),
            "sap": res_sap.get("ok", False),
            "mensagem": mensagem,
        })

    # 3. Atribuir funções individuais correspondentes às transações bloqueadas
    if incluir_transacoes:
        for t in transacoes:
            tc = t.get("tcode_falha")
            if not tc:
                continue
            try:
                roles_enc = mod_su53.buscar_funcao_individual_para_transacao(
                    caminho_excel=caminho, tcode=tc, usuario=u_clean
                )
                sgl_role = roles_enc[0].get("role") if roles_enc else None
            except Exception:
                sgl_role = None

            if sgl_role:
                _associar_funcao_composta(sgl_role, tcode_origem=tc)

    # 3B. Enriquecer objetos em falta com a função sugerida na Proposta (com cache por aplicação) e verificar/associar à composta
    objetos_proibidos = set(getattr(mod_su53, "OBJETOS_PROIBIDOS_ATUALIZACAO", set()) or set()) | {
        "S_TABU_DIS",
        "S_TABU_NAM",
    }
    validar_seguranca_fn = getattr(mod_su53, "validar_restricao_seguranca_objeto", None)
    eh_table_view_fn = getattr(
        mod_su53,
        "eh_funcao_table_view",
        lambda r: str(r or "").strip().upper().startswith("Z_") and str(r or "").strip().upper().endswith("_TABLE_VIEW"),
    )
    objetos_enriquecidos = []
    cache_proposta_app: Dict[tuple, Dict[str, Any]] = {}
    if incluir_objetos:
        for o in objetos:
            app_key = (
                str(o.get("aplicacao") or "").strip().upper(),
                str(o.get("tcode_falha") or "").strip().upper(),
            )
            if app_key in cache_proposta_app:
                cached = cache_proposta_app[app_key]
                o_enr = dict(o)
                o_enr["nome_aplicacao"] = cached.get("nome_aplicacao", "")
                o_enr["funcoes_proposta"] = cached.get("funcoes_proposta", [])
                o_enr["funcao_proposta"] = cached.get("funcao_proposta")
            else:
                try:
                    o_enr = mod_su53.enriquecer_objeto_com_proposta(o, caminho, u_clean)
                except Exception:
                    o_enr = dict(o)
                cache_proposta_app[app_key] = {
                    "nome_aplicacao": o_enr.get("nome_aplicacao", ""),
                    "funcoes_proposta": o_enr.get("funcoes_proposta", []),
                    "funcao_proposta": o_enr.get("funcao_proposta"),
                }
            objetos_enriquecidos.append(o_enr)

            obj_nome_chk = str(o_enr.get("objeto") or "").strip().upper()
            if not obj_nome_chk or obj_nome_chk in objetos_proibidos:
                continue

            fp = o_enr.get("funcao_proposta") or {}
            role_sugerida = str(fp.get("role") or "").strip().upper()
            if not role_sugerida:
                fps = o_enr.get("funcoes_proposta") or []
                if fps and isinstance(fps[0], dict):
                    role_sugerida = str(fps[0].get("role") or "").strip().upper()

            if role_sugerida:
                if validar_seguranca_fn and validar_seguranca_fn(obj_nome_chk, role_sugerida, o_enr.get("campos_relevantes")):
                    continue
                if obj_nome_chk in ("S_TABU_DIS", "S_TABU_NAM") and eh_table_view_fn(role_sugerida):
                    continue
                app_origem = str(o_enr.get("aplicacao") or o_enr.get("tcode_falha") or "").strip().upper()
                _associar_funcao_composta(
                    role_sugerida,
                    tcode_origem=app_origem,
                    mensagem="Função sugerida na Proposta verificada/associada à composta e ajustada no SAP",
                )

    # Fallback apenas quando um objeto não tem função sugerida na Proposta
    single_role_fallback = roles_mapeadas[0] if roles_mapeadas else (
        dados_user.get("funcoes_existentes", [""])[0]
        if dados_user and dados_user.get("funcoes_existentes")
        else comp_role
    )

    # 4. Atribuir os objetos de autorização em falta na folha PFCG_AUTHORITY
    objetos_atribuidos = []
    if incluir_objetos and objetos_enriquecidos:
        try:
            wb = openpyxl.load_workbook(caminho)
            if "PFCG_AUTHORITY" in wb.sheetnames:
                ws_auth = wb["PFCG_AUTHORITY"]
                max_id = 0
                for r in range(2, ws_auth.max_row + 1):
                    v_id = ws_auth.cell(row=r, column=1).value
                    try:
                        num_id = int(v_id)
                        if num_id > max_id:
                            max_id = num_id
                    except Exception:
                        pass

                for o in objetos_enriquecidos:
                    obj_nome = str(o.get("objeto") or "").strip().upper()
                    obj_desc = str(o.get("descricao") or "").strip()
                    if not obj_nome:
                        continue

                    fp = o.get("funcao_proposta") or {}
                    role_obj = str(fp.get("role") or "").strip().upper()
                    if not role_obj:
                        fps = o.get("funcoes_proposta") or []
                        if fps and isinstance(fps[0], dict):
                            role_obj = str(fps[0].get("role") or "").strip().upper()
                    if not role_obj:
                        role_obj = str(single_role_fallback or comp_role).strip().upper()

                    campos_dict = {f: v for f, v in (o.get("campos_relevantes") or [])}
                    actvt_val = str(campos_dict.get("ACTVT") or campos_dict.get("PS_ACTVT") or "").strip()
                    ktokd_val = str(campos_dict.get("KTOKD") or "").strip() or None
                    rltyp_val = str(campos_dict.get("RLTYP") or "").strip() or None

                    motivo_bloqueio = (
                        validar_seguranca_fn(obj_nome, role_obj, campos_dict)
                        if validar_seguranca_fn
                        else None
                    )
                    if not motivo_bloqueio and obj_nome in ("S_TABU_DIS", "S_TABU_NAM") and eh_table_view_fn(role_obj):
                        motivo_bloqueio = (
                            f"VIOLAÇÃO EWA S4P 11.2.5.2.1: Proibido atribuir {obj_nome} em {role_obj} "
                            f"(padrão Z_*_TABLE_VIEW). Só pode ser atribuído manualmente pela equipa de autorizações SAP."
                        )

                    if obj_nome in objetos_proibidos or motivo_bloqueio:
                        objetos_atribuidos.append({
                            "objeto": obj_nome,
                            "descricao": obj_desc,
                            "role": role_obj,
                            "composta": comp_role,
                            "actvt": actvt_val,
                            "status": "BLOQUEADO_SEGURANCA",
                            "motivo": motivo_bloqueio or (
                                f"Objeto {obj_nome} bloqueado para atribuição automática — só pode ser atribuído manualmente pela equipa de autorizações SAP."
                            ),
                        })
                        continue

                    # Verificar se já existe na folha para idempotência
                    ja_existe = False
                    for r in range(2, ws_auth.max_row + 1):
                        c_comp = str(ws_auth.cell(row=r, column=2).value or "").strip().upper()
                        c_sgl = str(ws_auth.cell(row=r, column=4).value or "").strip().upper()
                        c_obj = str(ws_auth.cell(row=r, column=6).value or "").strip().upper()
                        c_act = str(ws_auth.cell(row=r, column=8).value or "").strip()
                        if c_comp == comp_role.upper() and c_sgl == role_obj.upper() and c_obj == obj_nome:
                            if not actvt_val or c_act == actvt_val:
                                ja_existe = True
                                break

                    if not ja_existe:
                        max_id += 1
                        ws_auth.append([
                            max_id,
                            comp_role.strip().upper(),
                            dados_user.get("nome", "") if dados_user else "ATRIBUIDO SU53",
                            role_obj,
                            obj_desc or role_obj,
                            obj_nome,
                            ktokd_val,
                            actvt_val or None,
                            rltyp_val,
                            "Criado",
                            "Atribuído via diagnóstico SU53",
                            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "Validado",
                            "Validado",
                            None
                        ])
                        objetos_atribuidos.append({
                            "objeto": obj_nome,
                            "descricao": obj_desc,
                            "role": role_obj,
                            "composta": comp_role,
                            "actvt": actvt_val,
                            "status": "REGISTADO",
                        })
                    else:
                        objetos_atribuidos.append({
                            "objeto": obj_nome,
                            "descricao": obj_desc,
                            "role": role_obj,
                            "composta": comp_role,
                            "actvt": actvt_val,
                            "status": "JA_EXISTIA",
                        })

                import zipfile
                tmp_save = f"{caminho}.tmp_{os.getpid()}.xlsx"
                try:
                    wb.save(tmp_save)
                    wb.close()
                    if not zipfile.is_zipfile(tmp_save):
                        raise RuntimeError("Ficheiro Excel temporário gerado é inválido.")
                    os.replace(tmp_save, caminho)
                except Exception:
                    try:
                        wb.close()
                    except Exception:
                        pass
                    if os.path.exists(tmp_save):
                        try:
                            os.remove(tmp_save)
                        except Exception:
                            pass
                    raise
        except Exception as exc_auth:
            return {
                "ok": False,
                "message": f"Erro ao registar na folha PFCG_AUTHORITY: {exc_auth}",
                "funcoes_atribuidas": funcoes_atribuidas,
            }

    single_role_alvo = single_role_fallback
    if modo == "transacoes":
        resumo_msg = f"Atribuição de transações concluída para {u_clean} ({env_clean}): {len(funcoes_atribuidas)} função(ões) associada(s) a {comp_role}."
    elif modo == "objetos":
        resumo_msg = f"Atribuição de objetos concluída para {u_clean} ({env_clean}): {len(funcoes_atribuidas)} função(ões) associada(s) a {comp_role} e {len(objetos_atribuidos)} objeto(s) tratado(s) em PFCG_AUTHORITY."
    else:
        resumo_msg = f"Atribuição concluída para {u_clean} ({env_clean}): {len(funcoes_atribuidas)} função(ões) associada(s) a {comp_role} e {len(objetos_atribuidos)} objeto(s) registado(s) em PFCG_AUTHORITY."

    return {
        "ok": True,
        "usuario": u_clean,
        "composite_role": comp_role,
        "target_env": env_clean,
        "tipo_atualizacao": modo,
        "single_role_alvo": single_role_alvo,
        "funcoes_atribuidas": funcoes_atribuidas,
        "objetos_atribuidos": objetos_atribuidos,
        "total_funcoes_atribuidas": len(funcoes_atribuidas),
        "total_objetos_atribuidos": len(objetos_atribuidos),
        "message": resumo_msg,
    }

