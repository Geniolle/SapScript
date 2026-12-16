# -*- coding: utf-8 -*-
"""
Geração de relatórios estruturados (Markdown e JSON) para o SU53_AGENT.

Segue estritamente as regras de relatório:
  - Resumo executivo completo
  - Tabela de resumo por departamento
  - Detalhamento das novas falhas (com agrupamento auxiliar quando útil)
  - Análise técnica objetiva (sem alterações SAP e sem recomendar concessões indiscriminadas)
  - Secção separada de erros técnicos de execução
  - Mensagem "Nenhuma nova falha de autorização identificada nesta execução."
    APENAS quando a pesquisa tiver sido concluída integralmente e sem novas falhas.
"""

from __future__ import annotations

import json
from collections import defaultdict
from pathlib import Path
from typing import Any, Dict, List, Tuple

from sap_rfc.su53_agent_history import (
    CLASSIFICACAO_NOVA,
    CLASSIFICACAO_RECORRENTE,
    CLASSIFICACAO_SEM_ALTERACAO,
)


MENSAGEM_NENHUMA_NOVA_FALHA = "Nenhuma nova falha de autorização identificada nesta execução."

# Objetos críticos que exigem revisão manual estrita na governança do projeto
OBJETOS_CRITICOS_GOVERNANCA = {
    "M_EINK_FRG",
    "F_KNA1_BUK",
    "S_TABU_DIS",
    "S_TABU_NAM",
}

OBJETOS_TABELA_RESTRITOS = {
    "S_TABU_DIS",
    "S_TABU_NAM",
}


def _eh_funcao_table_view(role: str) -> bool:
    r_norm = str(role or "").strip().upper()
    return r_norm.startswith("Z_") and r_norm.endswith("_TABLE_VIEW")

DESCRICAO_RC = {
    4: "Falha de verificação de autorização (RC=4: valor ou campo não autorizado nas funções ativas).",
    12: "Ausência completa de autorização para o objeto/transação verificado (RC=12).",
}


def _md_escape(value: Any) -> str:
    text = str(value if value is not None else "").replace("\r", " ").replace("\n", " ").strip()
    return text.replace("|", "\\|")


def _format_campos(campos: List[Dict[str, str]] | List[Tuple[str, str]] | None) -> str:
    parts: List[str] = []
    for item in campos or []:
        if isinstance(item, dict):
            f_name = str(item.get("campo") or "").strip()
            f_val = str(item.get("valor") or "").strip()
        elif isinstance(item, (list, tuple)) and len(item) >= 2:
            f_name = str(item[0] or "").strip()
            f_val = str(item[1] or "").strip()
        else:
            continue
        if f_name and f_name.upper() != "DUMMYFIELD":
            parts.append(f"`{f_name}={f_val}`")
    return ", ".join(parts) if parts else "_Não disponibilizado_"


def _build_technical_analysis(novas_falhas: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Agrupa novas falhas por (objeto, transacao) para análise técnica objetiva."""
    grupos: Dict[Tuple[str, str], List[Dict[str, Any]]] = defaultdict(list)
    for f in novas_falhas:
        obj = str(f.get("objeto") or "").strip().upper()
        tc = str(f.get("transacao") or "").strip().upper()
        grupos[(obj, tc)].append(f)

    analises: List[Dict[str, Any]] = []
    for (obj, tc), itens in sorted(grupos.items()):
        sample = itens[0]
        rc = int(sample.get("rc") or 0)
        descricao_obj = str(sample.get("descricao_objeto") or "").strip()
        descricao_tc = str(sample.get("descricao_transacao") or "").strip()
        departamentos = sorted({str(i.get("departamento") or "") for i in itens if i.get("departamento")})
        utilizadores = sorted({str(i.get("usuario") or "") for i in itens if i.get("usuario")})
        funcoes_matriz = sorted({
            str(r.get("role") or "").strip()
            for i in itens
            for r in (i.get("funcoes_matriz_referencia") or [])
            if isinstance(r, dict) and r.get("role")
        })
        funcoes_table_view_bloqueadas = (
            [r for r in funcoes_matriz if _eh_funcao_table_view(r)]
            if obj in OBJETOS_TABELA_RESTRITOS
            else []
        )
        if obj in OBJETOS_TABELA_RESTRITOS:
            funcoes_matriz = [r for r in funcoes_matriz if not _eh_funcao_table_view(r)]

        if obj == "S_TCODE":
            causa = (
                f"O utilizador tentou iniciar a transação `{tc}` sem possuir autorização "
                f"no objeto `S_TCODE` (RC={rc}) através das suas funções ativas."
            )
            processo = f"Transação `{tc}`" + (f" ({descricao_tc})" if descricao_tc else "")
        else:
            causa = (
                f"Verificação falhada no objeto de autorização `{obj}`"
                + (f" ({descricao_obj})" if descricao_obj else "")
                + f" com código de retorno RC={rc}. "
                + DESCRICAO_RC.get(rc, "Valor/campo solicitado não coberto pelas funções ativas do utilizador.")
            )
            processo = (
                f"Transação/Aplicação `{tc}`" + (f" ({descricao_tc})" if descricao_tc else "")
                if tc
                else (f"Programa ABAP `{sample.get('programa')}`" if sample.get("programa") else "Processo não especificado na origem")
            )

        if obj in OBJETOS_TABELA_RESTRITOS:
            bloqueio_tv = (
                f" Recomendação bloqueada para {', '.join(f'`{r}`' for r in funcoes_table_view_bloqueadas)} "
                f"(proibido em funções `Z_*_TABLE_VIEW`)."
                if funcoes_table_view_bloqueadas
                else ""
            )
            recomendacao = (
                f"BLOQUEIO DE SEGURANÇA (Compliance EWA S4P 11.2.5.2.1): O objeto `{obj}` NÃO pode ser atribuído "
                f"a funções `Z_*_TABLE_VIEW` (nem `S_TABU_DIS` com `DICBERCLS=*` ou `ACTVT=*/02` em `Z_BASIS_BASE`)."
                f"{bloqueio_tv} Este objeto só pode ser revisto e atribuído manualmente pela equipa de autorizações SAP."
            )
        elif obj in OBJETOS_CRITICOS_GOVERNANCA:
            recomendacao = (
                f"Objeto sensível de governança (`{obj}`). Encaminhar para revisão manual da equipa de "
                f"Segurança/Autorizações SAP e aprovação do responsável funcional antes de qualquer ajuste. "
                f"Só pode ser atribuído manualmente; não efetuar atribuição automática nem concessão ampla."
            )
        else:
            ref_txt = (
                f" Verificar como referência na matriz de perfis: {', '.join(f'`{r}`' for r in funcoes_matriz[:5])}."
                if funcoes_matriz
                else ""
            )
            recomendacao = (
                f"Validar com a equipa funcional/autorizações se o acesso ao objeto `{obj}` "
                f"(com os campos/valores estritamente necessários) corresponde às funções do posto de trabalho "
                f"no(s) departamento(s) {', '.join(departamentos) or 'afetado(s)'}.{ref_txt} "
                f"Aplicar sempre o princípio do menor privilégio; nenhuma alteração foi realizada no SAP."
            )

        analises.append({
            "objeto": obj,
            "descricao_objeto": descricao_obj,
            "transacao": tc,
            "descricao_transacao": descricao_tc,
            "processo_afetado": processo,
            "possivel_causa": causa,
            "ocorrencias": len(itens),
            "departamentos_afetados": departamentos,
            "utilizadores_afetados": utilizadores,
            "funcoes_matriz_referencia": funcoes_matriz,
            "objeto_critico_governanca": obj in OBJETOS_CRITICOS_GOVERNANCA,
            "recomendacao": recomendacao,
        })

    return analises


def render_pending_summary(falhas: List[Dict[str, Any]], sistema: str) -> List[str]:
    """Cria uma lista compacta por utilizador com todas as falhas desta execução."""
    utilizadores: Dict[str, Dict[str, Any]] = {}
    for falha in falhas:
        usuario = str(falha.get("usuario") or "N/D").strip()
        entrada = utilizadores.setdefault(usuario, {
            "nome": str(falha.get("nome_utilizador") or "").strip(),
            "itens": set(),
        })
        objeto = str(falha.get("objeto") or "").strip().upper()
        transacao = str(falha.get("transacao") or "").strip().upper()
        item = transacao if objeto == "S_TCODE" else objeto
        if item:
            entrada["itens"].add(f"{item} ({transacao})" if objeto != "S_TCODE" and transacao else item)

    largura_usuario = max(10, *(len(usuario) for usuario in utilizadores))
    largura_nome = max(24, *(len(dados["nome"]) for dados in utilizadores.values()))
    largura_linha = 95
    separador = "=" * largura_linha
    linhas = [
        separador,
        f"  RESUMO DE PENDÊNCIAS SU53 - TODOS [{sistema}]",
        separador,
    ]
    if not utilizadores:
        linhas.extend(["  Sem pendências registadas.", "-" * largura_linha])
        return linhas

    for usuario, dados in sorted(utilizadores.items()):
        itens = ", ".join(sorted(dados["itens"])) or "Sem detalhe"
        linhas.append(
            f"  {usuario:<{largura_usuario}} | {dados['nome']:<{largura_nome}} "
            f"({len(dados['itens'])}): {itens}"
        )
    linhas.append("-" * largura_linha)
    return linhas


def render_markdown_report(result: Dict[str, Any]) -> str:
    """Renderiza o relatório Markdown estruturado a partir do dicionário de resultado."""
    resumo = result["resumo_executivo"]
    departamentos = result.get("departamentos", [])
    falhas = result.get("falhas", [])
    erros_exec = result.get("erros_execucao", {})
    novas_falhas = [f for f in falhas if f.get("classificacao") == CLASSIFICACAO_NOVA]
    pesquisa_integral = bool(resumo.get("pesquisa_concluida_integralmente", False))

    linhas: List[str] = [
        "# Relatório Autónomo SU53_AGENT (SAP PRD — Somente Leitura)",
        "",
        f"> **Run ID:** `{result.get('run_id', '')}`  ",
        f"> **Modo:** Autónomo / Somente Leitura (nenhuma alteração efetuada no SAP)",
        "",
        "```text",
        *render_pending_summary(falhas, str(resumo.get("sistema", "PRD"))),
        "```",
        "",
        "## Resumo Executivo",
        "",
        "| Indicador | Valor |",
        "|---|---|",
        f"| Data e hora de início | `{resumo.get('inicio', '')}` |",
        f"| Data e hora de conclusão | `{resumo.get('conclusao', '')}` |",
        f"| Sistema / SID / Mandante SAP | `{resumo.get('sistema', 'PRD')}` / `{resumo.get('sid', 'N/D')}` / Mandante `{resumo.get('mandante', 'N/D')}` |",
        f"| Tempo total de execução | `{resumo.get('tempo_execucao_segundos', 0):.2f}s` |",
        f"| Total de departamentos encontrados | {resumo.get('total_departamentos_encontrados', 0)} |",
        f"| Total de departamentos analisados | {resumo.get('total_departamentos_analisados', 0)} |",
        f"| Total de utilizadores analisados | {resumo.get('total_utilizadores_analisados', 0)} |",
        f"| Total de falhas encontradas | {resumo.get('total_falhas_encontradas', 0)} |",
        f"| Total de novas falhas (`NOVA`) | {resumo.get('total_novas_falhas', 0)} |",
        f"| Total de falhas recorrentes (`RECORRENTE`) | {resumo.get('total_falhas_recorrentes', 0)} |",
        f"| Total de falhas sem alteração (`SEM_ALTERACAO`) | {resumo.get('total_falhas_sem_alteracao', 0)} |",
        f"| Total de erros técnicos | {resumo.get('total_erros_tecnicos', 0)} |",
        f"| Estado final da execução | **{resumo.get('estado_final', 'DESCONHECIDO')}** |",
        "",
    ]

    if resumo.get("primeira_execucao_historico"):
        linhas.extend([
            "> **Nota de histórico:** Primeira execução registada. As falhas identificadas estabelecem a referência inicial do histórico.",
            "",
        ])

    # Resumo por departamento
    linhas.extend([
        "## Resumo por Departamento",
        "",
        "| Departamento | Utilizadores analisados | Falhas | Novas falhas | Estado |",
        "|---|---:|---:|---:|---|",
    ])
    if departamentos:
        for dep in departamentos:
            linhas.append(
                f"| {_md_escape(dep.get('departamento'))} "
                f"| {int(dep.get('utilizadores_analisados', 0))} "
                f"| {int(dep.get('falhas', 0))} "
                f"| {int(dep.get('novas_falhas', 0))} "
                f"| {_md_escape(dep.get('estado', ''))} |"
            )
    else:
        linhas.append("| _Nenhum departamento listado_ | 0 | 0 | 0 | N/A |")
    linhas.append("")

    # Detalhamento das novas falhas
    linhas.extend([
        "## Detalhamento das Novas Falhas",
        "",
    ])

    if not novas_falhas:
        if pesquisa_integral:
            linhas.append(MENSAGEM_NENHUMA_NOVA_FALHA)
        else:
            linhas.append(
                "Não foram registadas novas falhas nos departamentos analisados, "
                "mas **a pesquisa não foi concluída integralmente** devido a erros técnicos "
                "(consultar a secção **Erros de Execução**)."
            )
        linhas.append("")
    else:
        # Agrupamento auxiliar por objeto/transação quando há múltiplas novas falhas
        if len(novas_falhas) > 1:
            grupos_resumo: Dict[Tuple[str, str], List[Dict[str, Any]]] = defaultdict(list)
            for nf in novas_falhas:
                grupos_resumo[(str(nf.get("objeto") or ""), str(nf.get("transacao") or ""))].append(nf)
            linhas.extend([
                "### Agrupamento por Objeto / Transação",
                "",
                "| Objeto | Transação | Novas ocorrências | Departamentos | Utilizadores |",
                "|---|---|---:|---|---|",
            ])
            for (obj, tc), itens in sorted(grupos_resumo.items()):
                deps_txt = ", ".join(sorted({str(i.get("departamento") or "") for i in itens}))
                users_txt = ", ".join(sorted({str(i.get("usuario") or "") for i in itens}))
                linhas.append(
                    f"| `{_md_escape(obj)}` | `{_md_escape(tc or 'N/D')}` | {len(itens)} "
                    f"| {_md_escape(deps_txt)} | {_md_escape(users_txt)} |"
                )
            linhas.append("")

        linhas.extend([
            "### Ocorrências Individuais (`NOVA`)",
            "",
        ])
        for idx, nf in enumerate(novas_falhas, 1):
            campos_md = _format_campos(nf.get("campos"))
            linhas.extend([
                f"#### {idx}. `{nf.get('usuario', '')}` — `{nf.get('objeto', '')}`"
                + (f" (Transação `{nf.get('transacao')}`)" if nf.get("transacao") else ""),
                "",
                f"- **Sistema / Mandante:** `{nf.get('sistema', '')}` / `{nf.get('mandante', 'N/D')}`",
                f"- **Departamento:** {_md_escape(nf.get('departamento', ''))}",
                f"- **Utilizador SAP:** `{nf.get('usuario', '')}`"
                + (f" — {_md_escape(nf.get('nome_utilizador'))}" if nf.get("nome_utilizador") else ""),
                f"- **Data e hora da ocorrência:** `{nf.get('data_hora') or 'Não disponibilizado'}`",
                f"- **Transação:** `{nf.get('transacao') or 'Não disponibilizado'}`"
                + (f" ({_md_escape(nf.get('descricao_transacao'))})" if nf.get("descricao_transacao") else ""),
                f"- **Programa ABAP:** `{nf.get('programa') or 'Não disponibilizado'}`",
                f"- **Objeto de autorização:** `{nf.get('objeto', '')}`"
                + (f" ({_md_escape(nf.get('descricao_objeto'))})" if nf.get("descricao_objeto") else ""),
                f"- **Campos e valores solicitados:** {campos_md}",
                f"- **Código de retorno (RC):** `{nf.get('rc', '')}`",
                f"- **Descrição da falha:** {_md_escape(nf.get('descricao_falha') or 'Falha de autorização reportada pelo buffer SU53.')}",
                f"- **Chave de histórico:** `{str(nf.get('fingerprint', ''))[:16]}`",
                "",
            ])

    # Análise técnica
    linhas.extend([
        "## Análise Técnica",
        "",
    ])
    analises = result.get("analise_tecnica") or _build_technical_analysis(novas_falhas)
    if not analises:
        linhas.append("Sem novas falhas com dados para análise técnica nesta execução.")
        linhas.append("")
    else:
        for idx, an in enumerate(analises, 1):
            linhas.extend([
                f"### {idx}. Objeto `{an['objeto']}`"
                + (f" — Transação `{an['transacao']}`" if an.get("transacao") else ""),
                "",
                f"- **Possível causa:** {an['possivel_causa']}",
                f"- **Objeto de autorização envolvido:** `{an['objeto']}`"
                + (f" — {an['descricao_objeto']}" if an.get("descricao_objeto") else ""),
                f"- **Transação / processo afetado:** {an['processo_afetado']}",
                f"- **Utilizadores afetados ({an['ocorrencias']}):** {', '.join(f'`{u}`' for u in an['utilizadores_afetados'])}",
                f"- **Recomendação para investigação:** {an['recomendacao']}",
                "",
            ])

    # Erros de execução
    linhas.extend([
        "## Erros de Execução",
        "",
    ])
    secoes_erros = [
        ("Departamentos não analisados", erros_exec.get("departamentos_nao_analisados", [])),
        ("Utilizadores não analisados", erros_exec.get("utilizadores_nao_analisados", [])),
        ("Erros de ligação", erros_exec.get("erros_ligacao", [])),
        ("Erros de autenticação", erros_exec.get("erros_autenticacao", [])),
        ("Timeouts", erros_exec.get("timeouts", [])),
        ("Falhas técnicas de recolha", erros_exec.get("falhas_tecnicas_recolha", [])),
        ("Outras limitações encontradas", erros_exec.get("outras_limitacoes", [])),
    ]
    tem_algum_erro = any(bool(itens) for _, itens in secoes_erros)
    if not tem_algum_erro:
        linhas.append("Nenhum erro técnico de execução registado.")
        linhas.append("")
    else:
        for titulo, itens in secoes_erros:
            linhas.append(f"### {titulo}")
            linhas.append("")
            if not itens:
                linhas.append("- Nenhum.")
            else:
                for item in itens:
                    if isinstance(item, dict):
                        detalhes = " | ".join(
                            f"**{k}:** {_md_escape(v)}"
                            for k, v in item.items()
                            if v not in (None, "", [])
                        )
                        linhas.append(f"- {detalhes}")
                    else:
                        linhas.append(f"- {_md_escape(item)}")
            linhas.append("")

    return "\n".join(linhas).strip() + "\n"


def write_reports(
    result: Dict[str, Any],
    output_dir: Path | str,
    run_timestamp_slug: str,
) -> Tuple[Path, Path]:
    """
    Grava relatório Markdown e resultado JSON com timestamp e atualiza
    os ficheiros de referência `latest_report.md` e `latest_result.json`.
    """
    out_path = Path(output_dir)
    out_path.mkdir(parents=True, exist_ok=True)

    novas = [f for f in result.get("falhas", []) if f.get("classificacao") == CLASSIFICACAO_NOVA]
    result["analise_tecnica"] = _build_technical_analysis(novas)

    md_path = out_path / f"su53_agent_report_{run_timestamp_slug}.md"
    json_path = out_path / f"su53_agent_result_{run_timestamp_slug}.json"
    latest_md = out_path / "latest_report.md"
    latest_json = out_path / "latest_result.json"
    latest_ok_md = out_path / "latest_successful_report.md"
    latest_ok_json = out_path / "latest_successful_result.json"

    is_success = result.get("resumo_executivo", {}).get("estado_final") == "SUCESSO"
    result["artefactos"] = {
        "report_md": str(md_path),
        "report_json": str(json_path),
        "latest_md": str(latest_md),
        "latest_json": str(latest_json),
        "latest_successful_md": str(latest_ok_md) if is_success or latest_ok_md.exists() else None,
        "latest_successful_json": str(latest_ok_json) if is_success or latest_ok_json.exists() else None,
    }
    if "agent_summary" in result and isinstance(result["agent_summary"], dict):
        result["agent_summary"]["report_md"] = str(md_path)
        result["agent_summary"]["report_json"] = str(json_path)
        result["agent_summary"]["latest_md"] = str(latest_md)
        result["agent_summary"]["latest_json"] = str(latest_json)

    md_content = render_markdown_report(result)
    json_content = json.dumps(result, ensure_ascii=False, indent=2, default=str) + "\n"

    md_path.write_text(md_content, encoding="utf-8")
    json_path.write_text(json_content, encoding="utf-8")
    latest_md.write_text(md_content, encoding="utf-8")
    latest_json.write_text(json_content, encoding="utf-8")
    if is_success:
        latest_ok_md.write_text(md_content, encoding="utf-8")
        latest_ok_json.write_text(json_content, encoding="utf-8")

    return md_path, json_path
