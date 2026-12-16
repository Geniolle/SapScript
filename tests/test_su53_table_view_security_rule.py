# -*- coding: utf-8 -*-
"""Testes da regra obrigatória de segurança SAP (EWA S4P 11.2.5.2.1):
Proibição de S_TABU_DIS e S_TABU_NAM em funções Z_*_TABLE_VIEW e S_TABU_DIS amplo em Z_BASIS_BASE.
"""

import importlib.util
from pathlib import Path
from unittest.mock import patch

from sap_rfc.su53_agent_report import _build_technical_analysis


def _load_pesquisa_su53():
    path = Path(__file__).resolve().parents[1] / "Processos" / "Projeto Autorizações" / "Pesquisa_Erros_SU53.py"
    spec = importlib.util.spec_from_file_location("pesquisa_erros_su53_test_mod", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def test_objetos_tabela_constam_em_proibidos_atualizacao():
    mod = _load_pesquisa_su53()
    assert "S_TABU_DIS" in mod.OBJETOS_PROIBIDOS_ATUALIZACAO
    assert "S_TABU_NAM" in mod.OBJETOS_PROIBIDOS_ATUALIZACAO


def test_validar_restricao_bloqueia_table_view_para_s_tabu_dis_e_s_tabu_nam():
    mod = _load_pesquisa_su53()
    for obj in ("S_TABU_DIS", "S_TABU_NAM"):
        for role in (
            "Z_SALES_TABLE_VIEW",
            "Z_ACCOUNT_TABLE_VIEW",
            "Z_ARTICLE_TABLE_VIEW",
            "Z_PURCHASE_TABLE_VIEW",
            "Z_NOVA_AREA_TABLE_VIEW",
        ):
            motivo = mod.validar_restricao_seguranca_objeto(obj, role, {"ACTVT": "03", "DICBERCLS": "ZTAB"})
            assert motivo is not None
            assert "EWA S4P 11.2.5.2.1" in motivo
            assert "manualmente" in motivo.lower()


def test_validar_restricao_bloqueia_s_tabu_dis_amplo_em_z_basis_base():
    mod = _load_pesquisa_su53()
    for campos in (
        {"DICBERCLS": "*", "ACTVT": "03"},
        {"DICBERCLS": "ZGRP", "ACTVT": "02"},
        {"DICBERCLS": "ZGRP", "ACTVT": "*"},
        {"ACTVT": "03"},  # DICBERCLS omitido -> viraria '*'
    ):
        motivo = mod.validar_restricao_seguranca_objeto("S_TABU_DIS", "Z_BASIS_BASE", campos)
        assert motivo is not None
        assert "Z_BASIS_BASE" in motivo
        assert "manualmente" in motivo.lower()


def test_diagnosticar_e_executar_rfc_bloqueiam_s_tabu_dis_e_s_tabu_nam(capsys):
    mod = _load_pesquisa_su53()
    for obj in ("S_TABU_DIS", "S_TABU_NAM"):
        ok_diag = mod.diagnosticar_objeto_autorizacao(
            usuario="S9999",
            obj_info={"objeto": obj, "campos_relevantes": [("ACTVT", "03")], "aplicacao": "SE16N"},
            caminho_excel="dummy.xlsx",
            target_env="PRD",
        )
        assert ok_diag is False
        out = capsys.readouterr().out
        assert "MANUALMENTE" in out.upper()
        assert "EWA S4P 11.2.5.2.1" in out

        ok_rfc = mod.executar_atualizacao_objeto_rfc(
            {"objeto": obj, "roles": ["Z_SALES_TABLE_VIEW"], "campos": {"ACTVT": "03"}},
            env="PRD",
        )
        assert ok_rfc is False


def test_enriquecer_objeto_filtra_z_table_view_e_formata_aviso():
    mod = _load_pesquisa_su53()
    fake_roles = [
        {"role": "Z_SALES_TABLE_VIEW", "descricao": "Sales Table View", "fonte": "Folha 'Proposta'", "candidata": False},
        {"role": "Z_SALES_ORDER_REPORT", "descricao": "Sales Order Report", "fonte": "Folha 'Proposta'", "candidata": False},
    ]
    with patch.object(mod, "obter_descricao_transacao_sap", return_value="General Table Display"), \
         patch.object(mod, "buscar_funcao_individual_para_transacao", return_value=fake_roles):
        enr = mod.enriquecer_objeto_com_proposta(
            {"objeto": "S_TABU_DIS", "aplicacao": "SE16N", "campos_relevantes": [("ACTVT", "03")]},
            caminho_excel="dummy.xlsx",
            usuario="S9999",
        )

    roles_ret = [r["role"] for r in enr["funcoes_proposta"]]
    assert "Z_SALES_TABLE_VIEW" not in roles_ret
    assert "Z_SALES_TABLE_VIEW" in enr["funcoes_bloqueadas_seguranca"]

    relatorio = mod.formatar_relatorio_erro_aplicacao(enr)
    assert "EWA S4P 11.2.5.2.1" in relatorio
    assert "MANUALMENTE" in relatorio.upper()
    assert "Z_SALES_TABLE_VIEW" in relatorio


def test_su53_agent_report_bloqueia_recomendacao_table_view():
    analises = _build_technical_analysis([
        {
            "objeto": "S_TABU_DIS",
            "transacao": "SE16N",
            "rc": 4,
            "descricao_objeto": "Table Maintenance",
            "descricao_transacao": "General Table Display",
            "departamento": "Logistics",
            "usuario": "S2566",
            "funcoes_matriz_referencia": [
                {"role": "Z_SALES_TABLE_VIEW"},
                {"role": "Z_PURCHASE_TABLE_VIEW"},
            ],
        }
    ])
    assert len(analises) == 1
    item = analises[0]
    assert item["funcoes_matriz_referencia"] == []
    assert item["objeto_critico_governanca"] is True
    assert "EWA S4P 11.2.5.2.1" in item["recomendacao"]
    assert "manualmente" in item["recomendacao"].lower()
    assert "Z_SALES_TABLE_VIEW" in item["recomendacao"]
