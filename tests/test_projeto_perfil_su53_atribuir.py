import os
import shutil
import sys
import types
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

ROOT_DIR = Path(__file__).resolve().parents[1]
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from sap_rfc import projeto_perfil_service as pps


class TestAtribuirObjetosEFuncoesSu53(unittest.TestCase):
    def _criar_excel_teste(self, pasta: Path) -> Path:
        caminho = pasta / "S4H_Perfis_teste.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "PFCG_AUTHORITY"
        ws.append([
            "ID", "Composta", "Nome", "Single Role", "Descricao", "Objeto",
            "KTOKD", "ACTVT", "RLTYP", "Estado", "Obs", "Data", "V1", "V2", "Extra"
        ])
        wb.save(caminho)
        wb.close()
        return caminho

    def test_usa_funcao_proposta_do_objeto_e_associa_composta(self):
        tmp_dir = ROOT_DIR / "tests" / ".tmp" / "su53_atribuir_test_1"
        tmp_dir.mkdir(parents=True, exist_ok=True)
        try:
            self._run_test_usa_funcao_proposta(tmp_dir)
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)

    def _run_test_usa_funcao_proposta(self, tmp_dir: Path):
        excel_path = self._criar_excel_teste(tmp_dir)

        chamadas_excel = []
        chamadas_sap = []

        fake_mod = types.SimpleNamespace(
            CAMINHO_EXCEL_PADRAO=str(excel_path),
            OBJETOS_PROIBIDOS_ATUALIZACAO={"M_EINK_FRG"},
            consultar_erros_su53_rfc=lambda u, target_env="PRD": [{"dummy": True}],
            agrupar_erros_para_analise=lambda erros: (
                [],
                [
                    {
                        "aplicacao": "CJ30",
                        "objeto": "PLOG",
                        "descricao": "Personnel Planning",
                        "campos_relevantes": [("PPFCODE", "DISP")],
                    },
                    {
                        "aplicacao": "CJ30",
                        "objeto": "C_PRPS_KST",
                        "descricao": "PS: Cost Center",
                        "campos_relevantes": [("PS_ACTVT", "02")],
                    },
                    {
                        "aplicacao": "ME23N",
                        "objeto": "M_EINK_FRG",
                        "descricao": "Release Code",
                        "campos_relevantes": [("FRGGR", "JL")],
                    },
                ],
            ),
            obter_dados_utilizador_proposta_ativa=lambda caminho, u: {
                "usuario": u,
                "nome": "Carla Costa",
                "composite_role": "Z_BR_PURCHSERV_MANAGER",
                "departamento": "Purchase & Services",
                "funcoes_existentes": ["Z_ACCOUNTING_REPORT"],
            },
            resolver_nome_sheet_departamento=lambda caminho, dep: "Purchase & Services",
            enriquecer_objeto_com_proposta=lambda o, caminho, u: {
                **o,
                "funcao_proposta": {
                    "role": "Z_PROJECT_CREATE" if o["aplicacao"] == "CJ30" else "Z_PURCHASE_ORDER_CREATE",
                    "descricao": "Project System Creation and Reporting",
                },
                "funcoes_proposta": [
                    {
                        "role": "Z_PROJECT_CREATE" if o["aplicacao"] == "CJ30" else "Z_PURCHASE_ORDER_CREATE",
                    }
                ],
            },
            aplicar_alteracoes_excel=lambda **kwargs: (chamadas_excel.append(kwargs), {"ok": True})[1],
            sincronizar_sap_rfc=lambda **kwargs: (chamadas_sap.append(kwargs), {"ok": True})[1],
        )

        with patch.object(pps, "get_pesquisa_su53_module", return_value=fake_mod):
            res = pps.atribuir_objetos_e_funcoes_su53("S75", target_env="PRD", caminho_excel=str(excel_path))

        self.assertTrue(res["ok"])
        self.assertEqual(res["composite_role"], "Z_BR_PURCHSERV_MANAGER")
        # Apenas Z_PROJECT_CREATE deve ser associada (1 vez, deduplicada; M_EINK_FRG e proibido)
        self.assertEqual(len(res["funcoes_atribuidas"]), 1)
        self.assertEqual(res["funcoes_atribuidas"][0]["role"], "Z_PROJECT_CREATE")
        self.assertEqual(res["funcoes_atribuidas"][0]["tcode"], "CJ30")
        self.assertEqual(len(chamadas_excel), 1)
        self.assertEqual(chamadas_excel[0]["single_role"], "Z_PROJECT_CREATE")
        self.assertEqual(len(chamadas_sap), 1)
        self.assertEqual(chamadas_sap[0]["single_role"], "Z_PROJECT_CREATE")
        self.assertEqual(chamadas_sap[0]["composite_role"], "Z_BR_PURCHSERV_MANAGER")

        # Objetos gravados em PFCG_AUTHORITY devem ter Z_PROJECT_CREATE, nunca Z_ACCOUNTING_REPORT
        por_obj = {o["objeto"]: o for o in res["objetos_atribuidos"]}
        self.assertEqual(por_obj["PLOG"]["role"], "Z_PROJECT_CREATE")
        self.assertEqual(por_obj["PLOG"]["status"], "REGISTADO")
        self.assertEqual(por_obj["C_PRPS_KST"]["role"], "Z_PROJECT_CREATE")
        self.assertEqual(por_obj["C_PRPS_KST"]["actvt"], "02")
        self.assertEqual(por_obj["C_PRPS_KST"]["status"], "REGISTADO")
        self.assertEqual(por_obj["M_EINK_FRG"]["status"], "BLOQUEADO_SEGURANCA")

        wb = openpyxl.load_workbook(excel_path)
        ws = wb["PFCG_AUTHORITY"]
        linhas = list(ws.iter_rows(min_row=2, values_only=True))
        wb.close()
        self.assertEqual(len(linhas), 2)
        self.assertEqual(linhas[0][3], "Z_PROJECT_CREATE")
        self.assertEqual(linhas[0][5], "PLOG")
        self.assertEqual(linhas[1][3], "Z_PROJECT_CREATE")
        self.assertEqual(linhas[1][5], "C_PRPS_KST")
        self.assertEqual(linhas[1][7], "02")

    def test_tipo_atualizacao_apenas_transacoes_nao_grava_objetos(self):
        tmp_dir = ROOT_DIR / "tests" / ".tmp" / "su53_atribuir_test_2"
        tmp_dir.mkdir(parents=True, exist_ok=True)
        try:
            excel_path = self._criar_excel_teste(tmp_dir)
            chamadas_sap = []
            fake_mod = types.SimpleNamespace(
                CAMINHO_EXCEL_PADRAO=str(excel_path),
                OBJETOS_PROIBIDOS_ATUALIZACAO=set(),
                consultar_erros_su53_rfc=lambda u, target_env="QAD": [{"dummy": True}],
                agrupar_erros_para_analise=lambda erros: (
                    [{"tcode_falha": "VA55"}, {"tcode_falha": "VA45"}],
                    [{"aplicacao": "HASH", "objeto": "S_SERVICE", "descricao": "Service", "campos_relevantes": []}],
                ),
                obter_dados_utilizador_proposta_ativa=lambda caminho, u: {
                    "usuario": u, "nome": "User Teste", "composite_role": "Z_BR_SALES", "departamento": "Sales", "funcoes_existentes": [],
                },
                resolver_nome_sheet_departamento=lambda caminho, dep: "Sales",
                buscar_funcao_individual_para_transacao=lambda caminho_excel, tcode, usuario: [
                    {"role": "Z_SALES_ORDER_REPORT" if tcode == "VA55" else "Z_SALES_ORDER_CREATE"}
                ],
                enriquecer_objeto_com_proposta=lambda o, caminho, u: (_ for _ in ()).throw(AssertionError("Não deve enriquecer objetos")),
                aplicar_alteracoes_excel=lambda **kwargs: {"ok": True},
                sincronizar_sap_rfc=lambda **kwargs: (chamadas_sap.append(kwargs), {"ok": True})[1],
            )
            with patch.object(pps, "get_pesquisa_su53_module", return_value=fake_mod):
                res = pps.atribuir_objetos_e_funcoes_su53(
                    "S80000647", target_env="QAD", caminho_excel=str(excel_path), tipo_atualizacao="transacoes"
                )
            self.assertTrue(res["ok"])
            self.assertEqual(res["tipo_atualizacao"], "transacoes")
            self.assertEqual(res["total_funcoes_atribuidas"], 2)
            self.assertEqual(res["total_objetos_atribuidos"], 0)
            self.assertEqual(len(chamadas_sap), 2)
            wb = openpyxl.load_workbook(excel_path)
            ws = wb["PFCG_AUTHORITY"]
            linhas = list(ws.iter_rows(min_row=2, values_only=True))
            wb.close()
            self.assertEqual(len(linhas), 0)
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)


if __name__ == "__main__":
    unittest.main()
