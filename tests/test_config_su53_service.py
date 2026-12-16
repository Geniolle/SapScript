import sys
import types
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT_DIR = Path(__file__).resolve().parents[1]
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from sap_rfc import config_su53_service as cs


class TestConfigSu53SapPuro(unittest.TestCase):
    def test_diagnostico_su53_sap_puro_sem_excel(self):
        fake_mod = types.SimpleNamespace(
            OBJETOS_PROIBIDOS_ATUALIZACAO={"M_EINK_FRG"},
            consultar_erros_su53_rfc=lambda u, target_env="PRD": [{"dummy": 1}, {"dummy": 2}],
            agrupar_erros_para_analise=lambda erros: (
                [{"tcode_falha": "VA55", "rc": 4, "data": "20261211", "hora": "100000"}],
                [
                    {
                        "aplicacao": "ME23N",
                        "objeto": "M_EINK_FRG",
                        "descricao": "Release Code",
                        "rc_mais_recente": 4,
                        "data_hora_recente": "11.12.2026 10:00:00",
                        "campos_relevantes": [("FRGGR", "JL")],
                    }
                ],
            ),
        )
        fake_sap_info = {
            "utilizador_sap": {"existe": True, "bloqueado": False, "uflag": 0},
            "roles_utilizador": ["Z_SALES_ORDER_REPORT"],
            "roles_por_tcode": {
                "VA55": ["Z_SALES_ORDER_REPORT"],
                "ME23N": ["Z_PURCHASE_ORDER_DISPLAY"],
            },
            "descricoes_tcode": {"VA55": "Lista de ordens", "ME23N": "Exibir pedido"},
            "descricoes_role": {"Z_SALES_ORDER_REPORT": "Sales Orders Report"},
        }

        with patch.object(cs, "_get_pesquisa_su53_module", return_value=fake_mod), \
             patch.object(cs, "_coletar_enriquecimento_sap_rfc", return_value=fake_sap_info):
            res = cs.diagnostico_su53_sap_puro("S80000647", target_env="QAD")

        self.assertTrue(res["ok"])
        self.assertEqual(res["modo"], "config_sap_puro")
        self.assertEqual(res["target_env"], "QAD")
        self.assertEqual(res["total_transacoes"], 1)
        self.assertEqual(res["total_objetos"], 1)
        self.assertEqual(res["transacoes_bloqueadas"][0]["tcode"], "VA55")
        self.assertTrue(res["transacoes_bloqueadas"][0]["roles_sap"][0]["utilizador_possui"])
        self.assertTrue(res["objetos_em_falta"][0]["proibido_seguranca"])


if __name__ == "__main__":
    unittest.main()
