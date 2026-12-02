from pathlib import Path
import importlib.util
import unittest


class OtpmMissingOnlyContractTest(unittest.TestCase):
    def test_execute_guarantees_dev_login_before_request_search(self) -> None:
        source = (
            Path(__file__).resolve().parents[1] / "worker" / "sap_tasks.py"
        ).read_text(encoding="utf-8")
        execute = source[source.index("def _run_otpm_execute"):source.index("def _summarize_cadeia_xlsx")]

        login = execute.index("ensure_sap_access_from_env(key=sap_system)")
        request_search = execute.index("_find_request_by_text(environment")
        self.assertLess(login, request_search)

    def test_t028p_execution_filters_existing_assignments(self) -> None:
        source = (
            Path(__file__).resolve().parents[2]
            / "Processos"
            / "Cadeias de Pesquisa"
            / "Criar Atribuir Cadeias.py"
        ).read_text(encoding="utf-8")

        self.assertIn("missing_subset_indexes", source)
        self.assertIn("subset = subset.loc[missing_subset_indexes].copy()", source)
        self.assertIn("Atribuicao ja existente na T028P; linha ignorada.", source)
        self.assertNotIn("Vou seguir com o lancamento", source)

    def test_missing_index_filter_returns_only_absent_t028p_rows(self) -> None:
        script = (
            Path(__file__).resolve().parents[2]
            / "Processos"
            / "Cadeias de Pesquisa"
            / "Criar Atribuir Cadeias.py"
        )
        spec = importlib.util.spec_from_file_location("criar_atribuir_cadeias_test", script)
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        key_existing = ("2010", "BST01", "", "NDDT", "", "-VICTORIA SEGUROS", "ZDD3", "")
        key_missing = ("2010", "BST01", "", "NDDT", "", "-VICTORIA SEGUROS", "ZDD4", "")
        key_rows = {key_existing: [10], key_missing: [11, 12]}

        result = module._missing_subset_indexes_from_keys(key_rows, {key_existing})

        self.assertEqual(result, [11, 12])

    def test_review_mode_stops_before_t028p_save(self) -> None:
        source = (
            Path(__file__).resolve().parents[2]
            / "Processos"
            / "Cadeias de Pesquisa"
            / "Criar Atribuir Cadeias.py"
        ).read_text(encoding="utf-8")
        review = source.index("if parar_antes_de_gravar:")
        save = source.index('session.findById("wnd[0]/tbar[0]/btn[11]").press()', review)

        self.assertLess(review, save)
        self.assertIn('"status": "READY_FOR_REVIEW"', source[review:save])
        self.assertIn("SIMULACAO: criacao TPAMA ignorada", source)
        self.assertIn("SIMULACAO: validacao RFC externa ja concluida", source)


if __name__ == "__main__":
    unittest.main()
