"""
Testes da camada de rotas do Agente Salsa IT (`/api/salsa-it-agent/pfcg/*`).

Nao sobem servidor: importam `web_api.main` e chamam as funcoes das rotas
diretamente, com a base de dados de jobs redirecionada para um diretorio
temporario. Cobrem o contrato partilhado por ~12 pares de rotas:

    POST  ->  cria job, devolve `job_id` + `state`
    GET   ->  mapeia estado (pending/running/failed/succeeded) e valida o job

Executar (a partir de sap_script_web_cockpit_v2/, com o venv do cockpit):
    python -m unittest tests.test_salsa_agent_routes
"""

from __future__ import annotations

import json
import os
import sys
import shutil
import unittest
from pathlib import Path
from uuid import uuid4

_COCKPIT_DIR = Path(__file__).resolve().parents[1]
_REPO_ROOT = Path(__file__).resolve().parents[2]
# web_api.* (cockpit) e sap_rfc.* (raiz do repo, usado pela validacao PFCG).
for _p in (str(_COCKPIT_DIR), str(_REPO_ROOT)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

import tempfile
from html.parser import HTMLParser

# DATA_DIR tem de estar definido antes de importar web_api.store (le no import).
_TMPDIR = tempfile.mkdtemp(prefix="salsa_agent_routes_")
os.environ["DATA_DIR"] = _TMPDIR

import web_api.store as store  # noqa: E402
from web_api import main  # noqa: E402
from fastapi import HTTPException  # noqa: E402


def _body(response) -> dict:
    return json.loads(bytes(response.body).decode("utf-8"))


class _ElementIdParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.elements: dict[str, tuple[str, dict[str, str | None]]] = {}

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        values = dict(attrs)
        if values.get("id"):
            self.elements[str(values["id"])] = (tag, values)


class SalsaAgentRoutesTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        # Garante isolamento mesmo que um .env defina DATA_DIR.
        store.DATA_DIR = Path(_TMPDIR)
        store.DB_PATH = store.DATA_DIR / "sap_script_jobs.sqlite3"
        store.init_db()

    @classmethod
    def tearDownClass(cls) -> None:
        shutil.rmtree(_TMPDIR, ignore_errors=True)

    def _mark_running(self, job_id: str, worker_name: str = "ROUTE_TEST") -> None:
        with store.get_connection() as conn:
            conn.execute(
                "UPDATE jobs SET state = 'running', worker_name = ? WHERE id = ?",
                (worker_name, job_id),
            )
            conn.commit()

    def _complete_job(self, job_id: str, state: str, status: str, log: str) -> None:
        self._mark_running(job_id)
        store.complete_job(job_id, state, status, log)

    def test_ticket_hr_data_route_persists_validated_result(self) -> None:
        store.save_salsa_ticket_analysis({
            "ticket_key": "IZ-60365",
            "classification": "CREATE_USER",
            "level": "LEVEL_1",
            "status": "REVISION_REQUIRED",
            "intent": "Criar user",
            "justification": "Pedido de criação",
            "content_hash": "hash_route_hr",
            "extracted_data": {"sap_user_id": None},
            "missing_info": ["Utilizador SAP a atuar ou criar"],
            "suggested_next_action": "Validar dados",
            "requires_human_review": True,
            "confidence": 0.85,
            "rules_version": "1.1.0",
        })

        job = store.create_job("hr_lookup", {"pernr": "81000753"})
        self._complete_job(job["id"], "succeeded", json.dumps({
            "ok": True,
            "status": "OK",
            "pernr": "81000753",
            "username": "S81000753",
            "first_name": "Flávia",
            "last_name": "Depietri",
            "email": "Flavia.Depietri@SALSAJEANS.com",
            "system": "PRD",
        }), "")

        result = main.api_salsa_it_update_ticket_hr_data(
            "IZ-60365", main.SalsaHrDataUpdateRequest(job_id=job["id"])
        )

        self.assertEqual(result["status"], "success")
        self.assertEqual(result["analysis"]["extracted_data"]["hr_pernr"], "81000753")
        self.assertEqual(result["analysis"]["extracted_data"]["sap_user_id"], "S81000753")
        # E-mail guardado sempre em minusculas.
        self.assertEqual(result["analysis"]["extracted_data"]["hr_email"], "flavia.depietri@salsajeans.com")

    def test_hr_lookup_route_rejects_non_numeric_or_long_pernr(self) -> None:
        for invalid in ("81000753X", "123456789"):
            with self.subTest(invalid=invalid):
                with self.assertRaises(HTTPException) as ctx:
                    main.api_salsa_it_user_create_hr_lookup(main.SalsaItHrLookupRequest(pernr=invalid))
                self.assertEqual(ctx.exception.status_code, 400)

    def test_hr_lookup_route_accepts_sap_user_prefix_as_pernr(self) -> None:
        response = main.api_salsa_it_user_create_hr_lookup(main.SalsaItHrLookupRequest(pernr="S5887"))
        job = store.get_job(json.loads(response.body)["job_id"])
        self.assertEqual(job["params"], {"pernr": "00005887"})

    def test_hr_lookup_route_accepts_name_and_creates_name_job(self) -> None:
        response = main.api_salsa_it_user_create_hr_lookup(
            main.SalsaItHrLookupRequest(pernr="", name="  Susana   Pinheiro ")
        )
        job = store.get_job(json.loads(response.body)["job_id"])
        self.assertEqual(job["params"], {"name": "Susana Pinheiro"})

    def test_hr_lookup_route_rejects_invalid_name(self) -> None:
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_user_create_hr_lookup(main.SalsaItHrLookupRequest(name="Susana123"))
        self.assertEqual(ctx.exception.status_code, 400)

    def test_hr_name_options_use_exact_first_and_last_name(self) -> None:
        from sap_rfc.hr_lookup_service import _exact_options_name_hr

        texts = [row["TEXT"] for row in _exact_options_name_hr("Susana Pinheiro")]
        self.assertIn("VORNA = 'Susana' AND NACHN = 'Pinheiro'", texts[0])
        self.assertTrue(all("LIKE" not in t for t in texts))

    def test_ticket_hr_data_route_rejects_unrelated_job(self) -> None:
        job = store.create_job("user_search", {"query": "Flávia"})
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_update_ticket_hr_data(
                "IZ-60365",
                main.SalsaHrDataUpdateRequest(job_id=job["id"]),
            )
        self.assertEqual(ctx.exception.status_code, 400)

    def test_salsa_modal_exposes_accessible_hr_search_button(self) -> None:
        parser = _ElementIdParser()
        parser.feed((Path(__file__).resolve().parents[1] / "web_api" / "templates" / "index.html").read_text(encoding="utf-8"))

        tag, attrs = parser.elements["salsa-modal-search-hr"]
        self.assertEqual(tag, "button")
        self.assertEqual(attrs["type"], "button")
        self.assertEqual(attrs["aria-label"], "Pesquisar colaborador no RH")
        self.assertNotIn("salsa-modal-input-user", parser.elements)
        _, pernr_attrs = parser.elements["salsa-modal-input-hr-pernr"]
        self.assertNotIn("maxlength", pernr_attrs)
        _, result_attrs = parser.elements["salsa-modal-hr-result"]
        self.assertEqual(result_attrs["aria-live"], "polite")

    def test_worker_control_menu_contract(self) -> None:
        cockpit_dir = Path(__file__).resolve().parents[1]
        parser = _ElementIdParser()
        parser.feed((cockpit_dir / "web_api" / "templates" / "index.html").read_text(encoding="utf-8"))

        trigger_tag, trigger = parser.elements["worker-control-trigger"]
        self.assertEqual(trigger_tag, "button")
        self.assertEqual(trigger["aria-haspopup"], "menu")
        self.assertEqual(trigger["aria-controls"], "worker-control-menu")
        self.assertEqual(trigger["aria-expanded"], "false")

        _, menu = parser.elements["worker-control-menu"]
        self.assertEqual(menu["role"], "menu")
        for action in ("start", "stop", "restart", "cancel"):
            tag, attrs = parser.elements[f"worker-control-{action}"]
            self.assertEqual(tag, "button")
            self.assertEqual(attrs["data-worker-action"], action)

        _, feedback = parser.elements["worker-control-feedback"]
        self.assertEqual(feedback["aria-live"], "polite")

        source = (cockpit_dir / "web_api" / "static" / "js" / "cockpit.core.js").read_text(encoding="utf-8")
        for function_name in (
            "openWorkerControlMenu",
            "closeWorkerControlMenu",
            "submitWorkerControlAction",
            "cancelPendingWorkerControl",
        ):
            self.assertIn(f"function {function_name}", source)
        self.assertNotIn("sap-worker://start", source)

    def test_salsa_diagnostic_grid_user_card_spans_first_row(self) -> None:
        parser = _ElementIdParser()
        parser.feed((Path(__file__).resolve().parents[1] / "web_api" / "templates" / "index.html").read_text(encoding="utf-8"))

        # Solicitante, Estado e Dependência ficam na linha de cartões no lugar do banner (antes da grelha).
        expected_row = [
            "salsa-card-requester",
            "salsa-card-operational-status",
            "salsa-card-dependency",
        ]
        self.assertIn("salsa-modal-status-row", parser.elements)
        actual = [element_id for element_id in parser.elements if element_id in expected_row]
        self.assertEqual(actual, expected_row)
        self.assertNotIn("salsa-modal-notice-banner", parser.elements)
        _, grid_attrs = parser.elements["salsa-modal-diagnostic-grid"]
        self.assertIn("repeat(4", grid_attrs["style"])
        # Cartao SAP ocupa a linha inteira (sozinho na primeira linha).
        _, user_attrs = parser.elements["salsa-card-user"]
        self.assertIn("grid-column:1/-1", user_attrs["style"].replace(" ", ""))

    def test_salsa_hr_result_shows_labelled_collaborator_fields(self) -> None:
        js = (Path(__file__).resolve().parents[1] / "web_api" / "static" / "js" / "cockpit.agent.js").read_text(encoding="utf-8")
        for label in ["'Nome completo'", "'E-mail'", "'Utilizador SAP'", "'Cargo'", "'Departamento'"]:
            self.assertIn(label, js)

    def test_salsa_attachment_card_is_visible_for_tickets_with_attachments(self) -> None:
        js = (Path(__file__).resolve().parents[1] / "web_api" / "static" / "js" / "cockpit.agent.js").read_text(encoding="utf-8")
        start = js.index("function renderSalsaAttachmentCard(analysis)")
        end = js.index("async function refreshSalsaTicketAttachments", start)
        block = js[start:end]
        self.assertIn("if (files.length === 0)", block)
        self.assertIn("const hiddenColumns = ['STATUS', 'MSG', 'ORIGINAL_SHEET', '_ORIGINAL_SHEET_'];", block)

    def test_salsa_cadeia_modal_validates_and_renders_attachment_tpama_t028p_evidence(self) -> None:
        js = (Path(__file__).resolve().parents[1] / "web_api" / "static" / "js" / "cockpit.agent.js").read_text(encoding="utf-8")
        self.assertIn("function renderSalsaCadeiaValidationEvidence", js)
        self.assertIn("async function validateSalsaCadeiaEvidence", js)
        self.assertIn("Anexo XLSX identificado", js)
        self.assertIn("Cadeia existente na TPAMA", js)
        self.assertIn("Atribuição existente na T028P", js)
        self.assertIn("Cadeia não existente na TPAMA", js)
        self.assertIn("Atribuição não existente na T028P", js)
        self.assertIn("Não foi possível validar no SAP", js)
        self.assertIn("result.ok === false && chains.length === 0", js)
        self.assertIn("await validateSalsaCadeiaEvidence(ticketKey, summary);", js)
        self.assertIn("A ler o anexo do ticket...", js)
        self.assertIn("A validar TPAMA e T028P no SAP...", js)
        self.assertIn("Validação concluída.", js)
        self.assertIn("Validação não concluída:", js)

    def test_salsa_classification_is_select_with_operation_options(self) -> None:
        html = (Path(__file__).resolve().parents[1] / "web_api" / "templates" / "index.html").read_text(encoding="utf-8")
        parser = _ElementIdParser()
        parser.feed(html)
        tag, attrs = parser.elements["salsa-modal-classification-code"]
        self.assertEqual(tag, "select")
        for code in ["CREATE_USER", "UNLOCK_USER", "RESET_PASSWORD", "OTHER_ACCESS"]:
            self.assertIn(f'value="{code}"', html)

    def test_salsa_sap_user_exists_mark_uses_read_only_user_search(self) -> None:
        js = (Path(__file__).resolve().parents[1] / "web_api" / "static" / "js" / "cockpit.agent.js").read_text(encoding="utf-8")
        self.assertIn("salsa-sap-user-mark", js)
        self.assertIn("/api/salsa-it-agent/user/search", js)
        self.assertIn("runSalsaUserSearch(username, 'username')", js)
        self.assertIn("'✓'", js)
        self.assertIn("'✗'", js)

    def test_salsa_cargo_departamento_are_editable_fields(self) -> None:
        store.save_salsa_ticket_analysis({
            "ticket_key": "IZ-70001",
            "classification": "CREATE_USER",
            "level": "LEVEL_1",
            "status": "REVISION_REQUIRED",
            "intent": "Criar user",
            "justification": "Pedido de criação",
            "content_hash": "hash_cargo_dep",
            "extracted_data": {"sap_user_id": None},
            "missing_info": [],
            "suggested_next_action": "Validar dados",
            "requires_human_review": True,
            "confidence": 0.85,
            "rules_version": "1.1.0",
        })
        for field, value in (("cargo", "Analista Financeiro"), ("departamento", "Finanças")):
            result = main.api_salsa_it_update_ticket_extracted_data(
                "IZ-70001", main.SalsaExtractedDataUpdateRequest(field=field, value=value)
            )
            self.assertEqual(result["analysis"]["extracted_data"][field], value)

    def test_user_search_name_uses_exact_first_and_last_name(self) -> None:
        import sys as _sys
        project_root = str(Path(__file__).resolve().parents[2])
        if project_root not in _sys.path:
            _sys.path.insert(0, project_root)
        from sap_rfc.user_search_service import _exact_options_name

        rows = [r["TEXT"] for r in _exact_options_name("Adrian Gutierrez")]
        self.assertTrue(any("NAME_FIRST = 'Adrian' AND NAME_LAST = 'Gutierrez'" in r for r in rows))
        self.assertFalse(any("LIKE" in r for r in rows))
        self.assertTrue(all(len(r) <= 72 for r in rows))

    def test_create_user_operational_status_follows_required_fields(self) -> None:
        store.save_salsa_ticket_analysis({
            "ticket_key": "IZ-70002",
            "classification": "CREATE_USER",
            "level": "LEVEL_1",
            "status": "REVISION_REQUIRED",
            "intent": "Criar user",
            "justification": "Pedido de criação",
            "content_hash": "hash_op_status",
            "extracted_data": {},
            "missing_info": [],
            "suggested_next_action": "Validar dados",
            "requires_human_review": True,
            "confidence": 0.85,
            "rules_version": "1.1.0",
        })
        res = store.update_salsa_ticket_extracted_field("IZ-70002", "cargo", "Analista")
        self.assertEqual(res["operational_status"], "MISSING_INFORMATION")
        store.update_salsa_ticket_hr_data("IZ-70002", {
            "hr_pernr": "81000753", "sap_user_id": "S81000753",
            "hr_email": "flavia.depietri@salsajeans.com", "hr_first_name": "Flavia", "hr_last_name": "Depietri",
        })
        store.update_salsa_ticket_extracted_field("IZ-70002", "reference_user", "CSILVA")
        store.update_salsa_ticket_extracted_field("IZ-70002", "departamento", "Finanças")
        res = store.update_salsa_ticket_environment("IZ-70002", ["PRD"])
        self.assertEqual(res["operational_status"], "READY_FOR_REVIEW")
        self.assertEqual(res["missing_info"], [])

    def test_salsa_create_user_button_copies_active_roles_then_previews_and_confirms(self) -> None:
        html = (Path(__file__).resolve().parents[1] / "web_api" / "templates" / "index.html").read_text(encoding="utf-8")
        js = (Path(__file__).resolve().parents[1] / "web_api" / "static" / "js" / "cockpit.agent.js").read_text(encoding="utf-8")
        self.assertIn('id="salsa-create-user-btn"', html)
        self.assertIn('id="salsa-create-user-status"', html)
        self.assertIn("createSalsaUserFromTicket", js)
        self.assertIn("/api/salsa-it-agent/pfcg/user/roles", js)
        self.assertIn("assignment_status === 'ATIVO'", js)
        self.assertIn("/api/salsa-it-agent/user/create/rfc/preview", js)
        self.assertIn("/api/salsa-it-agent/user/create/rfc/confirm", js)

    def test_ticket_credentials_resolve_creates_job_without_password_in_payload(self) -> None:
        resp = main.api_salsa_it_ticket_credentials_resolve(
            "ic-60365", main.SalsaTicketCredentialsRequest(username="s81000753")
        )
        data = _body(resp)
        self.assertIn("job_id", data)
        job = store.get_job(data["job_id"])
        self.assertEqual(job["task"], "ticket_credentials_resolve")
        self.assertEqual(job["params"], {"ticket_key": "IC-60365", "username": "S81000753"})
        self.assertNotIn("password", job["params"])

    def test_salsa_client_log_appends_event_line(self) -> None:
        import tempfile
        from unittest.mock import patch
        with tempfile.TemporaryDirectory() as tmp:
            with patch.dict(os.environ, {"SALSA_LOG_DIR": tmp}):
                resp = main.api_salsa_it_client_log(
                    main.SalsaClientLogRequest(ticket="IZ-60365", event="confirm_cancelled", detail="ok=false")
                )
                self.assertEqual(_body(resp)["status"], "ok")
            text = (Path(tmp) / "salsa_create_user.log").read_text(encoding="utf-8")
        self.assertIn('"event": "confirm_cancelled"', text)
        self.assertIn('"ticket": "IZ-60365"', text)

    def test_salsa_client_log_get_returns_saved_text(self) -> None:
        import tempfile
        from unittest.mock import patch
        with tempfile.TemporaryDirectory() as tmp:
            with patch.dict(os.environ, {"SALSA_LOG_DIR": tmp}):
                main.api_salsa_it_client_log(main.SalsaClientLogRequest(ticket="IZ-1", event="create_start"))
                resp = main.api_salsa_it_client_log_download()
                body = resp.body.decode("utf-8")
        self.assertIn('"event": "create_start"', body)
        self.assertIn("attachment", resp.headers.get("content-disposition", ""))

    def test_salsa_reset_password_locks_reference_cargo_departamento(self) -> None:
        html = (Path(__file__).resolve().parents[1] / "web_api" / "templates" / "index.html").read_text(encoding="utf-8")
        js = (Path(__file__).resolve().parents[1] / "web_api" / "static" / "js" / "cockpit.agent.js").read_text(encoding="utf-8")
        self.assertIn("applySalsaReadOnlyForClassification", js)
        self.assertIn("'RESET_PASSWORD'", js)
        self.assertIn('onchange="handleSalsaClassificationChange(this.value)"', html)
        self.assertIn('value="COMPENSACAO_CONTAS_OB74"', html)
        self.assertIn("isSalsaClassificationValidForProcess", js)
        # Reset: ativa com RH preenchido, utilizador SAP validado e pelo menos um ambiente; usa o job de alteração de password.
        self.assertIn("resetSalsaPasswordFromTicket", js)
        self.assertIn("/api/salsa-it-agent/user/password/change", js)

    def test_salsa_reference_user_has_auto_existence_mark(self) -> None:
        html = (Path(__file__).resolve().parents[1] / "web_api" / "templates" / "index.html").read_text(encoding="utf-8")
        js = (Path(__file__).resolve().parents[1] / "web_api" / "static" / "js" / "cockpit.agent.js").read_text(encoding="utf-8")
        self.assertIn('id="salsa-ref-user-mark"', html)
        self.assertIn("updateSalsaRefUserMark", js)
        self.assertIn("Utilizador de referência existe", js)
        self.assertIn("Utilizador de referência não existe", js)
        # Pesquisa por username e, se falhar, por nome; mais de um resultado -> mensagem.
        self.assertIn("resolveSalsaReferenceUser", js)
        self.assertIn("runSalsaUserSearch(value, 'name')", js)
        self.assertIn("Não é possível encontrar", js)
        # Mostra o user SAP encontrado ao lado do visto.
        self.assertIn("fullName", js)

    def test_salsa_user_hr_controls_share_one_row(self) -> None:
        html = (Path(__file__).resolve().parents[1] / "web_api" / "templates" / "index.html").read_text(encoding="utf-8")
        start = html.index('id="salsa-card-user"')
        end = html.index('id="salsa-modal-hr-result"', start)
        block = html[start:end]
        # Ambiente(s), lupa, Nº colaborador RH e Utilizador de Referência ficam numa unica linha flex.
        self.assertRegex(block, r'<div style="display:flex; gap:6px; align-items:flex-end; justify-content:flex-start;">\s*<button[^>]*id="salsa-modal-search-hr"')
        # Ordem: lupa, Nº colaborador RH, Utilizador de Referência, Ambiente(s).
        self.assertLess(block.index('id="salsa-modal-search-hr"'), block.index('id="salsa-modal-input-hr-pernr"'))
        self.assertLess(block.index('id="salsa-modal-input-hr-pernr"'), block.index('id="salsa-modal-input-ref-user"'))
        self.assertLess(block.index('id="salsa-modal-input-ref-user"'), block.index('id="salsa-env-cb-prd"'))
        self.assertNotIn("salsa-modal-input-user", block)
        self.assertNotIn("margin-top:7px", block)

    # ---- POST: criacao de job -------------------------------------------------

    def test_pfcg_analyze_creates_job(self) -> None:
        resp = main.api_salsa_it_pfcg_analyze(
            main.SalsaItPfcgAnalyzeRequest(role_name="Z_FI_CLIENTES")
        )
        data = _body(resp)
        self.assertIn("job_id", data)
        self.assertEqual(data["state"], "pending")
        self.assertEqual(data["role_name"], "Z_FI_CLIENTES")

        job = store.get_job(data["job_id"])
        self.assertEqual(job["task"], "pfcg_role_analysis")
        self.assertEqual(job["params"].get("role_name"), "Z_FI_CLIENTES")
        self.assertEqual(job["params"].get("system"), "PRD")  # default

    def test_pfcg_analyze_passes_system(self) -> None:
        data = _body(
            main.api_salsa_it_pfcg_analyze(
                main.SalsaItPfcgAnalyzeRequest(role_name="Z_X", system="qad")
            )
        )
        self.assertEqual(store.get_job(data["job_id"])["params"].get("system"), "QAD")

    def test_pfcg_analyze_rejects_bad_system(self) -> None:
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_pfcg_analyze(
                main.SalsaItPfcgAnalyzeRequest(role_name="Z_X", system="XPTO")
            )
        self.assertEqual(ctx.exception.status_code, 400)

    def test_pfcg_analyze_rejects_invalid_role_name(self) -> None:
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_pfcg_analyze(
                main.SalsaItPfcgAnalyzeRequest(role_name="nome invalido !!")
            )
        self.assertEqual(ctx.exception.status_code, 400)

    def test_select_excel_creates_job(self) -> None:
        resp = main.api_salsa_it_pfcg_create_select_excel()
        data = _body(resp)
        self.assertIn("job_id", data)
        self.assertEqual(store.get_job(data["job_id"])["task"], "select_excel_file")

    def test_transactions_and_users_analyze_create_jobs(self) -> None:
        req = main.SalsaItPfcgAnalyzeRequest(role_name="Z_ROLE_X")
        t = _body(main.api_salsa_it_pfcg_transactions_analyze(req))
        u = _body(main.api_salsa_it_pfcg_users_analyze(req))
        self.assertEqual(store.get_job(t["job_id"])["task"], "pfcg_role_transactions_analysis")
        self.assertEqual(store.get_job(u["job_id"])["task"], "pfcg_role_users_analysis")

    def test_transaction_roles_create_job_and_states(self) -> None:
        created = _body(
            main.api_salsa_it_pfcg_transaction_roles(
                main.SalsaItPfcgTransactionRolesRequest(tcode="fb01")
            )
        )
        self.assertEqual(created["tcode"], "FB01")
        job = store.get_job(created["job_id"])
        self.assertEqual(job["task"], "pfcg_transaction_roles")
        self.assertEqual(job["params"].get("tcode"), "FB01")

        got = _body(main.api_salsa_it_pfcg_transaction_roles_job(created["job_id"]))
        self.assertEqual(got["state"], "pending")

        self._complete_job(
            created["job_id"],
            "succeeded",
            json.dumps(
                {
                    "ok": True,
                    "status": "OK",
                    "tcode": "FB01",
                    "tcode_description": "Enter Incoming Invoice",
                    "count": 1,
                    "roles": [
                        {"role": "Z_FI_X", "description": "FI X", "composite_parents": ["C_FI"], "segredo": "x"}
                    ],
                    "system": "PRD",
                    "client": "100",
                    "segredo_top": "x",
                }
            ),
            "",
        )
        done = _body(main.api_salsa_it_pfcg_transaction_roles_job(created["job_id"]))
        self.assertEqual(done["state"], "succeeded")
        self.assertEqual(done["result"]["count"], 1)
        self.assertEqual(done["result"]["roles"][0]["role"], "Z_FI_X")
        self.assertEqual(done["result"]["roles"][0]["composite_parents"], ["C_FI"])
        self.assertNotIn("segredo", done["result"]["roles"][0])
        self.assertNotIn("segredo_top", done["result"])

    def test_transaction_roles_rejects_bad_tcode(self) -> None:
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_pfcg_transaction_roles(
                main.SalsaItPfcgTransactionRolesRequest(tcode="")
            )
        self.assertEqual(ctx.exception.status_code, 400)

    def test_object_roles_create_job_and_shape(self) -> None:
        created = _body(
            main.api_salsa_it_pfcg_object_roles(
                main.SalsaItPfcgObjectRolesRequest(auth_object="s_tcode")
            )
        )
        self.assertEqual(created["auth_object"], "S_TCODE")
        job = store.get_job(created["job_id"])
        self.assertEqual(job["task"], "pfcg_object_roles")
        self.assertEqual(job["params"].get("auth_object"), "S_TCODE")

        got = _body(main.api_salsa_it_pfcg_object_roles_job(created["job_id"]))
        self.assertEqual(got["state"], "pending")

        self._complete_job(
            created["job_id"],
            "succeeded",
            json.dumps(
                {
                    "ok": True,
                    "status": "OK",
                    "auth_object": "S_TCODE",
                    "auth_object_text": "Transaction Code Check at Transaction Start",
                    "count": 1,
                    "roles": [{"role": "Z_X", "description": "X", "composite_parents": [], "seg": "x"}],
                    "system": "PRD",
                    "client": "100",
                }
            ),
            "",
        )
        done = _body(main.api_salsa_it_pfcg_object_roles_job(created["job_id"]))
        self.assertEqual(done["state"], "succeeded")
        self.assertEqual(done["result"]["roles"][0]["role"], "Z_X")
        self.assertNotIn("seg", done["result"]["roles"][0])

    def test_object_roles_rejects_bad_object(self) -> None:
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_pfcg_object_roles(
                main.SalsaItPfcgObjectRolesRequest(auth_object="")
            )
        self.assertEqual(ctx.exception.status_code, 400)

    def test_user_roles_create_job_and_shape(self) -> None:
        created = _body(
            main.api_salsa_it_pfcg_user_roles(
                main.SalsaItPfcgUserRolesRequest(username="clopes")
            )
        )
        self.assertEqual(created["username"], "CLOPES")
        job = store.get_job(created["job_id"])
        self.assertEqual(job["task"], "pfcg_user_roles")
        self.assertEqual(job["params"].get("username"), "CLOPES")

        got = _body(main.api_salsa_it_pfcg_user_roles_job(created["job_id"]))
        self.assertEqual(got["state"], "pending")

        self._complete_job(
            created["job_id"],
            "succeeded",
            json.dumps(
                {
                    "ok": True,
                    "status": "OK",
                    "username": "CLOPES",
                    "count": 1,
                    "roles": [
                        {
                            "role": "Z_FI",
                            "description": "FI",
                            "valid_from": "01/01/2026",
                            "valid_to": "31/12/9999",
                            "assignment_status": "ATIVO",
                            "seg": "x",
                        }
                    ],
                    "system": "PRD",
                    "client": "100",
                }
            ),
            "",
        )
        done = _body(main.api_salsa_it_pfcg_user_roles_job(created["job_id"]))
        self.assertEqual(done["state"], "succeeded")
        self.assertEqual(done["result"]["roles"][0]["role"], "Z_FI")
        self.assertEqual(done["result"]["roles"][0]["assignment_status"], "ATIVO")
        self.assertNotIn("seg", done["result"]["roles"][0])

    def test_user_roles_rejects_bad_user(self) -> None:
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_pfcg_user_roles(
                main.SalsaItPfcgUserRolesRequest(username="")
            )
        self.assertEqual(ctx.exception.status_code, 400)

    def test_user_data_create_job_and_shape(self) -> None:
        created = _body(
            main.api_salsa_it_user_data(
                main.SalsaItUserDataRequest(username="clopes", kind="master", system="qad")
            )
        )
        self.assertEqual(created["username"], "CLOPES")
        self.assertEqual(created["kind"], "master")
        job = store.get_job(created["job_id"])
        self.assertEqual(job["task"], "user_data")
        self.assertEqual(job["params"].get("kind"), "master")
        self.assertEqual(job["params"].get("system"), "QAD")

        self._complete_job(
            created["job_id"],
            "succeeded",
            json.dumps(
                {
                    "ok": True, "status": "OK", "username": "CLOPES", "kind": "master",
                    "fields": [{"label": "Tipo", "value": "A - Dialog", "x": 1}],
                    "system": "QAD", "client": "100",
                }
            ),
            "",
        )
        done = _body(main.api_salsa_it_user_data_job(created["job_id"]))
        self.assertEqual(done["state"], "succeeded")
        self.assertEqual(done["result"]["fields"][0]["label"], "Tipo")
        self.assertNotIn("x", done["result"]["fields"][0])

    def test_user_data_rejects_bad_kind(self) -> None:
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_user_data(
                main.SalsaItUserDataRequest(username="X", kind="xpto")
            )
        self.assertEqual(ctx.exception.status_code, 400)

    def test_user_search_create_job_and_shape(self) -> None:
        created = _body(
            main.api_salsa_it_user_search(
                main.SalsaItUserSearchRequest(query="Silva", system="prd")
            )
        )
        self.assertEqual(created["query"], "Silva")
        job = store.get_job(created["job_id"])
        self.assertEqual(job["task"], "user_search")
        self.assertEqual(job["params"].get("query"), "Silva")

        self._complete_job(
            created["job_id"],
            "succeeded",
            json.dumps({
                "ok": True, "status": "OK", "query": "Silva", "count": 1,
                "users": [{"username": "JSILVA", "full_name": "João Silva", "x": 1}],
                "system": "PRD", "client": "100",
            }),
            "",
        )
        done = _body(main.api_salsa_it_user_search_job(created["job_id"]))
        self.assertEqual(done["state"], "succeeded")
        self.assertEqual(done["result"]["users"][0]["username"], "JSILVA")
        self.assertNotIn("x", done["result"]["users"][0])

    def test_user_search_rejects_short_query(self) -> None:
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_user_search(
                main.SalsaItUserSearchRequest(query="a")
            )
        self.assertEqual(ctx.exception.status_code, 400)

    def test_pfcg_search_create_job_and_shape(self) -> None:
        created = _body(
            main.api_salsa_it_pfcg_search(
                main.SalsaItPfcgSearchRequest(pattern="z*equipa*", system="qad")
            )
        )
        self.assertEqual(created["pattern"], "Z*EQUIPA*")
        job = store.get_job(created["job_id"])
        self.assertEqual(job["task"], "pfcg_role_search")
        self.assertEqual(job["params"].get("pattern"), "Z*EQUIPA*")
        self.assertEqual(job["params"].get("system"), "QAD")

        got = _body(main.api_salsa_it_pfcg_search_job(created["job_id"]))
        self.assertEqual(got["state"], "pending")

        self._complete_job(
            created["job_id"],
            "succeeded",
            json.dumps({
                "ok": True, "status": "OK", "pattern": "Z*EQUIPA*", "count": 1,
                "roles": [{"role": "Z_IT_EQUIPA_INTERNA", "description": "Equipa Interna IT", "x": 1}],
                "system": "QAD", "client": "100",
            }),
            "",
        )
        done = _body(main.api_salsa_it_pfcg_search_job(created["job_id"]))
        self.assertEqual(done["state"], "succeeded")
        self.assertEqual(done["result"]["roles"][0]["role"], "Z_IT_EQUIPA_INTERNA")
        self.assertNotIn("x", done["result"]["roles"][0])

    def test_pfcg_search_rejects_short_pattern(self) -> None:
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_pfcg_search(
                main.SalsaItPfcgSearchRequest(pattern="a*")
            )
        self.assertEqual(ctx.exception.status_code, 400)

    def test_pfcg_search_job_wrong_task_returns_400(self) -> None:
        other = store.create_job("select_excel_file", {})
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_pfcg_search_job(other["id"])
        self.assertEqual(ctx.exception.status_code, 400)

    def test_pfcg_search_job_unknown_id_returns_404(self) -> None:
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_pfcg_search_job("nao-existe-1234")
        self.assertEqual(ctx.exception.status_code, 404)

    # ---- CUA (SU10) via job sap_cockpit / script CUA_*_WEB.py --------------

    def test_cua_remover_individual_cria_job_sap_cockpit(self) -> None:
        created = _body(
            main.api_salsa_it_cua_remover(
                main.SalsaItCuaAdicionarRequest(
                    mode="individual", system="prd",
                    username="clopes", agr_name="z_fi", subsystem="s4pclnt100",
                )
            )
        )
        self.assertIn("job_id", created)
        self.assertEqual(created["mode"], "individual")
        self.assertEqual(created["system"], "PRD")
        job = store.get_job(created["job_id"])
        self.assertEqual(job["task"], "sap_cockpit")
        self.assertEqual(job["params"].get("subprocesso"), "CUA_REMOVE_WEB.py")
        self.assertEqual(job["params"].get("ambiente"), "PRD")
        self.assertEqual(job["params"].get("utilizador"), "CLOPES")
        self.assertEqual(job["params"].get("agr_name"), "Z_FI")
        self.assertEqual(job["params"].get("subsystem"), "S4PCLNT100")

    def test_cua_adicionar_usa_script_web(self) -> None:
        created = _body(
            main.api_salsa_it_cua_adicionar(
                main.SalsaItCuaAdicionarRequest(
                    mode="individual", system="dev",
                    username="x", agr_name="z_x", subsystem="s4dclnt100",
                )
            )
        )
        job = store.get_job(created["job_id"])
        self.assertEqual(job["params"].get("subprocesso"), "CUA_ADICIONAR_WEB.py")

    def test_cua_remover_individual_incompleto_da_400(self) -> None:
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_cua_remover(
                main.SalsaItCuaAdicionarRequest(mode="individual", system="prd", username="clopes")
            )
        self.assertEqual(ctx.exception.status_code, 400)

    def test_cua_remover_mode_invalido_da_400(self) -> None:
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_cua_remover(
                main.SalsaItCuaAdicionarRequest(mode="xpto", system="prd")
            )
        self.assertEqual(ctx.exception.status_code, 400)

    def test_cua_remover_excel_selecao_inexistente_da_404(self) -> None:
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_cua_remover(
                main.SalsaItCuaAdicionarRequest(mode="excel", system="prd", selection_id="nao-existe")
            )
        self.assertEqual(ctx.exception.status_code, 404)

    # ---- GET: mapeamento de estado / validacao do job ----------------------

    def test_analyze_job_pending_state(self) -> None:
        created = _body(
            main.api_salsa_it_pfcg_analyze(
                main.SalsaItPfcgAnalyzeRequest(role_name="Z_PENDING")
            )
        )
        got = _body(main.api_salsa_it_pfcg_analyze_job(created["job_id"]))
        self.assertEqual(got["state"], "pending")

    def test_analyze_job_unknown_id_returns_404(self) -> None:
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_pfcg_analyze_job("nao-existe-1234")
        self.assertEqual(ctx.exception.status_code, 404)

    def test_analyze_job_wrong_task_returns_400(self) -> None:
        other = store.create_job("select_excel_file", {})
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_pfcg_analyze_job(other["id"])
        self.assertEqual(ctx.exception.status_code, 400)

    def test_analyze_job_succeeded_is_shaped(self) -> None:
        created = _body(
            main.api_salsa_it_pfcg_analyze(
                main.SalsaItPfcgAnalyzeRequest(role_name="Z_DONE")
            )
        )
        self._complete_job(
            created["job_id"],
            "succeeded",
            json.dumps(
                {
                    "ok": True,
                    "status": "VALID",
                    "role": "Z_DONE",
                    "description": "desc",
                    "language": "PT",
                    "system": "PRD",
                    "client": "100",
                    "segredo_interno": "nao deve sair",
                }
            ),
            "",
        )
        got = _body(main.api_salsa_it_pfcg_analyze_job(created["job_id"]))
        self.assertEqual(got["state"], "succeeded")
        self.assertEqual(got["result"]["role"], "Z_DONE")
        self.assertNotIn("segredo_interno", got["result"])  # whitelist de campos

    def test_analyze_job_failed_state(self) -> None:
        created = _body(
            main.api_salsa_it_pfcg_analyze(
                main.SalsaItPfcgAnalyzeRequest(role_name="Z_FAIL")
            )
        )
        self._complete_job(created["job_id"], "failed", "boom", "")
        got = _body(main.api_salsa_it_pfcg_analyze_job(created["job_id"]))
        self.assertEqual(got["state"], "failed")

    def test_projeto_perfil_su53_create_job(self) -> None:
        created = _body(
            main.api_salsa_it_projeto_perfil(
                "su53",
                main.SalsaItProjetoPerfilRequest(username="S2795", environment="PRD"),
            )
        )
        self.assertIn("job_id", created)
        self.assertEqual(created["state"], "pending")

    def test_projeto_perfil_su53_job_succeeded(self) -> None:
        created = _body(
            main.api_salsa_it_projeto_perfil(
                "su53",
                main.SalsaItProjetoPerfilRequest(username="S2795", environment="PRD"),
            )
        )
        payload_result = {
            "ok": True,
            "usuario": "S2795",
            "target_env": "PRD",
            "total_erros": 31,
            "total_transacoes": 4,
            "total_objetos": 1,
            "transacoes": [{"tcode": "ME21N", "rc": 4}],
            "objetos": [{"objeto": "B_BUP_PCPT", "rc": 12}],
            "message": "Diagnóstico SU53 concluído para S2795 em PRD.",
        }
        self._complete_job(
            created["job_id"],
            "succeeded",
            json.dumps(payload_result),
            "",
        )
        got = _body(main.api_salsa_it_projeto_perfil_job("su53", created["job_id"]))
        self.assertEqual(got["state"], "succeeded")
        self.assertEqual(got["result"]["usuario"], "S2795")
        self.assertEqual(got["result"]["total_erros"], 31)

    def test_projeto_perfil_atribuir_su53_create_and_succeed(self) -> None:
        created = _body(
            main.api_salsa_it_projeto_perfil(
                "atribuir_su53",
                main.SalsaItProjetoPerfilRequest(username="S2795", environment="PRD"),
            )
        )
        self.assertIn("job_id", created)
        self.assertEqual(created["state"], "pending")

        payload_result = {
            "ok": True,
            "usuario": "S2795",
            "composite_role": "Z_BR_BUYER_SPECIALIST",
            "target_env": "PRD",
            "funcoes_atribuidas": [{"tcode": "ME21N", "role": "Z_PURCHASE_ORDER_CREATE"}],
            "objetos_atribuidos": [{"objeto": "B_BUP_PCPT", "actvt": "03"}],
            "total_funcoes_atribuidas": 1,
            "total_objetos_atribuidos": 1,
            "message": "Atribuição concluída para S2795.",
        }
        self._complete_job(
            created["job_id"],
            "succeeded",
            json.dumps(payload_result),
            "",
        )
        got = _body(main.api_salsa_it_projeto_perfil_job("atribuir_su53", created["job_id"]))
        self.assertEqual(got["state"], "succeeded")
        self.assertEqual(got["result"]["usuario"], "S2795")
        self.assertEqual(got["result"]["total_funcoes_atribuidas"], 1)
        self.assertEqual(got["result"]["total_objetos_atribuidos"], 1)

    def test_otpm_validate_create_job_and_states(self) -> None:
        # 1. Validação com ambiente inválido é rejeitada
        with self.assertRaises(HTTPException) as ctx:
            main.api_salsa_it_otpm_validate(
                main.OtpmValidateRequest(environment="PRD", excel_path=r"C:\test.xlsx")
            )
        self.assertEqual(ctx.exception.status_code, 400)

        # 2. Criar job de validação válido em DEV
        created = _body(
            main.api_salsa_it_otpm_validate(
                main.OtpmValidateRequest(environment="DEV", excel_path=r"C:\test.xlsx")
            )
        )
        self.assertIn("job_id", created)
        self.assertEqual(created["state"], "pending")
        self.assertEqual(created["environment"], "DEV")

        # 3. Consultar em running
        self._mark_running(created["job_id"])
        running = _body(main.api_salsa_it_otpm_validate_job(created["job_id"]))
        self.assertEqual(running["state"], "running")

        # 4. Concluir com sucesso
        payload_result = {
            "ok": True,
            "status": "VALIDATED",
            "environment": "DEV",
            "file_name": "test.xlsx",
            "total_chains": 1,
            "total_actions_needed": 1,
            "chains": [],
        }
        self._complete_job(created["job_id"], "succeeded", json.dumps(payload_result), "")
        got = _body(main.api_salsa_it_otpm_validate_job(created["job_id"]))
        self.assertEqual(got["state"], "succeeded")
        self.assertEqual(got["result"]["total_chains"], 1)

    def test_otpm_dry_run_and_confirm(self) -> None:
        # 1. Criar job de dry-run
        created = _body(
            main.api_salsa_it_otpm_dry_run(
                main.OtpmDryRunRequest(environment="DEV", excel_path=r"C:\test.xlsx")
            )
        )
        job_id = created["job_id"]
        self.assertEqual(created["state"], "pending")

        # 2. Concluir dry-run com sucesso
        payload_dry_run = {
            "ok": True,
            "status": "DRY_RUN_COMPLETED",
            "dry_run": True,
            "environment": "DEV",
            "file_name": "test.xlsx",
            "excel_path": r"C:\test.xlsx",
            "total_chains": 1,
            "total_actions_needed": 1,
            "chains": [],
            "dry_run_actions": [{"panam": "TEST", "action": "CRIAR"}],
        }
        self._complete_job(job_id, "succeeded", json.dumps(payload_dry_run), "")
        res_dry_run = _body(main.api_salsa_it_otpm_dry_run_job(job_id))
        self.assertEqual(res_dry_run["state"], "succeeded")
        self.assertTrue(res_dry_run["result"]["ok"])

        # 3. Confirmar a partir do dry-run
        confirm = _body(
            main.api_salsa_it_otpm_confirm(
                main.OtpmConfirmRequest(dry_run_job_id=job_id, request_number="S4QK900123")
            )
        )
        self.assertIn("job_id", confirm)
        self.assertEqual(confirm["state"], "pending")

        # 4. Concluir execução real
        self._complete_job(
            confirm["job_id"],
            "succeeded",
            json.dumps({"ok": True, "status": "COMPLETED", "message": "Sucesso"}),
            "",
        )
        got_confirm = _body(main.api_salsa_it_otpm_confirm_job(confirm["job_id"]))
        self.assertEqual(got_confirm["state"], "succeeded")
        self.assertTrue(got_confirm["result"]["ok"])

    def test_otpm_creation_continues_without_confirmation_popup(self) -> None:
        js = (
            Path(__file__).resolve().parents[1]
            / "web_api"
            / "static"
            / "js"
            / "cockpit.agent.js"
        ).read_text(encoding="utf-8")

        self.assertNotIn("salsaAsyncConfirm", js)
        self.assertIn("cadeia_auto_confirmed", js)
        self.assertIn("A executar criação no SAP (DEV)...", js)


def tearDownModule() -> None:
    shutil.rmtree(_TMPDIR, ignore_errors=True)


if __name__ == "__main__":
    unittest.main()
