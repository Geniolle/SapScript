from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from fastapi import HTTPException, Response
from starlette.requests import Request

COCKPIT_ROOT = Path(__file__).resolve().parents[1]
SAPSCRIPT_ROOT = COCKPIT_ROOT.parent
for p in (str(COCKPIT_ROOT), str(SAPSCRIPT_ROOT)):
    if p not in sys.path:
        sys.path.insert(0, p)

from sap_debug.approval_service import ExternalApprovalService
from sap_debug.audit import SapAuditLogger
from sap_debug.crypto_ed25519 import Ed25519KeyRing
from sap_debug.session_lock import SapDebugSessionLockStore
from sap_debug.state_machine import InvestigationStore
from web_api import sap_debug_routes
from web_api.sap_debug_auth import (
    ROLE_ADMIN,
    ROLE_APPROVER,
    ROLE_INVESTIGATOR,
    ROLE_VIEWER,
    SESSION_COOKIE_NAME,
    SapDebugAuthManager,
)


def _make_request(*, headers: dict[str, str] | None = None, cookies: dict[str, str] | None = None) -> Request:
    raw_headers: list[tuple[bytes, bytes]] = []
    for k, v in (headers or {}).items():
        raw_headers.append((k.lower().encode("latin-1"), v.encode("latin-1")))
    if cookies:
        cookie_str = "; ".join(f"{k}={v}" for k, v in cookies.items())
        raw_headers.append((b"cookie", cookie_str.encode("latin-1")))
    scope = {
        "type": "http",
        "method": "POST",
        "path": "/api/sap-debugger/test",
        "headers": raw_headers,
    }
    return Request(scope)


class SapDebugRoutesTest(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory(dir=str(COCKPIT_ROOT / "tests"))
        self.tmp_path = Path(self._tmp.name)
        self.inv_store = InvestigationStore(store_dir=self.tmp_path / "investigations")
        self.audit = SapAuditLogger(log_path=self.tmp_path / "audit.jsonl")
        self.ring = Ed25519KeyRing.generate()
        self.apr_svc = ExternalApprovalService(
            ed25519_keyring=self.ring,
            allow_legacy_hmac=False,
            store_dir=self.tmp_path / "approvals",
            audit_logger=self.audit,
        )
        self.lock_store = SapDebugSessionLockStore(db_path=self.tmp_path / "gateway.sqlite3")
        self.auth_mgr = SapDebugAuthManager(db_path=self.tmp_path / "auth.sqlite3")

        # Register individual accounts with distinct roles
        self.auth_mgr.register_user(username="VIEWER1", role=ROLE_VIEWER, secret="viewer-secret-01")
        self.auth_mgr.register_user(username="INVEST1", role=ROLE_INVESTIGATOR, secret="invest-secret-01")
        self.auth_mgr.register_user(username="APPROVER1", role=ROLE_APPROVER, secret="approver-secret-01")
        self.auth_mgr.register_user(username="ADMIN1", role=ROLE_ADMIN, secret="admin-secret-01")

        self._rt_patch = patch.object(
            sap_debug_routes,
            "_get_runtime_components",
            return_value=(self.inv_store, self.apr_svc, self.lock_store, self.audit, self.auth_mgr),
        )
        self._rt_patch.start()

    def tearDown(self) -> None:
        self._rt_patch.stop()
        self._tmp.cleanup()

    def _login(self, username: str, secret: str) -> dict:
        resp = Response()
        return sap_debug_routes.api_sap_debugger_login(
            sap_debug_routes.LoginRequest(username=username, secret=secret),
            resp,
        )

    def test_unauthenticated_and_header_spoofing_attempts_are_blocked(self) -> None:
        # Unauthenticated dashboard/audit -> 401
        with self.assertRaises(HTTPException) as ctx1:
            sap_debug_routes.api_sap_debugger_dashboard(_make_request())
        self.assertEqual(ctx1.exception.status_code, 401)

        with self.assertRaises(HTTPException) as ctx_audit:
            sap_debug_routes.api_list_audit(_make_request())
        self.assertEqual(ctx_audit.exception.status_code, 401)

        # Client-supplied X-Approver-User / X-Approver-Role spoofing -> 403
        sess = self._login("VIEWER1", "viewer-secret-01")
        spoofed_req = _make_request(
            headers={
                "Authorization": f"Bearer {sess['access_token']}",
                "X-Approver-User": "ADMIN1",
                "X-Approver-Role": "ADMIN",
            }
        )
        with self.assertRaises(HTTPException) as ctx_spoof:
            sap_debug_routes.api_sap_debugger_dashboard(spoofed_req)
        self.assertEqual(ctx_spoof.exception.status_code, 403)

    def test_rbac_csrf_sod_ed25519_and_session_revocation(self) -> None:
        inv_sess = self._login("INVEST1", "invest-secret-01")
        apr_sess = self._login("APPROVER1", "approver-secret-01")
        viewer_sess = self._login("VIEWER1", "viewer-secret-01")

        # Dashboard returns real zero metrics for authenticated viewer
        dash = sap_debug_routes.api_sap_debugger_dashboard(
            _make_request(headers={"Authorization": f"Bearer {viewer_sess['access_token']}"})
        )
        self.assertEqual(dash["metrics"]["total_investigations"], 0)

        # Viewer cannot create investigation -> 403
        with self.assertRaises(HTTPException) as ctx_v:
            sap_debug_routes.api_create_investigation(
                sap_debug_routes.CreateInvestigationRequest(
                    problem_description="Teste RBAC viewer bloqueado",
                    system="QAD",
                ),
                _make_request(headers={"Authorization": f"Bearer {viewer_sess['access_token']}"}),
            )
        self.assertEqual(ctx_v.exception.status_code, 403)

        # Cookie session WITHOUT CSRF token on POST -> 403
        with self.assertRaises(HTTPException) as ctx_csrf:
            sap_debug_routes.api_create_investigation(
                sap_debug_routes.CreateInvestigationRequest(
                    problem_description="Erro F5 201 na FB60 em QAD",
                    system="QAD",
                ),
                _make_request(cookies={SESSION_COOKIE_NAME: inv_sess["access_token"]}),
            )
        self.assertEqual(ctx_csrf.exception.status_code, 403)

        # Cookie session WITH valid CSRF token -> 200
        created = sap_debug_routes.api_create_investigation(
            sap_debug_routes.CreateInvestigationRequest(
                problem_description="Erro F5 201 na FB60 em QAD durante lançamento de fatura",
                system="QAD",
                client="100",
                user="Z_AIDBG_QAD",
                message_class="F5",
                message_number="201",
            ),
            _make_request(
                cookies={SESSION_COOKIE_NAME: inv_sess["access_token"]},
                headers={"X-CSRF-Token": inv_sess["csrf_token"]},
            ),
        )
        inv_id = created["investigation"]["investigation_id"]

        # Investigator cannot approve -> 403
        with self.assertRaises(HTTPException) as ctx_inv_apr:
            sap_debug_routes.api_approve_investigation(
                inv_id,
                sap_debug_routes.ApproveInvestigationRequest(),
                _make_request(headers={"Authorization": f"Bearer {inv_sess['access_token']}"}),
            )
        self.assertEqual(ctx_inv_apr.exception.status_code, 403)

        # Separation of duties: APPROVER1 creates own investigation -> cannot self-approve -> 403
        own_created = sap_debug_routes.api_create_investigation(
            sap_debug_routes.CreateInvestigationRequest(
                problem_description="Investigação criada pelo próprio aprovador",
                system="QAD",
            ),
            _make_request(headers={"Authorization": f"Bearer {apr_sess['access_token']}"}),
        )
        with self.assertRaises(HTTPException) as ctx_sod:
            sap_debug_routes.api_approve_investigation(
                own_created["investigation"]["investigation_id"],
                sap_debug_routes.ApproveInvestigationRequest(),
                _make_request(headers={"Authorization": f"Bearer {apr_sess['access_token']}"}),
            )
        self.assertEqual(ctx_sod.exception.status_code, 403)

        # Distinct APPROVER1 approves INVEST1's investigation -> 200 Ed25519
        approved = sap_debug_routes.api_approve_investigation(
            inv_id,
            sap_debug_routes.ApproveInvestigationRequest(ttl_minutes=20, max_steps=15, max_breakpoints=3),
            _make_request(
                cookies={SESSION_COOKIE_NAME: apr_sess["access_token"]},
                headers={"X-CSRF-Token": apr_sess["csrf_token"]},
            ),
        )
        self.assertEqual(approved["approval"]["signature_algorithm"], "Ed25519")
        self.assertTrue(approved["approval"]["key_id"])
        self.assertTrue(approved["approval"]["signature"])

        # Report & Audit work for authenticated principal
        rep = sap_debug_routes.api_get_investigation_report(
            inv_id,
            _make_request(headers={"Authorization": f"Bearer {viewer_sess['access_token']}"}),
        )
        self.assertIn(inv_id, rep["markdown"])

        # Logout revokes session -> subsequent call returns 401
        sap_debug_routes.api_sap_debugger_logout(
            _make_request(
                cookies={SESSION_COOKIE_NAME: viewer_sess["access_token"]},
                headers={"X-CSRF-Token": viewer_sess["csrf_token"]},
            ),
            Response(),
        )
        with self.assertRaises(HTTPException) as ctx_revoked:
            sap_debug_routes.api_sap_debugger_dashboard(
                _make_request(headers={"Authorization": f"Bearer {viewer_sess['access_token']}"})
            )
        self.assertEqual(ctx_revoked.exception.status_code, 401)

    def test_prd_approval_is_permanently_blocked(self) -> None:
        inv_sess = self._login("INVEST1", "invest-secret-01")
        adm_sess = self._login("ADMIN1", "admin-secret-01")

        created = sap_debug_routes.api_create_investigation(
            sap_debug_routes.CreateInvestigationRequest(
                problem_description="Análise read-only em PRD erro M8 081",
                system="PRD",
                client="100",
                user="CSILVA",
            ),
            _make_request(headers={"Authorization": f"Bearer {inv_sess['access_token']}"}),
        )
        inv_id = created["investigation"]["investigation_id"]

        with self.assertRaises(HTTPException) as ctx:
            sap_debug_routes.api_approve_investigation(
                inv_id,
                sap_debug_routes.ApproveInvestigationRequest(),
                _make_request(headers={"Authorization": f"Bearer {adm_sess['access_token']}"}),
            )
        self.assertEqual(ctx.exception.status_code, 403)

    def test_personal_mode_allows_authenticated_consultant_to_approve_own_investigation(self) -> None:
        self.auth_mgr.register_user(username="CSILVA", role=ROLE_APPROVER, secret="csilva-personal-01")
        cs_sess = self._login("CSILVA", "csilva-personal-01")

        with patch.dict("os.environ", {"SAP_DEBUG_MODE": "personal"}):
            created = sap_debug_routes.api_create_investigation(
                sap_debug_routes.CreateInvestigationRequest(
                    problem_description="Investigação pessoal CSILVA em QAD STFC_CONNECTION",
                    system="QAD",
                    client="100",
                    user="CSILVA",
                ),
                _make_request(
                    cookies={SESSION_COOKIE_NAME: cs_sess["access_token"]},
                    headers={"X-CSRF-Token": cs_sess["csrf_token"]},
                ),
            )
            inv_id = created["investigation"]["investigation_id"]

            approved = sap_debug_routes.api_approve_investigation(
                inv_id,
                sap_debug_routes.ApproveInvestigationRequest(ttl_minutes=20, max_steps=10, max_breakpoints=2),
                _make_request(
                    cookies={SESSION_COOKIE_NAME: cs_sess["access_token"]},
                    headers={"X-CSRF-Token": cs_sess["csrf_token"]},
                ),
            )
            self.assertEqual(approved["approval"]["signature_algorithm"], "Ed25519")
            self.assertIn("CSILVA", approved["approval"]["approved_by"])


if __name__ == "__main__":
    unittest.main()
