from __future__ import annotations

import sqlite3
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

import pytest

from sap_debug.approval_service import ExternalApprovalService, compute_plan_hash
from sap_debug.audit import SapAuditLogger
from sap_debug.execution_gateway import GatewayPolicyConfig, SapDebugExecutionGateway
from sap_debug.models import SapEnvironment
from sap_debug.security import SapSecurityError
from sap_debug.session_lock import SapDebugSessionLockStore


def _make_gateway(tmp_path: Path):
    approval_svc = ExternalApprovalService(
        store_dir=tmp_path / "approvals",
        signing_secret="phase6-test-secret",
    )
    lock_store = SapDebugSessionLockStore(db_path=tmp_path / "gateway.sqlite3")
    audit = SapAuditLogger(log_path=tmp_path / "audit.jsonl")
    policy = GatewayPolicyConfig(
        dedicated_users_dev=frozenset({"Z_AIDBG_DEV"}),
        dedicated_users_qad=frozenset({"Z_AIDBG_QAD"}),
        require_https_for_active_debug=True,
        allow_unencrypted_http_dev=False,
    )
    gw = SapDebugExecutionGateway(
        approval_service=approval_svc,
        lock_store=lock_store,
        audit_logger=audit,
        policy=policy,
    )
    return gw, approval_svc, lock_store, audit


def _make_fake_adt(
    *,
    base_url: str = "https://sap-qad.internal:44300",
    user: str = "Z_AIDBG_QAD",
    verify_ssl: bool = True,
    ca_bundle: str | None = None,
):
    adt = MagicMock()
    adt.config = SimpleNamespace(
        environment=SapEnvironment.QAD,
        base_url=base_url,
        client="100",
        user=user,
        password="secret",
        verify_ssl=verify_ssl,
        ca_bundle=ca_bundle,
    )
    return adt


# ---------------------------------------------------------------------------
# 1. Persistent SQLite Session Lock Tests
# ---------------------------------------------------------------------------


def test_session_lock_exclusive_and_release(tmp_path: Path):
    locks = SapDebugSessionLockStore(db_path=tmp_path / "locks.sqlite3")
    l1 = locks.acquire(
        system="QAD",
        client="100",
        technical_user="Z_AIDBG_QAD",
        investigation_id="inv_1",
        timeout_seconds=60,
    )
    assert l1["state"] == "ACTIVE"

    # Concurrent session on same (system, client, technical_user) MUST fail
    with pytest.raises(SapSecurityError, match="already locked|Concurrent"):
        locks.acquire(
            system="QAD",
            client="100",
            technical_user="Z_AIDBG_QAD",
            investigation_id="inv_2",
            timeout_seconds=60,
        )

    # Heartbeat extends lock
    hb = locks.heartbeat(l1["session_id"], extend_seconds=90)
    assert hb["session_id"] == l1["session_id"]
    assert hb["expires_at"]

    # Release unblocks next session
    locks.release(l1["session_id"], details="clean")
    assert locks.list_locks(state="ACTIVE") == []
    l2 = locks.acquire(
        system="QAD",
        client="100",
        technical_user="Z_AIDBG_QAD",
        investigation_id="inv_2",
        timeout_seconds=60,
    )
    assert l2["state"] == "ACTIVE"


def test_session_lock_timeout_marks_cleanup_required_and_blocks_new_sessions(tmp_path: Path):
    db_file = tmp_path / "locks.sqlite3"
    locks = SapDebugSessionLockStore(db_path=db_file)
    l1 = locks.acquire(
        system="QAD",
        client="100",
        technical_user="Z_AIDBG_QAD",
        investigation_id="inv_timeout",
        timeout_seconds=60,
    )
    # Simulate timeout expiry by backdating expires_at in SQLite
    with sqlite3.connect(str(db_file)) as conn:
        conn.execute(
            "UPDATE debug_session_locks SET expires_at = ? WHERE session_id = ?",
            ("2020-01-01T00:00:00+00:00", l1["session_id"]),
        )
        conn.commit()

    # Attempting a new lock marks expired lock as CLEANUP_REQUIRED and blocks
    with pytest.raises(SapSecurityError, match="CLEANUP_REQUIRED"):
        locks.acquire(
            system="QAD",
            client="100",
            technical_user="Z_AIDBG_QAD",
            investigation_id="inv_next",
            timeout_seconds=60,
        )

    all_locks = locks.list_locks(state="CLEANUP_REQUIRED")
    assert len(all_locks) == 1
    assert all_locks[0]["session_id"] == l1["session_id"]

    # After explicit cleanup release, new sessions are permitted
    locks.release(l1["session_id"], details="cleaned up")
    l2 = locks.acquire(
        system="QAD",
        client="100",
        technical_user="Z_AIDBG_QAD",
        investigation_id="inv_next",
        timeout_seconds=60,
    )
    assert l2["state"] == "ACTIVE"


def test_session_lock_reconcile_after_restart(tmp_path: Path):
    db_file = tmp_path / "locks.sqlite3"
    locks1 = SapDebugSessionLockStore(db_path=db_file)
    locks1.acquire(
        system="DEV",
        client="100",
        technical_user="Z_AIDBG_DEV",
        investigation_id="inv_crash",
        timeout_seconds=300,
    )
    # Simulate process restart with new store instance
    locks2 = SapDebugSessionLockStore(db_path=db_file)
    marked = locks2.reconcile_after_restart()
    assert len(marked) == 1
    assert len(locks2.list_locks(state="CLEANUP_REQUIRED")) == 1


# ---------------------------------------------------------------------------
# 2. Execution Gateway Security Boundary Tests
# ---------------------------------------------------------------------------


def test_gateway_blocks_prd_and_shared_users_and_request_user_tampering(tmp_path: Path):
    gw, _, _, _ = _make_gateway(tmp_path)

    with pytest.raises(SapSecurityError, match="PRD"):
        gw.validate_dedicated_identity(
            environment=SapEnvironment.PRD,
            authenticated_user="Z_AIDBG_QAD",
            request_user="Z_AIDBG_QAD",
        )

    with pytest.raises(SapSecurityError, match="shared/non-dedicated"):
        gw.validate_dedicated_identity(
            environment=SapEnvironment.QAD,
            authenticated_user="CSILVA",
            request_user="CSILVA",
        )

    with pytest.raises(SapSecurityError, match="requestUser tampering"):
        gw.validate_dedicated_identity(
            environment=SapEnvironment.QAD,
            authenticated_user="Z_AIDBG_QAD",
            request_user="CSILVA",
        )

    assert (
        gw.validate_dedicated_identity(
            environment=SapEnvironment.QAD,
            authenticated_user="Z_AIDBG_QAD",
            request_user="Z_AIDBG_QAD",
        )
        == "Z_AIDBG_QAD"
    )


def test_gateway_enforces_strict_https_and_verify_ssl(tmp_path: Path):
    gw, _, _, _ = _make_gateway(tmp_path)

    with pytest.raises(SapSecurityError, match="HTTPS"):
        gw.validate_channel_security(
            environment=SapEnvironment.QAD,
            base_url="http://sap-qad.internal:8000",
            verify_ssl=True,
            ca_bundle=None,
        )

    with pytest.raises(SapSecurityError, match="verify_ssl=True"):
        gw.validate_channel_security(
            environment=SapEnvironment.QAD,
            base_url="https://sap-qad.internal:44300",
            verify_ssl=False,
            ca_bundle=None,
        )

    with pytest.raises(SapSecurityError, match="SAP_ADT_CA_BUNDLE"):
        gw.validate_channel_security(
            environment=SapEnvironment.QAD,
            base_url="https://sap-qad.internal:44300",
            verify_ssl=True,
            ca_bundle=str(tmp_path / "missing_ca.pem"),
        )

    # Valid HTTPS + existing CA bundle passes
    ca_file = tmp_path / "corp_ca.pem"
    ca_file.write_text("-----BEGIN CERTIFICATE-----\nFAKE\n-----END CERTIFICATE-----\n", encoding="utf-8")
    gw.validate_channel_security(
        environment=SapEnvironment.QAD,
        base_url="https://sap-qad.internal:44300",
        verify_ssl=True,
        ca_bundle=str(ca_file),
    )


def test_gateway_executes_with_valid_approval_and_blocks_replay(tmp_path: Path, monkeypatch):
    gw, approval_svc, lock_store, _ = _make_gateway(tmp_path)
    plan = {"target_uri": "/sap/bc/adt/functions/groups/stfc/includes/lstfcu01", "line": 13}
    plan_hash = compute_plan_hash(plan)

    req = approval_svc.submit_request(
        investigation_id="inv_gw1",
        system="QAD",
        client="100",
        target_user="Z_AIDBG_QAD",
        debug_plan=plan,
        requested_operations=["execute_debug"],
    )
    apr = approval_svc.approve_request(
        req.request_id,
        approver_identity="CSILVA",
        ttl_minutes=20,
    )

    class _FakeController:
        def __init__(self, *args, **kwargs):
            pass

        def __enter__(self):
            return self

        def __exit__(self, exc_type, exc, tb):
            return False

        def set_controlled_breakpoint(self, uri: str, line: int):
            return {"id": "bp_fake_1", "uri": uri, "line": line}

        def cleanup(self):
            return {"clean": True, "removed": ["bp_fake_1"]}

    monkeypatch.setattr("sap_debug.execution_gateway.BreakpointSafetyController", _FakeController)
    adt = _make_fake_adt(user="Z_AIDBG_QAD")
    adt.request.return_value = SimpleNamespace(
        status=200,
        headers={},
        body='<asx:abap xmlns:asx="http://www.sap.com/abapxml"><asx:values/></asx:abap>',
    )

    res = gw.execute_approved_debug_plan(
        investigation_id="inv_gw1",
        environment="QAD",
        client="100",
        authenticated_user="Z_AIDBG_QAD",
        request_user="Z_AIDBG_QAD",
        debug_plan=plan,
        approval_id=apr.approval_id,
        approval_signature=apr.signature,
        adt_client=adt,
    )
    assert res["status"] in ("ok", "inconclusive")
    assert lock_store.list_locks(state="ACTIVE") == []
    assert len(lock_store.list_locks(state="RELEASED")) == 1

    # Replay with the same consumed approval MUST be rejected
    with pytest.raises(SapSecurityError):
        gw.execute_approved_debug_plan(
            investigation_id="inv_gw1",
            environment="QAD",
            client="100",
            authenticated_user="Z_AIDBG_QAD",
            request_user="Z_AIDBG_QAD",
            debug_plan=plan,
            approval_id=apr.approval_id,
            approval_signature=apr.signature,
            adt_client=adt,
        )
