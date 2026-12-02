from __future__ import annotations

import shutil
import tempfile
import unittest
from pathlib import Path

from fastapi import HTTPException
from pydantic import ValidationError
from starlette.requests import Request

from web_api import main, store


def _request(*, site: str = "same-origin", origin: str | None = "http://testserver") -> Request:
    headers = [(b"host", b"testserver"), (b"sec-fetch-site", site.encode())]
    if origin is not None:
        headers.append((b"origin", origin.encode()))
    return Request(
        {
            "type": "http",
            "method": "POST",
            "path": "/api/worker/control/commands",
            "headers": headers,
            "scheme": "http",
            "server": ("testserver", 80),
            "client": ("127.0.0.1", 1234),
        }
    )


class _WorkerControlRouteBase(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.tmpdir = Path(tempfile.mkdtemp(prefix="worker_control_routes_"))
        cls.original_data_dir = store.DATA_DIR
        cls.original_db_path = store.DB_PATH
        store.DATA_DIR = cls.tmpdir
        store.DB_PATH = cls.tmpdir / "sap_script_jobs.sqlite3"
        store.init_db()

    @classmethod
    def tearDownClass(cls) -> None:
        store.DATA_DIR = cls.original_data_dir
        store.DB_PATH = cls.original_db_path
        shutil.rmtree(cls.tmpdir, ignore_errors=True)

    def setUp(self) -> None:
        with store.get_connection() as conn:
            conn.execute("DELETE FROM jobs")
            conn.execute("DELETE FROM worker_control")


class WorkerControlPublicRoutesTest(_WorkerControlRouteBase):
    def test_status_contains_no_worker_token(self) -> None:
        status = main.api_worker_control_status()

        self.assertEqual(status["worker_name"], main.CONTROLLED_WORKER_NAME)
        self.assertFalse(status["controller_online"])
        self.assertNotIn(main.WORKER_TOKEN, str(status))

    def test_valid_action_and_conflict(self) -> None:
        first = main.api_worker_control_command(
            main.WorkerControlCommandRequest(action="restart"), _request()
        )
        self.assertEqual(first["action"], "restart")

        with self.assertRaises(HTTPException) as ctx:
            main.api_worker_control_command(
                main.WorkerControlCommandRequest(action="stop"), _request()
            )
        self.assertEqual(ctx.exception.status_code, 409)

    def test_invalid_action_is_rejected_by_schema(self) -> None:
        with self.assertRaises(ValidationError):
            main.WorkerControlCommandRequest(action="shell")

    def test_cross_site_request_is_rejected(self) -> None:
        with self.assertRaises(HTTPException) as ctx:
            main.api_worker_control_command(
                main.WorkerControlCommandRequest(action="stop"),
                _request(site="cross-site", origin="http://evil.example"),
            )
        self.assertEqual(ctx.exception.status_code, 403)

    def test_waiting_command_can_be_cancelled(self) -> None:
        running = store.create_job("active", {})
        with store.get_connection() as conn:
            conn.execute(
                "UPDATE jobs SET state = 'running', worker_name = ? WHERE id = ?",
                (main.CONTROLLED_WORKER_NAME, running["id"]),
            )
        command = main.api_worker_control_command(
            main.WorkerControlCommandRequest(action="stop"), _request()
        )

        cancelled = main.api_worker_control_cancel(command["command_id"], _request())
        self.assertEqual(cancelled["command_state"], "cancelled")

    def test_late_cancel_returns_conflict(self) -> None:
        command = store.create_worker_command(main.CONTROLLED_WORKER_NAME, "stop")
        store.claim_worker_command(main.CONTROLLED_WORKER_NAME, command["command_id"])

        with self.assertRaises(HTTPException) as ctx:
            main.api_worker_control_cancel(command["command_id"], _request())
        self.assertEqual(ctx.exception.status_code, 409)


class WorkerControllerRoutesTest(_WorkerControlRouteBase):
    def test_controller_routes_require_token(self) -> None:
        with self.assertRaises(HTTPException) as ctx:
            main.api_worker_controller_command(x_worker_token="wrong")
        self.assertEqual(ctx.exception.status_code, 401)

    def test_heartbeat_and_command_lifecycle(self) -> None:
        heartbeat = main.api_worker_controller_heartbeat(
            main.WorkerControllerHeartbeatRequest(
                controller_name="CTRL_A", worker_pid=4321, worker_running=True
            ),
            x_worker_token=main.WORKER_TOKEN,
        )
        self.assertEqual(heartbeat["worker_pid"], 4321)

        created = store.create_worker_command(main.CONTROLLED_WORKER_NAME, "restart")
        available = main.api_worker_controller_command(x_worker_token=main.WORKER_TOKEN)
        self.assertEqual(available["command"]["command_id"], created["command_id"])

        claimed = main.api_worker_controller_claim(
            created["command_id"], x_worker_token=main.WORKER_TOKEN
        )
        self.assertEqual(claimed["command_state"], "executing")

        completed = main.api_worker_controller_result(
            created["command_id"],
            main.WorkerControllerResultRequest(outcome="succeeded", message="reiniciado"),
            x_worker_token=main.WORKER_TOKEN,
        )
        self.assertEqual(completed["command_state"], "succeeded")

    def test_old_result_is_conflict_and_message_is_sanitized(self) -> None:
        first = store.create_worker_command(main.CONTROLLED_WORKER_NAME, "restart")
        store.complete_worker_command(
            main.CONTROLLED_WORKER_NAME, first["command_id"], "succeeded", "ok"
        )
        second = store.create_worker_command(main.CONTROLLED_WORKER_NAME, "stop")

        with self.assertRaises(HTTPException) as ctx:
            main.api_worker_controller_result(
                first["command_id"],
                main.WorkerControllerResultRequest(
                    outcome="failed", message=f"token={main.WORKER_TOKEN}"
                ),
                x_worker_token=main.WORKER_TOKEN,
            )
        self.assertEqual(ctx.exception.status_code, 409)

        store.claim_worker_command(main.CONTROLLED_WORKER_NAME, second["command_id"])
        result = main.api_worker_controller_result(
            second["command_id"],
            main.WorkerControllerResultRequest(
                outcome="failed", message=f"token={main.WORKER_TOKEN}"
            ),
            x_worker_token=main.WORKER_TOKEN,
        )
        self.assertNotIn(main.WORKER_TOKEN, result["message"])


if __name__ == "__main__":
    unittest.main()
