from __future__ import annotations

import atexit
import importlib.util
import os
import shutil
import sys
import tempfile
import types
import unittest
from pathlib import Path
from unittest.mock import patch

from web_api import main, store


class WorkerGracefulApiTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.tmpdir = Path(tempfile.mkdtemp(prefix="worker_graceful_"))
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

    def _poll(self) -> dict:
        return main.api_worker_claim_next_job(
            worker_name=main.CONTROLLED_WORKER_NAME,
            x_worker_token=main.WORKER_TOKEN,
        )

    def test_normal_poll_does_not_request_shutdown(self) -> None:
        response = self._poll()

        self.assertIsNone(response["job"])
        self.assertFalse(response["control"]["shutdown_requested"])

    def test_stop_without_active_job_requests_shutdown(self) -> None:
        command = store.create_worker_command(main.CONTROLLED_WORKER_NAME, "stop")

        response = self._poll()

        self.assertIsNone(response["job"])
        self.assertTrue(response["control"]["shutdown_requested"])
        self.assertEqual(response["control"]["command_id"], command["command_id"])

    def test_active_job_keeps_shutdown_waiting_until_completion(self) -> None:
        running = store.create_job("active", {})
        with store.get_connection() as conn:
            conn.execute(
                "UPDATE jobs SET state = 'running', worker_name = ? WHERE id = ?",
                (main.CONTROLLED_WORKER_NAME, running["id"]),
            )
        command = store.create_worker_command(main.CONTROLLED_WORKER_NAME, "restart")

        waiting = self._poll()
        self.assertFalse(waiting["control"]["shutdown_requested"])
        self.assertEqual(
            store.get_worker_control(main.CONTROLLED_WORKER_NAME)["command_state"],
            "waiting_for_job",
        )

        store.complete_job(running["id"], "succeeded", "ok", "")
        ready = self._poll()
        self.assertTrue(ready["control"]["shutdown_requested"])
        self.assertEqual(ready["control"]["command_id"], command["command_id"])

    def test_running_job_record_never_allows_forced_shutdown(self) -> None:
        running = store.create_job("unreconciled", {})
        with store.get_connection() as conn:
            conn.execute(
                "UPDATE jobs SET state = 'running', worker_name = ? WHERE id = ?",
                (main.CONTROLLED_WORKER_NAME, running["id"]),
            )
        store.create_worker_command(main.CONTROLLED_WORKER_NAME, "stop")

        for _ in range(2):
            self.assertFalse(self._poll()["control"]["shutdown_requested"])


class WorkerGracefulClientTest(unittest.TestCase):
    def test_claim_next_job_response_preserves_control_contract(self) -> None:
        worker_path = Path(__file__).resolve().parents[1] / "worker" / "worker.py"
        fake_tasks = types.ModuleType("sap_tasks")
        fake_tasks.run_sap_task = lambda job: ("ok", "")
        fake_tasks.JobCancelledException = RuntimeError
        spec = importlib.util.spec_from_file_location("worker_control_test_module", worker_path)
        module = importlib.util.module_from_spec(spec)
        fake_response = types.SimpleNamespace(
            raise_for_status=lambda: None,
            json=lambda: {
                "job": None,
                "control": {"shutdown_requested": True, "command_id": 7},
            },
        )
        fake_session = types.SimpleNamespace(get=lambda *args, **kwargs: fake_response)

        with patch.dict(os.environ, {"WORKER_TOKEN": "test-token"}), patch.dict(
            sys.modules, {"sap_tasks": fake_tasks}
        ), patch("pathlib.Path.write_text"):
            spec.loader.exec_module(module)
        atexit.unregister(module._remove_worker_pid)
        atexit.unregister(module._remove_worker_heartbeat)
        module._REQUEST_SESSION = fake_session

        job, control = module.claim_next_job_response()

        self.assertIsNone(job)
        self.assertTrue(control["shutdown_requested"])
        self.assertEqual(control["command_id"], 7)


if __name__ == "__main__":
    unittest.main()
