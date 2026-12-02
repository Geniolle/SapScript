from __future__ import annotations

import shutil
import tempfile
import unittest
from pathlib import Path

from web_api import store


class WorkerControlStoreTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.tmpdir = Path(tempfile.mkdtemp(prefix="worker_control_store_"))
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

    def test_initial_state(self) -> None:
        state = store.get_worker_control("WORKER_A")

        self.assertEqual(state["command_state"], "idle")
        self.assertEqual(state["desired_state"], "running")
        self.assertIsNone(state["action"])
        self.assertIsNone(state["controller_last_seen"])
        self.assertIsNone(state["worker_last_seen"])

    def test_command_validation_conflict_and_monotonic_id(self) -> None:
        with self.assertRaises(ValueError):
            store.create_worker_command("WORKER_A", "shell")

        first = store.create_worker_command("WORKER_A", "restart")
        self.assertEqual(first["command_state"], "pending_controller")

        with self.assertRaises(RuntimeError):
            store.create_worker_command("WORKER_A", "stop")

        store.complete_worker_command("WORKER_A", first["command_id"], "succeeded", "ok")
        second = store.create_worker_command("WORKER_A", "stop")
        self.assertGreater(second["command_id"], first["command_id"])

    def test_old_result_cannot_complete_new_command(self) -> None:
        first = store.create_worker_command("WORKER_A", "restart")
        store.complete_worker_command("WORKER_A", first["command_id"], "succeeded", "ok")
        second = store.create_worker_command("WORKER_A", "stop")

        with self.assertRaises(RuntimeError):
            store.complete_worker_command("WORKER_A", first["command_id"], "succeeded", "late")

        current = store.get_worker_control("WORKER_A")
        self.assertEqual(current["command_id"], second["command_id"])
        self.assertNotEqual(current["command_state"], "succeeded")

    def test_stop_blocks_claim_until_cancelled(self) -> None:
        running = store.create_job("active_job", {})
        with store.get_connection() as conn:
            conn.execute(
                "UPDATE jobs SET state = 'running', worker_name = ? WHERE id = ?",
                ("WORKER_A", running["id"]),
            )
        job = store.create_job("test_controlled_job", {})
        command = store.create_worker_command("WORKER_A", "stop")
        self.assertEqual(command["command_state"], "waiting_for_job")

        self.assertIsNone(store.claim_next_job("WORKER_A"))
        self.assertEqual(store.get_job(job["id"])["state"], "pending")

        cancelled = store.cancel_worker_command("WORKER_A", command["command_id"])
        self.assertEqual(cancelled["command_state"], "cancelled")
        claimed = store.claim_next_job("WORKER_A")
        self.assertEqual(claimed["id"], job["id"])

    def test_drain_is_scoped_to_worker(self) -> None:
        job = store.create_job("test_other_worker", {})
        store.create_worker_command("WORKER_A", "restart")

        claimed = store.claim_next_job("WORKER_B")

        self.assertEqual(claimed["id"], job["id"])

    def test_cancel_is_only_allowed_while_waiting(self) -> None:
        command = store.create_worker_command("WORKER_A", "stop")
        store.claim_worker_command("WORKER_A", command["command_id"])

        with self.assertRaises(RuntimeError):
            store.cancel_worker_command("WORKER_A", command["command_id"])

    def test_controller_heartbeat_persists_separate_worker_state(self) -> None:
        state = store.record_controller_heartbeat(
            "WORKER_A", "CTRL_A", worker_pid=1234, worker_running=True
        )

        self.assertEqual(state["controller_name"], "CTRL_A")
        self.assertEqual(state["worker_pid"], 1234)
        self.assertIsNotNone(state["controller_last_seen"])
        self.assertIsNotNone(state["worker_last_seen"])


if __name__ == "__main__":
    unittest.main()
