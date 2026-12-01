import json
import sqlite3
import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from contextlib import closing
from pathlib import Path
from unittest.mock import patch

from core.services.history_service import list_history, record_run
from core.services.usage_outbox import acknowledge_event, mark_delivery_attempt, pending_events


class UsageOutboxTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.path = Path(self.temp.name) / "history.sqlite3"
        self.identity = {"vendor_id": "vendor-a", "device_id": "device-a"}

    def tearDown(self):
        self.temp.cleanup()

    def record(self, ids=("100",), *, run_id="run-1", operation="lks", **identity):
        return record_run(operation, "private-input.xlsm", "private/output.xlsm", ids,
                          run_id=run_id, db_path=self.path, **(self.identity | identity))

    def pending(self, **identity):
        return pending_events(**(self.identity | identity), db_path=self.path)

    def ack(self, event="run-1", receipt="receipt-1", **identity):
        acknowledge_event(event, **(self.identity | identity), receipt_id=receipt, db_path=self.path)

    def test_history_and_event_persist_across_reopened_connections(self):
        self.record(ids=["100", "100.0", "200"])
        event = self.pending()[0]
        self.assertEqual(event["processed_sos"], 2)
        self.assertEqual(event["local_new_sos"], 2)
        self.assertEqual(event["event_id"], "run-1")
        self.assertEqual(self.pending()[0], event)
        history = list_history(db_path=self.path, vendor_id="vendor-a")
        self.assertEqual(history["pending_events"], 1)
        self.assertNotIn("sync_status", history)  # Connection state has a separate service.
        self.assertEqual(history["runs"][0]["delivery_state"], "pending")

    def test_retry_does_not_duplicate_event_or_usage(self):
        first = self.record()
        original = self.pending()[0]
        self.assertEqual(self.record(), first)
        for _ in range(3):
            mark_delivery_attempt("run-1", **self.identity, error="Connection unavailable", db_path=self.path)
        self.assertEqual(self.pending(), [original])
        self.assertEqual(list_history(db_path=self.path)["unique_sos"], 1)
        with closing(sqlite3.connect(self.path)) as connection:
            attempts = connection.execute("SELECT attempts FROM usage_outbox").fetchone()[0]
        self.assertEqual(attempts, 3)

    def test_repeated_so_in_new_run_has_no_new_local_usage(self):
        self.record()
        self.record(run_id="run-2")
        self.assertEqual([event["local_new_sos"] for event in self.pending()], [1, 0])
        self.assertEqual(list_history(db_path=self.path)["pending_events"], 2)

    def test_acknowledgement_is_idempotent_and_keeps_audit_record(self):
        self.record()
        self.ack()
        self.ack()
        mark_delivery_attempt("run-1", **self.identity, error="Late failed request", db_path=self.path)
        self.assertEqual(self.pending(), [])
        history = list_history(db_path=self.path)
        self.assertEqual(history["pending_events"], 0)
        self.assertEqual(history["unique_sos"], 1)
        self.assertEqual(history["runs"][0]["delivery_state"], "acknowledged")
        with closing(sqlite3.connect(self.path)) as connection:
            row = connection.execute("SELECT payload_json, receipt_id, acknowledged_at, last_error FROM usage_outbox").fetchone()
        self.assertEqual(json.loads(row[0])["event_id"], "run-1")
        self.assertEqual(row[1], "receipt-1")
        self.assertTrue(row[2])
        self.assertIsNone(row[3])
        with self.assertRaises(ValueError):
            self.ack(receipt="conflicting-receipt")

    def test_unknown_cross_vendor_and_missing_receipts_cannot_ack(self):
        self.record()
        for kwargs in [{"event": "unknown"}, {"vendor_id": "vendor-b"},
                       {"device_id": "device-b"}, {"receipt": ""}]:
            with self.subTest(kwargs=kwargs), self.assertRaises(ValueError):
                self.ack(**kwargs)
        self.assertEqual(self.pending(vendor_id="vendor-b"), [])
        self.assertEqual(self.pending(device_id="device-b"), [])
        self.assertEqual(len(self.pending()), 1)

    def test_outbox_insert_failure_rolls_back_history_and_dedup(self):
        list_history(db_path=self.path)
        with closing(sqlite3.connect(self.path)) as connection, connection:
            connection.execute("CREATE TRIGGER fail_event BEFORE INSERT ON usage_outbox BEGIN SELECT RAISE(ABORT, 'simulated write failure'); END")
        with self.assertRaises(sqlite3.IntegrityError):
            self.record()
        self.assertEqual(list_history(db_path=self.path)["total_runs"], 0)
        self.assertEqual(self.pending(), [])
        with closing(sqlite3.connect(self.path)) as connection, connection:
            self.assertEqual(connection.execute("SELECT COUNT(*) FROM seen_sos").fetchone()[0], 0)
            connection.execute("DROP TRIGGER fail_event")
        self.assertEqual(self.record()["billable_sos"], 1)

    def test_existing_runs_are_not_retroactively_queued(self):
        self.record()
        with closing(sqlite3.connect(self.path)) as connection, connection:
            connection.execute("DROP TABLE usage_outbox")
        history = list_history(db_path=self.path)
        self.assertEqual(history["total_runs"], 1)
        self.assertEqual(history["pending_events"], 0)
        self.assertEqual(history["runs"][0]["delivery_state"], "not_queued")
        self.record()
        self.assertEqual(self.pending(), [])

    def test_unassigned_and_deviceless_runs_stay_local(self):
        self.record(vendor_id="unassigned")
        self.record(run_id="run-2", device_id="")
        self.assertEqual(list_history(db_path=self.path)["pending_events"], 0)

    def test_payload_excludes_private_paths_and_raw_sos(self):
        self.record(ids=["PRIVATE-SO-123"])
        payload = self.pending()[0]
        text = json.dumps(payload)
        for value in ["PRIVATE-SO-123", "private-input.xlsm", "private/output.xlsm"]:
            self.assertNotIn(value, text)
        self.assertEqual(payload["fingerprint_scheme"], "installation-hmac-sha256-v1")
        self.assertEqual(len(payload["so_fingerprints"][0]), 64)

    def test_non_lks_events_add_no_so_usage(self):
        for operation in ["merge", "payslip", "pdf"]:
            self.record(ids=(), operation=operation, run_id=operation)
        self.assertEqual(len(self.pending()), 3)
        self.assertTrue(all(event["local_new_sos"] == 0 for event in self.pending()))

    def test_concurrent_retries_create_one_event(self):
        with ThreadPoolExecutor(max_workers=3) as pool:
            results = list(pool.map(lambda _: self.record(), range(3)))
        self.assertTrue(all(result == results[0] for result in results))
        self.assertEqual(len(self.pending()), 1)

    def test_failed_lks_processing_does_not_record_usage(self):
        from modern_shell import WebLksWorker
        with patch("modern_shell.run_process", side_effect=RuntimeError("Failed input")), patch("modern_shell.record_run") as recorder:
            worker = WebLksWorker(Path("input.xls"), Path("template.xlsm"))
            worker.run()
            recorder.assert_not_called()


if __name__ == "__main__":
    unittest.main()
