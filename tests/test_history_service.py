import sqlite3
import tempfile
import unittest
from contextlib import closing
from pathlib import Path

from core.services.history_service import list_history, record_run


class HistoryServiceTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.db_path = Path(self.temp_dir.name) / "history.sqlite3"

    def tearDown(self):
        self.temp_dir.cleanup()

    def record(self, operation, ids=(), **kwargs):
        return record_run(operation, "input.xlsm", "output.xlsm", ids, db_path=self.db_path, **kwargs)

    def test_repeated_sos_are_free_for_lifetime_of_local_history(self):
        first = self.record("lks", ["100", "200", "200.0", " "])
        second = self.record("lks", ["200", "300"])
        self.assertEqual((first["processed_sos"], first["billable_sos"], first["repeated_sos"]), (2, 2, 0))
        self.assertEqual((second["processed_sos"], second["billable_sos"], second["repeated_sos"]), (2, 1, 1))
        self.assertEqual(list_history(db_path=self.db_path)["unique_sos"], 3)

    def test_run_id_is_idempotent(self):
        first = self.record("lks", ["100"], run_id="run-1")
        second = self.record("lks", ["100"], run_id="run-1")
        self.assertEqual(first, second)
        self.assertEqual(list_history(db_path=self.db_path)["total_runs"], 1)

    def test_vendor_isolation_and_nonbillable_tools(self):
        self.record("lks", ["100"], vendor_id="vendor-a")
        other = self.record("lks", ["100"], vendor_id="vendor-b")
        self.record("merge")
        self.record("payslip")
        self.assertEqual(other["billable_sos"], 1)
        self.assertEqual(list_history(db_path=self.db_path)["unique_sos"], 2)
        self.assertEqual(list_history(db_path=self.db_path)["total_runs"], 4)

    def test_run_id_cannot_reuse_another_vendors_record(self):
        self.record("lks", ["100"], vendor_id="vendor-a", device_id="device-a", run_id="run-1")
        with self.assertRaises(ValueError):
            self.record("lks", ["100"], vendor_id="vendor-b", device_id="device-b", run_id="run-1")

    def test_raw_so_not_stored(self):
        self.record("lks", ["SECRET-SO-123"])
        with closing(sqlite3.connect(self.db_path)) as connection:
            row = connection.execute("SELECT so_fingerprint FROM seen_sos").fetchone()
        self.assertEqual(len(row[0]), 64)
        self.assertNotIn("SECRET", row[0])
        self.assertNotIn(b"SECRET-SO-123", self.db_path.read_bytes())

    def test_profiles_keep_legacy_and_vendor_history_separate(self):
        self.record("lks", ["100"])
        self.record("lks", ["100"], vendor_id="vendor-a", device_id="device-a")
        self.record("pdf", vendor_id="vendor-b", device_id="device-b")
        history = list_history(db_path=self.db_path, vendor_id="vendor-a")
        self.assertEqual(history["total_runs"], 1)
        self.assertEqual(history["legacy_runs"], 1)
        self.assertEqual(history["runs"][0]["device_id"], "device-a")
        legacy = list_history(db_path=self.db_path, vendor_id="unassigned")
        self.assertEqual(legacy["total_runs"], 1)
        self.assertEqual(legacy["runs"][0]["vendor_id"], "unassigned")

    def test_migrates_old_database_without_reassigning_records(self):
        self.record("lks", ["100"])
        with closing(sqlite3.connect(self.db_path)) as connection, connection:
            connection.execute("ALTER TABLE runs DROP COLUMN device_id")
            connection.execute("ALTER TABLE runs DROP COLUMN tras_by_date_json")
        history = list_history(db_path=self.db_path)
        self.assertEqual(history["unique_sos"], 1)
        self.assertEqual(history["runs"][0]["device_id"], "")
        self.assertEqual(history["runs"][0]["vendor_id"], "unassigned")
        self.assertIsNone(history["runs"][0]["tras_by_date"])
        self.assertEqual(self.record("lks", ["100"])["billable_sos"], 0)

    def test_lks_summary_is_local_and_does_not_enter_usage_event(self):
        self.record("lks", ["100"], vendor_id="vendor-a", device_id="device-a",
                    summary={"Processed SOs": 1, "Rows needing review": 2,
                             "Execution time": "4.2s", "raw_so_ids": "SECRET-SO-123"},
                    tras_by_date={"01 Dec 2026": 2, "Unknown date": 1})
        run = list_history(db_path=self.db_path, vendor_id="vendor-a")["runs"][0]
        self.assertEqual(run["summary"], {"Processed SOs": 1, "Rows needing review": 2,
                                           "Execution time": "4.2s"})
        self.assertEqual(run["tras_by_date"], {"01 Dec 2026": 2, "Unknown date": 1})
        with closing(sqlite3.connect(self.db_path)) as connection:
            payload = connection.execute("SELECT payload_json FROM usage_outbox").fetchone()[0]
        self.assertNotIn("summary", payload)
        self.assertNotIn("tras_by_date", payload)
        self.assertNotIn("SECRET-SO-123", self.db_path.read_bytes().decode("latin1", errors="ignore"))

    def test_older_runs_have_no_saved_summary(self):
        self.record("lks", ["100"])
        self.assertIsNone(list_history(db_path=self.db_path)["runs"][0]["summary"])
        self.assertIsNone(list_history(db_path=self.db_path)["runs"][0]["tras_by_date"])

    def test_rejects_invalid_tras_dates_without_recording_run(self):
        with self.assertRaises(ValueError):
            self.record("lks", ["100"], tras_by_date={"SECRET-SO-123": 1})
        with self.assertRaises(ValueError):
            self.record("merge", tras_by_date={"01 Dec 2026": 1})
        self.assertEqual(list_history(db_path=self.db_path)["total_runs"], 0)

    def test_other_tools_save_only_local_count_summaries(self):
        examples = {
            "payslip": {"PDF payslips": 4, "CLAIM SOs": 90},
            "merge": {"Unique SOs": 90, "Files created": 2},
            "pdf": {"ATTACHMENT PDFs": 6, "CLAIM SOs": 90},
        }
        for operation, summary in examples.items():
            with self.subTest(operation=operation):
                self.record(operation, summary={**summary, "private_path": "DO-NOT-SAVE"})
        runs = list_history(db_path=self.db_path)["runs"]
        for run in runs:
            self.assertEqual(run["summary"], examples[run["operation"]])
        self.assertNotIn(b"DO-NOT-SAVE", self.db_path.read_bytes())

    def test_month_filter_uses_malaysia_local_date_and_keeps_global_pending_count(self):
        self.record("lks", ["100"], vendor_id="vendor-a", device_id="device-a")
        with closing(sqlite3.connect(self.db_path)) as connection, connection:
            run_id = connection.execute("SELECT id FROM runs").fetchone()[0]
            connection.execute("UPDATE runs SET created_at = ? WHERE id = ?", ("2026-11-30T16:30:00+00:00", run_id))
        december = list_history(db_path=self.db_path, vendor_id="vendor-a", month="2026-12")
        november = list_history(db_path=self.db_path, vendor_id="vendor-a", month="2026-11")
        self.assertEqual(december["total_runs"], 1)
        self.assertEqual(november["total_runs"], 0)
        self.assertEqual(november["pending_events"], 1)
        for invalid in ("2026-13", "2026-00", "0000-12", "9999-12", "all", "2026-12' OR 1=1"):
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                list_history(db_path=self.db_path, month=invalid)

    def test_failed_validation_leaves_no_run(self):
        with self.assertRaises(ValueError):
            self.record("merge", ["100"])
        self.assertEqual(list_history(db_path=self.db_path)["total_runs"], 0)


if __name__ == "__main__":
    unittest.main()
