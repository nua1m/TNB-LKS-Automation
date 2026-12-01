import copy
import json
import os
import sqlite3
import subprocess
import sys
import tempfile
import unittest
from contextlib import closing
from datetime import datetime, timedelta, timezone
from pathlib import Path
from unittest.mock import Mock, patch
from uuid import uuid4

from core.services import sync_storage as storage
from core.services.history_service import list_history, record_run
from core.services.sync_storage import SyncError, SyncBusy, SyncPaths
from core.services.sync_transport import API_ORIGIN, TransportError
from core.services.usage_outbox import pending_events
from core.services.usage_sync import UsageSync, validate_receipt
from core.services.vendor_profile import create_profile

TOKEN = "synthetic_test_token_" + "A" * 24
CODE = "synthetic_test_code_" + "B" * 25


class FakeTransport:
    def __init__(self, profile):
        self.profile = profile
        self.calls = []
        self.failures = []
        self.receipts = {}
        self.closed = 0
        self.activation_reply = None
        self.access_reply = None

    def close(self):
        self.closed += 1

    def request(self, path, payload=None, token=None):
        self.calls.append((path, copy.deepcopy(payload), token))
        if self.failures and self.failures[0][0] == path:
            _, error = self.failures.pop(0)
            raise error
        identity = {key: self.profile[key] for key in ("vendor_id", "device_id")}
        if path == "/v1/activate":
            return self.activation_reply or {**identity, "device_token": TOKEN,
                "token_expires_at": (datetime.now(timezone.utc) + timedelta(days=90)).isoformat(),
                "features": self.profile["features"]}
        if path == "/v1/device/access":
            return self.access_reply or {**identity, "status": "active", "features": self.profile["features"],
                "billing_enabled": False, "offline_license_implemented": False}
        return self.receipts.setdefault(payload["event_id"], {**identity, "event_id": payload["event_id"],
            "receipt_id": str(uuid4()), "new_device_sos": payload["processed_sos"], "billable_sos": 0,
            "billing_status": "observation_only"})


class UsageSyncTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.paths = SyncPaths(Path(self.temp.name))
        self.profile = create_profile("bs-global", "BS Global", {"lks": True, "merge": True, "pdf": True, "payslip": True}, self.paths.profile)
        self.profile_bytes = self.paths.profile.read_bytes()
        # Test-only cipher; real Windows DPAPI has a separate roundtrip test.
        cipher = lambda data: bytes(byte ^ 0x42 for byte in data)
        self.protect = patch.object(storage, "protect", side_effect=cipher).start()
        self.unprotect = patch.object(storage, "unprotect", side_effect=cipher).start()
        self.addCleanup(patch.stopall)
        # Queue/transport tests are independent of deployed signing keys.
        # Signed renewal is exercised separately in test_offline_permit.py.
        patch("core.services.permit_policy.TRUSTED_PUBLIC_KEYS", {}).start()
        patch("core.services.permit_policy.ENFORCE_OFFLINE_PERMIT", False).start()
        self.transport = FakeTransport(self.profile)
        self.factory = Mock(return_value=self.transport)
        self.client = UsageSync(self.paths, self.factory)

    def tearDown(self):
        self.temp.cleanup()

    def activate(self):
        return self.client.activate(CODE, "Office laptop")

    def record(self, sos=("12345",), **extra):
        return record_run("lks", "private-input.xls", r"C:\private\output.xlsm", sos,
            vendor_id=self.profile["vendor_id"], device_id=self.profile["device_id"],
            db_path=self.paths.database, **extra)["run_id"]

    def queued(self):
        return pending_events(self.profile["vendor_id"], self.profile["device_id"], db_path=self.paths.database)

    def row(self, event):
        with closing(sqlite3.connect(self.paths.database)) as connection:
            connection.row_factory = sqlite3.Row
            return dict(connection.execute("SELECT * FROM usage_outbox WHERE event_id=?", (event,)).fetchone())

    def allow_retry(self):
        state = storage.read_json(self.paths.state)
        state["next_attempt_at"] = (datetime.now(timezone.utc) - timedelta(seconds=1)).isoformat()
        storage.write_json(self.paths.state, state)

    def test_activation_preserves_profile_history_and_keeps_credentials_out_of_ui(self):
        event = self.record()
        before = self.row(event)["payload_json"]
        status = self.activate()
        self.assertTrue(status["activated"])
        self.assertEqual(self.paths.profile.read_bytes(), self.profile_bytes)
        self.assertEqual(before, self.row(event)["payload_json"])
        self.assertNotIn(TOKEN, json.dumps(status))
        self.assertNotIn(CODE, self.paths.state.read_text())
        self.assertNotIn(TOKEN.encode(), self.paths.credential.read_bytes())
        self.assertEqual(self.client.credential(self.profile)["device_token"], TOKEN)

    def test_no_activation_means_no_network(self):
        self.record()
        self.assertFalse(self.client.run_once()["activated"])
        self.factory.assert_not_called()

    def test_dpapi_failure_happens_before_code_consumption(self):
        self.protect.side_effect = SyncError("Windows protection failed")
        with self.assertRaises(SyncError):
            self.activate()
        self.factory.assert_not_called()

    def test_activation_wrong_vendor_does_not_change_profile_or_save_token(self):
        self.transport.activation_reply = {"vendor_id": "other", "device_id": self.profile["device_id"],
            "device_token": TOKEN, "token_expires_at": (datetime.now(timezone.utc) + timedelta(days=90)).isoformat(),
            "features": self.profile["features"]}
        with self.assertRaises(SyncError):
            self.activate()
        self.assertFalse(self.paths.credential.exists())
        self.assertEqual(self.paths.profile.read_bytes(), self.profile_bytes)

    def test_delivery_sends_only_outbox_contract_and_retains_acknowledged_event(self):
        event = self.record(sos=["12345", "12345.0", "67890"])
        self.activate()
        self.assertEqual(self.client.run_once()["state"], "ready")
        sent = [call[1] for call in self.transport.calls if call[0] == "/v1/usage"]
        self.assertEqual(len(sent), 1)
        self.assertEqual(sent[0]["processed_sos"], 2)
        for secret in ("private-input", "output.xlsm", '"12345"', '"67890"'):
            self.assertNotIn(secret, json.dumps(sent))
        row = self.row(event)
        self.assertEqual(row["state"], "acknowledged")
        self.assertEqual(row["receipt_id"], self.transport.receipts[event]["receipt_id"])
        self.assertEqual(row["attempts"], 1)
        self.assertTrue(row["payload_json"])
        self.client.run_once()
        self.assertEqual(len([c for c in self.transport.calls if c[0] == "/v1/usage"]), 1)

    def test_other_vendor_and_legacy_events_are_not_sent(self):
        self.activate()
        self.record()
        record_run("lks", "private.xls", "out.xlsm", ["x"], vendor_id="other-vendor", device_id=str(uuid4()), db_path=self.paths.database)
        record_run("lks", "old.xls", "out.xlsm", ["y"], db_path=self.paths.database)
        self.client.run_once()
        self.assertEqual(len([c for c in self.transport.calls if c[0] == "/v1/usage"]), 1)

    def test_lost_response_retries_same_immutable_payload(self):
        event = self.record()
        original = self.row(event)["payload_json"]
        self.activate()
        self.transport.failures = [("/v1/usage", TransportError("Connection lost after server commit"))]
        self.client.run_once()
        self.assertEqual(self.row(event)["state"], "pending")
        self.assertEqual(self.row(event)["attempts"], 1)
        call_count = len(self.transport.calls)
        self.client.run_once()
        self.assertEqual(len(self.transport.calls), call_count)
        self.allow_retry()
        UsageSync(self.paths, self.factory).run_once()
        self.assertEqual(self.row(event)["state"], "acknowledged")
        self.assertEqual(self.row(event)["payload_json"], original)
        self.assertEqual(self.row(event)["attempts"], 2)
        sent = [call[1] for call in self.transport.calls if call[0] == "/v1/usage"]
        self.assertEqual(sent[0], sent[1])

    def test_failed_local_receipt_save_is_retry_safe(self):
        event = self.record()
        self.activate()
        with patch("core.services.usage_sync.acknowledge_event", side_effect=OSError("Injected disk failure")):
            with self.assertRaises(OSError):
                self.client.run_once()
        receipt = self.transport.receipts[event]["receipt_id"]
        self.assertEqual(self.row(event)["state"], "pending")
        self.client.run_once()
        self.assertEqual(self.row(event)["receipt_id"], receipt)
        self.assertEqual(len(self.transport.receipts), 1)

    def test_rate_limit_is_persisted_and_not_bypassed_by_manual_sync(self):
        self.activate()
        self.transport.failures = [("/v1/device/access", TransportError("Wait", 429, 7200))]
        result = self.client.run_once()
        self.assertGreaterEqual(datetime.fromisoformat(result["next_attempt_at"]), datetime.now(timezone.utc) + timedelta(seconds=7190))
        calls = len(self.transport.calls)
        self.client.run_once()
        self.assertEqual(len(self.transport.calls), calls)

    def test_revoked_credential_pauses_until_explicit_reactivation(self):
        event = self.record()
        self.activate()
        self.transport.failures = [("/v1/device/access", TransportError("Reactivate", 401))]
        self.assertEqual(self.client.run_once()["state"], "activation_required")
        calls = len(self.transport.calls)
        self.client.run_once()
        self.assertEqual(len(self.transport.calls), calls)
        self.assertEqual(self.row(event)["state"], "pending")
        self.activate()
        self.client.run_once()
        self.assertEqual(self.row(event)["state"], "acknowledged")

    def test_expired_token_does_not_make_network_requests(self):
        self.activate()
        credential = self.client.credential(self.profile)
        credential["token_expires_at"] = (datetime.now(timezone.utc) - timedelta(seconds=1)).isoformat()
        storage.save_credential(self.paths, credential)
        self.transport.calls.clear()
        self.assertEqual(self.client.run_once()["state"], "activation_required")
        self.assertFalse(self.transport.calls)

    def test_conflicting_event_is_quarantined_without_blocking_later_events(self):
        first, second = self.record(), self.record(sos=["67890"])
        self.activate()
        self.transport.failures = [("/v1/usage", TransportError("Needs review", 409))]
        self.client.run_once()
        self.assertEqual(self.row(first)["state"], "pending")
        self.assertEqual(self.row(first)["review_reason"], "Needs review")
        self.assertEqual(self.row(second)["state"], "acknowledged")
        self.assertEqual(self.queued(), [])
        history = list_history(db_path=self.paths.database, vendor_id="bs-global")
        self.assertEqual(history["pending_events"], 1)
        self.assertEqual(history["review_events"], 1)

    def test_unexpected_private_field_is_never_transmitted(self):
        event = self.record()
        payload = json.loads(self.row(event)["payload_json"])
        payload["filename"] = "private.xlsm"
        with closing(sqlite3.connect(self.paths.database)) as connection, connection:
            connection.execute("UPDATE usage_outbox SET payload_json=? WHERE event_id=?", (json.dumps(payload), event))
        self.activate()
        self.client.run_once()
        self.assertFalse([c for c in self.transport.calls if c[0] == "/v1/usage"])
        self.assertIsNotNone(self.row(event)["review_reason"])

    def test_invalid_receipt_does_not_acknowledge(self):
        event = self.record()
        self.activate()
        self.transport.receipts[event] = {"event_id": event, "receipt_id": str(uuid4()), "vendor_id": "other", "device_id": self.profile["device_id"]}
        self.assertEqual(self.client.run_once()["state"], "waiting")
        self.assertEqual(self.row(event)["state"], "pending")
        self.assertIn("Receipt validation", self.row(event)["last_error"])

    def test_receipt_identity_and_counter_validation(self):
        self.record()
        event = self.queued()[0]
        good = self.transport.request("/v1/usage", payload=event)
        self.assertEqual(validate_receipt(good, event), good["receipt_id"])
        for change in ({"event_id": str(uuid4())}, {"device_id": str(uuid4())}, {"receipt_id": ""},
                       {"billable_sos": True}, {"billable_sos": 1}, {"new_device_sos": 100}, {"billing_status": "charged"}):
            with self.subTest(change=change), self.assertRaises(TransportError):
                validate_receipt({**good, **change}, event)

    def test_lock_prevents_overlapping_sync_or_activation(self):
        self.activate()
        calls = len(self.transport.calls)
        with storage.sync_lock(self.paths):
            self.assertIn("already running", self.client.run_once()["message"])
            with self.assertRaises(SyncBusy):
                self.activate()
        self.assertEqual(len(self.transport.calls), calls)

    def test_os_lock_prevents_a_second_process_and_releases_after_exit(self):
        script = """
import sys
from pathlib import Path
from core.services.sync_storage import SyncPaths, SyncBusy, sync_lock
try:
    with sync_lock(SyncPaths(Path(sys.argv[1]))):
        print('acquired')
except SyncBusy:
    print('busy')
"""
        def child():
            result = subprocess.run([sys.executable, "-B", "-c", script, str(self.paths.directory)],
                                    capture_output=True, text=True, timeout=20)
            self.assertEqual(result.returncode, 0, result.stderr)
            return result.stdout.strip()
        with storage.sync_lock(self.paths):
            self.assertEqual(child(), "busy")
        self.assertEqual(child(), "acquired")

    def test_batch_limit_preserves_remaining_events(self):
        self.activate()
        for index in range(3):
            self.record(sos=[str(index)])
        self.client.run_once(limit=2)
        self.assertEqual(len(self.queued()), 1)

    def test_atomic_write_failure_preserves_previous_credential(self):
        self.activate()
        before = self.paths.credential.read_bytes()
        with patch("core.services.sync_storage.os.replace", side_effect=OSError("Injected")):
            with self.assertRaises(OSError):
                storage.save_credential(self.paths, {"new": "value"})
        self.assertEqual(self.paths.credential.read_bytes(), before)
        self.assertFalse(list(self.paths.directory.glob("*.tmp")))

    def test_corrupt_queue_payloads_are_held_without_blocking_valid_jobs(self):
        broken, wrong_id, good = self.record(), self.record(), self.record()
        with closing(sqlite3.connect(self.paths.database)) as connection, connection:
            connection.execute("UPDATE usage_outbox SET payload_json=? WHERE event_id=?", ("not json", broken))
            connection.execute("UPDATE usage_outbox SET payload_json=? WHERE event_id=?", (json.dumps({"event_id": good}), wrong_id))
        self.activate()
        self.client.run_once()
        self.assertIsNotNone(self.row(broken)["review_reason"])
        self.assertIsNotNone(self.row(wrong_id)["review_reason"])
        self.assertEqual(self.row(good)["state"], "acknowledged")
        self.assertEqual(len([c for c in self.transport.calls if c[0] == "/v1/usage"]), 1)

    def test_invalid_retry_metadata_fails_safely_without_network_or_history_changes(self):
        event = self.record()
        self.activate()
        before = self.row(event)
        self.transport.calls.clear()
        state = storage.read_json(self.paths.state)
        state["next_attempt_at"] = "invalid date"
        storage.write_json(self.paths.state, state)
        self.assertEqual(self.client.public_status()["state"], "needs_attention")
        with self.assertRaises(SyncError):
            self.client.run_once()
        self.assertFalse(self.transport.calls)
        self.assertEqual(self.row(event), before)

    def test_old_outbox_schema_migrates_without_losing_pending_events(self):
        event = self.record()
        before = self.row(event)
        with closing(sqlite3.connect(self.paths.database)) as connection, connection:
            connection.execute("ALTER TABLE usage_outbox DROP COLUMN review_reason")
        self.assertEqual(self.queued()[0]["event_id"], event)
        self.assertEqual(self.row(event), before)


@unittest.skipUnless(os.name == "nt", "Windows DPAPI only")
class WindowsProtectionTests(unittest.TestCase):
    def test_real_dpapi_roundtrip_and_tamper_rejection(self):
        value = ("synthetic-not-a-real-token-" + str(uuid4())).encode()
        encrypted = storage.protect(value)
        self.assertNotIn(value, encrypted)
        self.assertEqual(storage.unprotect(encrypted), value)
        changed = encrypted[:-1] + bytes([encrypted[-1] ^ 1])
        with self.assertRaises(SyncError):
            storage.unprotect(changed)


if __name__ == "__main__":
    unittest.main()
