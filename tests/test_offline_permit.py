import base64
import json
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import Mock, patch
from uuid import uuid4

from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey

from core.services import sync_storage as storage
from core.services.history_service import record_run
from core.services.offline_permit import DOMAIN, LIFETIME, OfflinePermit, verify
from core.services.sync_storage import SyncError, SyncPaths
from core.services.usage_outbox import flag_for_review, renewal_checkpoint
from core.services.usage_sync import UsageSync
from core.services.sync_transport import TransportError
from core.services.vendor_profile import create_profile, require_feature, record_vendor_run


def b64(value):
    return base64.urlsafe_b64encode(value).rstrip(b"=").decode()


class OfflinePermitTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.paths = SyncPaths(Path(temp.name))
        self.profile = create_profile("test-vendor", "Test Vendor", dict(lks=True, merge=True, pdf=True, payslip=True), self.paths.profile)
        self.now = int(time.time())
        self.clock = Mock(return_value=self.now)
        self.key = Ed25519PrivateKey.generate()
        self.keys = {"test-key": b64(self.key.public_key().public_bytes_raw())}
        self.permit = OfflinePermit(self.paths, keys=self.keys, enforce=True, clock=self.clock)
        # Synthetic tests only; the separate Windows test verifies real DPAPI.
        for name in ("protect", "unprotect"):
            p = patch.object(storage, name, side_effect=lambda data: bytes(b ^ 42 for b in data))
            p.start()
            self.addCleanup(p.stop)
        self.nonce = str(uuid4())

    def sign(self, **changes):
        claims = {"schema_version": 1, "issuer": "https://lks-api.nuaim.my", "audience": "autolks-desktop",
                  "permit_id": str(uuid4()), "nonce": self.nonce, "vendor_id": self.profile["vendor_id"],
                  "device_id": self.profile["device_id"], "issued_at": self.now, "expires_at": self.now + LIFETIME,
                  "features": self.profile["features"], **changes}
        payload = b64(json.dumps(claims, sort_keys=True, separators=(",", ":")).encode())
        return {"key_id": "test-key", "payload": payload, "signature": b64(self.key.sign(DOMAIN + payload.encode()))}

    def accept(self):
        self.permit.accept(self.sign(), self.profile, self.nonce)

    def test_default_policy_enforces_access_without_an_explicit_override(self):
        service = OfflinePermit(self.paths, keys=self.keys, clock=self.clock)
        self.assertTrue(service.enforce)
        with patch("core.services.permit_policy.TRUSTED_PUBLIC_KEYS", self.keys):
            for feature in self.profile["features"]:
                with self.subTest(feature=feature), self.assertRaises(ValueError):
                    require_feature(feature, self.paths.profile)
            self.accept()
            self.assertEqual(require_feature("lks", self.paths.profile), self.profile)
            self.permit.path.write_bytes(b"corrupted")
            with self.assertRaises(ValueError):
                require_feature("lks", self.paths.profile)

    def test_missing_valid_and_exact_seven_day_expiry(self):
        self.assertFalse(self.permit.status(self.profile)["allowed"])
        self.accept()
        self.assertNotIn(b"test-vendor", self.permit.path.read_bytes())
        self.assertEqual(self.permit.status(self.profile)["days_remaining"], 7)
        self.clock.return_value += LIFETIME - 1
        self.assertTrue(self.permit.status(self.profile)["allowed"])
        self.clock.return_value += 1
        self.assertEqual(self.permit.status(self.profile)["state"], "expired")
        with self.assertRaises(ValueError):
            self.permit.require("lks", self.profile)

    def test_forgery_wrong_identity_purpose_and_replayed_response_rejected(self):
        for change in ({"vendor_id": "other"}, {"device_id": str(uuid4())}, {"nonce": str(uuid4())},
                       {"issuer": "https://other.test"}, {"audience": "other"}, {"schema_version": True},
                       {"expires_at": self.now + LIFETIME + 1}, {"issued_at": True},
                       {"features": {"lks": "true"}}):
            with self.subTest(change=change), self.assertRaises(SyncError):
                self.permit.accept(self.sign(**change), self.profile, self.nonce)
        envelope = self.sign()
        for change in ({"key_id": "unknown"}, {"signature": "a" * 86}, {"payload": envelope["payload"] + "a"}):
            with self.subTest(change=change), self.assertRaises(SyncError):
                self.permit.accept({**envelope, **change}, self.profile, self.nonce)
        self.assertFalse(self.permit.path.exists())

    def test_corrupted_saved_permit_and_clock_rollback_fail_closed(self):
        self.accept()
        self.clock.return_value += 86400
        self.permit.status(self.profile)
        self.clock.return_value -= 86400
        self.assertFalse(self.permit.status(self.profile)["allowed"])
        # An authenticated online renewal can recover a corrected clock.
        self.accept()
        self.assertTrue(self.permit.status(self.profile)["allowed"])
        self.permit.path.write_bytes(b"corrupted")
        self.assertFalse(self.permit.status(self.profile)["allowed"])

    def test_features_are_intersection_and_signature_checked_on_every_start(self):
        envelope = self.sign(features={**self.profile["features"], "payslip": False})
        self.permit.accept(envelope, self.profile, self.nonce)
        self.permit.require("lks", self.profile)
        with self.assertRaises(ValueError):
            self.permit.require("payslip", self.profile)
        with patch("core.services.offline_permit.OfflinePermit", return_value=self.permit):
            require_feature("lks", self.paths.profile)
            self.clock.return_value += LIFETIME
            with self.assertRaises(ValueError):
                require_feature("lks", self.paths.profile)

    def test_failed_renewal_does_not_overwrite_existing_permit(self):
        self.accept()
        before = self.permit.path.read_bytes()
        with self.assertRaises(SyncError):
            self.permit.accept(self.sign(nonce=str(uuid4())), self.profile, self.nonce)
        self.assertEqual(before, self.permit.path.read_bytes())

    def test_no_keys_is_fail_closed_when_enforced_but_staged_build_is_explicit(self):
        self.assertFalse(OfflinePermit(self.paths, keys={}, enforce=True).status(self.profile)["allowed"])
        staged = OfflinePermit(self.paths, keys={}, enforce=False).status(self.profile)
        self.assertTrue(staged["allowed"])
        self.assertEqual(staged["state"], "staged")

    def test_completion_records_usage_without_rechecking_expired_permit(self):
        with patch("core.services.vendor_profile.load_profile", return_value=self.profile), \
                patch("core.services.vendor_profile.require_feature", side_effect=AssertionError("Must not gate completion")):
            record_vendor_run("lks", "synthetic.xls", "out.xlsm", ["123"], db_path=self.paths.database)
        self.assertEqual(renewal_checkpoint(self.profile["vendor_id"], self.profile["device_id"], db_path=self.paths.database)["pending"], 1)

    def test_renewal_waits_for_all_jobs_including_quarantined_jobs(self):
        client = UsageSync(self.paths, permit_service=self.permit)
        scope = dict(vendor_id=self.profile["vendor_id"], device_id=self.profile["device_id"], db_path=self.paths.database)
        event = record_run("lks", "synthetic.xls", "out.xlsm", ["123"], **scope)["run_id"]
        transport = Mock()
        credential = {"device_token": "synthetic"}
        message = client._renew_permit(transport, credential, self.profile, {"status": "active"})
        self.assertIn("not renewed", message)
        transport.request.assert_not_called()
        flag_for_review(event, **scope, reason="Synthetic review")
        client._renew_permit(transport, credential, self.profile, {"status": "active"})
        transport.request.assert_not_called()
        self.assertFalse(self.permit.path.exists())

    def test_active_account_and_empty_queue_can_renew_but_suspension_cannot(self):
        client = UsageSync(self.paths, permit_service=self.permit)
        transport = Mock()
        transport.request.side_effect = lambda _, **kwargs: self.sign(nonce=kwargs["payload"]["nonce"])
        self.assertIn("renewed for seven days", client._renew_permit(transport, {"device_token": "synthetic"}, self.profile, {"status": "active"}))
        before = self.permit.path.read_bytes()
        transport.reset_mock()
        client._renew_permit(transport, {"device_token": "synthetic"}, self.profile, {"status": "suspended"})
        transport.request.assert_not_called()
        self.assertNotEqual(before, self.permit.path.read_bytes())
        restarted = OfflinePermit(self.paths, keys=self.keys, enforce=True, clock=self.clock)
        self.assertEqual(restarted.status(self.profile)["state"], "suspended")
        for feature in self.profile["features"]:
            with self.assertRaises(ValueError):
                restarted.require(feature, self.profile)
        with self.assertRaises(SyncError):
            restarted.accept(self.sign(vendor_id="other"), self.profile, self.nonce)
        self.assertFalse(restarted.status(self.profile)["allowed"])
        client._renew_permit(transport, {"device_token": "synthetic"}, self.profile, {"status": "active"})
        self.assertTrue(restarted.status(self.profile)["allowed"])

    def test_confirmed_denial_blocks_but_network_failure_keeps_offline_access(self):
        self.accept()
        client = UsageSync(self.paths, permit_service=self.permit)
        transport = Mock()
        transport.request.side_effect = TransportError("Unavailable", status=503)
        with self.assertRaises(TransportError):
            client._renew_permit(transport, {"device_token": "synthetic"}, self.profile, {"status": "active"})
        self.assertTrue(self.permit.status(self.profile)["allowed"])
        transport.request.side_effect = TransportError("Access denied", status=403)
        client._renew_permit(transport, {"device_token": "synthetic"}, self.profile, {"status": "active"})
        self.assertFalse(self.permit.status(self.profile)["allowed"])

    def test_job_completed_during_renewal_keeps_permit_unmodified(self):
        client = UsageSync(self.paths, permit_service=self.permit)
        def reply(_, **kwargs):
            record_run("lks", "synthetic.xls", "out.xlsm", ["123"], vendor_id=self.profile["vendor_id"],
                       device_id=self.profile["device_id"], db_path=self.paths.database)
            return self.sign(nonce=kwargs["payload"]["nonce"])
        transport = Mock()
        transport.request.side_effect = reply
        client._renew_permit(transport, {"device_token": "synthetic"}, self.profile, {"status": "active"})
        self.assertFalse(self.permit.path.exists())
