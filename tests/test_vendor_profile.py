import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from core.services.vendor_profile import create_profile, load_profile, require_feature


class VendorProfileTests(unittest.TestCase):
    def setUp(self):
        # These tests cover local setup. Real permit enforcement has its own suite.
        permit_gate = patch("core.services.offline_permit.OfflinePermit.require")
        permit_gate.start()
        self.addCleanup(permit_gate.stop)
        self.directory = tempfile.TemporaryDirectory()
        self.path = Path(self.directory.name) / "vendor_profile.json"
        self.features = dict(lks=True, merge=True, pdf=True, payslip=False)

    def tearDown(self):
        self.directory.cleanup()

    def test_setup_normalizes_id_and_survives_reload(self):
        self.assertIsNone(load_profile(self.path))
        profile = create_profile(" BS-GLOBAL ", " BS Global Ventures ", self.features, self.path)
        self.assertEqual(profile["vendor_id"], "bs-global")
        self.assertEqual(load_profile(self.path), profile)
        self.assertEqual(require_feature("lks", self.path), profile)

    def test_separate_devices_for_same_vendor(self):
        first = create_profile("bs-global", "BS Global", self.features, self.path)
        second = create_profile("bs-global", "BS Global", self.features, self.path.with_name("other.json"))
        self.assertNotEqual(first["device_id"], second["device_id"])

    def test_disabled_payslip_and_unassigned_installation_are_blocked(self):
        with self.assertRaises(ValueError):
            require_feature("lks", self.path)
        create_profile("vendor-a", "Vendor A", self.features, self.path)
        with self.assertRaises(ValueError):
            require_feature("payslip", self.path)

    def test_internal_profile_can_enable_payslip(self):
        create_profile("bs-global", "BS Global", {**self.features, "payslip": True}, self.path)
        self.assertTrue(require_feature("payslip", self.path)["features"]["payslip"])

    def test_existing_profile_cannot_be_reassigned(self):
        original = create_profile("vendor-a", "Vendor A", self.features, self.path)
        with self.assertRaises(ValueError):
            create_profile("vendor-b", "Vendor B", self.features, self.path)
        self.assertEqual(load_profile(self.path), original)

    def test_invalid_profile_does_not_reset_identity(self):
        self.path.write_text("{broken", encoding="utf-8")
        with self.assertRaises(ValueError):
            load_profile(self.path)
        self.assertEqual(self.path.read_text(), "{broken")

    def test_rejects_invalid_setup(self):
        for vendor, features in [("unassigned", self.features), ("a/b", self.features),
                                 ("vendor-a", {**self.features, "payslip": "false"}),
                                 ("vendor-a", dict.fromkeys(self.features, False))]:
            with self.subTest(vendor=vendor, features=features), self.assertRaises(ValueError):
                create_profile(vendor, "Vendor", features, self.path)
        self.assertFalse(self.path.exists())


if __name__ == "__main__":
    unittest.main()
