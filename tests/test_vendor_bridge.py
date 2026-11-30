import json
import unittest
from unittest.mock import Mock, patch

from PySide6.QtCore import QObject
from modern_shell import Bridge


class VendorBridgeTests(unittest.TestCase):
    def setUp(self):
        self.parent = QObject()
        self.bridge = Bridge(self.parent)
        self.bridge._emit = Mock()

    def test_disabled_actions_stop_before_parsing_or_starting_worker(self):
        for feature, action in [("lks", self.bridge.startLks), ("payslip", self.bridge.startPayslip),
                                ("merge", self.bridge.startMerge), ("pdf", self.bridge.startPdf)]:
            with self.subTest(feature=feature), patch("modern_shell.require_feature", side_effect=ValueError("Not enabled")) as check:
                action("invalid json that must not be parsed")
                check.assert_called_once_with(feature)
                self.assertEqual(self.bridge._emit.call_args.args[0]["module"], feature)

    def test_initial_state_reports_profile_errors_without_resetting(self):
        with patch("modern_shell.load_profile", side_effect=ValueError("Corrupt profile")):
            state = json.loads(self.bridge.getInitialState())
        self.assertIsNone(state["profile"])
        self.assertEqual(state["profileError"], "Corrupt profile")

    def test_history_is_scoped_to_installed_vendor(self):
        with patch("modern_shell.load_profile", return_value={"vendor_id": "vendor-a"}), patch("modern_shell.list_history", return_value={}) as history:
            self.bridge.getHistory(False)
            history.assert_called_once_with(vendor_id="vendor-a")
            self.bridge.getHistory(True)
            self.assertEqual(history.call_args.kwargs, {"vendor_id": "unassigned"})


if __name__ == "__main__":
    unittest.main()
