import json
import unittest
from unittest.mock import Mock, patch

from PySide6.QtCore import QObject
from modern_shell import Bridge


class SyncBridgeTests(unittest.TestCase):
    def setUp(self):
        profile_patch = patch("modern_shell.load_profile", return_value=None)
        profile_patch.start()
        self.addCleanup(profile_patch.stop)
        self.parent = QObject()
        self.bridge = Bridge(self.parent)
        self.bridge._emit = Mock()

    def inline_worker(self, **kwargs):
        return Mock(start=kwargs["target"])

    def test_activation_thread_does_not_emit_code_or_token(self):
        with patch("modern_shell.UsageSync") as client, patch("modern_shell.background_status", return_value={}), patch("modern_shell.threading.Thread", side_effect=self.inline_worker):
            client.return_value.public_status.return_value = {"activated": True, "state": "ready"}
            self.bridge.activateDevice(json.dumps({"code": "sensitive-activation-code", "label": "Office"}))
            client.return_value.activate.assert_called_once_with("sensitive-activation-code", "Office")
            client.return_value.run_once.assert_called_once()
        payloads = json.dumps([call.args[0] for call in self.bridge._emit.call_args_list])
        self.assertNotIn("sensitive-activation-code", payloads)
        self.assertFalse(self.bridge.sync_busy)

    def test_unexpected_error_is_sanitized_and_busy_state_is_cleared(self):
        with patch("modern_shell.UsageSync") as client, patch("modern_shell.background_status", return_value={}), patch("modern_shell.threading.Thread", side_effect=self.inline_worker):
            client.return_value.public_status.return_value = {"activated": True}
            client.return_value.run_once.side_effect = RuntimeError("secret-token-do-not-print")
            self.bridge.syncUsageNow()
        payload = self.bridge._emit.call_args.args[0]
        self.assertTrue(payload["error"])
        self.assertNotIn("secret-token", json.dumps(payload))
        self.assertFalse(self.bridge.sync_busy)

    def test_busy_bridge_does_not_start_second_task(self):
        self.bridge.sync_busy = True
        with patch("modern_shell.threading.Thread") as thread:
            self.bridge.syncUsageNow()
            thread.assert_not_called()

    def test_bad_activation_payload_is_rejected_without_worker(self):
        with patch("modern_shell.threading.Thread") as thread:
            self.bridge.activateDevice('{"url":"https://other.test"}')
            thread.assert_not_called()

    def test_sync_status_only_uses_public_projection(self):
        with patch("modern_shell.UsageSync") as client, patch("modern_shell.background_status", return_value={"enabled": False}):
            client.return_value.public_status.return_value = {"activated": False}
            state = json.loads(self.bridge.getSyncStatus())
            self.assertEqual(state["connection"], {"activated": False})
            client.return_value.credential.assert_not_called()
