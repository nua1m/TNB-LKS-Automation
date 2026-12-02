import json
import threading
import unittest
from unittest.mock import Mock, patch

from PySide6.QtCore import QObject
from modern_shell import Bridge


class UiSnapshotTests(unittest.TestCase):
    def setUp(self):
        self.parent = QObject()
        self.bridge = Bridge(self.parent)
        self.bridge._emit = Mock()
        self.bridge.getSyncStatus = Mock(return_value=json.dumps({"busy": False}))
        self.bridge.getHistory = Mock(return_value=json.dumps({"runs": []}))

    def test_requests_return_without_reading_on_the_calling_thread(self):
        with patch("modern_shell.threading.Thread") as thread:
            self.bridge.requestSnapshot("1", True, False, "2026-12")
            self.bridge.getSyncStatus.assert_not_called()
            self.bridge.getHistory.assert_not_called()
            thread.return_value.start.assert_called_once()
            thread.call_args.kwargs["target"]()
        event = self.bridge._emit.call_args.args[0]
        self.assertEqual(event["requestId"], "1")
        self.assertEqual(event["history"], {"runs": []})
        self.assertFalse(self.bridge._snapshot_busy)

    def test_rapid_requests_coalesce_to_latest_selection(self):
        with patch("modern_shell.threading.Thread") as thread:
            self.bridge.requestSnapshot("1", True, False, "2026-12")
            self.bridge.requestSnapshot("2", True, True, "2026-11")
            thread.assert_called_once()
            thread.call_args.kwargs["target"]()
        self.bridge.getHistory.assert_called_once_with(True, "2026-11")
        self.assertEqual(self.bridge._emit.call_args.args[0]["requestId"], "2")

    def test_background_refresh_skips_history_and_sanitizes_failure(self):
        self.bridge.getSyncStatus.side_effect = ValueError("private detail")
        with patch("modern_shell.threading.Thread") as thread:
            self.bridge.requestSnapshot("3", False, False, "")
            thread.call_args.kwargs["target"]()
        self.bridge.getHistory.assert_not_called()
        self.assertEqual(self.bridge._emit.call_args.args[0], {"type": "snapshotFailed", "requestId": "3"})
        self.assertFalse(self.bridge._snapshot_busy)

    def test_real_worker_does_not_run_on_ui_thread(self):
        done = threading.Event()
        thread_ids = []
        def read():
            thread_ids.append(threading.get_ident())
            return '{}'
        self.bridge.getSyncStatus.side_effect = read
        self.bridge._emit.side_effect = lambda _: done.set()
        self.bridge.requestSnapshot("4", False, False, "")
        self.assertTrue(done.wait(5))
        self.assertNotEqual(thread_ids, [threading.get_ident()])
