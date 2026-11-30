import json
import unittest
from unittest.mock import Mock

from PySide6.QtCore import QObject
from modern_shell import Bridge


class BridgeDeliveryTests(unittest.TestCase):
    def test_both_transports_share_one_id_and_distinct_emissions_get_new_ids(self):
        parent = QObject()
        parent.view = Mock()
        bridge = Bridge(parent)
        received = []
        bridge.eventEmitted.connect(received.append)
        event = {"type": "toast", "message": 'Quotes: "test"'}
        bridge._emit(event)
        bridge._emit(event)
        self.assertEqual(len(received), 2)
        self.assertNotEqual(json.loads(received[0])["eventId"], json.loads(received[1])["eventId"])
        calls = parent.view.page.return_value.runJavaScript.call_args_list
        self.assertEqual(len(calls), 2)
        for payload, call in zip(received, calls):
            self.assertIn(f"window.__tnbDispatchEvent({json.dumps(payload)})", call.args[0])
        self.assertNotIn("eventId", event)
