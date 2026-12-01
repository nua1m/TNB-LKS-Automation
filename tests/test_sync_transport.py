import unittest
from datetime import datetime, timedelta, timezone
from email.utils import format_datetime
from unittest.mock import Mock

import requests

from core.services.sync_storage import SyncError
from core.services.sync_transport import SyncTransport, TransportError, retry_after_seconds, API_ORIGIN


class TransportTests(unittest.TestCase):
    def setUp(self):
        self.session = Mock()
        self.response = Mock()
        self.response.__enter__ = Mock(return_value=self.response)
        self.response.__exit__ = Mock(return_value=False)
        self.session.request.return_value = self.response
        self.response.status_code = 200
        self.response.headers = {"Content-Type": "application/json"}
        self.response.iter_content.return_value = [b'{"ok":true}']
        self.client = SyncTransport(self.session)

    def test_tls_fixed_origin_no_redirect_and_no_environment_credentials(self):
        self.assertEqual(self.client.request("/v1/usage", payload={"a": 1}, token="secret"), {"ok": True})
        args, kwargs = self.session.request.call_args
        self.assertEqual(args, ("POST", API_ORIGIN + "/v1/usage"))
        self.assertIs(kwargs["verify"], True)
        self.assertIs(kwargs["allow_redirects"], False)
        self.assertIs(self.session.trust_env, False)
        self.assertEqual(kwargs["timeout"], (5, 15))
        self.assertEqual(kwargs["headers"]["Authorization"], "Bearer secret")

    def test_redirect_never_retries_on_another_host(self):
        self.response.status_code = 307
        self.response.headers["Location"] = "https://other.test"
        with self.assertRaises(TransportError):
            self.client.request("/v1/usage", payload={}, token="secret")
        self.session.request.assert_called_once()

    def test_unexpected_endpoint_never_uses_network(self):
        with self.assertRaises(SyncError):
            self.client.request("https://other.test", token="secret")
        self.session.request.assert_not_called()

    def test_html_captive_portal_and_invalid_json_are_rejected(self):
        for headers, body in [({"Content-Type": "text/html"}, b"<html>Login</html>"),
                              ({"Content-Type": "application/json"}, b"not json"),
                              ({"Content-Type": "application/json"}, b"[]")]:
            with self.subTest(body=body), self.assertRaises(TransportError):
                self.response.headers = headers
                self.response.iter_content.return_value = [body]
                self.client.request("/v1/device/access", token="secret")

    def test_oversized_response_is_rejected(self):
        self.response.iter_content.return_value = [b"x" * 65537]
        with self.assertRaises(TransportError):
            self.client.request("/v1/device/access", token="secret")

    def test_tls_failures_and_response_errors_do_not_leak_secrets(self):
        self.session.request.side_effect = requests.exceptions.SSLError("secret-token private-response")
        with self.assertRaises(TransportError) as context:
            self.client.request("/v1/usage", payload={}, token="secret-token")
        self.assertNotIn("secret-token", str(context.exception))
        self.session.request.side_effect = None
        self.response.status_code = 401
        self.response.iter_content.return_value = [b'{"detail":"secret-token"}']
        with self.assertRaises(TransportError) as context:
            self.client.request("/v1/usage", payload={}, token="secret-token")
        self.assertEqual(context.exception.status, 401)
        self.assertNotIn("secret-token", str(context.exception))

    def test_retry_after_seconds_and_http_date(self):
        self.assertEqual(retry_after_seconds("120"), 120)
        value = format_datetime(datetime.now(timezone.utc) + timedelta(minutes=10))
        self.assertGreaterEqual(retry_after_seconds(value), 598)
        self.assertEqual(retry_after_seconds("invalid"), 0)
        self.response.status_code = 429
        self.response.headers["Retry-After"] = "3600"
        with self.assertRaises(TransportError) as context:
            self.client.request("/v1/device/access", token="secret")
        self.assertEqual(context.exception.retry_after, 3600)
