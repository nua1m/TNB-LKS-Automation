"""Restricted HTTPS transport; never follow a redirect with a device credential."""

from __future__ import annotations

import json
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime

import requests

from core.services.sync_storage import SyncError

API_ORIGIN = "https://lks-api.nuaim.my"
MAX_REPLY_BYTES = 65536


class TransportError(SyncError):
    def __init__(self, message: str, status: int = 0, retry_after: int = 0):
        super().__init__(message)
        self.status = status
        self.retry_after = retry_after


def retry_after_seconds(value: str | None) -> int:
    if not value:
        return 0
    try:
        if value.strip().isdigit():
            return max(0, int(value))
        when = parsedate_to_datetime(value)
        return max(0, int((when - datetime.now(timezone.utc)).total_seconds()))
    except (ValueError, TypeError, OverflowError):
        return 0


class SyncTransport:
    def __init__(self, session=None):
        self.session = session or requests.Session()
        # Do not inherit netrc credentials, proxy authentication, or CA overrides.
        self.session.trust_env = False

    def close(self):
        self.session.close()

    def request(self, path: str, *, payload=None, token: str | None = None) -> dict:
        if path not in {"/v1/activate", "/v1/usage", "/v1/device/access", "/v1/device/permit"}:
            raise SyncError("Unsupported sync endpoint.")
        headers = {"Accept": "application/json"}
        if token:
            headers["Authorization"] = "Bearer " + token
        try:
            with self.session.request(
                "GET" if payload is None else "POST", API_ORIGIN + path,
                json=payload, headers=headers, timeout=(5, 15),
                allow_redirects=False, verify=True, stream=True,
            ) as response:
                expected = 201 if path == "/v1/activate" else 200
                status = response.status_code
                if status != expected:
                    messages = {
                        401: "Device credential or activation code was rejected. Reactivate this laptop.",
                        403: "Server rejected this device's access or identity. Contact support.",
                        409: "Server found a conflicting record. Kept locally for review.",
                        422: "Server rejected this event's format. Kept locally for review.",
                        429: "Server requested a pause. Sync will retry later.",
                    }
                    message = messages.get(status, "Server is unavailable or returned an unexpected response. Nothing was acknowledged.")
                    raise TransportError(message, status, retry_after_seconds(response.headers.get("Retry-After")))
                if response.headers.get("Content-Type", "").split(";", 1)[0].strip().lower() != "application/json":
                    raise TransportError("Server did not return JSON. Nothing was acknowledged.")
                content = bytearray()
                for chunk in response.iter_content(chunk_size=4096):
                    content.extend(chunk)
                    if len(content) > MAX_REPLY_BYTES:
                        raise TransportError("Server response exceeded the safe limit. Nothing was acknowledged.")
                result = json.loads(content.decode("utf-8"))
                if not isinstance(result, dict):
                    raise ValueError("Expected object")
                return result
        except requests.RequestException:
            raise TransportError("Cannot securely reach the sync server. Local work is safe; sync will retry later.") from None
        except (ValueError, UnicodeError):
            raise TransportError("Invalid server response. Nothing was acknowledged.") from None
