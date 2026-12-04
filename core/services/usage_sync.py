"""Activation, retry-safe usage delivery, then signed offline permit renewal."""

from __future__ import annotations

import json
import random
import re
import time
from datetime import datetime, timedelta, timezone
from uuid import UUID, uuid4

from core.services import sync_storage as storage
from core.services.offline_permit import OfflinePermit
from core.services.sync_storage import SyncPaths, SyncError, SyncBusy
from core.services.sync_transport import API_ORIGIN, SyncTransport, TransportError
from core.services.usage_outbox import pending_events, mark_delivery_attempt, acknowledge_event, flag_for_review, record_delivery_error
from core.services.usage_outbox import renewal_checkpoint
from core.services.vendor_profile import load_profile, FEATURES

TOKEN = re.compile(r"^[A-Za-z0-9_-]{40,100}$")
FINGERPRINT = re.compile(r"^[0-9a-f]{64}$")
EVENT_KEYS = {"schema_version", "event_id", "vendor_id", "device_id", "completed_at", "operation",
              "app_version", "processed_sos", "local_new_sos", "local_repeated_sos",
              "so_fingerprints", "fingerprint_scheme"}


def utcnow():
    return datetime.now(timezone.utc)


def timestamp(value):
    if not isinstance(value, str):
        raise ValueError("Timestamp must be text")
    result = datetime.fromisoformat(value.replace("Z", "+00:00"))
    if result.tzinfo is None:
        raise ValueError("Missing timezone")
    return result


def uuid_text(value):
    if not isinstance(value, str):
        raise ValueError("UUID must be text")
    return str(UUID(value))


def identity_matches(value: dict, profile: dict):
    try:
        return (value.get("vendor_id") == profile["vendor_id"]
                and uuid_text(value.get("device_id")) == uuid_text(profile["device_id"]))
    except (ValueError, TypeError, AttributeError, KeyError):
        return False


def valid_features(value):
    return isinstance(value, dict) and set(value) == set(FEATURES) and all(type(v) is bool for v in value.values())


def validate_event(event: dict, profile: dict):
    try:
        if not isinstance(event, dict) or set(event) != EVENT_KEYS or not identity_matches(event, profile):
            raise ValueError("Unexpected fields or identity")
        uuid_text(event["event_id"])
        if type(event["schema_version"]) is not int or event["schema_version"] != 1:
            raise ValueError("Schema version")
        if event["fingerprint_scheme"] != "installation-hmac-sha256-v1":
            raise ValueError("Fingerprint scheme")
        if timestamp(event["completed_at"]) > utcnow() + timedelta(minutes=10):
            raise ValueError("Future timestamp")
        if not isinstance(event["app_version"], str) or len(event["app_version"]) > 40:
            raise ValueError("App version")
        for key in ("processed_sos", "local_new_sos", "local_repeated_sos"):
            if type(event[key]) is not int or not 0 <= event[key] <= 20000:
                raise ValueError("Count")
        fingerprints = event["so_fingerprints"]
        if (not isinstance(fingerprints, list) or len(fingerprints) > 20000
                or any(not isinstance(f, str) or not FINGERPRINT.fullmatch(f) for f in fingerprints)
                or len(set(fingerprints)) != len(fingerprints)):
            raise ValueError("Fingerprints")
        if len(fingerprints) != event["processed_sos"] or event["local_new_sos"] + event["local_repeated_sos"] != len(fingerprints):
            raise ValueError("Inconsistent counts")
        if event["operation"] not in FEATURES or (event["operation"] != "lks" and fingerprints):
            raise ValueError("Operation")
        if len(json.dumps(event).encode("utf-8")) > 1_900_000:
            raise ValueError("Payload too large")
    except (ValueError, TypeError, KeyError, AttributeError):
        raise SyncError("Local event does not match the server contract. Preserved for support review.") from None


def validate_receipt(reply: dict, event: dict) -> str:
    try:
        if not isinstance(reply, dict) or not identity_matches(reply, event):
            raise ValueError("Identity mismatch")
        if uuid_text(reply.get("event_id")) != uuid_text(event["event_id"]):
            raise ValueError("Event mismatch")
        receipt = uuid_text(reply.get("receipt_id"))
        if (reply.get("billing_status") != "observation_only" or type(reply.get("billable_sos")) is not int
                or reply["billable_sos"] != 0 or type(reply.get("new_device_sos")) is not int
                or not 0 <= reply["new_device_sos"] <= event["processed_sos"]):
            raise ValueError("Invalid receipt counters")
        return receipt
    except (ValueError, TypeError, AttributeError, KeyError):
        raise TransportError("Receipt validation failed. Event remains pending; contact support if this repeats.") from None


class UsageSync:
    def __init__(self, paths: SyncPaths | None = None, transport_factory=SyncTransport, permit_service=None):
        self.paths = paths or SyncPaths()
        self.transport_factory = transport_factory
        self.permit = permit_service or OfflinePermit(self.paths)

    def profile(self):
        try:
            profile = load_profile(self.paths.profile)
        except ValueError:
            raise SyncError("Vendor profile is unreadable. Contact support; do not reset history.") from None
        if profile is None:
            raise SyncError("Complete vendor setup before activating this laptop.")
        return profile

    def state(self, profile):
        value = storage.read_json(self.paths.state, {})
        if value and (value.get("schema_version") != 1 or not identity_matches(value, profile)):
            raise SyncError("Sync settings belong to a different identity. Contact support.")
        try:
            if type(value.get("failures", 0)) is not int or not 0 <= value.get("failures", 0) <= 16:
                raise ValueError("Invalid retry counter")
            for key in ("last_success_at", "last_attempt_at", "next_attempt_at"):
                if value.get(key) is not None:
                    timestamp(value[key])
            if value.get("state", "ready") not in {"ready", "waiting", "activation_required", "needs_attention"}:
                raise ValueError("Invalid state")
            if not isinstance(value.get("message", ""), str):
                raise ValueError("Invalid message")
            if value.get("vendor_status") not in {None, "active", "suspended"}:
                raise ValueError("Invalid vendor status")
        except (ValueError, TypeError):
            raise SyncError("Sync settings are invalid. Contact support; history has not been changed.") from None
        return value

    def credential(self, profile):
        value = storage.load_credential(self.paths)
        if value is None:
            return None
        try:
            if (value.get("schema_version") != 1 or value.get("api_origin") != API_ORIGIN
                    or not identity_matches(value, profile) or not TOKEN.fullmatch(value.get("device_token", ""))):
                raise ValueError("Invalid credential")
            timestamp(value["token_expires_at"])
        except (ValueError, TypeError, KeyError):
            raise SyncError("Saved credential does not match this installation. Reactivate without resetting history.") from None
        return value

    def save_state(self, profile, **changes):
        state = self.state(profile)
        state.update(schema_version=1, vendor_id=profile["vendor_id"], device_id=profile["device_id"])
        state.update(changes)
        storage.write_json(self.paths.state, state)

    def public_status(self):
        """No tokens, activation codes, paths or arbitrary server messages cross the UI bridge."""
        result = {"activated": False, "state": "not_activated", "message": "Activate this laptop to sync usage metadata.",
                  "last_success_at": None, "next_attempt_at": None, "token_expires_at": None, "vendor_status": None}
        try:
            profile = self.profile()
            credential = self.credential(profile)
            state = self.state(profile)
            if credential:
                expired = timestamp(credential["token_expires_at"]) <= utcnow()
                result.update(activated=True, state="activation_required" if expired else state.get("state", "ready"),
                              message="Device credential expired. Reactivate this laptop." if expired else state.get("message", "Ready to sync."),
                              token_expires_at=credential["token_expires_at"])
            result.update({key: state.get(key) for key in ("last_success_at", "next_attempt_at", "vendor_status")})
        except (SyncError, OSError):
            result.update(state="needs_attention", message="Connection settings need attention. Contact support or reactivate; do not reset history.")
        return result

    def activate(self, code: str, label: str):
        if not isinstance(code, str) or not TOKEN.fullmatch(code.strip()):
            raise SyncError("Enter a valid one-time activation code from the admin dashboard.")
        if not isinstance(label, str) or not 1 <= len(label.strip()) <= 100:
            raise SyncError("Enter a laptop label of 1-100 characters.")
        with storage.sync_lock(self.paths):
            profile = self.profile()
            self.state(profile)
            # Fail before consuming a one-time code if this Windows account cannot use DPAPI.
            if storage.unprotect(storage.protect(b"autolks-dpapi-check")) != b"autolks-dpapi-check":
                raise SyncError("Windows credential protection is unavailable.")
            transport = self.transport_factory()
            try:
                reply = transport.request("/v1/activate", payload={"code": code.strip(), "device_id": profile["device_id"], "label": label.strip()})
                try:
                    if (not identity_matches(reply, profile) or not TOKEN.fullmatch(reply.get("device_token", ""))
                            or not valid_features(reply.get("features")) or timestamp(reply["token_expires_at"]) <= utcnow()):
                        raise ValueError("Invalid activation reply")
                except (ValueError, TypeError, KeyError):
                    raise SyncError("Activation reply did not match this laptop. Ask for a new code; the profile was not changed.") from None
                value = {"schema_version": 1, "api_origin": API_ORIGIN, "vendor_id": profile["vendor_id"],
                         "device_id": profile["device_id"], "device_token": reply["device_token"], "token_expires_at": reply["token_expires_at"]}
                try:
                    storage.save_credential(self.paths, value)
                    self.save_state(profile, state="ready", message="Activated. Sync usage to obtain offline access. No charges applied.",
                                    failures=0, next_attempt_at=None, vendor_status="active")
                except OSError:
                    raise SyncError("Activation completed but could not be saved. Request a new code and contact support. History is unchanged.") from None
            finally:
                transport.close()
        return self.public_status()

    def defer(self, profile, error):
        if error.status in {401, 403}:
            self.save_state(profile, state="activation_required", message=str(error), next_attempt_at=None)
            return
        failures = min(int(self.state(profile).get("failures", 0)) + 1, 16)
        delay = min(3600, 60 * 2 ** (failures - 1)) + random.randint(0, 30)
        if error.retry_after > 86400:
            self.save_state(profile, state="needs_attention", message="Server requested an unusually long pause. Contact support.", next_attempt_at=None)
            return
        delay = max(delay, error.retry_after)
        self.save_state(profile, state="waiting", failures=failures, message=str(error),
                        next_attempt_at=(utcnow() + timedelta(seconds=delay)).isoformat())

    def run_once(self, *, limit=20, budget_seconds=150):
        try:
            with storage.sync_lock(self.paths):
                self._deliver(limit, budget_seconds)
        except SyncBusy:
            return {**self.public_status(), "message": "Another activation or sync is already running."}
        return self.public_status()

    def _renew_permit(self, transport, credential, profile, access):
        if access["status"] != "active":
            self.permit.block(profile)
            return " Access is disabled. Contact support."
        if not self.permit.keys:
            if self.permit.enforce:
                raise SyncError("This build is missing the trusted permit key. Contact support.")
            return " Offline permit enforcement is not enabled in this build."
        scope = dict(vendor_id=profile["vendor_id"], device_id=profile["device_id"], db_path=self.paths.database)
        checkpoint = renewal_checkpoint(**scope)
        if checkpoint["pending"]:
            return " Offline access was not renewed: queued or review jobs remain. Sync again or contact support."
        nonce = str(uuid4())
        try:
            envelope = transport.request("/v1/device/permit", token=credential["device_token"],
                                         payload={"nonce": nonce, "last_receipt_id": checkpoint["last_receipt_id"]})
        except TransportError as exc:
            if exc.status == 403:
                self.permit.block(profile)
                return " Server declined access renewal. New processing is disabled; contact support."
            raise
        # A job may finish while this request is in flight. Do not renew past an unsent job.
        if renewal_checkpoint(**scope)["pending"]:
            return " A new job is queued. Offline access will renew after it is synced."
        self.permit.accept(envelope, profile, nonce)
        return " Offline access renewed for seven days."

    def _deliver(self, limit, budget_seconds):
        profile = self.profile()
        credential = self.credential(profile)
        if not credential:
            return
        state = self.state(profile)
        if timestamp(credential["token_expires_at"]) <= utcnow():
            self.save_state(profile, state="activation_required", message="Device credential expired. Reactivate this laptop.")
            return
        if state.get("state") in {"activation_required", "needs_attention"}:
            return
        if state.get("next_attempt_at") and timestamp(state["next_attempt_at"]) > utcnow():
            return
        transport = self.transport_factory()
        started = time.monotonic()
        delivered = 0
        reviewed = 0
        try:
            self.save_state(profile, last_attempt_at=utcnow().isoformat())
            access = transport.request("/v1/device/access", token=credential["device_token"])
            if (not identity_matches(access, profile) or access.get("status") not in {"active", "suspended"}
                    or not valid_features(access.get("features")) or access.get("billing_enabled") is not False
                    or access.get("offline_license_implemented") is not False):
                raise TransportError("Server access response did not match this device. Nothing was acknowledged.")
            if access["status"] == "suspended":
                self.permit.block(profile)
            self.save_state(profile, vendor_status=access["status"])
            for event in pending_events(profile["vendor_id"], profile["device_id"], limit=limit, db_path=self.paths.database):
                if time.monotonic() - started >= budget_seconds:
                    break
                scope = dict(event_id=event["event_id"], vendor_id=profile["vendor_id"], device_id=profile["device_id"], db_path=self.paths.database)
                try:
                    validate_event(event, profile)
                except SyncError as exc:
                    flag_for_review(**scope, reason=str(exc))
                    reviewed += 1
                    continue
                mark_delivery_attempt(**scope)
                try:
                    reply = transport.request("/v1/usage", payload=event, token=credential["device_token"])
                    receipt = validate_receipt(reply, event)
                except TransportError as exc:
                    if exc.status in {409, 422}:
                        flag_for_review(**scope, reason=str(exc))
                        reviewed += 1
                        continue
                    record_delivery_error(**scope, error=str(exc))
                    raise
                acknowledge_event(**scope, receipt_id=receipt)
                delivered += 1
            renewal_message = self._renew_permit(transport, credential, profile, access)
            self.save_state(profile, state="ready", failures=0, next_attempt_at=None, last_success_at=utcnow().isoformat(),
                            message=f"Sync complete: {delivered} job(s) acknowledged, {reviewed} held for review. No charges applied." + renewal_message)
        except TransportError as exc:
            self.defer(profile, exc)
        finally:
            transport.close()
