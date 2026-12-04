"""Verify server-signed seven-day access locally. No network calls at job start."""

from __future__ import annotations

import base64
import json
import math
import re
import time
from uuid import UUID

from cryptography.exceptions import InvalidSignature
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey

from core.services import permit_policy, sync_storage as storage
from core.services.sync_storage import SyncError, SyncPaths
from core.services.vendor_profile import FEATURES

DOMAIN = b"autolks-offline-permit-v1\0"
LIFETIME = 7 * 86400
CLOCK_TOLERANCE = 300
CLAIMS = {"schema_version", "issuer", "audience", "permit_id", "nonce", "vendor_id",
          "device_id", "issued_at", "expires_at", "features"}


def decode(value, max_length=8192):
    if not isinstance(value, str) or not 1 <= len(value) <= max_length or not re.fullmatch(r"[A-Za-z0-9_-]+", value):
        raise ValueError("Invalid encoding")
    return base64.b64decode(value + "=" * (-len(value) % 4), altchars=b"-_", validate=True)


def verify(envelope, profile, keys, *, now, nonce=None):
    try:
        if not isinstance(envelope, dict) or set(envelope) != {"key_id", "payload", "signature"}:
            raise ValueError("Invalid envelope")
        public = keys[envelope["key_id"]]
        raw = decode(envelope["payload"])
        Ed25519PublicKey.from_public_bytes(decode(public, 100)).verify(
            decode(envelope["signature"], 100), DOMAIN + envelope["payload"].encode("ascii"))
        claims = json.loads(raw)
        if not isinstance(claims, dict) or set(claims) != CLAIMS:
            raise ValueError("Invalid claims")
        if (type(claims["schema_version"]) is not int or claims["schema_version"] != 1
                or claims["issuer"] != "https://lks-api.nuaim.my" or claims["audience"] != "autolks-desktop"
                or claims["vendor_id"] != profile["vendor_id"]
                or str(UUID(claims["device_id"])) != str(UUID(profile["device_id"]))):
            raise ValueError("Identity or purpose mismatch")
        UUID(claims["permit_id"])
        UUID(claims["nonce"])
        if nonce is not None and claims["nonce"] != nonce:
            raise ValueError("Renewal response replay")
        if (type(claims["issued_at"]) is not int or type(claims["expires_at"]) is not int
                or claims["issued_at"] <= 0 or claims["expires_at"] - claims["issued_at"] != LIFETIME
                or claims["issued_at"] > now + CLOCK_TOLERANCE):
            raise ValueError("Invalid validity period or computer clock")
        features = claims["features"]
        if not isinstance(features, dict) or set(features) != set(FEATURES) or any(type(v) is not bool for v in features.values()):
            raise ValueError("Invalid features")
        return claims
    except (ValueError, TypeError, KeyError, AttributeError, InvalidSignature):
        raise SyncError("Offline permit cannot be verified. Check Windows date/time, then sync or contact support.") from None


class OfflinePermit:
    def __init__(self, paths=None, *, keys=None, enforce=None, clock=time.time):
        self.paths = paths or SyncPaths()
        self.keys = permit_policy.TRUSTED_PUBLIC_KEYS if keys is None else keys
        self.enforce = permit_policy.ENFORCE_OFFLINE_PERMIT if enforce is None else enforce
        self.clock = clock

    @property
    def path(self):
        return self.paths.directory / "offline_permit.dpapi"

    def accept(self, envelope, profile, nonce):
        current = int(self.clock())
        claims = verify(envelope, profile, self.keys, now=current, nonce=nonce)
        if claims["expires_at"] <= current:
            raise SyncError("Server returned an expired permit. Check Windows date/time and contact support.")
        with storage.sync_lock(self.paths, name="offline_permit"):
            storage.atomic_write(self.path, storage.protect(json.dumps({
                "envelope": envelope, "last_seen_at": max(current, claims["issued_at"])
            }).encode("utf-8")))

    def block(self, profile):
        """Replace cached permission after an authenticated server denial."""
        with storage.sync_lock(self.paths, name="offline_permit"):
            storage.atomic_write(self.path, storage.protect(json.dumps({
                "blocked": True, "vendor_id": profile["vendor_id"],
                "device_id": profile["device_id"],
            }).encode("utf-8")))

    def status(self, profile):
        result = {"enforced": self.enforce, "allowed": not self.enforce, "state": "sync_required",
                  "days_remaining": 0, "expires_at": None,
                  "features": dict(profile["features"]) if not self.enforce else dict.fromkeys(FEATURES, False),
                  "message": "Sync required before starting new work. Open History & Usage and connect this laptop."}
        if not self.enforce and not self.keys:
            return {**result, "state": "staged", "message": "Offline access enforcement is staged, not enabled in this build."}
        try:
            with storage.sync_lock(self.paths, name="offline_permit"):
                bundle = json.loads(storage.unprotect(self.path.read_bytes()))
                if (bundle.get("blocked") is True and bundle.get("vendor_id") == profile["vendor_id"]
                        and bundle.get("device_id") == profile["device_id"]):
                    return {**result, "allowed": False, "state": "suspended",
                            "message": "Access is disabled by your administrator. Contact support, then sync after access is restored."}
                current = int(self.clock())
                claims = verify(bundle["envelope"], profile, self.keys, now=current)
                high_water = bundle["last_seen_at"]
                if type(high_water) is not int or high_water < claims["issued_at"]:
                    raise SyncError("Offline clock record is invalid. Sync again; do not delete history.")
                if current < high_water - CLOCK_TOLERANCE:
                    raise SyncError("Windows time moved backwards. Correct the clock and sync before starting new work.")
                effective = max(current, high_water)
                if effective > high_water:
                    bundle["last_seen_at"] = effective
                    storage.atomic_write(self.path, storage.protect(json.dumps(bundle).encode("utf-8")))
                result["expires_at"] = claims["expires_at"]
                if effective >= claims["expires_at"]:
                    return {**result, "state": "expired", "message": "Offline access expired. Successfully sync usage to renew access."}
                days = math.ceil((claims["expires_at"] - effective) / 86400)
                result.update(allowed=True, state="valid", days_remaining=days,
                              features={key: profile["features"][key] and claims["features"][key] for key in FEATURES},
                              message=f"Offline access: {days} day(s) remaining. Sync before it expires.")
                return result
        except FileNotFoundError:
            return result
        except (SyncError, OSError, ValueError, KeyError, TypeError):
            return {**result, "state": "needs_attention",
                    "message": "Offline access needs attention. Check Windows date/time and sync; contact support if this repeats."}

    def require(self, feature, profile):
        status = self.status(profile)
        if not self.enforce:
            return
        if not status["allowed"]:
            raise ValueError(status["message"])
        if not status["features"].get(feature, False):
            raise ValueError(f"{feature.upper()} is not enabled by your vendor's offline permit. Contact support.")
