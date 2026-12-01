"""Local installation identity; not authentication or a payment licence."""

import json
import os
import re
from pathlib import Path
from uuid import UUID, uuid4


STATE_DIR = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local")) / "TNB LKS Automation"
PROFILE_PATH = STATE_DIR / "vendor_profile.json"
FEATURES = ("lks", "merge", "pdf", "payslip")


def validate_profile(profile: dict) -> dict:
    if not isinstance(profile, dict) or profile.get("schema_version") != 1:
        raise ValueError("Unsupported vendor profile. Contact support; do not reset the history.")
    vendor_id = profile.get("vendor_id", "")
    if not isinstance(vendor_id, str) or not re.fullmatch(r"[a-z0-9][a-z0-9_-]{1,63}", vendor_id) or vendor_id == "unassigned":
        raise ValueError("Vendor ID must be 2-64 lowercase letters, digits, underscores or hyphens (not 'unassigned').")
    name = profile.get("vendor_name")
    if not isinstance(name, str) or not name.strip() or len(name) > 120:
        raise ValueError("Enter a vendor name of up to 120 characters.")
    try:
        UUID(profile.get("device_id", ""))
    except (ValueError, TypeError, AttributeError) as exc:
        raise ValueError("Invalid device ID. Contact support.") from exc
    features = profile.get("features")
    if not isinstance(features, dict) or set(features) != set(FEATURES) or any(type(value) is not bool for value in features.values()):
        raise ValueError("Invalid feature settings. Contact support.")
    if not any(features.values()):
        raise ValueError("Enable at least one processing feature.")
    return profile


def load_profile(path: Path = PROFILE_PATH) -> dict | None:
    try:
        return validate_profile(json.loads(path.read_text(encoding="utf-8")))
    except FileNotFoundError:
        return None
    except (OSError, ValueError) as exc:
        raise ValueError(f"Cannot read vendor profile at {path}: {exc}") from exc


def create_profile(vendor_id: str, vendor_name: str, features: dict, path: Path = PROFILE_PATH) -> dict:
    if not isinstance(vendor_id, str) or not isinstance(vendor_name, str):
        raise ValueError("Enter a vendor ID and name.")
    profile = validate_profile({
        "schema_version": 1,
        "vendor_id": vendor_id.strip().lower(),
        "vendor_name": vendor_name.strip(),
        "device_id": str(uuid4()),
        "features": features,
    })
    path.parent.mkdir(parents=True, exist_ok=True)
    # Exclusive creation prevents setup from replacing an existing installation.
    try:
        with path.open("x", encoding="utf-8") as stream:
            json.dump(profile, stream, indent=2)
            stream.write("\n")
    except FileExistsError as exc:
        raise ValueError("This installation is already assigned. Contact support to change vendors.") from exc
    return profile


def _local_feature(feature: str, path: Path = PROFILE_PATH) -> dict:
    profile = load_profile(path)
    if profile is None:
        raise ValueError("Complete vendor setup in the main desktop app first.")
    if not profile["features"].get(feature, False):
        raise ValueError(f"{feature.upper()} is not enabled for {profile['vendor_name']}.")
    return profile


def require_feature(feature: str, path: Path = PROFILE_PATH) -> dict:
    from core.services.offline_permit import OfflinePermit
    from core.services.sync_storage import SyncPaths

    profile = _local_feature(feature, path)
    OfflinePermit(SyncPaths(path.parent)).require(feature, profile)
    return profile


def record_vendor_run(operation: str, source_label: str, output_path: str, so_ids=(), **kwargs) -> dict:
    from core.services.history_service import record_run

    # A permit is checked before work starts, never after completion. Expiry during
    # a run must not discard its history or outbox event.
    profile = load_profile()
    if profile is None:
        raise ValueError("Vendor profile is missing. Completed work needs history reconciliation.")
    return record_run(operation, source_label, output_path, so_ids,
                      vendor_id=profile["vendor_id"], device_id=profile["device_id"], **kwargs)
