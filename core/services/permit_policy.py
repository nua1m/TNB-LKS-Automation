"""Release policy, not a per-vendor preference. Never put private keys here.

The operator-supplied VPS public key is pinned for the live pilot.
Enforcement is enabled for the local pilot after successful live permit verification.
Do not distribute this build until the pilot and vendor activation checks pass.
"""

ENFORCE_OFFLINE_PERMIT = True
TRUSTED_PUBLIC_KEYS: dict[str, str] = {
    "lks-2026-12": "ZAyQyFahhGPjHemeALAVFekMGuo0elP7-_SOQy6A1uc",
}
