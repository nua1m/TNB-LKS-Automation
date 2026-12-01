"""Short-lived scheduled worker. No Qt, Excel, updater, or command-line secrets."""

from __future__ import annotations

import argparse

from core.services.sync_scheduler import background_status
from core.services.sync_storage import SyncPaths, SyncError
from core.services.usage_sync import UsageSync


def main(argv=None):
    parser = argparse.ArgumentParser(description="Sync AutoLKS usage metadata once.")
    parser.add_argument("--scheduled", action="store_true")
    args = parser.parse_args(argv)
    paths = SyncPaths()
    if args.scheduled and not background_status(paths)["enabled"]:
        return 0
    try:
        UsageSync(paths).run_once()
        return 0
    except (SyncError, OSError, ValueError):
        # Do not print raw exceptions, profile contents, or HTTP request data.
        return 1
    except Exception:
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
