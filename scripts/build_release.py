from __future__ import annotations

import argparse
import json
import re
import runpy
import zipfile
from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parent.parent
DIST_DIR = PROJECT_ROOT / "dist"
VERSION_FILE = PROJECT_ROOT / "VERSION"
APP_NAME = "TNB-LKS-Automation"
MANIFEST_NAME = "release_manifest.json"

INCLUDE_FILES = [
    "VERSION",
    "README.md",
    "requirements.txt",
    "Run LKS Automation.bat",
    "launcher.py",
    "modern_shell.py",
    "sync_agent.py",
    "payslip_launcher.py",
    "main.py",
    "config.py",
    "ui_theme.py",
    "updater.py",
    "LKS Template (M).xlsm",
    "docs/RELEASE_PROCESS.md",
    "docs/Auto-Payslip/TNBGAJICALCULATION.xlsx",
    "docs/Auto-Payslip/CONSTRUCTION TEAM BSG.xlsx",
    "docs/Auto-Payslip/Masburan Salary Template.xlsx",
    "web_ui/index.html",
    "web_ui/autolks-logo.svg",
]

PYTHON_PATTERNS = [
    "core/*.py",
    "core/services/*.py",
    "ui/*.py",
]

ASSET_REFERENCE = re.compile(r'(?:src|href)="\./(assets/[A-Za-z0-9_.-]+\.(?:js|css))"')


def get_version() -> str:
    return VERSION_FILE.read_text(encoding="utf-8").strip()


def iter_release_files() -> list[Path]:
    policy = runpy.run_path(str(PROJECT_ROOT / "core/services/permit_policy.py"))
    if policy["ENFORCE_OFFLINE_PERMIT"] and not policy["TRUSTED_PUBLIC_KEYS"]:
        raise ValueError("Refusing to package enforced offline access without a pinned public key")
    files: list[Path] = []

    for relative_name in INCLUDE_FILES:
        candidate = PROJECT_ROOT / relative_name
        if not candidate.is_file():
            raise FileNotFoundError(f"Required release file not found: {relative_name}")
        files.append(candidate)

    for pattern in PYTHON_PATTERNS:
        files.extend(path for path in PROJECT_ROOT.glob(pattern) if path.is_file())

    html = (PROJECT_ROOT / "web_ui/index.html").read_text(encoding="utf-8")
    assets = set(ASSET_REFERENCE.findall(html))
    if not any(asset.endswith(".js") for asset in assets):
        raise ValueError("web_ui/index.html does not reference a JavaScript bundle")
    for asset in sorted(assets):
        path = PROJECT_ROOT / "web_ui" / asset
        if not path.is_file():
            raise FileNotFoundError(f"Referenced UI asset not found: web_ui/{asset}")
        files.append(path)

    # Preserve order while removing duplicates.
    unique_files: list[Path] = []
    seen: set[Path] = set()
    for path in files:
        relative = path.relative_to(PROJECT_ROOT)
        if relative not in seen:
            unique_files.append(path)
            seen.add(relative)
    return unique_files


def build_manifest(version: str, archive_name: str, files: list[Path]) -> dict:
    return {
        "app_name": APP_NAME,
        "version": version,
        "archive_name": archive_name,
        "entrypoint": "Run LKS Automation.bat",
        "launch_script": "modern_shell.py",
        "updater_script": "updater.py",
        "included_files": [str(path.relative_to(PROJECT_ROOT)).replace("\\", "/") for path in files],
    }


def build_zip(version: str) -> Path:
    DIST_DIR.mkdir(parents=True, exist_ok=True)
    archive_name = f"{APP_NAME}-v{version}.zip"
    archive_path = DIST_DIR / archive_name

    files = iter_release_files()
    manifest = build_manifest(version, archive_name, files)

    with zipfile.ZipFile(archive_path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for path in files:
            archive.write(path, arcname=path.relative_to(PROJECT_ROOT))
        archive.writestr(MANIFEST_NAME, json.dumps(manifest, indent=2))

    manifest_path = DIST_DIR / MANIFEST_NAME
    manifest_path.write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")
    return archive_path


def main() -> int:
    parser = argparse.ArgumentParser(description="Build the release ZIP consumed by the updater.")
    parser.add_argument("--version", default="", help="Override VERSION file value for the release artifact name.")
    args = parser.parse_args()

    version = args.version.strip() or get_version()
    archive_path = build_zip(version)
    print(f"Built release artifact: {archive_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
