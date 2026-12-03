import unittest
import tempfile
import zipfile
from pathlib import Path
from unittest.mock import patch

from scripts import build_release


class ReleaseFilesTests(unittest.TestCase):
    def test_enforced_release_requires_a_pinned_key(self):
        with patch.object(build_release.runpy, "run_path", return_value={"ENFORCE_OFFLINE_PERMIT": True, "TRUSTED_PUBLIC_KEYS": {}}):
            with self.assertRaises(ValueError):
                build_release.iter_release_files()

    def test_release_uses_only_approved_docs_and_referenced_ui_assets(self):
        names = {
            path.relative_to(build_release.PROJECT_ROOT).as_posix()
            for path in build_release.iter_release_files()
        }
        allowed_docs = {
            name for name in build_release.INCLUDE_FILES if name.startswith("docs/")
        }
        self.assertEqual({name for name in names if name.startswith("docs/")}, allowed_docs)
        self.assertNotIn("docs/Auto-Payslip/LKS Sample.xlsm", names)
        self.assertNotIn("docs/SYSTEM_REFERENCE.md", names)
        self.assertNotIn("Run Payslip Generator.bat", names)
        self.assertIn("core/services/usage_outbox.py", names)
        self.assertNotIn("vendor_profile.json", names)
        self.assertNotIn("history.sqlite3", names)
        for name in ("sync_agent.py", "core/services/usage_sync.py", "core/services/sync_storage.py",
                     "core/services/sync_scheduler.py", "core/services/sync_transport.py"):
            self.assertIn(name, names)
        self.assertFalse(any(name.endswith((".dpapi", ".sqlite3")) for name in names))
        self.assertNotIn("usage_sync.json", names)
        self.assertNotIn("usage_sync_task.json", names)
        self.assertIn("web_ui/autolks-logo.svg", names)

        html = (build_release.PROJECT_ROOT / "web_ui/index.html").read_text(encoding="utf-8")
        expected_assets = {
            f"web_ui/{asset}" for asset in build_release.ASSET_REFERENCE.findall(html)
        }
        self.assertEqual({name for name in names if name.startswith("web_ui/assets/")}, expected_assets)
        self.assertTrue(all(name.endswith(".py") for name in names if name.startswith(("core/", "ui/"))))

    def test_zip_build_contains_sync_agent_and_no_local_state(self):
        with tempfile.TemporaryDirectory() as directory, patch.object(build_release, "DIST_DIR", Path(directory)):
            archive_path = build_release.build_zip("0.0.0-test")
            with zipfile.ZipFile(archive_path) as archive:
                self.assertIsNone(archive.testzip())
                self.assertIn("sync_agent.py", archive.namelist())
                self.assertIn("release_manifest.json", archive.namelist())
                self.assertIn("web_ui/autolks-logo.svg", archive.namelist())
                self.assertFalse(any(name.endswith((".dpapi", ".sqlite3")) for name in archive.namelist()))


if __name__ == "__main__":
    unittest.main()
