import unittest

from scripts import build_release


class ReleaseFilesTests(unittest.TestCase):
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

        html = (build_release.PROJECT_ROOT / "web_ui/index.html").read_text(encoding="utf-8")
        expected_assets = {
            f"web_ui/{asset}" for asset in build_release.ASSET_REFERENCE.findall(html)
        }
        self.assertEqual({name for name in names if name.startswith("web_ui/assets/")}, expected_assets)
        self.assertTrue(all(name.endswith(".py") for name in names if name.startswith(("core/", "ui/"))))


if __name__ == "__main__":
    unittest.main()
