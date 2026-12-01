import base64
import os
import subprocess
import tempfile
import unittest
from datetime import datetime, timedelta, timezone
from pathlib import Path
from unittest.mock import Mock, patch

from core.services.sync_scheduler import background_status, configure_background, task_script
from core.services.sync_storage import SyncError, SyncPaths, read_json, write_json
from core.services.vendor_profile import create_profile


class SchedulerTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name) / "app with space's $ name"
        self.root.mkdir()
        (self.root / ".venv/Scripts").mkdir(parents=True)
        (self.root / ".venv/Scripts/pythonw.exe").touch()
        (self.root / "sync_agent.py").write_text("# test stub", encoding="utf-8")
        self.paths = SyncPaths(Path(self.temp.name) / "state")
        self.profile = create_profile("bs-global", "BS Global", {"lks": True, "merge": True, "pdf": True, "payslip": False}, self.paths.profile)
        self.runner = Mock(return_value=Mock(returncode=0, stdout="AUTOLKS_TASK_OK", stderr=""))

    def test_script_uses_current_user_interactive_limited_and_no_credentials(self):
        script = task_script(self.profile, self.root, enable=True)
        self.assertIn("-LogonType Interactive -RunLevel Limited", script)
        self.assertIn("-RepetitionInterval (New-TimeSpan -Minutes 5)", script)
        self.assertIn("-AtLogOn -User $identity.Name", script)
        self.assertIn("-MultipleInstances IgnoreNew", script)
        self.assertIn("-ExecutionTimeLimit (New-TimeSpan -Minutes 4)", script)
        self.assertIn("pythonw.exe", script)
        self.assertIn("space''s $ name", script)
        self.assertIn("$existing.Description -ne $description", script)
        self.assertNotIn("-Password", script)
        self.assertNotIn("Highest", script)
        self.assertNotIn("ExecutionPolicy", script)
        self.assertNotIn("device_token", script)

    @unittest.skipUnless(os.name == "nt", "PowerShell parser")
    def test_generated_scripts_parse_without_executing_any_commands(self):
        for enable in (False, True):
            script = task_script(self.profile, self.root, enable=enable)
            encoded = base64.b64encode(script.encode("utf-16-le")).decode("ascii")
            parser = f"""
$text = [Text.Encoding]::Unicode.GetString([Convert]::FromBase64String('{encoded}'))
$tokens = $null
$errors = $null
[void][Management.Automation.Language.Parser]::ParseInput($text, [ref]$tokens, [ref]$errors)
if ($errors.Count -gt 0) {{ exit 1 }}
"""
            command = base64.b64encode(parser.encode("utf-16-le")).decode("ascii")
            result = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand", command],
                                    capture_output=True, timeout=20, creationflags=subprocess.CREATE_NO_WINDOW)
            self.assertEqual(result.returncode, 0)

    @unittest.skipUnless(os.name == "nt", "Windows task registration wrapper")
    def test_enable_is_explicit_and_persists_only_after_verified_registration(self):
        self.assertFalse(background_status(self.paths, self.root)["enabled"])
        self.runner.assert_not_called()
        credential = {"token_expires_at": (datetime.now(timezone.utc) + timedelta(days=1)).isoformat()}
        with patch("core.services.usage_sync.UsageSync.credential", return_value=credential):
            result = configure_background(True, self.paths, self.root, self.runner)
        self.assertTrue(result["enabled"])
        args, kwargs = self.runner.call_args
        script = base64.b64decode(args[0][-1]).decode("utf-16-le")
        self.assertIn("Register-ScheduledTask", script)
        self.assertEqual(kwargs["creationflags"], 0x08000000)
        self.assertNotIn("token", self.paths.task.read_text())
        self.assertEqual(background_status(self.paths, self.root / "moved")["state"], "repair_needed")

    @unittest.skipUnless(os.name == "nt", "Windows task registration wrapper")
    def test_registration_denied_is_not_reported_as_enabled(self):
        self.runner.return_value.returncode = 1
        credential = {"token_expires_at": (datetime.now(timezone.utc) + timedelta(days=1)).isoformat()}
        with patch("core.services.usage_sync.UsageSync.credential", return_value=credential), self.assertRaises(SyncError):
            configure_background(True, self.paths, self.root, self.runner)
        self.assertFalse(background_status(self.paths, self.root)["enabled"])

    @unittest.skipUnless(os.name == "nt", "Windows task registration wrapper")
    def test_disabling_stops_agent_even_if_windows_refuses_task_removal(self):
        write_json(self.paths.task, {"enabled": True, "device_id": self.profile["device_id"], "app_root": str(self.root)})
        self.runner.return_value.returncode = 1
        with self.assertRaises(SyncError):
            configure_background(False, self.paths, self.root, self.runner)
        self.assertIs(read_json(self.paths.task)["enabled"], False)
        self.assertFalse(background_status(self.paths, self.root)["enabled"])

    def test_scheduled_agent_does_not_sync_when_disabled(self):
        import sync_agent
        with patch("sync_agent.background_status", return_value={"enabled": False}), patch("sync_agent.UsageSync") as client:
            self.assertEqual(sync_agent.main(["--scheduled"]), 0)
            client.assert_not_called()
