import json
from pathlib import Path
import subprocess
import sys
import unittest
from unittest.mock import Mock, patch

from PySide6.QtCore import QObject
from modern_shell import Bridge, VERSION
import updater


class StartupTests(unittest.TestCase):
    def setUp(self):
        self.parent = QObject()
        self.parent.close = Mock()
        self.bridge = Bridge(self.parent)
        self.bridge._emit = Mock()

    def test_fresh_shell_import_does_not_load_processing_libraries(self):
        code = "import modern_shell,sys,json; print(json.dumps([m for m in ('pandas','numpy','openpyxl','xlwings','pypdf','tkinter','main') if m in sys.modules]))"
        output = subprocess.check_output([sys.executable, '-c', code],
            cwd=Path(__file__).resolve().parents[1], text=True, timeout=60)
        self.assertEqual(json.loads(output), [])

    def test_ready_schedules_startup_work_only_once(self):
        with patch('modern_shell.QTimer.singleShot') as timer:
            self.bridge.uiReady()
            self.bridge.uiReady()
        self.assertEqual(timer.call_count, 2)

    def test_silent_check_has_no_offline_or_up_to_date_popups(self):
        self.bridge.update_silent = True
        for result in ({'error': 'offline'}, {'release': None}, {'release': {'version': VERSION}}):
            self.bridge._handle_update_check(result)
        self.bridge._emit.assert_not_called()

    def test_silent_available_update_does_not_install_or_close(self):
        self.bridge.update_silent = True
        with patch('modern_shell.subprocess.Popen') as spawn:
            self.bridge._handle_update_check({'release': {'version': '999.0.0'}})
        spawn.assert_not_called()
        self.parent.close.assert_not_called()
        self.assertIn('available', self.bridge._emit.call_args.args[0]['message'])

    def test_busy_job_defers_update(self):
        self.bridge.lks_thread = Mock()
        with patch('modern_shell.subprocess.Popen') as spawn:
            self.bridge._handle_update_check({'release': {'version': '999.0.0'}})
        spawn.assert_not_called()
        self.parent.close.assert_not_called()

    def test_sync_starting_during_confirmation_defers_update(self):
        def confirm(*args):
            self.bridge.sync_busy = True
            return updater_yes()
        with patch('modern_shell.QMessageBox.question', side_effect=confirm), patch('modern_shell.subprocess.Popen') as spawn:
            self.bridge._handle_update_check({'release': {'version': '999.0.0'}})
        spawn.assert_not_called()
        self.parent.close.assert_not_called()

    def test_update_network_check_runs_on_a_daemon_not_the_ui_thread(self):
        with patch('modern_shell.threading.Thread') as thread, patch('modern_shell.get_latest_release') as fetch:
            self.bridge._begin_update_check(silent=True)
            fetch.assert_not_called()
            self.assertTrue(thread.call_args.kwargs['daemon'])
            self.bridge._begin_update_check(silent=False)
            thread.assert_called_once()
            self.assertFalse(self.bridge.update_silent)

    def test_failed_updater_spawn_keeps_the_app_open(self):
        with patch('modern_shell.QMessageBox.question', return_value=updater_yes()), patch('modern_shell.subprocess.Popen', side_effect=OSError('Unavailable')):
            self.bridge._handle_update_check({'release': {'version': '999.0.0'}})
        self.parent.close.assert_not_called()
        self.assertEqual(self.bridge._emit.call_args.args[0]['level'], 'error')

    def test_confirmed_update_waits_for_parent_and_relaunches(self):
        with patch('modern_shell.QMessageBox.question', return_value=updater_yes()) as prompt, patch('modern_shell.subprocess.Popen') as spawn:
            self.bridge._handle_update_check({'release': {'version': '999.0.0'}})
        prompt.assert_called_once()
        args = spawn.call_args.args[0]
        self.assertIn('--wait-pid', args)
        self.assertEqual(args[-2:], ['--launch', 'modern_shell.py'])
        self.parent.close.assert_called_once()

    @unittest.skipUnless(sys.platform == 'win32', 'Windows updater')
    def test_updater_waits_for_an_actual_child_process_to_exit(self):
        child = subprocess.Popen([sys.executable, '-c', 'import time; time.sleep(0.5)'])
        try:
            updater.wait_for_parent(child.pid, 5000)
            self.assertIsNotNone(child.poll())
        finally:
            child.wait(timeout=5)

    @unittest.skipUnless(sys.platform == 'win32', 'Windows updater')
    def test_wait_timeout_refuses_to_proceed(self):
        import os
        with self.assertRaisesRegex(RuntimeError, 'No update was installed'):
            updater.wait_for_parent(os.getpid(), 1)


def updater_yes():
    from PySide6.QtWidgets import QMessageBox
    return QMessageBox.Yes
