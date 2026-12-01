"""Explicit opt-in, least-privilege scheduled sync for the current Windows user."""

from __future__ import annotations

import base64
import os
import subprocess
from pathlib import Path
from uuid import UUID

from core.services.sync_storage import SyncPaths, SyncError, read_json, write_json, sync_lock
from core.services.vendor_profile import load_profile

APP_ROOT = Path(__file__).resolve().parents[2]


def task_name(profile):
    return "AutoLKS Usage Sync " + str(UUID(profile["device_id"]))


def ps_quote(value):
    return "'" + str(value).replace("'", "''") + "'"


def task_script(profile, root: Path, *, enable: bool):
    name = task_name(profile)
    description = "AutoLKS observation-only usage sync; device " + str(UUID(profile["device_id"]))
    command = root / ".venv" / "Scripts" / "pythonw.exe"
    agent = root / "sync_agent.py"
    script = f"""
$ErrorActionPreference = 'Stop'
$identity = [Security.Principal.WindowsIdentity]::GetCurrent()
$name = {ps_quote(name)}
$description = {ps_quote(description)}
$existing = Get-ScheduledTask -TaskName $name -TaskPath '\\' -ErrorAction SilentlyContinue
if ($existing) {{
    if ($existing.Description -ne $description -or
        ($existing.Principal.UserId -ne $identity.Name -and $existing.Principal.UserId -ne $identity.User.Value)) {{
        throw 'Task ownership does not match this Windows user.'
    }}
}}
"""
    if enable:
        script += f"""
$action = New-ScheduledTaskAction -Execute {ps_quote(command)} -Argument {ps_quote('-B "' + str(agent) + '" --scheduled')} -WorkingDirectory {ps_quote(root)}
$principal = New-ScheduledTaskPrincipal -UserId $identity.Name -LogonType Interactive -RunLevel Limited
$logon = New-ScheduledTaskTrigger -AtLogOn -User $identity.Name
$repeat = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 5)
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 4)
Register-ScheduledTask -TaskName $name -TaskPath '\\' -Action $action -Trigger @($logon, $repeat) -Principal $principal -Settings $settings -Description $description -Force | Out-Null
$check = Get-ScheduledTask -TaskName $name -TaskPath '\\'
if ($check.Actions.Execute -ne {ps_quote(command)}) {{ throw 'Task verification failed.' }}
"""
    else:
        script += "if ($existing) { Unregister-ScheduledTask -TaskName $name -TaskPath '\\' -Confirm:$false }\n"
    script += "Write-Output 'AUTOLKS_TASK_OK'\n"
    return script


def background_status(paths: SyncPaths | None = None, root: Path = APP_ROOT):
    paths = paths or SyncPaths()
    try:
        config = read_json(paths.task, {})
        if config.get("enabled") is not True:
            return {"enabled": False, "state": "disabled", "message": config.get("message", "Off. Sync runs only while the app is open.")}
        profile = load_profile(paths.profile)
        if not profile or config.get("device_id") != profile["device_id"] or Path(config.get("app_root", "")).resolve() != root.resolve():
            return {"enabled": False, "state": "repair_needed", "message": "App folder or identity changed. Repair the background task."}
        return {"enabled": True, "state": "registered", "message": "Task registered: every 5 minutes while this Windows user is signed in, including when the app is closed."}
    except (SyncError, ValueError, OSError):
        return {"enabled": False, "state": "repair_needed", "message": "Background task settings need repair."}


def configure_background(enable: bool, paths: SyncPaths | None = None, root: Path = APP_ROOT, runner=subprocess.run):
    from core.services.usage_sync import UsageSync, timestamp, utcnow

    paths = paths or SyncPaths()
    root = root.resolve()
    if type(enable) is not bool or os.name != "nt":
        raise SyncError("Background syncing requires Windows Task Scheduler.")
    with sync_lock(paths):
        client = UsageSync(paths)
        profile = client.profile()
        if enable:
            credential = client.credential(profile)
            if not credential or timestamp(credential["token_expires_at"]) <= utcnow():
                raise SyncError("Activate this laptop before enabling background sync.")
            if not (root / ".venv/Scripts/pythonw.exe").is_file() or not (root / "sync_agent.py").is_file():
                raise SyncError("The app's virtual environment or sync agent is missing. Launch the BAT file once, then retry.")
        else:
            # Disable the agent first, even if corporate policy prevents task removal.
            write_json(paths.task, {"enabled": False, "device_id": profile["device_id"], "app_root": str(root)})
        encoded = base64.b64encode(task_script(profile, root, enable=enable).encode("utf-16-le")).decode("ascii")
        powershell = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32/WindowsPowerShell/v1.0/powershell.exe"
        try:
            result = runner([str(powershell), "-NoLogo", "-NoProfile", "-NonInteractive", "-EncodedCommand", encoded],
                            capture_output=True, text=True, timeout=45, creationflags=subprocess.CREATE_NO_WINDOW)
            if result.returncode != 0 or "AUTOLKS_TASK_OK" not in result.stdout:
                raise SyncError("Windows could not update the background task. Corporate policy may block it; manual sync still works.")
        except (OSError, subprocess.TimeoutExpired):
            raise SyncError("Windows Task Scheduler could not be reached. Manual sync still works.") from None
        write_json(paths.task, {"enabled": enable, "device_id": profile["device_id"], "app_root": str(root), "task_name": task_name(profile)})
    return background_status(paths, root)
