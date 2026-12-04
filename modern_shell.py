from __future__ import annotations

import json
import re
import subprocess
import sys
import threading
from datetime import date
from pathlib import Path
from uuid import uuid4

from config import DEFAULT_TEMPLATE_PATH
from core.services.history_service import list_history
from core.services.vendor_profile import create_profile, load_profile, require_feature, record_vendor_run as record_run
from core.services.usage_sync import UsageSync
from core.services.offline_permit import OfflinePermit
from core.services.sync_storage import SyncError, SyncPaths
from core.services.sync_scheduler import background_status, configure_background
from core.services.payslip_paths import (
    DEFAULT_CALC_PATH,
    DEFAULT_LKS_SAMPLE_PATH,
    DEFAULT_MASTER_PATH,
    DEFAULT_OUTPUT_DIR,
)
from ui_theme import apply_app_palette, apply_light_title_bar
from updater import APP_DIR, get_latest_release, should_update

try:
    from PySide6.QtCore import QObject, QThread, QTimer, QUrl, Signal, Slot
    from PySide6.QtGui import QAction, QDesktopServices
    from PySide6.QtWebChannel import QWebChannel
    from PySide6.QtWebEngineCore import QWebEngineSettings
    from PySide6.QtWebEngineWidgets import QWebEngineView
    from PySide6.QtWidgets import QApplication, QFileDialog, QMainWindow, QMessageBox
except ImportError as exc:
    raise SystemExit(
        "PySide6 with Qt WebEngine is required to run the modern desktop prototype."
    ) from exc


VERSION_FILE = APP_DIR / "VERSION"
VERSION = VERSION_FILE.read_text(encoding="utf-8").strip() if VERSION_FILE.exists() else "0.0.0"
WEB_UI_DIR = APP_DIR / "web_ui"
INDEX_FILE = WEB_UI_DIR / "index.html"
ANSI_PATTERN = re.compile(r"\x1b\[[0-9;]*m")


def run_process(*args, **kwargs):
    # Called on the LKS worker, not on the window's startup/input thread.
    from main import run_process as process
    return process(*args, **kwargs)


class WebLksWorker(QObject):
    log_message = Signal(str)
    status_changed = Signal(str)
    finished = Signal(dict)
    failed = Signal(str)
    append_confirmation_requested = Signal(int, int)

    def __init__(self, data_path: Path, template_path: Path):
        super().__init__()
        self.data_path = data_path
        self.template_path = template_path
        self._confirm_event = threading.Event()
        self._confirm_value = False

    def run(self) -> None:
        try:
            result = run_process(
                self.data_path,
                self.template_path,
                log_fn=self.log_message.emit,
                confirm_append_fn=self._confirm_append,
                status_fn=self.status_changed.emit,
                show_cli_summary=False,
            )
        except Exception as exc:
            self.failed.emit(str(exc))
            return
        if not result.get("aborted"):
            try:
                usage = record_run(
                    "lks", self.data_path.name, result["output_path"],
                    result.get("processed_so_ids", []), app_version=VERSION,
                    summary=result.get("summary"),
                    tras_by_date=result.get("tras_by_date"),
                )
                result["usage"] = usage
                self.log_message.emit(
                    f"New unique SOs: {usage['billable_sos']}; repeated SOs: {usage['repeated_sos']}"
                )
            except Exception as exc:
                self.log_message.emit(f"History could not be saved: {exc}")
                result["history_error"] = str(exc)
        self.finished.emit(result)

    def _confirm_append(self, existing_count: int, new_count: int) -> bool:
        self._confirm_event.clear()
        self.append_confirmation_requested.emit(existing_count, new_count)
        self._confirm_event.wait()
        return self._confirm_value

    def set_append_confirmation(self, answer: bool) -> None:
        self._confirm_value = answer
        self._confirm_event.set()


class WebPayslipWorker(QObject):
    log_message = Signal(str)
    finished = Signal(object)
    failed = Signal(str)

    def __init__(
        self,
        calc_path: Path,
        master_path: Path,
        output_dir: Path,
        salary_month: str,
        payment_date: date,
        lks_paths: list[Path],
    ):
        super().__init__()
        self.calc_path = calc_path
        self.master_path = master_path
        self.output_dir = output_dir
        self.salary_month = salary_month
        self.payment_date = payment_date
        self.lks_paths = lks_paths

    def run(self) -> None:
        try:
            from core.services.payslip_service import generate_payslips, format_claim_summary_lines

            if self.lks_paths:
                self.log_message.emit("Loading LKS CLAIM workbooks...")
                self.log_message.emit("Building calculation workbook from CLAIM rows...")
            else:
                self.log_message.emit("Loading calculation workbook...")
            self.log_message.emit("Loading worker master file...")
            result = generate_payslips(
                calc_path=self.calc_path,
                master_path=self.master_path,
                output_dir=self.output_dir,
                salary_month=self.salary_month,
                payment_date=self.payment_date,
                lks_paths=self.lks_paths,
            )
            if result.claim_summary is not None:
                for line in format_claim_summary_lines(result.claim_summary):
                    self.log_message.emit(line)
            self.log_message.emit(f"Generated Excel payslips: {result.generated_xlsx_count}")
            self.log_message.emit(f"Generated PDF payslips: {result.generated_pdf_count}")
            self.log_message.emit(f"Output folder: {result.output_dir}")
        except Exception as exc:
            self.failed.emit(str(exc))
            return
        try:
            record_run(
                "payslip", ", ".join(path.name for path in self.lks_paths) or self.calc_path.name,
                str(result.output_dir), app_version=VERSION,
                summary={"Excel payslips": result.generated_xlsx_count,
                         "PDF payslips": result.generated_pdf_count,
                         "CLAIM SOs": result.claim_summary.counted_rows if result.claim_summary else 0,
                         "Warnings": len(result.warnings), "PDF failures": len(result.pdf_failures)},
            )
        except Exception as exc:
            self.log_message.emit(f"History could not be saved: {exc}")
        self.finished.emit(result)


class WebMergeWorker(QObject):
    finished = Signal(dict)
    failed = Signal(str)
    progress = Signal(str)

    def __init__(self, previous: Path, new: Path, output_dir: Path):
        super().__init__()
        self.previous = previous
        self.new = new
        self.output_dir = output_dir

    def run(self) -> None:
        import pythoncom

        pythoncom.CoInitialize()
        try:
            from core.services.lks_merge_service import merge_lks

            result = merge_lks(self.previous, self.new, self.output_dir, log=self.progress.emit)
        except Exception as exc:
            self.failed.emit(str(exc))
            return
        finally:
            pythoncom.CoUninitialize()
        try:
            record_run(
                "merge", f"{self.previous.name}, {self.new.name}",
                str(self.output_dir), app_version=VERSION,
                summary={"Unique SOs": result["unique_sos"],
                         "Duplicates skipped": result["duplicates_skipped"],
                         "TRAS combined": result["tras_count"],
                         "Files created": len(result["paths"]),
                         "Source backups": len(result["backup_paths"])},
            )
        except Exception as exc:
            self.progress.emit(f"History could not be saved: {exc}")
        self.finished.emit(result)


class WebPdfWorker(QObject):
    finished = Signal(dict)
    failed = Signal(str)
    progress = Signal(str)

    def __init__(self, source: Path):
        super().__init__()
        self.source = source

    def run(self) -> None:
        import pythoncom

        pythoncom.CoInitialize()
        try:
            from core.services.pdf_export_service import export_lks_pdfs

            result = export_lks_pdfs(self.source, log=self.progress.emit)
        except Exception as exc:
            self.failed.emit(str(exc))
            return
        finally:
            pythoncom.CoUninitialize()
        try:
            record_run("pdf", self.source.name, result["output_dir"], app_version=VERSION,
                summary={"Summary dates": result["summary_dates"], "CLAIM SOs": result["claim_sos"],
                         "ATTACHMENT SOs": result["attachment_sos"],
                         "ATTACHMENT PDFs": len(result["attachment_paths"])})
        except Exception as exc:
            self.progress.emit(f"History could not be saved: {exc}")
        self.finished.emit(result)


class Bridge(QObject):
    eventEmitted = Signal(str)
    queuedEvent = Signal(str)
    updateResult = Signal(dict)

    def __init__(self, window: "ModernShellWindow"):
        super().__init__(window)
        self.window = window
        self.lks_thread: QThread | None = None
        self.lks_worker: WebLksWorker | None = None
        self.payslip_thread: QThread | None = None
        self.payslip_worker: WebPayslipWorker | None = None
        self.merge_thread: QThread | None = None
        self.merge_worker: WebMergeWorker | None = None
        self.pdf_thread: QThread | None = None
        self.pdf_worker: WebPdfWorker | None = None
        self.update_thread: threading.Thread | None = None
        self.update_silent = False
        self.startup_ready = False
        self.sync_busy = False
        self.sync_enabled = False
        self._snapshot_lock = threading.Lock()
        self._snapshot_busy = False
        self._snapshot_request = None
        self.queuedEvent.connect(self._dispatch_event)
        self.updateResult.connect(self._handle_update_check)

    def _emit(self, payload: dict) -> None:
        self.queuedEvent.emit(json.dumps({**payload, "eventId": uuid4().hex}))

    @Slot(str)
    def _dispatch_event(self, payload_json: str) -> None:
        self.eventEmitted.emit(payload_json)
        # Keep the WebEngine fallback: channel signals can stall on some installs.
        # Both deliveries carry the same ID so React handles the event only once.
        self.window.view.page().runJavaScript(
            "if (window.__tnbDispatchEvent) { "
            f"window.__tnbDispatchEvent({json.dumps(payload_json)});"
            " }"
        )
        if self.sync_enabled and json.loads(payload_json).get("type") == "runCompleted":
            self.syncSilently()

    @staticmethod
    def _clean_log_message(message: str) -> str:
        return ANSI_PATTERN.sub("", message).rstrip()

    @staticmethod
    def _friendly_lks_error(raw_message: str) -> str:
        text = raw_message.strip()
        lowered = text.lower()
        if "missing '3ms so no.'" in lowered:
            return "The required column '3MS SO No.' was not found in the input file."
        if "template file not found" in lowered:
            return "The template file could not be found."
        if "permission" in lowered:
            return "The app could not access one of the files. Close Excel or any open workbook and try again."
        if "excel" in lowered and "could not auto-refresh" in lowered:
            return "The file was saved, but Excel could not refresh it automatically."
        return text

    @Slot(result=str)
    def getInitialState(self) -> str:
        profile = None
        profile_error = ""
        try:
            profile = load_profile()
        except ValueError as exc:
            profile_error = str(exc)
        return json.dumps(
            {
                "profile": profile,
                "profileError": profile_error,
                "version": VERSION,
                "supportEmail": "syahmi@nuaim.my",
                "supportPhone": "+60 18 2605 390",
                "defaults": {
                    "lksTemplate": str(Path(DEFAULT_TEMPLATE_PATH).resolve()),
                    "calcPath": str(DEFAULT_CALC_PATH) if DEFAULT_CALC_PATH.exists() else "",
                    "masterPath": str(DEFAULT_MASTER_PATH) if DEFAULT_MASTER_PATH.exists() else "",
                    "outputDir": str(DEFAULT_OUTPUT_DIR),
                    "mergeOutputDir": str(APP_DIR / "results" / "merged"),
                    "lksSampleDir": str(DEFAULT_LKS_SAMPLE_PATH.parent),
                },
            }
        )

    @Slot(str, result=str)
    def setupVendor(self, payload_json: str) -> str:
        try:
            payload = json.loads(payload_json)
            profile = create_profile(payload.get("vendorId", ""), payload.get("vendorName", ""), payload.get("features"))
            return json.dumps({"profile": profile})
        except Exception as exc:
            return json.dumps({"error": str(exc)})

    @Slot(bool, str, result=str)
    def getHistory(self, legacy: bool = False, month: str = "") -> str:
        try:
            profile = load_profile()
            if profile is None:
                raise ValueError("Complete vendor setup first.")
            kwargs = {"vendor_id": "unassigned" if legacy else profile["vendor_id"]}
            if month:
                kwargs["month"] = month
            return json.dumps(list_history(**kwargs))
        except Exception as exc:
            return json.dumps({"error": str(exc), "runs": [], "total_runs": 0, "unique_sos": 0})

    @Slot(result=str)
    def getSyncStatus(self) -> str:
        access = None
        try:
            profile = load_profile()
            if profile:
                access = OfflinePermit().status(profile)
        except ValueError:
            pass
        return json.dumps({"connection": UsageSync().public_status(), "background": background_status(),
                           "busy": self.sync_busy, "access": access})

    @Slot(str, bool, bool, str)
    def requestSnapshot(self, request_id: str, include_history: bool, legacy: bool, month: str):
        # SQLite and protected-permit I/O must not block painting or window input.
        # Coalesce requests to the newest view rather than spawning a thread per click.
        with self._snapshot_lock:
            self._snapshot_request = (request_id, include_history, legacy, month)
            if self._snapshot_busy:
                return
            self._snapshot_busy = True

        def read_snapshots():
            while True:
                with self._snapshot_lock:
                    request = self._snapshot_request
                    self._snapshot_request = None
                    if request is None:
                        self._snapshot_busy = False
                        return
                request_id, include_history, legacy, month = request
                try:
                    self._emit({
                        "type": "snapshotLoaded", "requestId": request_id,
                        "status": json.loads(self.getSyncStatus()),
                        "history": json.loads(self.getHistory(legacy, month)) if include_history else None,
                    })
                except RuntimeError:
                    # The window can close while this daemon finishes reading.
                    with self._snapshot_lock:
                        self._snapshot_busy = False
                    return
                except Exception:
                    self._emit({"type": "snapshotFailed", "requestId": request_id})

        threading.Thread(target=read_snapshots, name="autolks-ui-snapshot", daemon=True).start()

    def _start_sync_action(self, action: str, payload=None, *, notify=True):
        if self.sync_busy:
            if notify:
                self._emit({"type": "toast", "level": "info", "message": "A connection task is already running."})
            return
        self.sync_busy = True

        def perform():
            error = ""
            try:
                self._emit({"type": "syncChanged", "status": json.loads(self.getSyncStatus())})
                client = UsageSync()
                if action == "activate":
                    client.activate(payload.get("code"), payload.get("label"))
                    client.run_once()
                elif action == "background":
                    configure_background(payload)
                else:
                    client.run_once()
            except SyncError as exc:
                error = str(exc)
            except Exception:
                error = "The connection task could not finish. Local history is preserved. Contact support if this repeats."
            finally:
                self.sync_busy = False
                try:
                    self._emit({"type": "syncChanged", "status": json.loads(self.getSyncStatus()),
                                "error": error, "notify": notify, "action": action})
                except RuntimeError:
                    # Closing the UI may destroy its QObject; scheduled retries are independent.
                    pass

        # A daemon worker cannot prevent closing the app. A lost receipt is safe to retry.
        threading.Thread(target=perform, name="autolks-usage-sync", daemon=True).start()

    @Slot(str)
    def activateDevice(self, payload_json: str):
        try:
            payload = json.loads(payload_json)
            if not isinstance(payload, dict) or set(payload) != {"code", "label"}:
                raise ValueError("Invalid activation input")
        except (ValueError, TypeError):
            self._emit({"type": "toast", "level": "error", "message": "Enter an activation code and laptop label."})
            return
        self._start_sync_action("activate", payload)

    @Slot()
    def syncUsageNow(self):
        self._start_sync_action("sync")

    @Slot(bool)
    def setBackgroundSync(self, enabled: bool):
        self._start_sync_action("background", enabled)

    @Slot()
    def copyDeviceId(self):
        try:
            profile = load_profile()
            if profile:
                QApplication.clipboard().setText(profile["device_id"])
                self._emit({"type": "toast", "level": "success", "message": "Device ID copied."})
        except Exception:
            self._emit({"type": "toast", "level": "error", "message": "Could not copy the device ID."})

    @Slot()
    def syncSilently(self):
        if self.sync_enabled and not self.sync_busy and SyncPaths().credential.exists():
            self._start_sync_action("sync", notify=False)

    def _allow_feature(self, feature: str) -> bool:
        try:
            require_feature(feature)
            return True
        except ValueError as exc:
            self._emit({"type": "runFailed", "module": feature, "message": str(exc)})
            return False

    @Slot(str, result=str)
    def pickFile(self, kind: str) -> str:
        if kind == "pdfInput":
            path, _ = QFileDialog.getOpenFileName(
                self.window, "Select completed LKS workbook", str(Path.home()), "LKS workbooks (*.xlsm)"
            )
            return path
        if kind in ("mergePrevious", "mergeNew"):
            path, _ = QFileDialog.getOpenFileName(
                self.window,
                "Select previous balance LKS" if kind == "mergePrevious" else "Select new LKS",
                str(Path.home()),
                "LKS workbooks (*.xlsm)",
            )
            return path
        if kind == "lksInput":
            path, _ = QFileDialog.getOpenFileName(
                self.window,
                "Select Input Excel File",
                str(Path.home()),
                "Excel files (*.xls *.xlsx);;All files (*.*)",
            )
            return path
        if kind == "calc":
            path, _ = QFileDialog.getOpenFileName(
                self.window,
                "Select Calculation Workbook",
                str(DEFAULT_CALC_PATH.parent),
                "Excel files (*.xlsx *.xlsm);;All files (*.*)",
            )
            return path
        if kind == "master":
            path, _ = QFileDialog.getOpenFileName(
                self.window,
                "Select Worker Master Workbook",
                str(DEFAULT_MASTER_PATH.parent),
                "Excel files (*.xlsx *.xlsm);;All files (*.*)",
            )
            return path
        return ""

    @Slot(result=str)
    def pickLksFiles(self) -> str:
        paths, _ = QFileDialog.getOpenFileNames(
            self.window,
            "Select LKS Files",
            str(DEFAULT_LKS_SAMPLE_PATH.parent),
            "Excel files (*.xlsx *.xlsm);;All files (*.*)",
        )
        return json.dumps(paths)

    @Slot(result=str)
    def pickDirectory(self) -> str:
        folder = QFileDialog.getExistingDirectory(
            self.window,
            "Select Output Folder",
            str(DEFAULT_OUTPUT_DIR),
        )
        return folder

    @Slot(result=str)
    def pickMergeDirectory(self) -> str:
        return QFileDialog.getExistingDirectory(
            self.window,
            "Select Merge Output Folder",
            str(APP_DIR),
        )

    @Slot(str)
    def checkUpdates(self, _module: str = "") -> None:
        self._begin_update_check(silent=False)

    @Slot()
    def uiReady(self) -> None:
        if self.startup_ready:
            return
        self.startup_ready = True
        # Start network work only after React has mounted and painted its shell.
        QTimer.singleShot(1500, self, lambda: self._begin_update_check(silent=True))
        QTimer.singleShot(2500, self, self.syncSilently)

    def _begin_update_check(self, *, silent: bool) -> None:
        if self.update_thread is not None:
            if not silent:
                self.update_silent = False
            return
        self.update_silent = silent

        def check():
            try:
                result = {"release": get_latest_release()}
            except Exception as exc:
                result = {"error": str(exc)}
            try:
                self.updateResult.emit(result)
            except RuntimeError:
                pass  # The user closed the window while the network was slow.

        # Read-only network work must not delay shutdown or destroy a running QThread.
        self.update_thread = threading.Thread(target=check, name="autolks-update-check", daemon=True)
        self.update_thread.start()

    def _work_is_active(self):
        return self.sync_busy or any(worker is not None for worker in
            (self.lks_thread, self.payslip_thread, self.merge_thread, self.pdf_thread))

    @Slot(dict)
    def _handle_update_check(self, result: dict) -> None:
        self.update_thread = None
        if result.get("error"):
            if not self.update_silent:
                self._emit({"type": "toast", "level": "error", "message": f"Could not check for updates: {result['error']}"})
            return
        release = result.get("release")
        if not release or not release.get("version"):
            if not self.update_silent:
                self._emit({"type": "toast", "level": "info", "message": "No release is available yet."})
            return
        if not should_update(VERSION, release["version"]):
            if not self.update_silent:
                self._emit({"type": "toast", "level": "success", "message": f"You are up to date (v{VERSION})."})
            return
        if self.update_silent:
            self._emit({"type": "toast", "level": "info", "message":
                f"Update {release['version']} is available. Open Information > Check Updates to install."})
            return
        if self._work_is_active():
            self._emit({"type": "toast", "level": "info", "message":
                "An update is available. Finish the current task or sync, then check again."})
            return
        if QMessageBox.question(self.window, "Update available",
                f"Version {release['version']} is available. Close the app and open the updater? "
                "The app will reopen afterwards.") != QMessageBox.Yes:
            return
        if self._work_is_active():
            self._emit({"type": "toast", "level": "info", "message":
                "A task or sync started while confirming. Finish it, then check updates again."})
            return
        try:
            import os

            # No files or dependencies may change underneath the running process.
            subprocess.Popen([sys.executable, str(APP_DIR / "updater.py"),
                "--wait-pid", str(os.getpid()), "--launch", "modern_shell.py"], cwd=str(APP_DIR))
            self.window.close()
        except Exception as exc:
            self._emit({"type": "toast", "level": "error", "message": str(exc)})

    @Slot(str)
    def openPath(self, target: str) -> None:
        if not target or not Path(target).exists():
            self._emit({"type": "toast", "level": "error", "message": "This file or folder is no longer at its saved location. It may have been moved or deleted. Find it in File Explorer, or generate a new result."})
            return
        if not QDesktopServices.openUrl(QUrl.fromLocalFile(target)):
            self._emit({"type": "toast", "level": "error", "message": f"Windows could not open this file or folder. Try opening it in File Explorer and check that the required app is installed: {target}"})

    @Slot(bool)
    def respondAppendConfirmation(self, answer: bool) -> None:
        if self.lks_worker is not None:
            self.lks_worker.set_append_confirmation(answer)

    @Slot(str)
    def startLks(self, payload_json: str) -> None:
        if not self._allow_feature("lks"):
            return
        if self.lks_thread is not None:
            self._emit({"type": "toast", "level": "error", "message": "LKS processing is already running."})
            return

        payload = json.loads(payload_json)
        input_path = Path(payload.get("inputPath", "")).expanduser()
        template_path = Path(payload.get("templatePath") or DEFAULT_TEMPLATE_PATH).resolve()

        if not input_path.exists():
            self._emit({"type": "runFailed", "module": "lks", "message": "Select a valid input workbook."})
            return
        if not template_path.exists():
            self._emit({"type": "runFailed", "module": "lks", "message": "The LKS template file could not be found."})
            return

        self.lks_thread = QThread(self.window)
        self.lks_worker = WebLksWorker(input_path.resolve(), template_path)
        self.lks_worker.moveToThread(self.lks_thread)
        self.lks_thread.started.connect(self.lks_worker.run)
        self.lks_worker.log_message.connect(
            lambda message: self._emit(
                {"type": "log", "module": "lks", "message": self._clean_log_message(message)}
            )
        )
        self.lks_worker.status_changed.connect(
            lambda status: self._emit({"type": "status", "module": "lks", "value": status})
        )
        self.lks_worker.append_confirmation_requested.connect(
            lambda existing_count, new_count: self._emit(
                {
                    "type": "appendConfirmation",
                    "module": "lks",
                    "existingCount": existing_count,
                    "newCount": new_count,
                }
            )
        )
        self.lks_worker.finished.connect(self._handle_lks_finished)
        self.lks_worker.failed.connect(self._handle_lks_failed)
        self.lks_worker.finished.connect(self.lks_thread.quit)
        self.lks_worker.failed.connect(self.lks_thread.quit)
        self.lks_thread.finished.connect(self.lks_worker.deleteLater)
        self.lks_thread.finished.connect(self.lks_thread.deleteLater)
        self._emit({"type": "runStarted", "module": "lks"})
        self.lks_thread.start()

    @Slot(object)
    def _handle_lks_finished(self, result: dict) -> None:
        self.lks_worker = None
        self.lks_thread = None
        self._emit(
            {
                "type": "runCompleted",
                "module": "lks",
                "result": {
                    "aborted": result.get("aborted", False),
                    "outputPath": result.get("output_path"),
                    "generatedInputPath": result.get("generated_input_path"),
                    "summary": result.get("summary", {}),
                    "trasByDate": result.get("tras_by_date", {}),
                    "usage": result.get("usage"),
                    "historyError": result.get("history_error"),
                },
            }
        )

    @Slot(str)
    def _handle_lks_failed(self, message: str) -> None:
        self.lks_worker = None
        self.lks_thread = None
        self._emit(
            {
                "type": "runFailed",
                "module": "lks",
                "message": self._friendly_lks_error(message),
            }
        )

    @Slot(str)
    def startPayslip(self, payload_json: str) -> None:
        if not self._allow_feature("payslip"):
            return
        if self.payslip_thread is not None:
            self._emit({"type": "toast", "level": "error", "message": "Payslip generation is already running."})
            return

        payload = json.loads(payload_json)
        calc_path = Path(payload.get("calcPath", "")).expanduser()
        master_path = Path(payload.get("masterPath", "")).expanduser()
        output_dir = Path(payload.get("outputDir", "")).expanduser() if payload.get("outputDir") else DEFAULT_OUTPUT_DIR
        salary_month = payload.get("salaryMonth", "").strip()
        payment_date = date.fromisoformat(payload.get("paymentDate"))
        lks_paths = [Path(value).expanduser() for value in payload.get("lksPaths", []) if value]

        if not calc_path.exists():
            self._emit({"type": "runFailed", "module": "payslip", "message": "Select a valid calculation workbook."})
            return
        if not master_path.exists():
            self._emit({"type": "runFailed", "module": "payslip", "message": "Select a valid worker master workbook."})
            return
        if not salary_month:
            self._emit({"type": "runFailed", "module": "payslip", "message": "Enter the salary month label."})
            return
        for path in lks_paths:
            if not path.exists():
                self._emit(
                    {
                        "type": "runFailed",
                        "module": "payslip",
                        "message": f"LKS file not found: {path}",
                    }
                )
                return

        self.payslip_thread = QThread(self.window)
        self.payslip_worker = WebPayslipWorker(
            calc_path=calc_path.resolve(),
            master_path=master_path.resolve(),
            output_dir=output_dir,
            salary_month=salary_month,
            payment_date=payment_date,
            lks_paths=[path.resolve() for path in lks_paths],
        )
        self.payslip_worker.moveToThread(self.payslip_thread)
        self.payslip_thread.started.connect(self.payslip_worker.run)
        self.payslip_worker.log_message.connect(
            lambda message: self._emit(
                {"type": "log", "module": "payslip", "message": self._clean_log_message(message)}
            )
        )
        self.payslip_worker.finished.connect(self._handle_payslip_finished)
        self.payslip_worker.failed.connect(self._handle_payslip_failed)
        self.payslip_worker.finished.connect(self.payslip_thread.quit)
        self.payslip_worker.failed.connect(self.payslip_thread.quit)
        self.payslip_thread.finished.connect(self.payslip_worker.deleteLater)
        self.payslip_thread.finished.connect(self.payslip_thread.deleteLater)
        self._emit({"type": "runStarted", "module": "payslip"})
        self.payslip_thread.start()

    @Slot(object)
    def _handle_payslip_finished(self, result) -> None:
        self.payslip_worker = None
        self.payslip_thread = None
        self._emit(
            {
                "type": "runCompleted",
                "module": "payslip",
                "result": {
                    "outputDir": str(result.output_dir),
                    "generatedXlsxCount": result.generated_xlsx_count,
                    "generatedPdfCount": result.generated_pdf_count,
                    "warnings": list(result.warnings),
                    "pdfFailures": list(result.pdf_failures),
                    "calculationWorkbookPath": (
                        str(result.calculation_workbook_path) if result.calculation_workbook_path else ""
                    ),
                    "claimSummary": (
                        {
                            "sourceFiles": result.claim_summary.source_files,
                            "totalRows": result.claim_summary.total_rows,
                            "countedRows": result.claim_summary.counted_rows,
                            "skippedRows": result.claim_summary.skipped_rows,
                            "fileSummaries": [
                                {
                                    "fileName": file_summary.file_name,
                                    "totalRows": file_summary.total_rows,
                                    "countedRows": file_summary.counted_rows,
                                    "skippedRows": file_summary.skipped_rows,
                                }
                                for file_summary in result.claim_summary.file_summaries
                            ],
                        }
                        if result.claim_summary
                        else None
                    ),
                },
            }
        )

    @Slot(str)
    def _handle_payslip_failed(self, message: str) -> None:
        self.payslip_worker = None
        self.payslip_thread = None
        self._emit({"type": "runFailed", "module": "payslip", "message": message})

    @Slot(str)
    def startMerge(self, payload_json: str) -> None:
        if not self._allow_feature("merge"):
            return
        if self.merge_thread is not None:
            self._emit({"type": "runFailed", "module": "merge", "message": "A merge is already running."})
            return
        payload = json.loads(payload_json)
        previous = Path(payload.get("previousPath", "")).expanduser()
        new = Path(payload.get("newPath", "")).expanduser()
        output_dir = Path(payload.get("outputDir", "")).expanduser()
        if not previous.is_file() or not new.is_file() or not payload.get("outputDir"):
            self._emit({"type": "runFailed", "module": "merge", "message": "Select both LKS files and an output folder."})
            return

        self.merge_thread = QThread(self.window)
        self.merge_worker = WebMergeWorker(previous.resolve(), new.resolve(), output_dir.resolve())
        self.merge_worker.moveToThread(self.merge_thread)
        self.merge_thread.started.connect(self.merge_worker.run)
        self.merge_worker.progress.connect(
            lambda message: self._emit({"type": "log", "module": "merge", "message": message})
        )
        self.merge_worker.finished.connect(self._handle_merge_finished)
        self.merge_worker.failed.connect(self._handle_merge_failed)
        self.merge_worker.finished.connect(self.merge_thread.quit)
        self.merge_worker.failed.connect(self.merge_thread.quit)
        self.merge_thread.finished.connect(self.merge_worker.deleteLater)
        self.merge_thread.finished.connect(self.merge_thread.deleteLater)
        self._emit({"type": "runStarted", "module": "merge"})
        self.merge_thread.start()

    @Slot(dict)
    def _handle_merge_finished(self, result: dict) -> None:
        self.merge_worker = None
        self.merge_thread = None
        self._emit({
            "type": "runCompleted",
            "module": "merge",
            "result": {
                "paths": [str(path) for path in result["paths"]],
                "backupPaths": [str(path) for path in result["backup_paths"]],
                "uniqueSos": result["unique_sos"],
                "duplicatesSkipped": result["duplicates_skipped"],
                "trasCount": result["tras_count"],
            },
        })

    @Slot(str)
    def _handle_merge_failed(self, message: str) -> None:
        self.merge_worker = None
        self.merge_thread = None
        self._emit({"type": "runFailed", "module": "merge", "message": message})

    @Slot(str)
    def startPdf(self, payload_json: str) -> None:
        if not self._allow_feature("pdf"):
            return
        if self.pdf_thread is not None:
            self._emit({"type": "runFailed", "module": "pdf", "message": "PDF conversion is already running."})
            return
        source = Path(json.loads(payload_json).get("inputPath", "")).expanduser()
        if not source.is_file() or source.suffix.lower() != ".xlsm":
            self._emit({"type": "runFailed", "module": "pdf", "message": "Select a completed LKS .xlsm workbook."})
            return

        self.pdf_thread = QThread(self.window)
        self.pdf_worker = WebPdfWorker(source.resolve())
        self.pdf_worker.moveToThread(self.pdf_thread)
        self.pdf_thread.started.connect(self.pdf_worker.run)
        self.pdf_worker.progress.connect(
            lambda message: self._emit({"type": "log", "module": "pdf", "message": message})
        )
        self.pdf_worker.finished.connect(self._handle_pdf_finished)
        self.pdf_worker.failed.connect(self._handle_pdf_failed)
        self.pdf_worker.finished.connect(self.pdf_thread.quit)
        self.pdf_worker.failed.connect(self.pdf_thread.quit)
        self.pdf_thread.finished.connect(self.pdf_worker.deleteLater)
        self.pdf_thread.finished.connect(self.pdf_thread.deleteLater)
        self._emit({"type": "runStarted", "module": "pdf"})
        self.pdf_thread.start()

    @Slot(dict)
    def _handle_pdf_finished(self, result: dict) -> None:
        self.pdf_worker = None
        self.pdf_thread = None
        self._emit({"type": "runCompleted", "module": "pdf", "result": result})

    @Slot(str)
    def _handle_pdf_failed(self, message: str) -> None:
        self.pdf_worker = None
        self.pdf_thread = None
        self._emit({"type": "runFailed", "module": "pdf", "message": message})


class ModernShellWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"AutoLKS v{VERSION}")
        self.resize(1440, 960)
        self.setMinimumSize(620, 340)

        self.view = QWebEngineView(self)
        settings = self.view.settings()
        settings.setAttribute(QWebEngineSettings.LocalContentCanAccessFileUrls, True)
        settings.setAttribute(QWebEngineSettings.LocalContentCanAccessRemoteUrls, False)
        settings.setAttribute(QWebEngineSettings.ErrorPageEnabled, True)

        self.bridge = Bridge(self)
        self.channel = QWebChannel(self.view.page())
        self.channel.registerObject("bridge", self.bridge)
        self.view.page().setWebChannel(self.channel)
        self.view.setUrl(QUrl.fromLocalFile(str(INDEX_FILE.resolve())))
        self.setCentralWidget(self.view)
        self.bridge.sync_enabled = True
        self.sync_timer = QTimer(self)
        self.sync_timer.timeout.connect(self.bridge.syncSilently)
        self.sync_timer.start(5 * 60 * 1000)

        refresh_action = QAction("Reload UI", self)
        refresh_action.triggered.connect(self.view.reload)
        self.addAction(refresh_action)
        refresh_action.setShortcut("Ctrl+R")



def main() -> int:
    app = QApplication(sys.argv)
    app.setApplicationName("AutoLKS")
    app.setOrganizationName("TNB LKS")
    app.setStyle("Fusion")
    app.setPalette(apply_app_palette(app.palette()))

    if not INDEX_FILE.exists():
        QMessageBox.critical(None, "Missing UI Files", f"Could not find:\n{INDEX_FILE}")
        return 1

    window = ModernShellWindow()
    window.showMaximized()
    apply_light_title_bar(int(window.winId()))
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
