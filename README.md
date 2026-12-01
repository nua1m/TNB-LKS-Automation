# TNB Smart Meter Reporting Automation

## Overview

This project automates two internal Excel-heavy workflows:

- preparation of *Laporan Kerja Selesai* (LKS) workbooks for TNB smart meter installation reporting
- generation of worker payslips from the TNB salary calculation workbook

The current app family is built around:
- a PySide6/Qt desktop launcher for file selection and run monitoring
- a Python processing pipeline for Excel transformation
- Excel template filling and PDF export where required

The immediate product direction is internal operational use first: make the tool easy to launch, update, and use for non-technical colleagues.

## Current Capabilities

- ingest raw `.xls` and `.xlsx` source files
- convert legacy `.xls` inputs before processing
- clean and normalize LKS source data
- remove `TRAS` rows
- skip duplicate service orders already present in the template
- write claim and attachment rows into the target workbook
- fill the SUMMARY sheet by date, day type, phase, KIV/appointment, and TRAS; CLAIM counts recalculate when edited in Excel
- fill the KPI sheet for every team in CLAIM with installed SOs, distinct working days, and average installations per day
- inject image evidence into the output workbook
- detect missing image slots and highlight defective rows
- save a final `.xlsm` file based on the bundled template
- optionally read one or more LKS `CLAIM` sheets and auto-fill the TNB salary calculation workbook
- generate helper, installer, and supervisor payslips from a filled TNB calculation workbook
- export payslips as both `.xlsx` and `.pdf`
- show local run history and count each new SO only once on this computer; repeated SOs are free

The History tab records completed LKS, merge, payslip, and PDF runs in
`%LOCALAPPDATA%\TNB LKS Automation\history.sqlite3`, outside the app update folder.
Only new SOs added by LKS generation count toward usage. Combining files and
generating payslips do not add usage. History starts with the version that adds
this feature; earlier runs are not imported. This is a local estimate, not a
billing system: another computer has separate history, and the local database
can be modified or deleted. Vendor login, server sync, and payment lock are not
implemented yet. Those require an authoritative backend before charging vendors.

## Vendor Setup (Local Only)

On first launch, the installer enters a stable vendor ID (for example `bs-global`),
the company name, and enabled features. Use the same vendor ID on every laptop for
that company. For BS Global, enable Payslip explicitly; it is off by default.
The app generates a unique device ID. Disabled processing modules are hidden and
their desktop Python actions reject runs. This is configuration, not authentication
or tamper-proof licensing. The standalone legacy launchers also check the profile;
use the main desktop app to complete setup first.

The profile is stored at `%LOCALAPPDATA%\TNB LKS Automation\vendor_profile.json`.
It survives application updates and is specific to the Windows user installation.
Do not distribute this file or the history database with release ZIPs: copying the
profile clones the device identity. First-run setup will not overwrite a profile.
Contact the installer to correct a profile; do not delete it to change vendors.
An invalid profile blocks processing without resetting existing data.

New desktop history records include the vendor and device IDs. Existing records
remain `unassigned`, accessible using the History tab's legacy-history checkbox.
They are not silently transferred or included in the new vendor's totals. SOs from
legacy history may therefore be counted again after setup. Deduplication is still
local to this database, not across devices; these counts must not be billed yet.

GitHub remains the public update source. No vendor data is sent to a server by
these features. Cloud activation, network sync, and payment rules are later milestones.

## Local Usage Outbox

New completed desktop runs with a vendor and device ID create one queued event.
The history record, local SO deduplication, and event are committed together in
one SQLite transaction. A write failure rolls all three back and is reported in
the run log. The workbook itself is not part of that transaction: a crash after
saving a workbook but before recording the run still requires reconciliation.

History shows **Pending sync** (number of job events, not SOs) and **Not connected**.
There is no background network process yet. Old history is not backfilled, and
unassigned/device-less runs remain local-only. Replaying the same run ID does not
create another event. Reprocessing an SO in a new run creates an event but does
not add to the local new-SO total. Merge, Payslip and PDF events add no SO usage.

The queued payload excludes filenames, file paths, raw SO identifiers, workbooks
and images. SO fingerprints are explicitly marked `installation-hmac-sha256-v1`:
they are per-installation, cannot yet deduplicate across laptops, and are not an
authoritative billing total. A shared vendor fingerprint/identity migration must
be designed before connecting this queue to billable server usage.

The queue API retains pending events on errors and marks them acknowledged only
when supplied a server receipt. These functions are for future sync integration;
the UI does not fake acknowledgements or offer a clear-queue button. Acknowledged
events are retained for audit. SQLite transactions protect a queue write against
process crashes, but do not replace disk backups or the future server ledger.

The standalone `Run Payslip Generator.bat` launcher has been removed. Use the
Payslip tab in the main app when the installed vendor profile enables it.

## Current Desktop Flow

1. Launch `Run LKS Automation.bat`
2. The updater checks GitHub Releases for a newer version
3. If an update exists, the user can approve the update
4. The desktop app opens with tabs for `LKS Automation` and `Payslip Generator`
5. Use the `LKS Automation` tab to select the input workbook and process it

## Payslip Generator Flow

1. Launch `Run LKS Automation.bat`
2. Open the `Payslip Generator` tab
3. Select the filled `TNBGAJICALCULATION.xlsx`
4. Select the worker master workbook
5. Optionally select one or more LKS files to auto-build the calculation workbook from the `CLAIM` sheet
6. Enter the salary month and payment date
7. Generate Excel payslips and PDF copies for all workers in one run

The current v1 source of truth is the final combined payroll block inside `TNBGAJICALCULATION.xlsx`.
The app does not re-calculate payroll rules in Python. It copies the workbook output into the payslip templates.
The current payslip export uses the single template `Masburan Salary Template.xlsx`.
The deduction shown on the payslip is fixed at `RM180`, as confirmed for the current workflow.

The current LKS-to-calculation automation uses these `CLAIM` fields:
- `Labor` -> team code, with `ZMRT####` normalized to `KMRT####`
- `Voltage` -> `PH1` / `PH3` using `01 -> PH1` and `02 -> PH3`
- `Hari Biasa / Hujung Minggu / Cuti Umum` -> day bucket

Rows with missing or invalid values in those fields are skipped.

## Milestone A Status

Milestone A is the internal distribution milestone. The current repo now includes the first update foundation:
- `Run LKS Automation.bat` uses a relative path instead of a machine-specific hardcoded path
- `Run LKS Automation.bat` creates a local `.venv` on first run and reuses it afterward
- `updater.py` checks GitHub Releases before launching the app
- `VERSION` stores the local app version shown in the launcher
- `launcher.py` displays the current app version, live run status, and a manual update check

What is still needed to complete Milestone A:
- validate the `.venv` bootstrap flow on the other laptop
- make Python version setup more predictable across internal machines
- later return to signed packaging for broader distribution

The release/update contract now uses:
- `VERSION` as the local version source
- `Run LKS Automation.bat` to bootstrap the local `.venv` when missing
- `scripts/build_release.py` to produce the release ZIP
- `.github/workflows/release.yml` to publish tagged releases to GitHub
- `docs/RELEASE_PROCESS.md` as the release operator guide

## Current Business Areas

In this project, `BA` means `Business Area`.

The app currently maps the following Business Areas from `Site ID`:

| Site ID | Business Area |
| --- | --- |
| `6340` | Johor Bahru |
| `6342` | Kulai Jaya |
| `6345` | Pasir Gudang |
| `6346` | Johor Jaya |
| `6410` | Kota Bharu |
| `6333` | Pontian |

## Current Business Analysis

This section captures the current business analysis assumptions and scope.

### Current Users

- primary users are internal operators: me and my colleague
- users are assumed to be non-technical and should not need Git or terminal usage

### Current Problem Being Solved

- manual LKS preparation takes too long
- manual copy-paste and screenshot work creates avoidable reporting errors
- updates are hard to distribute if the app depends on source-code workflows

### Current Business Value

- faster report preparation
- lower chance of missing-photo and formatting errors
- easier handoff to another operator on a different laptop
- simpler support model through release-based updates instead of Git commands

### Current Product Scope

- internal desktop tool first
- release-based updating for non-technical users
- UI improvements after the update path is in place
- future external/vendor distribution only after internal workflow is stable

### Future Business Path

If the tool is later sold to other vendors, the app should move toward:
- packaged Windows installer/executable distribution
- vendor-specific configuration instead of hardcoded rules
- clearer licensing and support boundaries
- a stable release channel for customer updates

## Tech Stack

- Python 3.10+
- PySide6/Qt for the current desktop launcher
- Pandas for data processing
- OpenPyXL and Xlwings for Excel handling
- Requests and BeautifulSoup4 for supporting data and image workflows

## Local Run

### Combine completed LKS files

In the desktop app, select the `Combine LKS` tab. Choose the previous
balance first, the newer LKS second, then an output folder. Both inputs must be
`.xlsm` workbooks. The merge keeps the first copy of a duplicate SO, including
its manual CLAIM and ATTACHMENT edits, and creates files of up to 1,000 SOs.
Any remainder becomes a separate balance file. ATTACHMENT pictures are pasted
as embedded Excel image values, so the merge works without the TNB network.
TRAS counts from both input SUMMARY sheets are added by date in the first
merged file. The balance file does not repeat them.

The source files are opened read-only and are never overwritten. Close any
generated output before merging again. Before Excel starts the merge, the app
copies both source workbooks to a `backup` folder inside the selected output
folder and verifies the copies. It stops if either backup fails. These backups
can be large because they contain the embedded images; they are not deleted
automatically.

Install dependencies:

```powershell
pip install -r requirements.txt
```

Run the app:

```powershell
python updater.py --launch launcher.py
```

Or use:

```powershell
Run LKS Automation.bat
```

On first run, the batch launcher:

- looks for Python 3.11 first, then 3.10, then `python`
- creates `.venv` if it does not already exist
- installs `requirements.txt`
- reuses the same `.venv` on later runs
- reinstalls dependencies only when `requirements.txt` changes

Build the release ZIP:

```powershell
.venv\Scripts\python.exe scripts\build_release.py
```

Run the payslip tool directly:

```powershell
python updater.py --launch payslip_launcher.py
```

## Notes

- The updater depends on GitHub Releases, not Git pulls on the user machine.
- Until releases are published, the updater stays quiet during normal launch and will report release status only when the user clicks `Check Updates`.
- Proprietary TNB data and customer-specific material should stay out of the repository.
