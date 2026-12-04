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
can be modified or deleted. Optional device activation and observation-only server
sync are implemented. Payment locking and authoritative billing are not enabled.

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

GitHub remains the public update source. Local vendor setup does not send usage.
Explicit activation connects this installation to the control-plane server and
allows queued usage metadata to sync. It does not replace local feature settings.

## Local Usage Outbox

New completed desktop runs with a vendor and device ID create one queued event.
The history record, local SO deduplication, and event are committed together in
one SQLite transaction. A write failure rolls all three back and is reported in
the run log. The workbook itself is not part of that transaction: a crash after
saving a workbook but before recording the run still requires reconciliation.

History shows **Pending sync** (number of job events, not SOs), connection status,
and events held for review. Old history is not backfilled, and
unassigned/device-less runs remain local-only. Replaying the same run ID does not
create another event. Reprocessing an SO in a new run creates an event but does
not add to the local new-SO total. Merge, Payslip and PDF events add no SO usage.

The queued payload excludes filenames, file paths, raw SO identifiers, workbooks
and images. SO fingerprints are explicitly marked `installation-hmac-sha256-v1`:
they are per-installation, cannot yet deduplicate across laptops, and are not an
authoritative billing total. A shared vendor fingerprint/identity migration must
be designed before connecting this queue to billable server usage.

The queue API retains pending events on errors and marks them acknowledged only
after validating a matching server receipt. The UI does not fake acknowledgements
or offer a clear-queue button. Acknowledged
events are retained for audit. SQLite transactions protect a queue write against
process crashes, but do not replace disk backups or the future server ledger.

The standalone `Run Payslip Generator.bat` launcher has been removed. Use the
Payslip tab in the main app when the installed vendor profile enables it.

## Device Activation And Background Sync

This milestone connects the local desktop app to `https://lks-api.nuaim.my`.
Excel processing, images, workbooks and file paths remain local. The server receives
vendor/device IDs, the laptop label, job IDs, completion times, operation/version,
counts and installation-scoped SO fingerprints. Raw SO numbers are not uploaded.
Fingerprints are still pseudonymous usage data, not anonymous data.

### Activate An Installed Laptop

1. Launch the main BAT file under the Windows account that will use the app.
2. Open **History & Usage**, then **Activate laptop**. Copy the device ID.
3. In `https://lks-admin.nuaim.my`, select the matching vendor (for example
   `bs-global`) and issue a one-time activation code for that device ID.
4. Enter a useful laptop label and the code in the desktop dialog, then choose
   **Activate and sync**. This also sends already-queued jobs for that identity.
5. Verify the device and received jobs in the admin dashboard. A server receipt
   means received, not billed. Repeated delivery of the same event is idempotent:
   it does not create another server job.
6. Optionally choose **Enable background sync**. This registers a Windows Task
   Scheduler task for the current user, without administrator privileges or a
   saved Windows password. If policy blocks it, manual/app-open sync still works.

Activation codes expire after one hour and work once. Device credentials currently
expire after 90 days; issue another code to reactivate the same device. A lost
activation response can consume the code: request a new code, not a new device ID.
Never paste codes, credentials or passwords into logs or support screenshots.

While the app is open, an activated installation tries syncing at startup, after
completed runs and every five minutes. The optional scheduled worker also tries
every five minutes and at sign-in, even with the app closed. The user must remain
signed in and the laptop must be awake; it is not a system service and does not
wake the computer. The UI reports **registered**, not proof that Windows ran it.
Check the task's Last Run Time/Last Run Result and the app's last successful sync.
If the installation folder moves, reopen the app and repair background sync.
Choose **Disable background sync** before uninstalling or removing the folder.

### Offline Behaviour And Recovery

- Network/TLS failures preserve jobs and apply persisted exponential retry delays.
  Manual sync also respects the delay and server `Retry-After` responses.
- HTTP 401/403 pauses delivery until reactivation/support. HTTP 409/422 holds the
  affected job for review without deleting it or blocking unrelated jobs.
- Server suspension still permits backlog sync, but immediately disables new
  processing once a validated sync response reports suspension. Enforcement
  is enabled in current releases. Receiving laptops need activation and a valid
  offline permit before processing can start.
- No direct network requests occur before activation. Sync never uses GitHub as
  a usage database, follows redirects with credentials, or disables TLS verification.
  Environment proxies, netrc and custom CA overrides are deliberately not inherited.
  Networks requiring those settings are not supported yet; sync on an approved
  network later rather than bypassing corporate controls.
- Keep the local database and profile. Do not delete/recreate them to fix a sync
  problem: this changes identity or loses deduplication/history. A corrupt state
  file, conflicting event or inaccessible Windows credential needs support review.

All state lives under `%LOCALAPPDATA%\TNB LKS Automation`, outside release updates:

| File | Purpose |
| --- | --- |
| `vendor_profile.json` | Stable vendor/device identity and local feature settings |
| `history.sqlite3` | History, local SO deduplication, immutable outbox and receipts |
| `device_credential.dpapi` | Credential encrypted with current-user Windows DPAPI |
| `usage_sync.json` | Non-secret status and persisted retry schedule |
| `usage_sync_task.json` | Opt-in background task settings and installation path |
| `usage_sync.lock` | OS-released lock preventing concurrent senders |
| `offline_permit.dpapi` | Signed permit and protected last-seen clock record |

DPAPI binds the saved credential to the Windows account; it is not protection
against malicious code running as that same user. Do not clone these files to
another vendor or distribute them in release ZIPs. Maintain protected backups
of the history/profile; the server does not back up local Excel workbooks.

### Installer Acceptance Checks

- Activate a test laptop for the correct vendor and confirm the admin device ID.
- Complete one small LKS run; confirm one received job and expected SO counts.
- Reprocess those SOs; local new SOs should be zero. There are still no charges.
- Disconnect the network, run another job, and confirm it remains queued.
- Enable background sync, close the app, reconnect to an approved network while
  still signed in, and wait through the displayed retry time plus a task interval.
  Confirm receipt in the admin dashboard without reopening the desktop app.
- Restart/sign in, verify the scheduled task runs, then test disabling it.
- Test revocation/reactivation and a failed send on a test vendor before rollout.

Automated tests cover protected storage, strict payload/receipt validation,
retry/replay, isolation, quarantine, and mocked task registration. Real Task
Scheduler execution and the live backend handshake still require the acceptance
checks above. BS Global's operator has confirmed live usage delivery, repeated-run
deduplication and app-closed offline backlog delivery. The operator also confirmed
successful live seven-day permit renewal and offline processing with enforcement
enabled and confirmed post-run delivery in the admin dashboard.

On 2026-12-02, the isolated suspension pilot verified a suspended server status,
acknowledgement of a synthetic zero-SO event, HTTP 403 on direct permit renewal,
and an unchanged, still-valid existing permit. The operator then confirmed a real
test run appeared in admin while suspended and renewal succeeded after the test
vendor was reactivated. Expiry blocking remains covered by automated tests, not
by changing a production clock. The teammate laptop activation, vendor rollout,
and backup/restore checks remain outstanding. Do not bill from these counts yet.

## Seven-Day Offline Access (Local Pilot)

`core/services/permit_policy.py` now has `ENFORCE_OFFLINE_PERMIT = True` for the
operator-approved rollout. The `lks-2026-12` public key is pinned, and the
operator confirmed successful live renewal. Before enabling the policy, the saved
permit's signature, device/vendor identity, expiry and all four enabled modules
were verified locally without modifying that permit or contacting the server.
Restart the desktop app to load the new policy. Activate each receiving laptop
and verify it can obtain a permit before installing an enforced release.

The server signs a seven-day permit with Ed25519. The desktop contains only pinned
public keys; the private signing key must be generated and kept on the VPS. A key
downloaded alongside a permit is never trusted automatically. The permit covers
vendor ID, device ID, allowed features, issuance/expiry, issuer, audience and a
fresh renewal nonce. Changing the expiry or copying it to another device fails
verification. Permits are saved using current-user Windows DPAPI.

After uploading usage and validating every receipt, the client checks that its
vendor/device queue is empty, including jobs held for review. Only then does it
request `/v1/device/permit`. The server authenticates the device, checks vendor
status and ownership of the supplied receipt, and signs current feature settings.
The client checks the queue again after the response, so work completed during
renewal is not silently skipped. A failed request does not extend the old permit.
Large backlogs may need several batches; manual Sync does not override retry delays.

In an enforced build:

- Missing, invalid or expired permits block new LKS, Combine, PDF and Payslip jobs.
- The desktop Python start actions and legacy launchers check access, not just UI
  buttons. Already-running work completes and records usage even after expiry.
- Existing files, output buttons, history, activation and sync remain available.
- Effective modules are the intersection of local setup and the signed server
  flags. A server flag cannot enable a locally disabled module without installer
  configuration. Revoked flags apply at the next successful renewal.
- A confirmed suspension or permit-renewal denial replaces cached permission with
  a protected block that survives restart and going offline. Only a fresh valid
  signed permit restores access. Offline laptops cannot learn about suspension
  until they successfully contact the server, so their existing permit can remain
  usable until expiry. Network failures alone do not revoke access.
  There is no payment gateway or automatic invoice detection;
  the administrator must suspend/re-enable the vendor explicitly for now.
- A protected last-seen timestamp detects obvious clock rollback. Correct Windows
  time and successfully renew to recover. This is basic rollback detection, not a
  trusted hardware clock or protection against local administrators editing code.

The server cannot independently prove there are no hidden/deleted local jobs. Queue
drain enforcement is in the official client, with server-side receipt ownership
checks. Public Python source, modified clients and old app builds can bypass local
licensing; old releases do not gain enforcement retroactively. No billing should
rely on these permits or installation-scoped SO hashes alone.

### Coordinated Rollout

1. Review/push/deploy the new backend endpoint without enabling desktop enforcement.
2. Follow the backend's `docs/deployment.md` signing-key steps. Keep the private key
   on the VPS and back it up securely. Only the public key output is safe to share.
3. Pin that public key and key ID in `permit_policy.py`, still with enforcement off.
4. Sync BS Global and verify a genuine signed permit arrives. Test all modules,
   app-closed renewal and suspension/recovery on a test vendor.
5. Enable `ENFORCE_OFFLINE_PERMIT` in a coordinated desktop release. Test first
   activation and expiry before installing for vendors. Never shorten production
   permits or change the production server clock for an expiry test.

Keep old public verification keys during a planned rotation until their last
permit expires. A compromised signing key requires a new trusted desktop release
and recovery plan. Never ship private keys, test signing keys or user state in ZIPs.

## Current Desktop Flow

1. Launch `Run LKS Automation.bat`
2. The launcher reuses `.venv` and checks the requirements hash; installation only runs when it changes
3. The desktop window opens without waiting for GitHub
4. After the interface is ready, update checking and usage sync start in the background
5. Use the available module tabs to select workbooks and process them

If a new release is found, a notification points to **Information > Check Updates**.
The automatic check stays quiet when offline or already up to date. Manual checks
still report errors. Installation requires confirmation and no active job or sync;
the updater waits for the old process to exit, applies the update, checks dependencies
and relaunches the app. Cancelling the update prompt also relaunches the app.

### Desktop interface and responsiveness

The desktop shell uses locally bundled React/TypeScript inside PySide6's QtWebEngine,
not a remotely hosted website. Excel/COM work remains on the laptop. The interface
uses a restrained blue palette, soft neutral surfaces, compact controls and Windows system fonts.
The sidebar uses the supplied Canva wordmark as a bundled SVG. The app does not
bundle the underlying font file. Check the Canva design's usage rights before
commercial distribution.

- `F1` opens App Information. `Ctrl+O` selects the current module's main workbook.
  Shortcuts do not open another picker while a dialog or that module's run is active.
- Status and history snapshots run in a background thread. Repeated requests are
  coalesced, and the UI ignores responses for older selections. Opening Information
  does not trigger disk reads. Job-start licence checks remain unchanged.
- Log messages are grouped into 50 ms batches, then flushed before completion,
  failure or a new run. All messages are retained; the view follows new output only
  when already at the bottom. Both bridge transports retain event-ID deduplication.
- Rebuild bundled assets with `npm.cmd run build` from `frontend`. Restart the
  desktop app after changing both Python bridge code and frontend assets.
- Excel and PDF libraries load on the corresponding processing worker's first run,
  rather than before the window opens. The first run therefore includes their import
  cost; subsequent runs reuse the loaded modules. No licence checks are skipped.
- Run `python scripts/benchmark_startup.py` for five fresh-process import timings.
  On the development laptop, the median fell from 0.794 s to 0.231 s after lazy loading
  (warm OS file cache). This measures imports, not full launch or Excel execution.
- Regression checks: `python -m unittest discover -s tests -q`, plus
  `node --test tests/bridge-events.test.cjs tests/log-batch.test.cjs` from `frontend`.
  `node frontend/tests/sync-ui-smoke.cjs` uses Playwright and synthetic bridge data
  to check layouts, shortcuts, notifications, access controls and a 5,000-log burst.
  These checks do not measure real Excel processing speed.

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
- PySide6/QtWebEngine for the desktop shell and native file dialogs
- React, TypeScript, Tailwind CSS and Radix UI for the locally bundled interface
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
