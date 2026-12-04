# Release Process

## Release Contract

The updater expects a GitHub Release with:

- a semantic version tag such as `v0.1.0`
- a ZIP asset produced by `scripts/build_release.py`
- repository files laid out at the ZIP root, not nested under an extra top-level folder

The current artifact name format is:

```text
TNB-LKS-Automation-v<version>.zip
```

Example:

```text
TNB-LKS-Automation-v0.1.0.zip
```

## Included in the Release ZIP

The build script includes:

- `Run LKS Automation.bat`
- `launcher.py`
- `updater.py`
- `main.py`
- `config.py`
- `VERSION`
- `README.md`
- `requirements.txt`
- `LKS Template (M).xlsm`
- Python modules under `core/` and `ui/`
- `web_ui/index.html`, its referenced JavaScript/CSS bundles, and the sidebar wordmark SVG
- `docs/RELEASE_PROCESS.md` and the three required payslip workbooks

The build script excludes runtime and local-machine state such as:

- `.git/`
- `.venv/`
- `dist/`
- `build/`
- `uploads/`
- `results/`
- `__pycache__/`
- `*.pyc`
- any other `docs/` files, including sample LKS and local notes

## Local Release Build

Build the release ZIP locally:

```powershell
.venv\Scripts\python.exe scripts\build_release.py
```

Output:

- `dist/TNB-LKS-Automation-v<version>.zip`
- `dist/release_manifest.json`

## Publish Flow

1. Update `VERSION`
2. Commit the release changes
3. Create and push a Git tag matching the version in `VERSION`

Example:

```powershell
git tag v0.1.0
git push origin v0.1.0
```

4. GitHub Actions runs `.github/workflows/release.yml`
5. The shared validation workflow installs dependencies, runs frontend unit tests,
   rebuilds the UI, runs Python tests and the Playwright smoke test, and checks
   that the tag matches VERSION. Only then does it build the release ZIP.
6. Publishing depends on validation succeeding and downloads that exact validated
   ZIP. A failed check prevents publishing; no separate untested rebuild occurs.

Validation also runs on main pushes and pull requests. UI screenshots are retained
as workflow artifacts for seven days. The smoke test uses synthetic data and a
fixed Malaysia date, not real workbooks or the production backend. Real Excel/COM,
installation, update and offline-sync acceptance tests still need a Windows laptop.
Configure the validation check as required in GitHub branch protection separately
if merges must also be blocked. The release dependency already blocks publishing.

## Notes

- `updater.py` checks the latest GitHub Release, not Git commits directly.
- If multiple release assets exist, the updater prefers a `.zip` asset.
- Keep the tag format aligned with `VERSION` so update prompts remain consistent.
