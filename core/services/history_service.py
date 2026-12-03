"""Local run history and lifetime per-vendor SO deduplication."""

from __future__ import annotations

import hashlib
import hmac
import json
import os
import re
import secrets
import sqlite3
from contextlib import closing
from datetime import datetime, timedelta, timezone
from pathlib import Path
from uuid import uuid4

from core.so_utils import clean_so


DEFAULT_DB_PATH = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local")) / "TNB LKS Automation" / "history.sqlite3"
SUMMARY_KEYS = {
    "lks": ("Processed SOs", "Added to template", "Duplicate SOs skipped", "SOs with duplicates",
            "Rows needing review", "Rows skipped for TRAS", "Missing OLD meter", "Missing CARD",
            "Missing NEW meter", "Diskon found", "Execution time"),
    "payslip": ("Excel payslips", "PDF payslips", "CLAIM SOs", "Warnings", "PDF failures"),
    "merge": ("Unique SOs", "Duplicates skipped", "TRAS combined", "Files created", "Source backups"),
    "pdf": ("Summary dates", "CLAIM SOs", "ATTACHMENT SOs", "ATTACHMENT PDFs"),
}


def _connect(path: Path) -> sqlite3.Connection:
    path.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(path, timeout=30)
    try:
        _initialize_schema(connection)
    except Exception:
        connection.close()
        raise
    return connection


def _initialize_schema(connection: sqlite3.Connection) -> None:
    connection.execute("PRAGMA foreign_keys = ON")
    connection.executescript(
        """
        BEGIN IMMEDIATE;
        CREATE TABLE IF NOT EXISTS settings (
            key TEXT PRIMARY KEY,
            value TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS runs (
            id TEXT PRIMARY KEY,
            created_at TEXT NOT NULL,
            vendor_id TEXT NOT NULL,
            operation TEXT NOT NULL,
            source_label TEXT NOT NULL,
            output_path TEXT NOT NULL,
            processed_sos INTEGER NOT NULL,
            billable_sos INTEGER NOT NULL,
            repeated_sos INTEGER NOT NULL,
            app_version TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS seen_sos (
            vendor_id TEXT NOT NULL,
            so_fingerprint TEXT NOT NULL,
            first_run_id TEXT NOT NULL REFERENCES runs(id),
            PRIMARY KEY (vendor_id, so_fingerprint)
        );
        CREATE TABLE IF NOT EXISTS usage_outbox (
            event_id TEXT PRIMARY KEY REFERENCES runs(id),
            payload_json TEXT NOT NULL,
            state TEXT NOT NULL DEFAULT 'pending' CHECK (state IN ('pending', 'acknowledged')),
            attempts INTEGER NOT NULL DEFAULT 0,
            last_attempt_at TEXT,
            last_error TEXT,
            acknowledged_at TEXT,
            receipt_id TEXT
        );
        CREATE INDEX IF NOT EXISTS outbox_state ON usage_outbox(state);
        """
    )
    columns = {row[1] for row in connection.execute("PRAGMA table_info(runs)")}
    if "device_id" not in columns:
        connection.execute("ALTER TABLE runs ADD COLUMN device_id TEXT NOT NULL DEFAULT ''")
    if "summary_json" not in columns:
        connection.execute("ALTER TABLE runs ADD COLUMN summary_json TEXT")
    if "tras_by_date_json" not in columns:
        connection.execute("ALTER TABLE runs ADD COLUMN tras_by_date_json TEXT")
    outbox_columns = {row[1] for row in connection.execute("PRAGMA table_info(usage_outbox)")}
    if "review_reason" not in outbox_columns:
        connection.execute("ALTER TABLE usage_outbox ADD COLUMN review_reason TEXT")
    connection.commit()


def record_run(
    operation: str,
    source_label: str,
    output_path: str,
    so_ids=(),
    *,
    vendor_id: str = "unassigned",
    device_id: str = "",
    app_version: str = "",
    run_id: str | None = None,
    summary: dict | None = None,
    tras_by_date: dict | None = None,
    db_path: Path = DEFAULT_DB_PATH,
) -> dict:
    """Record one completed run; repeated SOs do not add to usage."""
    if operation not in {"lks", "merge", "payslip", "pdf"}:
        raise ValueError(f"Unsupported operation: {operation}")
    if not vendor_id.strip():
        raise ValueError("Vendor ID cannot be empty.")
    run_id = run_id or str(uuid4())
    unique_sos = list(dict.fromkeys(so for value in so_ids if (so := clean_so(value))))
    if operation != "lks" and unique_sos:
        raise ValueError("Only LKS generation can add billable SOs.")
    if summary is not None:
        if not isinstance(summary, dict):
            raise ValueError("Run summary must be a dictionary.")
        summary = {key: summary[key] for key in SUMMARY_KEYS[operation] if key in summary}
        if any(type(value) not in (int, float, str) for value in summary.values()):
            raise ValueError("Run summary must contain counts and short text only.")
        if len(json.dumps(summary)) > 2048:
            raise ValueError("Run summary is too large.")
    if tras_by_date is not None:
        if operation != "lks" or not isinstance(tras_by_date, dict):
            raise ValueError("TRAS dates are only supported for LKS runs.")
        if any(not isinstance(date, str) or not (date == "Unknown date" or re.fullmatch(r"\d{2} [A-Z][a-z]{2} \d{4}", date))
               or type(count) is not int or count < 0 for date, count in tras_by_date.items()):
            raise ValueError("Invalid TRAS date counts.")
        if len(tras_by_date) > 500 or len(json.dumps(tras_by_date)) > 16000:
            raise ValueError("TRAS date counts are too large.")

    with closing(_connect(Path(db_path))) as connection, connection:
        connection.execute("BEGIN IMMEDIATE")
        prior = connection.execute(
            "SELECT processed_sos, billable_sos, repeated_sos, vendor_id, device_id FROM runs WHERE id = ?", (run_id,)
        ).fetchone()
        if prior:
            if (prior[3], prior[4]) != (vendor_id, device_id):
                raise ValueError("Run ID already belongs to another vendor or device.")
            return {"run_id": run_id, "processed_sos": prior[0], "billable_sos": prior[1], "repeated_sos": prior[2]}

        connection.execute(
            "INSERT OR IGNORE INTO settings (key, value) VALUES ('fingerprint_key', ?)",
            (secrets.token_hex(32),),
        )
        salt_row = connection.execute("SELECT value FROM settings WHERE key = 'fingerprint_key'").fetchone()
        key = bytes.fromhex(salt_row[0])
        fingerprints = [
            hmac.new(key, f"{vendor_id}\0{so}".encode("utf-8"), hashlib.sha256).hexdigest()
            for so in unique_sos
        ]
        existing = sum(
            connection.execute(
                "SELECT 1 FROM seen_sos WHERE vendor_id = ? AND so_fingerprint = ?",
                (vendor_id, fingerprint),
            ).fetchone() is not None
            for fingerprint in fingerprints
        )
        billable = len(unique_sos) - existing
        created_at = datetime.now(timezone.utc).isoformat()
        connection.execute(
            """INSERT INTO runs
               (id, created_at, vendor_id, operation, source_label, output_path,
                processed_sos, billable_sos, repeated_sos, app_version, device_id, summary_json, tras_by_date_json)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (
                run_id, created_at, vendor_id, operation,
                source_label, output_path, len(unique_sos), billable, existing, app_version, device_id,
                json.dumps(summary) if summary is not None else None,
                json.dumps(tras_by_date) if tras_by_date is not None else None,
            ),
        )
        connection.executemany(
            "INSERT OR IGNORE INTO seen_sos (vendor_id, so_fingerprint, first_run_id) VALUES (?, ?, ?)",
            ((vendor_id, fingerprint, run_id) for fingerprint in fingerprints),
        )
        if vendor_id != "unassigned" and device_id:
            # History, deduplication and the outbox commit together. Do not queue
            # old records or send source filenames, paths, or raw SO identifiers.
            payload = {
                "schema_version": 1, "event_id": run_id, "vendor_id": vendor_id,
                "device_id": device_id, "completed_at": created_at, "operation": operation,
                "app_version": app_version, "processed_sos": len(unique_sos),
                "local_new_sos": billable, "local_repeated_sos": existing,
                "so_fingerprints": sorted(fingerprints),
                "fingerprint_scheme": "installation-hmac-sha256-v1",
            }
            connection.execute(
                "INSERT INTO usage_outbox (event_id, payload_json) VALUES (?, ?)",
                (run_id, json.dumps(payload, sort_keys=True, separators=(",", ":"))),
            )
    return {"run_id": run_id, "processed_sos": len(unique_sos), "billable_sos": billable, "repeated_sos": existing}


def _month_bounds(month: str) -> tuple[str, str]:
    if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", month):
        raise ValueError("Invalid history month")
    year, number = map(int, month.split("-"))
    if year < 1 or year >= 9999:
        raise ValueError("Invalid history month")
    malaysia = timezone(timedelta(hours=8))
    start = datetime(year, number, 1, tzinfo=malaysia)
    end = datetime(year + (number == 12), number % 12 + 1, 1, tzinfo=malaysia)
    return start.astimezone(timezone.utc).isoformat(), end.astimezone(timezone.utc).isoformat()


def list_history(*, db_path: Path = DEFAULT_DB_PATH, limit: int = 100,
                 vendor_id: str | None = None, month: str = "") -> dict:
    conditions = []
    parameters = []
    if vendor_id is not None:
        conditions.append("vendor_id = ?")
        parameters.append(vendor_id)
    if month:
        start, end = _month_bounds(month)
        conditions.extend(("created_at >= ?", "created_at < ?"))
        parameters.extend((start, end))
    where = " WHERE " + " AND ".join(conditions) if conditions else ""
    vendor_where = " WHERE vendor_id = ?" if vendor_id is not None else ""
    vendor_parameters = (vendor_id,) if vendor_id is not None else ()
    with closing(_connect(Path(db_path))) as connection:
        rows = connection.execute(
            """SELECT id, created_at, vendor_id, operation, source_label, output_path,
                      processed_sos, billable_sos, repeated_sos, app_version, device_id,
                      COALESCE((SELECT CASE WHEN review_reason IS NOT NULL THEN 'review' ELSE state END
                                FROM usage_outbox WHERE event_id = runs.id), 'not_queued'),
                      (SELECT review_reason FROM usage_outbox WHERE event_id = runs.id), summary_json, tras_by_date_json
               FROM runs""" + where + " ORDER BY created_at DESC, rowid DESC LIMIT ?",
            (*parameters, limit),
        ).fetchall()
        totals = connection.execute(
            "SELECT COUNT(*), COALESCE(SUM(billable_sos), 0) FROM runs" + where, parameters
        ).fetchone()
        legacy_count = connection.execute("SELECT COUNT(*) FROM runs WHERE vendor_id = 'unassigned'").fetchone()[0]
        pending = connection.execute(
            "SELECT COUNT(*) FROM usage_outbox JOIN runs ON runs.id = usage_outbox.event_id"
            + vendor_where + (" AND" if vendor_where else " WHERE") + " usage_outbox.state = 'pending'", vendor_parameters
        ).fetchone()[0]
        review = connection.execute(
            "SELECT COUNT(*) FROM usage_outbox JOIN runs ON runs.id = usage_outbox.event_id"
            + vendor_where + (" AND" if vendor_where else " WHERE") + " usage_outbox.state = 'pending' AND review_reason IS NOT NULL",
            vendor_parameters,
        ).fetchone()[0]
    run_columns = (
        "id", "created_at", "vendor_id", "operation", "source_label", "output_path",
        "processed_sos", "billable_sos", "repeated_sos", "app_version", "device_id",
        "delivery_state", "review_reason",
    )
    runs = []
    for row in rows:
        run = dict(zip(run_columns, row[:len(run_columns)]))
        run["summary"] = json.loads(row[-2]) if row[-2] else None
        run["tras_by_date"] = json.loads(row[-1]) if row[-1] else None
        runs.append(run)
    return {
        "total_runs": totals[0],
        "unique_sos": totals[1],
        "pending_events": pending,
        "review_events": review,
        "legacy_runs": legacy_count,
        "runs": runs,
    }
