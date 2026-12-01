"""Durable local queue. No HTTP calls or billing decisions are made here."""

import json
from contextlib import closing
from datetime import datetime, timezone
from pathlib import Path

from core.services.history_service import DEFAULT_DB_PATH, _connect


def _check_identity(vendor_id: str, device_id: str) -> None:
    if not vendor_id or vendor_id == "unassigned" or not device_id:
        raise ValueError("A vendor and device are required to access the outbox.")


def pending_events(vendor_id: str, device_id: str, *, limit: int = 100, db_path: Path = DEFAULT_DB_PATH) -> list[dict]:
    _check_identity(vendor_id, device_id)
    if not 1 <= limit <= 1000:
        raise ValueError("Batch size must be between 1 and 1000.")
    with closing(_connect(Path(db_path))) as connection:
        rows = connection.execute(
            """SELECT payload_json FROM usage_outbox o JOIN runs r ON r.id = o.event_id
               WHERE r.vendor_id = ? AND r.device_id = ? AND o.state = 'pending'
               ORDER BY r.created_at, r.id LIMIT ?""", (vendor_id, device_id, limit)
        ).fetchall()
    return [json.loads(row[0]) for row in rows]


def _event_state(connection, event_id: str, vendor_id: str, device_id: str):
    row = connection.execute(
        """SELECT o.state, o.receipt_id FROM usage_outbox o JOIN runs r ON r.id = o.event_id
           WHERE o.event_id = ? AND r.vendor_id = ? AND r.device_id = ?""",
        (event_id, vendor_id, device_id),
    ).fetchone()
    if row is None:
        raise ValueError("Queued event was not found for this vendor and device.")
    return row


def mark_delivery_attempt(event_id: str, vendor_id: str, device_id: str, *,
                          error: str | None = None, db_path: Path = DEFAULT_DB_PATH) -> None:
    """Record an actual transport attempt; failure never removes the event."""
    _check_identity(vendor_id, device_id)
    with closing(_connect(Path(db_path))) as connection, connection:
        connection.execute("BEGIN IMMEDIATE")
        if _event_state(connection, event_id, vendor_id, device_id)[0] == "acknowledged":
            return
        connection.execute(
            """UPDATE usage_outbox SET attempts = attempts + 1, last_attempt_at = ?, last_error = ?
               WHERE event_id = ?""",
            (datetime.now(timezone.utc).isoformat(), error[:500] if error else None, event_id),
        )


def acknowledge_event(event_id: str, vendor_id: str, device_id: str, receipt_id: str, *,
                      db_path: Path = DEFAULT_DB_PATH) -> None:
    """Future sync must call this only after validating a server acknowledgement.

    Acknowledgement does not imply a charge. Keep the event and original payload
    for reconciliation; repeated acknowledgements have no additional effect.
    """
    _check_identity(vendor_id, device_id)
    if not isinstance(receipt_id, str) or not receipt_id.strip() or len(receipt_id) > 200:
        raise ValueError("A server receipt ID is required.")
    with closing(_connect(Path(db_path))) as connection, connection:
        connection.execute("BEGIN IMMEDIATE")
        state, prior_receipt = _event_state(connection, event_id, vendor_id, device_id)
        if state == "acknowledged":
            if prior_receipt != receipt_id:
                raise ValueError("Event already has a different server receipt.")
            return
        connection.execute(
            """UPDATE usage_outbox SET state = 'acknowledged', acknowledged_at = ?, receipt_id = ?,
               last_error = NULL WHERE event_id = ?""",
            (datetime.now(timezone.utc).isoformat(), receipt_id, event_id),
        )
