"""Helpers for append-only audit logs, verbatim text hashing, and versioned approvals."""

import hashlib
from typing import Any

from sqlalchemy.orm import Session

from app.db.models import AuditLog


def sha256_text(text: str) -> str:
    """Compute SHA-256 fingerprint of exact verbatim UTF-8 text."""
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def log_audit_event(
    session: Session,
    *,
    action: str,
    entity_type: str,
    entity_id: int | None = None,
    actor_user_id: int | None = None,
    source_document_id: int | None = None,
    reason: str | None = None,
    before: dict[str, Any] | None = None,
    after: dict[str, Any] | None = None,
) -> AuditLog:
    """Append an immutable entry to `audit_log` inside the current transaction."""
    entry = AuditLog(
        actor_user_id=actor_user_id,
        action=action,
        entity_type=entity_type,
        entity_id=entity_id,
        source_document_id=source_document_id,
        reason=reason,
        before_json=before,
        after_json=after,
    )
    session.add(entry)
    session.flush()
    return entry


def supersede_with_new_version(
    session: Session,
    *,
    previous_record: Any | None,
    new_record: Any,
    actor_user_id: int | None,
    reason: str | None = None,
    before_snapshot: dict[str, Any] | None = None,
    after_snapshot: dict[str, Any] | None = None,
) -> Any:
    """Insert a new approved ledger row while permanently preserving any previous version.

    - First approval: stores `version_no = 1`, `is_current = True`, `supersedes_id = None`.
    - Revised approval: marks the old row `is_current = False` (never deleted!), links the
      new row via `supersedes_id = previous_record.id` and `version_no = previous + 1`,
      and writes a permanent `audit_log` record explaining the change.
    """
    if previous_record is not None:
        previous_record.is_current = False
        new_record.version_no = previous_record.version_no + 1
        new_record.supersedes_id = previous_record.id
        action = "record_superseded"
    else:
        new_record.version_no = 1
        new_record.supersedes_id = None
        action = "record_approved"

    new_record.is_current = True
    session.add(new_record)
    session.flush()

    log_audit_event(
        session,
        action=action,
        entity_type=new_record.__tablename__,
        entity_id=new_record.id,
        actor_user_id=actor_user_id,
        source_document_id=new_record.source_document_id,
        reason=reason,
        before=before_snapshot,
        after=after_snapshot,
    )
    return new_record
