"""Shared SQLAlchemy base class, column types, and versioning mixin."""

from datetime import datetime, timezone

from sqlalchemy import Boolean, DateTime, ForeignKey, Integer, JSON, String
from sqlalchemy.dialects.postgresql import JSONB
from sqlalchemy.orm import DeclarativeBase, Mapped, mapped_column


def utc_now() -> datetime:
    """Return current timezone-aware UTC timestamp."""
    return datetime.now(timezone.utc)


# Use native JSONB on PostgreSQL (fast indexing) and standard JSON on SQLite (testing).
JSONType = JSON().with_variant(JSONB(), "postgresql")


class Base(DeclarativeBase):
    """Base class for every database table in the system."""


class VersionedRecordMixin:
    """Adds multi-year verifiability and append-only revision history to a table.

    Instead of overwriting an approved number when a revised report arrives:
    1. The old row stays in the database with `is_current = False`.
    2. A brand-new row is inserted with `version_no = old.version_no + 1`,
       `is_current = True`, and `supersedes_id = old.id`.
    3. Every row points permanently back to the original uploaded report and
       exact cell/page coordinate via `source_document_id` and `lineage_id`.
    """

    version_no: Mapped[int] = mapped_column(Integer, nullable=False, default=1)
    is_current: Mapped[bool] = mapped_column(
        Boolean, nullable=False, default=True, index=True
    )
    supersedes_id: Mapped[int | None] = mapped_column(Integer, nullable=True, index=True)

    # How this row entered the main database:
    # "auto_approved" | "human_approved" | "human_corrected"
    approval_type: Mapped[str] = mapped_column(String(32), nullable=False)
    approved_by_id: Mapped[int | None] = mapped_column(
        ForeignKey("users.id"), nullable=True
    )
    approved_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True), nullable=False, default=utc_now
    )

    # Traceability back to the exact source file and exact cell/page coordinate.
    source_document_id: Mapped[int] = mapped_column(
        ForeignKey("source_documents.id"), nullable=False, index=True
    )
    lineage_id: Mapped[int] = mapped_column(
        ForeignKey("data_lineage.id"), nullable=False, index=True
    )

    created_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True), nullable=False, default=utc_now
    )
