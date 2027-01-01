"""Database schema models for the Daily Report Data Extraction & Management System.

The schema is organized into four clear zones:
1. Identity & Registry: users, facilities
2. Provenance & Quarantine: source_documents, data_lineage, staging_extractions, validation_flags
3. Approved Main Ledger (versioned, never silently overwritten):
   field_daily_metrics, well_daily_metrics, loss_events, equipment_metrics
4. Verbatim Text & Immutable Journal:
   operational_notes (Track B, locked raw_text), audit_log (append-only)
"""

import enum
from datetime import date, datetime

from sqlalchemy import (
    Boolean,
    Date,
    DateTime,
    Enum as SAEnum,
    Float,
    ForeignKey,
    Index,
    Integer,
    String,
    Text,
    UniqueConstraint,
    event,
    inspect,
)
from sqlalchemy.orm import Mapped, mapped_column, relationship

from app.db.base import Base, JSONType, VersionedRecordMixin, utc_now


class ImmutabilityError(RuntimeError):
    """Raised when code tries to overwrite or delete locked audit/verbatim records."""


# ---------------------------------------------------------------------------
# Controlled Vocabularies (Enums)
# ---------------------------------------------------------------------------


class UserRole(str, enum.Enum):
    VIEWER = "viewer"
    UPLOADER = "uploader"
    REVIEWER = "reviewer"
    ADMIN = "admin"


class FileType(str, enum.Enum):
    XLSX = "xlsx"
    PDF_DIGITAL = "pdf_digital"
    PDF_SCANNED = "pdf_scanned"


class DocumentStatus(str, enum.Enum):
    UPLOADED = "uploaded"
    PROCESSING = "processing"
    PENDING_REVIEW = "pending_review"
    COMPLETED = "completed"
    SUPERSEDED = "superseded"
    FAILED = "failed"


class ReviewStatus(str, enum.Enum):
    AUTO_APPROVED = "auto_approved"
    PENDING_REVIEW = "pending_review"
    APPROVED = "approved"
    CORRECTED = "corrected"
    REJECTED = "rejected"


class FlagSeverity(str, enum.Enum):
    INFO = "info"
    WARNING = "warning"
    ERROR = "error"


# ---------------------------------------------------------------------------
# 1. Identity & Registry
# ---------------------------------------------------------------------------


class User(Base):
    """System user account. Users are deactivated, never deleted, to preserve audit trails."""

    __tablename__ = "users"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    username: Mapped[str] = mapped_column(String(64), unique=True, nullable=False, index=True)
    full_name: Mapped[str] = mapped_column(String(128), nullable=False)
    email: Mapped[str | None] = mapped_column(String(255), unique=True, nullable=True)
    password_hash: Mapped[str] = mapped_column(String(255), nullable=False)
    role: Mapped[UserRole] = mapped_column(
        SAEnum(UserRole, name="user_role", native_enum=False),
        nullable=False,
        default=UserRole.VIEWER,
    )
    is_active: Mapped[bool] = mapped_column(Boolean, nullable=False, default=True)
    created_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True), nullable=False, default=utc_now
    )


class Facility(Base):
    """An oil & gas production facility (field, FPSO, platform, processing plant)."""

    __tablename__ = "facilities"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    code: Mapped[str] = mapped_column(String(32), unique=True, nullable=False, index=True)
    name: Mapped[str] = mapped_column(String(128), nullable=False)
    facility_type: Mapped[str | None] = mapped_column(String(64), nullable=True)
    default_oil_unit: Mapped[str] = mapped_column(String(24), nullable=False, default="stb/d")
    default_gas_unit: Mapped[str] = mapped_column(String(24), nullable=False, default="MMscf/d")
    default_water_unit: Mapped[str] = mapped_column(String(24), nullable=False, default="bwpd")
    timezone: Mapped[str] = mapped_column(String(64), nullable=False, default="UTC")
    is_active: Mapped[bool] = mapped_column(Boolean, nullable=False, default=True)
    created_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True), nullable=False, default=utc_now
    )


# ---------------------------------------------------------------------------
# 2. Provenance, Lineage & Quarantine (Staging)
# ---------------------------------------------------------------------------


class SourceDocument(Base):
    """Immutable metadata record for every uploaded daily operational report."""

    __tablename__ = "source_documents"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    facility_id: Mapped[int] = mapped_column(
        ForeignKey("facilities.id"), nullable=False, index=True
    )
    report_date: Mapped[date] = mapped_column(Date, nullable=False, index=True)
    original_filename: Mapped[str] = mapped_column(String(255), nullable=False)
    file_type: Mapped[FileType] = mapped_column(
        SAEnum(FileType, name="file_type", native_enum=False), nullable=False
    )
    sha256_hash: Mapped[str] = mapped_column(String(64), nullable=False, index=True)
    # Relative path inside the File Vault (e.g. "2026/12/<sha256>.xlsx")
    vault_path: Mapped[str] = mapped_column(String(512), nullable=False)
    size_bytes: Mapped[int] = mapped_column(Integer, nullable=False)

    revision_no: Mapped[int] = mapped_column(Integer, nullable=False, default=1)
    status: Mapped[DocumentStatus] = mapped_column(
        SAEnum(DocumentStatus, name="document_status", native_enum=False),
        nullable=False,
        default=DocumentStatus.UPLOADED,
    )
    supersedes_document_id: Mapped[int | None] = mapped_column(
        ForeignKey("source_documents.id"), nullable=True
    )
    uploaded_by_id: Mapped[int | None] = mapped_column(ForeignKey("users.id"), nullable=True)
    uploaded_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True), nullable=False, default=utc_now
    )
    notes: Mapped[str | None] = mapped_column(Text, nullable=True)

    facility: Mapped[Facility] = relationship()
    uploaded_by: Mapped[User | None] = relationship()

    __table_args__ = (
        UniqueConstraint(
            "facility_id",
            "report_date",
            "revision_no",
            name="uq_source_doc_facility_date_rev",
        ),
        Index("ix_source_doc_facility_date", "facility_id", "report_date"),
    )


class DataLineage(Base):
    """Exact origin receipt pointing back to a cell, table row, or PDF page/box."""

    __tablename__ = "data_lineage"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    source_document_id: Mapped[int] = mapped_column(
        ForeignKey("source_documents.id"), nullable=False, index=True
    )

    # e.g., "excel_cell" | "pdf_table_cell" | "pdf_text_region" | "ocr_region"
    location_type: Mapped[str] = mapped_column(String(32), nullable=False)
    sheet_name: Mapped[str | None] = mapped_column(String(128), nullable=True)
    cell_ref: Mapped[str | None] = mapped_column(String(64), nullable=True)  # e.g., "Oil!I33"
    page_number: Mapped[int | None] = mapped_column(Integer, nullable=True)
    table_name: Mapped[str | None] = mapped_column(String(128), nullable=True)
    row_index: Mapped[int | None] = mapped_column(Integer, nullable=True)
    col_index: Mapped[int | None] = mapped_column(Integer, nullable=True)
    bbox_json: Mapped[dict | None] = mapped_column(JSONType, nullable=True)

    # Exact raw value / formula as seen inside the source report.
    raw_value_text: Mapped[str | None] = mapped_column(Text, nullable=True)
    raw_unit: Mapped[str | None] = mapped_column(String(64), nullable=True)
    formula_text: Mapped[str | None] = mapped_column(Text, nullable=True)

    ocr_used: Mapped[bool] = mapped_column(Boolean, nullable=False, default=False)
    extraction_confidence: Mapped[float | None] = mapped_column(Float, nullable=True)

    created_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True), nullable=False, default=utc_now
    )


class StagingExtraction(Base):
    """Quarantine table holding extracted numerical values prior to main database approval.

    Rows are kept permanently even after approval/rejection so we can always compare
    what the extractor originally read against what a human approved or corrected.
    """

    __tablename__ = "staging_extractions"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    source_document_id: Mapped[int] = mapped_column(
        ForeignKey("source_documents.id"), nullable=False, index=True
    )
    lineage_id: Mapped[int] = mapped_column(
        ForeignKey("data_lineage.id"), nullable=False, index=True
    )

    target_table: Mapped[str] = mapped_column(String(64), nullable=False, index=True)
    entity_key: Mapped[str] = mapped_column(String(128), nullable=False, index=True)
    metric_name: Mapped[str] = mapped_column(String(128), nullable=False, index=True)
    report_date: Mapped[date] = mapped_column(Date, nullable=False, index=True)

    value_numeric: Mapped[float | None] = mapped_column(Float, nullable=True)
    value_text: Mapped[str | None] = mapped_column(Text, nullable=True)
    unit_raw: Mapped[str | None] = mapped_column(String(64), nullable=True)
    unit_standard: Mapped[str | None] = mapped_column(String(64), nullable=True)
    value_standard: Mapped[float | None] = mapped_column(Float, nullable=True)

    ocr_used: Mapped[bool] = mapped_column(Boolean, nullable=False, default=False)
    extraction_confidence: Mapped[float | None] = mapped_column(Float, nullable=True)

    # Filled when a newly uploaded report differs from an already-approved historical row.
    diff_from_current_value: Mapped[float | None] = mapped_column(Float, nullable=True)
    existing_record_id: Mapped[int | None] = mapped_column(Integer, nullable=True)

    review_status: Mapped[ReviewStatus] = mapped_column(
        SAEnum(ReviewStatus, name="review_status", native_enum=False),
        nullable=False,
        default=ReviewStatus.PENDING_REVIEW,
        index=True,
    )
    reviewed_by_id: Mapped[int | None] = mapped_column(ForeignKey("users.id"), nullable=True)
    reviewed_at: Mapped[datetime | None] = mapped_column(DateTime(timezone=True), nullable=True)
    review_comment: Mapped[str | None] = mapped_column(Text, nullable=True)
    corrected_value_numeric: Mapped[float | None] = mapped_column(Float, nullable=True)
    corrected_value_text: Mapped[str | None] = mapped_column(Text, nullable=True)

    created_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True), nullable=False, default=utc_now
    )

    flags: Mapped[list["ValidationFlag"]] = relationship(
        back_populates="staging_extraction", cascade="all, delete-orphan"
    )
    lineage: Mapped[DataLineage] = relationship()


class ValidationFlag(Base):
    """Records every validation rule triggered for a staged extraction item."""

    __tablename__ = "validation_flags"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    staging_extraction_id: Mapped[int] = mapped_column(
        ForeignKey("staging_extractions.id"), nullable=False, index=True
    )
    rule_code: Mapped[str] = mapped_column(String(64), nullable=False, index=True)
    severity: Mapped[FlagSeverity] = mapped_column(
        SAEnum(FlagSeverity, name="flag_severity", native_enum=False), nullable=False
    )
    message: Mapped[str] = mapped_column(Text, nullable=False)
    expected_value: Mapped[str | None] = mapped_column(String(128), nullable=True)
    actual_value: Mapped[str | None] = mapped_column(String(128), nullable=True)
    created_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True), nullable=False, default=utc_now
    )

    staging_extraction: Mapped[StagingExtraction] = relationship(back_populates="flags")


# ---------------------------------------------------------------------------
# 3. Approved Main Database (Versioned — Single Source of Truth)
# ---------------------------------------------------------------------------


class FieldDailyMetric(VersionedRecordMixin, Base):
    """Approved field-level daily metrics (oil, gas, water, forecast, storage, etc.)."""

    __tablename__ = "field_daily_metrics"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    facility_id: Mapped[int] = mapped_column(
        ForeignKey("facilities.id"), nullable=False, index=True
    )
    report_date: Mapped[date] = mapped_column(Date, nullable=False, index=True)
    metric_name: Mapped[str] = mapped_column(String(96), nullable=False, index=True)

    value_numeric: Mapped[float] = mapped_column(Float, nullable=False)
    unit_standard: Mapped[str] = mapped_column(String(32), nullable=False)
    raw_value_numeric: Mapped[float | None] = mapped_column(Float, nullable=True)
    raw_unit: Mapped[str | None] = mapped_column(String(32), nullable=True)

    __table_args__ = (
        Index(
            "ix_field_daily_current_lookup",
            "facility_id",
            "report_date",
            "metric_name",
            "is_current",
        ),
    )


class WellDailyMetric(VersionedRecordMixin, Base):
    """Approved daily production & operating metrics for an individual well."""

    __tablename__ = "well_daily_metrics"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    facility_id: Mapped[int] = mapped_column(
        ForeignKey("facilities.id"), nullable=False, index=True
    )
    report_date: Mapped[date] = mapped_column(Date, nullable=False, index=True)
    well_name: Mapped[str] = mapped_column(String(64), nullable=False, index=True)

    choke_pct: Mapped[float | None] = mapped_column(Float, nullable=True)
    online_hours: Mapped[float | None] = mapped_column(Float, nullable=True)
    zonal_icv_position: Mapped[str | None] = mapped_column(String(128), nullable=True)

    whp_psia: Mapped[float | None] = mapped_column(Float, nullable=True)
    wht_c: Mapped[float | None] = mapped_column(Float, nullable=True)
    bhp_psia: Mapped[float | None] = mapped_column(Float, nullable=True)
    bht_c: Mapped[float | None] = mapped_column(Float, nullable=True)

    reconciled_oil_stbd: Mapped[float | None] = mapped_column(Float, nullable=True)
    gas_mmscfd: Mapped[float | None] = mapped_column(Float, nullable=True)
    water_bwpd: Mapped[float | None] = mapped_column(Float, nullable=True)
    gor_scfstb: Mapped[float | None] = mapped_column(Float, nullable=True)
    water_cut_pct: Mapped[float | None] = mapped_column(Float, nullable=True)

    __table_args__ = (
        Index(
            "ix_well_daily_current_lookup",
            "facility_id",
            "report_date",
            "well_name",
            "is_current",
        ),
    )


class LossEvent(VersionedRecordMixin, Base):
    """Approved daily production loss entry (oil, gas, or deferred water)."""

    __tablename__ = "loss_events"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    facility_id: Mapped[int] = mapped_column(
        ForeignKey("facilities.id"), nullable=False, index=True
    )
    report_date: Mapped[date] = mapped_column(Date, nullable=False, index=True)
    fluid_type: Mapped[str] = mapped_column(String(16), nullable=False, index=True)  # oil|gas|water
    rank_no: Mapped[int | None] = mapped_column(Integer, nullable=True)

    loss_area: Mapped[str] = mapped_column(String(64), nullable=False, index=True)
    wells_affected: Mapped[str | None] = mapped_column(String(128), nullable=True)
    equipment_name: Mapped[str | None] = mapped_column(String(255), nullable=True)
    quantity: Mapped[float] = mapped_column(Float, nullable=False)
    unit: Mapped[str] = mapped_column(String(32), nullable=False)
    choke_pct: Mapped[float | None] = mapped_column(Float, nullable=True)
    category: Mapped[str] = mapped_column(String(32), nullable=False)  # Planned | Unplanned

    # Optional links to Track B verbatim notes (never rewritten or duplicated).
    reason_note_id: Mapped[int | None] = mapped_column(
        ForeignKey("operational_notes.id"), nullable=True
    )
    comments_note_id: Mapped[int | None] = mapped_column(
        ForeignKey("operational_notes.id"), nullable=True
    )

    __table_args__ = (
        Index(
            "ix_loss_events_current_lookup",
            "facility_id",
            "report_date",
            "fluid_type",
            "is_current",
        ),
    )


class EquipmentMetric(VersionedRecordMixin, Base):
    """Reserved approved table for future reports with equipment hours, availability & power."""

    __tablename__ = "equipment_metrics"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    facility_id: Mapped[int] = mapped_column(
        ForeignKey("facilities.id"), nullable=False, index=True
    )
    report_date: Mapped[date] = mapped_column(Date, nullable=False, index=True)
    equipment_tag: Mapped[str] = mapped_column(String(64), nullable=False, index=True)
    equipment_name: Mapped[str | None] = mapped_column(String(255), nullable=True)

    operating_hours: Mapped[float | None] = mapped_column(Float, nullable=True)
    availability_pct: Mapped[float | None] = mapped_column(Float, nullable=True)
    power_consumption: Mapped[float | None] = mapped_column(Float, nullable=True)
    power_unit: Mapped[str | None] = mapped_column(String(32), nullable=True)

    __table_args__ = (
        Index(
            "ix_equipment_metrics_current_lookup",
            "facility_id",
            "report_date",
            "equipment_tag",
            "is_current",
        ),
    )


# ---------------------------------------------------------------------------
# 4. Track B (Verbatim Written Notes) & Immutable Audit Log
# ---------------------------------------------------------------------------


class OperationalNote(Base):
    """Track B: verbatim operational descriptions preserved word-for-word forever.

    `raw_text` is protected by an ORM immutability guard so it cannot be altered
    or summarized in place. Any nicer formatting belongs in `display_text`.
    """

    __tablename__ = "operational_notes"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    facility_id: Mapped[int] = mapped_column(
        ForeignKey("facilities.id"), nullable=False, index=True
    )
    report_date: Mapped[date] = mapped_column(Date, nullable=False, index=True)
    source_document_id: Mapped[int] = mapped_column(
        ForeignKey("source_documents.id"), nullable=False, index=True
    )
    lineage_id: Mapped[int] = mapped_column(
        ForeignKey("data_lineage.id"), nullable=False, index=True
    )

    # e.g., "maintenance" | "equipment_issue" | "operating_change" | "loss_reason" | "general"
    category: Mapped[str] = mapped_column(String(64), nullable=False, index=True)
    section_name: Mapped[str | None] = mapped_column(String(128), nullable=True)
    well_name: Mapped[str | None] = mapped_column(String(64), nullable=True, index=True)
    equipment_tag: Mapped[str | None] = mapped_column(String(128), nullable=True, index=True)

    # Word-for-word original text — NEVER rewritten or summarized.
    raw_text: Mapped[str] = mapped_column(Text, nullable=False)
    sha256_text: Mapped[str] = mapped_column(String(64), nullable=False, index=True)
    # Optional cleaned copy solely for readable screen display.
    display_text: Mapped[str | None] = mapped_column(Text, nullable=True)

    created_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True), nullable=False, default=utc_now
    )


class AuditLog(Base):
    """Append-only immutable journal recording every upload, review, edit, and rule change."""

    __tablename__ = "audit_log"

    id: Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    actor_user_id: Mapped[int | None] = mapped_column(
        ForeignKey("users.id"), nullable=True, index=True
    )
    action: Mapped[str] = mapped_column(String(64), nullable=False, index=True)
    entity_type: Mapped[str] = mapped_column(String(64), nullable=False, index=True)
    entity_id: Mapped[int | None] = mapped_column(Integer, nullable=True, index=True)
    source_document_id: Mapped[int | None] = mapped_column(
        ForeignKey("source_documents.id"), nullable=True, index=True
    )
    reason: Mapped[str | None] = mapped_column(Text, nullable=True)
    before_json: Mapped[dict | None] = mapped_column(JSONType, nullable=True)
    after_json: Mapped[dict | None] = mapped_column(JSONType, nullable=True)
    created_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True), nullable=False, default=utc_now, index=True
    )


# ---------------------------------------------------------------------------
# Immutability Guards (Application-Level Safety Net)
# ---------------------------------------------------------------------------


@event.listens_for(AuditLog, "before_update")
def _prevent_audit_log_update(mapper, connection, target) -> None:
    raise ImmutabilityError("AuditLog records are append-only and cannot be modified.")


@event.listens_for(AuditLog, "before_delete")
def _prevent_audit_log_delete(mapper, connection, target) -> None:
    raise ImmutabilityError("AuditLog records are permanent and cannot be deleted.")


@event.listens_for(OperationalNote, "before_update")
def _prevent_verbatim_text_update(mapper, connection, target) -> None:
    state = inspect(target)
    if state.attrs.raw_text.history.has_changes():
        raise ImmutabilityError(
            "OperationalNote.raw_text must remain verbatim and cannot be modified."
        )
    if state.attrs.sha256_text.history.has_changes():
        raise ImmutabilityError(
            "OperationalNote.sha256_text cannot be modified."
        )


@event.listens_for(OperationalNote, "before_delete")
def _prevent_verbatim_note_delete(mapper, connection, target) -> None:
    raise ImmutabilityError("OperationalNote records are permanent and cannot be deleted.")
