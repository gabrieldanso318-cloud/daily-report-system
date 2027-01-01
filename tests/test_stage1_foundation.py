"""Verification tests for Stage 1 Foundation (schema, vault, versioning, immutability, roles)."""

from datetime import date
from pathlib import Path
import stat

import pytest
from sqlalchemy import inspect, select

from app.auth.security import has_permission, hash_password, verify_password
from app.db.models import (
    AuditLog,
    DataLineage,
    Facility,
    FieldDailyMetric,
    FileType,
    ImmutabilityError,
    OperationalNote,
    SourceDocument,
    User,
    UserRole,
)
from app.db.session import build_engine, build_session_factory, init_db, session_scope
from app.services.audit import sha256_text, supersede_with_new_version
from app.vault.file_vault import ImmutableFileVault

SAMPLE_XLSX = Path(
    "/home/antigravity/upload/3396e5b5-f20c-4475-ba8e-2a49bdde6e86/"
    "December_2026_Field_Production_Report.xlsx"
)
SAMPLE_PDF = Path(
    "/home/antigravity/upload/3396e5b5-f20c-4475-ba8e-2a49bdde6e86/"
    "December_2026_Field_Production_Report.pdf"
)

EXPECTED_TABLES = {
    "users",
    "facilities",
    "source_documents",
    "data_lineage",
    "staging_extractions",
    "validation_flags",
    "field_daily_metrics",
    "well_daily_metrics",
    "loss_events",
    "equipment_metrics",
    "operational_notes",
    "audit_log",
}


@pytest.fixture()
def db_session_factory(tmp_path: Path):
    db_file = tmp_path / "test_stage1.db"
    engine = build_engine(f"sqlite:///{db_file}")
    init_db(engine)
    yield engine, build_session_factory(engine)
    engine.dispose()


def test_all_12_tables_created(db_session_factory):
    engine, _ = db_session_factory
    actual_tables = set(inspect(engine).get_table_names())
    assert EXPECTED_TABLES.issubset(actual_tables)


def test_file_vault_archives_sample_reports_read_only(tmp_path: Path):
    vault = ImmutableFileVault(tmp_path / "vault")
    report_day = date(2026, 12, 31)

    xlsx_info = vault.store_file(SAMPLE_XLSX, report_day)
    pdf_info = vault.store_file(SAMPLE_PDF, report_day)

    assert not xlsx_info.already_existed
    assert not pdf_info.already_existed
    assert xlsx_info.relative_path.startswith("2026/12/")
    assert pdf_info.relative_path.endswith(".pdf")

    # Archived file must be read-only (no write bits).
    mode = xlsx_info.absolute_path.stat().st_mode
    assert not (mode & stat.S_IWUSR)
    assert not (mode & stat.S_IWGRP)
    assert not (mode & stat.S_IWOTH)

    # Re-uploading exact same file detects duplicate without overwriting.
    dup_info = vault.store_file(SAMPLE_XLSX, report_day)
    assert dup_info.already_existed
    assert dup_info.sha256_hash == xlsx_info.sha256_hash

    # Multi-year integrity verification passes for true hash, fails for altered hash.
    assert vault.verify_integrity(xlsx_info.relative_path, xlsx_info.sha256_hash)
    assert not vault.verify_integrity(xlsx_info.relative_path, "0" * 64)

    # Path traversal blocked.
    with pytest.raises(ValueError):
        vault.resolve_path("../../etc/passwd")


def test_versioned_history_and_traceability(db_session_factory):
    _, factory = db_session_factory

    with session_scope(factory) as session:
        user = User(
            username="reviewer1",
            full_name="Lead Reviewer",
            password_hash=hash_password("StrongPass123!"),
            role=UserRole.REVIEWER,
        )
        facility = Facility(code="SAMPLE-FPSO", name="Sample Offshore FPSO Field")
        session.add_all([user, facility])
        session.flush()

        doc_v1 = SourceDocument(
            facility_id=facility.id,
            report_date=date(2026, 12, 31),
            original_filename="December_2026_Field_Production_Report.xlsx",
            file_type=FileType.XLSX,
            sha256_hash="a" * 64,
            vault_path="2026/12/" + "a" * 64 + ".xlsx",
            size_bytes=23000,
            revision_no=1,
            uploaded_by_id=user.id,
        )
        session.add(doc_v1)
        session.flush()

        lin_v1 = DataLineage(
            source_document_id=doc_v1.id,
            location_type="excel_cell",
            sheet_name="Daily Data",
            cell_ref="Daily Data!D33",
            raw_value_text="78900",
            raw_unit="stb/d",
            formula_text="=ROUND(C33*Oil!$C$13,0)",
        )
        session.add(lin_v1)
        session.flush()

        m1 = FieldDailyMetric(
            facility_id=facility.id,
            report_date=date(2026, 12, 31),
            metric_name="reconciled_oil",
            value_numeric=78900.0,
            unit_standard="stb/d",
            raw_value_numeric=78900.0,
            raw_unit="stb/d",
            approval_type="auto_approved",
            approved_by_id=None,
            source_document_id=doc_v1.id,
            lineage_id=lin_v1.id,
        )
        supersede_with_new_version(
            session,
            previous_record=None,
            new_record=m1,
            actor_user_id=None,
            reason="Initial clean extraction",
            after_snapshot={"value": 78900.0},
        )

        # Simulate a revised report arriving weeks/years later.
        doc_v2 = SourceDocument(
            facility_id=facility.id,
            report_date=date(2026, 12, 31),
            original_filename="December_2026_Field_Production_Report_REV2.xlsx",
            file_type=FileType.XLSX,
            sha256_hash="b" * 64,
            vault_path="2026/12/" + "b" * 64 + ".xlsx",
            size_bytes=23100,
            revision_no=2,
            supersedes_document_id=doc_v1.id,
            uploaded_by_id=user.id,
        )
        session.add(doc_v2)
        session.flush()

        lin_v2 = DataLineage(
            source_document_id=doc_v2.id,
            location_type="excel_cell",
            sheet_name="Daily Data",
            cell_ref="Daily Data!D33",
            raw_value_text="79120",
            raw_unit="stb/d",
        )
        session.add(lin_v2)
        session.flush()

        m2 = FieldDailyMetric(
            facility_id=facility.id,
            report_date=date(2026, 12, 31),
            metric_name="reconciled_oil",
            value_numeric=79120.0,
            unit_standard="stb/d",
            raw_value_numeric=79120.0,
            raw_unit="stb/d",
            approval_type="human_approved",
            approved_by_id=user.id,
            source_document_id=doc_v2.id,
            lineage_id=lin_v2.id,
        )
        supersede_with_new_version(
            session,
            previous_record=m1,
            new_record=m2,
            actor_user_id=user.id,
            reason="Verified revised allocation factor from field team",
            before_snapshot={"value": 78900.0},
            after_snapshot={"value": 79120.0},
        )

    # Verify BOTH versions remain permanently accessible and linked.
    with session_scope(factory) as session:
        rows = list(
            session.scalars(
                select(FieldDailyMetric).order_by(FieldDailyMetric.version_no)
            )
        )
        assert len(rows) == 2
        assert rows[0].version_no == 1 and rows[0].is_current is False
        assert rows[0].value_numeric == 78900.0
        assert rows[1].version_no == 2 and rows[1].is_current is True
        assert rows[1].value_numeric == 79120.0
        assert rows[1].supersedes_id == rows[0].id

        logs = list(session.scalars(select(AuditLog).order_by(AuditLog.id)))
        assert [l.action for l in logs] == ["record_approved", "record_superseded"]


def test_audit_log_and_verbatim_notes_are_immutable(db_session_factory):
    _, factory = db_session_factory
    original_text = "Well shut in; hydraulic line diagnostics in progress"

    with session_scope(factory) as session:
        facility = Facility(code="SAMPLE-FPSO", name="Sample Offshore FPSO Field")
        session.add(facility)
        session.flush()

        doc = SourceDocument(
            facility_id=facility.id,
            report_date=date(2026, 12, 31),
            original_filename="report.xlsx",
            file_type=FileType.XLSX,
            sha256_hash="c" * 64,
            vault_path="2026/12/" + "c" * 64 + ".xlsx",
            size_bytes=100,
        )
        session.add(doc)
        session.flush()

        lin = DataLineage(
            source_document_id=doc.id,
            location_type="excel_cell",
            sheet_name="Oil",
            cell_ref="Oil!J46",
            raw_value_text=original_text,
        )
        session.add(lin)
        session.flush()

        note = OperationalNote(
            facility_id=facility.id,
            report_date=date(2026, 12, 31),
            source_document_id=doc.id,
            lineage_id=lin.id,
            category="loss_action",
            section_name="2.1.4 Top Daily Oil Losses",
            well_name="P-07",
            equipment_tag="DHSV",
            raw_text=original_text,
            sha256_text=sha256_text(original_text),
        )
        log = AuditLog(action="note_extracted", entity_type="operational_notes")
        session.add_all([note, log])
        session.flush()
        note_id, log_id = note.id, log.id

    # Changing raw_text must be blocked.
    with pytest.raises(ImmutabilityError):
        with session_scope(factory) as session:
            n = session.get(OperationalNote, note_id)
            n.raw_text = "Rewritten summary"

    # Updating display_text is allowed while raw_text remains verbatim.
    with session_scope(factory) as session:
        n = session.get(OperationalNote, note_id)
        n.display_text = "Well shut in — hydraulic line diagnostics in progress."

    with session_scope(factory) as session:
        n = session.get(OperationalNote, note_id)
        assert n.raw_text == original_text

    # Deleting OperationalNote must be blocked.
    with pytest.raises(ImmutabilityError):
        with session_scope(factory) as session:
            session.delete(session.get(OperationalNote, note_id))

    # Updating or deleting AuditLog must be blocked.
    with pytest.raises(ImmutabilityError):
        with session_scope(factory) as session:
            entry = session.get(AuditLog, log_id)
            entry.reason = "Tampered reason"

    with pytest.raises(ImmutabilityError):
        with session_scope(factory) as session:
            session.delete(session.get(AuditLog, log_id))


def test_passwords_and_4_role_permissions():
    h1 = hash_password("FieldOps2027!")
    h2 = hash_password("FieldOps2027!")
    assert h1 != h2  # unique random salt each time
    assert verify_password("FieldOps2027!", h1)
    assert not verify_password("WrongPass!", h1)

    with pytest.raises(ValueError):
        hash_password("short")

    # Viewer
    assert has_permission(UserRole.VIEWER, "view_data")
    assert not has_permission(UserRole.VIEWER, "upload_report")
    # Uploader
    assert has_permission(UserRole.UPLOADER, "upload_report")
    assert not has_permission(UserRole.UPLOADER, "review_flagged")
    # Reviewer
    assert has_permission(UserRole.REVIEWER, "review_flagged")
    assert has_permission(UserRole.REVIEWER, "approve_revision")
    assert not has_permission(UserRole.REVIEWER, "manage_users")
    # Admin
    assert has_permission(UserRole.ADMIN, "manage_users")
    assert has_permission(UserRole.ADMIN, "manage_rules")
