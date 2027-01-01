"""Vault-to-Staging ingestion service (Stage 2).

Flow:
1. Validate facility exists.
2. Run the registered extractor to read report date & Track A numerical items.
3. Archive the untouched original file in `ImmutableFileVault`.
4. Detect exact duplicates (same facility + same SHA-256 hash) without duplicating
   staging rows; otherwise assign `revision_no = latest + 1` linked to prior doc.
5. Persist every `DataLineage` receipt and `StagingExtraction` row (in
   `PENDING_REVIEW` state — NOTHING enters the approved main tables yet!).
6. Append an immutable `AuditLog` entry recording the upload.
"""

from dataclasses import dataclass
from pathlib import Path

from sqlalchemy import func, select
from sqlalchemy.orm import Session

from app.db.models import (
    DataLineage,
    DocumentStatus,
    Facility,
    FileType,
    ReviewStatus,
    SourceDocument,
    StagingExtraction,
)
from app.extractors.registry import get_extractor
from app.services.audit import log_audit_event
from app.vault.file_vault import ImmutableFileVault


@dataclass(frozen=True)
class IngestionSummary:
    """Plain-language summary returned after ingesting a single report."""

    source_document_id: int
    facility_code: str
    report_date: str
    revision_no: int
    sha256_hash: str
    vault_path: str
    is_duplicate: bool
    canonical_staged_count: int
    cross_check_count: int
    warnings: list[str]


def ingest_excel_report(
    session: Session,
    vault: ImmutableFileVault,
    *,
    facility_code: str,
    source_path: Path,
    uploaded_by_id: int | None = None,
    notes: str | None = None,
) -> IngestionSummary:
    """Archive an Excel report and stage all extracted Track A numbers with lineage."""
    facility = session.scalar(select(Facility).where(Facility.code == facility_code))
    if facility is None:
        raise LookupError(f"Unknown facility code: '{facility_code}'. Seed or register it first.")

    src = Path(source_path).resolve()
    if not src.is_file():
        raise FileNotFoundError(f"Report file not found: {src}")

    extractor = get_extractor(facility_code, FileType.XLSX)
    extraction = extractor.extract(src)

    # Archive the untouched original file using SHA-256 content addressing.
    stored = vault.store_file(src, extraction.report_date)

    # Duplicate guard: same facility + same exact bytes already ingested.
    existing_same_hash = session.scalar(
        select(SourceDocument).where(
            SourceDocument.facility_id == facility.id,
            SourceDocument.sha256_hash == stored.sha256_hash,
        )
    )
    if existing_same_hash is not None:
        log_audit_event(
            session,
            action="report_duplicate_skipped",
            entity_type="source_documents",
            entity_id=existing_same_hash.id,
            actor_user_id=uploaded_by_id,
            source_document_id=existing_same_hash.id,
            reason=f"Identical SHA-256 uploaded as '{src.name}'",
        )
        return IngestionSummary(
            source_document_id=existing_same_hash.id,
            facility_code=facility_code,
            report_date=existing_same_hash.report_date.isoformat(),
            revision_no=existing_same_hash.revision_no,
            sha256_hash=stored.sha256_hash,
            vault_path=existing_same_hash.vault_path,
            is_duplicate=True,
            canonical_staged_count=0,
            cross_check_count=0,
            warnings=extraction.warnings,
        )

    # Revision tracking: never overwrite an earlier report for the same facility & date.
    latest_rev = session.scalar(
        select(func.max(SourceDocument.revision_no)).where(
            SourceDocument.facility_id == facility.id,
            SourceDocument.report_date == extraction.report_date,
        )
    )
    next_rev = 1 if latest_rev is None else latest_rev + 1
    supersedes_doc = None
    if latest_rev is not None:
        supersedes_doc = session.scalar(
            select(SourceDocument).where(
                SourceDocument.facility_id == facility.id,
                SourceDocument.report_date == extraction.report_date,
                SourceDocument.revision_no == latest_rev,
            )
        )

    doc = SourceDocument(
        facility_id=facility.id,
        report_date=extraction.report_date,
        original_filename=src.name,
        file_type=FileType.XLSX,
        sha256_hash=stored.sha256_hash,
        vault_path=stored.relative_path,
        size_bytes=stored.size_bytes,
        revision_no=next_rev,
        status=DocumentStatus.PENDING_REVIEW,
        supersedes_document_id=supersedes_doc.id if supersedes_doc else None,
        uploaded_by_id=uploaded_by_id,
        notes=notes,
    )
    session.add(doc)
    session.flush()

    canonical_count = 0
    cross_check_count = 0

    for item in extraction.items:
        lin = item.lineage
        lineage_row = DataLineage(
            source_document_id=doc.id,
            location_type=lin.location_type,
            sheet_name=lin.sheet_name,
            cell_ref=lin.cell_ref,
            page_number=lin.page_number,
            table_name=lin.table_name,
            row_index=lin.row_index,
            col_index=lin.col_index,
            bbox_json=lin.bbox_json,
            raw_value_text=lin.raw_value_text,
            raw_unit=lin.raw_unit,
            formula_text=lin.formula_text,
            ocr_used=lin.ocr_used,
            extraction_confidence=lin.extraction_confidence,
        )
        session.add(lineage_row)
        session.flush()

        staging_row = StagingExtraction(
            source_document_id=doc.id,
            lineage_id=lineage_row.id,
            target_table=item.target_table,
            entity_key=item.entity_key,
            metric_name=item.metric_name,
            report_date=item.report_date,
            value_numeric=item.value_numeric,
            value_text=item.value_text,
            unit_raw=item.unit_raw,
            unit_standard=item.unit_standard,
            value_standard=item.value_standard,
            ocr_used=lin.ocr_used,
            extraction_confidence=lin.extraction_confidence,
            # Every row waits in Quarantine until Stage 3 Validation + Gate runs.
            review_status=ReviewStatus.PENDING_REVIEW,
        )
        session.add(staging_row)

        if item.target_table == "cross_check":
            cross_check_count += 1
        else:
            canonical_count += 1

    log_audit_event(
        session,
        action="report_staged",
        entity_type="source_documents",
        entity_id=doc.id,
        actor_user_id=uploaded_by_id,
        source_document_id=doc.id,
        reason=(
            f"Extracted via {extraction.extractor_name}: "
            f"{canonical_count} canonical items, {cross_check_count} cross-checks"
        ),
        after={
            "filename": src.name,
            "sha256": stored.sha256_hash,
            "revision_no": next_rev,
            "canonical_count": canonical_count,
            "cross_check_count": cross_check_count,
        },
    )

    return IngestionSummary(
        source_document_id=doc.id,
        facility_code=facility_code,
        report_date=extraction.report_date.isoformat(),
        revision_no=next_rev,
        sha256_hash=stored.sha256_hash,
        vault_path=stored.relative_path,
        is_duplicate=False,
        canonical_staged_count=canonical_count,
        cross_check_count=cross_check_count,
        warnings=extraction.warnings,
    )
