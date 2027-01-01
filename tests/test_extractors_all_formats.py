"""End-to-end verification across Excel, Digital PDF, Scanned PDF (OCR), and Track B notes."""

from datetime import date
from pathlib import Path

import pypdfium2 as pdfium
import pytest
from sqlalchemy import func, select

from app.db.models import (
    Facility,
    FieldDailyMetric,
    FileType,
    OperationalNote,
    StagingExtraction,
)
from app.db.session import build_engine, build_session_factory, init_db, session_scope
from app.extractors.pdf_classifier import classify_pdf
from app.extractors.registry import extract_report
from app.services.ingestion import ingest_report
from app.vault.file_vault import ImmutableFileVault

SAMPLE_XLSX = Path(
    "/home/antigravity/upload/3396e5b5-f20c-4475-ba8e-2a49bdde6e86/"
    "December_2026_Field_Production_Report.xlsx"
)
SAMPLE_PDF = Path(
    "/home/antigravity/upload/3396e5b5-f20c-4475-ba8e-2a49bdde6e86/"
    "December_2026_Field_Production_Report.pdf"
)


def _make_scanned_pdf(src_pdf: Path, dst_pdf: Path, page_numbers: list[int]) -> None:
    """Render selected pages of a digital PDF into an image-only PDF (zero text layer)."""
    doc = pdfium.PdfDocument(str(src_pdf))
    images = []
    try:
        for pno in page_numbers:
            bitmap = doc[pno - 1].render(scale=2.5)
            images.append(bitmap.to_pil().convert("RGB"))
    finally:
        doc.close()
    images[0].save(dst_pdf, "PDF", save_all=True, append_images=images[1:], resolution=180.0)


def test_digital_pdf_matches_excel_parity():
    xlsx_type, xlsx_res = extract_report("SAMPLE-FPSO", SAMPLE_XLSX)
    pdf_type, pdf_res = extract_report("SAMPLE-FPSO", SAMPLE_PDF)

    assert xlsx_type == FileType.XLSX
    assert pdf_type == FileType.PDF_DIGITAL
    assert xlsx_res.report_date == pdf_res.report_date == date(2026, 12, 31)

    # Identical canonical counts across Track A.
    assert len(xlsx_res.canonical_items) == len(pdf_res.canonical_items)

    # Compare every Daily Data value (31 days x 10 metrics) Excel vs Digital PDF.
    def daily_map(res):
        return {
            (i.report_date, i.metric_name): i.value_standard
            for i in res.canonical_items
            if i.target_table == "field_daily_metrics" and i.metric_name in {
                "tsc_oil_forecast", "metered_oil", "reconciled_oil",
                "produced_water", "water_injection", "gas_produced",
                "gas_injected", "gas_fuel", "gas_flare", "gas_export",
            }
        }

    assert daily_map(xlsx_res) == daily_map(pdf_res)

    # Verify equipment tag `S-4001` was NOT corrupted by PDF reading.
    pdf_equip = {
        i.value_text
        for i in pdf_res.canonical_items
        if i.target_table == "loss_events" and i.metric_name == "equipment_name"
    }
    assert "Produced water hydrocyclone (S-4001)" in pdf_equip

    # Verify Track B verbatim notes match word-for-word between Excel & Digital PDF.
    xlsx_raw_notes = sorted(n.raw_text for n in xlsx_res.notes)
    pdf_raw_notes = sorted(n.raw_text for n in pdf_res.notes)
    assert len(xlsx_raw_notes) == len(pdf_raw_notes)
    assert xlsx_raw_notes == pdf_raw_notes
    assert "Well shut in; hydraulic line diagnostics in progress" in pdf_raw_notes


def test_scanned_pdf_triggers_ocr_and_flags_every_value(tmp_path: Path):
    scanned_path = tmp_path / "scanned_report.pdf"
    # Render Page 3 (Top Daily Oil Losses) and Page 8 (Daily Data) as pure images.
    _make_scanned_pdf(SAMPLE_PDF, scanned_path, page_numbers=[3, 8])

    cls = classify_pdf(scanned_path)
    assert cls.file_type == FileType.PDF_SCANNED
    assert cls.scanned_pages == [1, 2]

    detected_type, ocr_res = extract_report("SAMPLE-FPSO", scanned_path)
    assert detected_type == FileType.PDF_SCANNED
    assert ocr_res.warnings  # Mandatory human-review OCR warning present.

    # Verbatim OCR page notes captured with ocr_used=True and valid confidence.
    assert len(ocr_res.notes) == 2
    assert all(n.lineage.ocr_used for n in ocr_res.notes)
    assert all((n.lineage.extraction_confidence or 0) > 0.5 for n in ocr_res.notes)

    # Every extracted structured number must carry ocr_used=True!
    assert len(ocr_res.items) >= 100  # Daily rows parsed from scanned page
    assert all(i.lineage.ocr_used for i in ocr_res.items)
    assert all(i.lineage.location_type == "ocr_region" for i in ocr_res.items)

    # Spot-check real OCR accuracy on 31-Dec-26 reconciled oil (78,900).
    dec31_oil = next(
        (
            i for i in ocr_res.items
            if i.report_date == date(2026, 12, 31) and i.metric_name == "reconciled_oil"
        ),
        None,
    )
    assert dec31_oil is not None
    assert dec31_oil.value_standard == 78900.0


def test_unified_ingestion_persists_track_a_and_track_b(tmp_path: Path):
    engine = build_engine(f"sqlite:///{tmp_path / 'all_formats.db'}")
    init_db(engine)
    factory = build_session_factory(engine)
    vault = ImmutableFileVault(tmp_path / "vault")

    with session_scope(factory) as session:
        session.add(Facility(code="SAMPLE-FPSO", name="Sample Offshore FPSO Field"))

    with session_scope(factory) as session:
        pdf_summary = ingest_report(
            session, vault, facility_code="SAMPLE-FPSO", source_path=SAMPLE_PDF
        )

    assert pdf_summary.file_type == "pdf_digital"
    assert pdf_summary.canonical_staged_count == 546
    assert pdf_summary.notes_stored_count > 60

    with session_scope(factory) as session:
        # Track A still strictly quarantined (nothing in approved main ledger yet).
        assert session.scalar(select(func.count(FieldDailyMetric.id))) == 0
        assert session.scalar(select(func.count(StagingExtraction.id))) == (
            pdf_summary.canonical_staged_count + pdf_summary.cross_check_count
        )
        # Track B verbatim notes stored & fingerprinted.
        assert session.scalar(select(func.count(OperationalNote.id))) == (
            pdf_summary.notes_stored_count
        )

    engine.dispose()
