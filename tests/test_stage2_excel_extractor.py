"""Verification tests for Stage 2 Excel numerical extractor & vault-to-staging pipeline."""

from datetime import date
from pathlib import Path

import pytest
from sqlalchemy import func, select

from app.db.models import (
    AuditLog,
    DataLineage,
    Facility,
    FieldDailyMetric,
    LossEvent,
    ReviewStatus,
    SourceDocument,
    StagingExtraction,
    WellDailyMetric,
)
from app.db.session import build_engine, build_session_factory, init_db, session_scope
from app.extractors.fpso_sample_excel import SampleFPSOExcelExtractor
from app.services.ingestion import ingest_excel_report
from app.vault.file_vault import ImmutableFileVault

SAMPLE_XLSX = Path(
    "/home/antigravity/upload/3396e5b5-f20c-4475-ba8e-2a49bdde6e86/"
    "December_2026_Field_Production_Report.xlsx"
)


@pytest.fixture()
def stage2_env(tmp_path: Path):
    engine = build_engine(f"sqlite:///{tmp_path / 'stage2.db'}")
    init_db(engine)
    factory = build_session_factory(engine)
    vault = ImmutableFileVault(tmp_path / "vault")
    with session_scope(factory) as session:
        session.add(Facility(code="SAMPLE-FPSO", name="Sample Offshore FPSO Field"))
    yield factory, vault
    engine.dispose()


def test_extractor_reads_real_sample_workbook():
    extractor = SampleFPSOExcelExtractor()
    result = extractor.extract(SAMPLE_XLSX)

    assert result.report_date == date(2026, 12, 31)
    assert result.warnings == []

    # 31 days x 10 Daily Data metrics = 310 canonical rows from Daily Data alone.
    daily_reconciled = [
        i for i in result.canonical_items
        if i.target_table == "field_daily_metrics" and i.metric_name == "reconciled_oil"
    ]
    assert len(daily_reconciled) == 31
    dec31_oil = next(i for i in daily_reconciled if i.report_date == date(2026, 12, 31))
    assert dec31_oil.value_standard == 78900.0
    assert dec31_oil.lineage.cell_ref == "Daily Data!D33"
    assert dec31_oil.lineage.formula_text == "=ROUND(C33*Oil!$C$13,0)"

    # Percentage normalization: Excel decimal formatted as `0.0%` -> 92.8235 %
    oil_pct = next(
        i for i in result.canonical_items if i.metric_name == "oil_actual_vs_forecast_pct"
    )
    assert oil_pct.lineage.cell_ref == "Oil!C4"
    assert oil_pct.value_numeric == pytest.approx(0.9282352941, rel=1e-6)
    assert oil_pct.value_standard == pytest.approx(92.823529, rel=1e-5)

    # Hardcoded formula constant on Net Oil Onboard preserved in lineage.formula_text.
    net_onboard = next(i for i in result.canonical_items if i.metric_name == "net_oil_onboard")
    assert net_onboard.value_standard == 957800.0
    assert net_onboard.lineage.formula_text == "=C9-C14-6200"

    # Integer choke (%) stays 62.0 (never multiplied to 6200%).
    p01_choke = next(
        i for i in result.canonical_items
        if i.target_table == "well_daily_metrics"
        and i.entity_key == "P-01"
        and i.metric_name == "choke_pct"
    )
    assert p01_choke.value_standard == 62.0
    assert p01_choke.lineage.cell_ref == "Oil!B33"

    # All 8 wells present including shut-in P-07.
    well_names = {
        i.entity_key for i in result.canonical_items if i.target_table == "well_daily_metrics"
    }
    assert well_names == {f"P-0{n}" for n in range(1, 9)}

    # All 24 loss events (8 Oil + 8 Gas + 8 Water) extracted.
    loss_keys = {
        i.entity_key for i in result.canonical_items if i.target_table == "loss_events"
    }
    assert len(loss_keys) == 24

    # Cross-checks capture duplicates & totals without polluting canonical tables.
    cc_totals = [
        i for i in result.cross_check_items if i.metric_name == "total_losses"
    ]
    assert sorted((i.entity_key, i.value_standard) for i in cc_totals) == [
        ("gas_loss_total", 5.0),
        ("oil_loss_total", 6100.0),
        ("water_loss_total", 3000.0),
    ]
    well_total_oil = next(
        i for i in result.cross_check_items
        if i.entity_key == "well_field_total" and i.metric_name == "reconciled_oil_stbd"
    )
    assert well_total_oil.value_standard == 78900.0
    assert well_total_oil.lineage.cell_ref == "Oil!I41"


def test_ingestion_quarantines_data_and_deduplicates_reupload(stage2_env):
    factory, vault = stage2_env

    with session_scope(factory) as session:
        summary1 = ingest_excel_report(
            session,
            vault,
            facility_code="SAMPLE-FPSO",
            source_path=SAMPLE_XLSX,
        )
    assert not summary1.is_duplicate
    assert summary1.revision_no == 1
    assert summary1.canonical_staged_count > 450
    assert summary1.cross_check_count > 50

    with session_scope(factory) as session:
        # Strict Quarantine: NOTHING enters approved ledger tables yet!
        assert session.scalar(select(func.count(FieldDailyMetric.id))) == 0
        assert session.scalar(select(func.count(WellDailyMetric.id))) == 0
        assert session.scalar(select(func.count(LossEvent.id))) == 0

        # Every staged row is pending review and links to a real DataLineage receipt.
        pending_count = session.scalar(
            select(func.count(StagingExtraction.id)).where(
                StagingExtraction.review_status == ReviewStatus.PENDING_REVIEW
            )
        )
        lineage_count = session.scalar(select(func.count(DataLineage.id)))
        assert pending_count == summary1.canonical_staged_count + summary1.cross_check_count
        assert lineage_count == pending_count + summary1.notes_stored_count

        # Vault file integrity matches stored SourceDocument fingerprint.
        doc = session.get(SourceDocument, summary1.source_document_id)
        assert vault.verify_integrity(doc.vault_path, doc.sha256_hash)

    # Re-uploading exact same file skips duplicate staging and logs the event.
    with session_scope(factory) as session:
        summary2 = ingest_excel_report(
            session,
            vault,
            facility_code="SAMPLE-FPSO",
            source_path=SAMPLE_XLSX,
        )
    assert summary2.is_duplicate
    assert summary2.source_document_id == summary1.source_document_id

    with session_scope(factory) as session:
        actions = list(session.scalars(select(AuditLog.action).order_by(AuditLog.id)))
        assert actions == ["report_staged", "report_duplicate_skipped"]
