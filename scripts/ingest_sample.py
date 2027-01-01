"""CLI helper to run Stage 2 ingestion against an Excel daily report.

Usage (from daily_report_system/):
    .venv/bin/python -m scripts.ingest_sample \
        /path/to/December_2026_Field_Production_Report.xlsx
"""

import argparse
from collections import Counter
from pathlib import Path

from sqlalchemy import select

from app.config import get_settings
from app.db.models import DataLineage, StagingExtraction
from app.db.session import build_engine, build_session_factory, init_db, session_scope
from app.services.ingestion import ingest_excel_report
from app.vault.file_vault import ImmutableFileVault


def main() -> None:
    parser = argparse.ArgumentParser(description="Archive and stage an Excel daily report.")
    parser.add_argument("excel_path", type=Path, help="Path to the .xlsx daily report.")
    parser.add_argument("--facility", default="SAMPLE-FPSO", help="Facility code.")
    args = parser.parse_args()

    settings = get_settings()
    engine = build_engine(settings.database_url)
    init_db(engine)
    factory = build_session_factory(engine)
    vault = ImmutableFileVault(settings.resolved_vault_dir())

    with session_scope(factory) as session:
        summary = ingest_excel_report(
            session,
            vault,
            facility_code=args.facility,
            source_path=args.excel_path,
        )
        print("=== Ingestion Summary ===")
        print(f"Document ID : {summary.source_document_id}")
        print(f"Facility    : {summary.facility_code}")
        print(f"Report Date : {summary.report_date} (Rev {summary.revision_no})")
        print(f"Duplicate?  : {summary.is_duplicate}")
        print(f"Vault Path  : {summary.vault_path}")
        print(f"SHA-256     : {summary.sha256_hash}")
        print(f"Staged      : {summary.canonical_staged_count} canonical, {summary.cross_check_count} cross-checks")
        if summary.warnings:
            print(f"Warnings    : {summary.warnings}")

        if not summary.is_duplicate:
            rows = list(
                session.scalars(
                    select(StagingExtraction).where(
                        StagingExtraction.source_document_id == summary.source_document_id
                    )
                )
            )
            counts = Counter(r.target_table for r in rows)
            print("\nBreakdown by target_table:")
            for tbl, cnt in sorted(counts.items()):
                print(f"  - {tbl:22s}: {cnt}")

            print("\nSample Lineage Receipts:")
            samples = session.execute(
                select(StagingExtraction, DataLineage)
                .join(DataLineage, StagingExtraction.lineage_id == DataLineage.id)
                .where(
                    StagingExtraction.source_document_id == summary.source_document_id,
                    StagingExtraction.metric_name.in_(
                        ["reconciled_oil", "net_oil_onboard", "oil_actual_vs_forecast_pct", "choke_pct"]
                    ),
                )
                .limit(6)
            ).all()
            for st, lin in samples:
                print(
                    f"  {st.target_table}.{st.metric_name} [{st.entity_key} | {st.report_date}] "
                    f"= {st.value_standard} {st.unit_standard or ''}  "
                    f"<- {lin.cell_ref} (raw={lin.raw_value_text!r}, formula={lin.formula_text!r})"
                )


if __name__ == "__main__":
    main()
