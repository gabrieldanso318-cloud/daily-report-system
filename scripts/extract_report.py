"""Standalone CLI to extract ANY daily report (Excel, Digital PDF, or Scanned PDF).

Usage (from daily_report_system/):
    .venv/bin/python -m scripts.extract_report path/to/report.xlsx
    .venv/bin/python -m scripts.extract_report path/to/report.pdf --json out.json
"""

import argparse
from collections import Counter
from dataclasses import asdict
from datetime import date
import json
from pathlib import Path

from app.extractors.registry import extract_report


def _json_default(obj):
    if isinstance(obj, date):
        return obj.isoformat()
    raise TypeError(f"Not JSON serializable: {type(obj)}")


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Extract Track A numerical items & Track B verbatim notes from Excel/PDF."
    )
    parser.add_argument("report_path", type=Path, help="Path to .xlsx or .pdf report.")
    parser.add_argument("--facility", default="SAMPLE-FPSO", help="Facility code.")
    parser.add_argument("--json", dest="json_out", type=Path, help="Optional JSON output path.")
    args = parser.parse_args()

    file_type, result = extract_report(args.facility, args.report_path)
    print(f"=== Extraction Result: {args.report_path.name} ===")
    print(f"Detected Type : {file_type.value}")
    print(f"Extractor     : {result.extractor_name}")
    print(f"Facility      : {result.facility_code}")
    print(f"Report Date   : {result.report_date.isoformat()}")
    print(f"Track A Items : {len(result.canonical_items)} canonical, {len(result.cross_check_items)} cross-checks")
    print(f"Track B Notes : {len(result.notes)} verbatim operational notes")
    if result.warnings:
        print(f"Warnings      : {result.warnings}")

    print("\nTrack A Breakdown:")
    for tbl, cnt in sorted(Counter(i.target_table for i in result.items).items()):
        print(f"  - {tbl:22s}: {cnt}")

    print("\nTrack B Categories:")
    for cat, cnt in sorted(Counter(n.category for n in result.notes).items()):
        print(f"  - {cat:22s}: {cnt}")

    print("\nSample Track B Verbatim Notes:")
    for note in result.notes[:5]:
        loc = note.lineage.cell_ref or f"Page {note.lineage.page_number}"
        print(f"  [{note.category}] ({loc}) {note.raw_text!r}")

    if args.json_out:
        payload = {
            "facility_code": result.facility_code,
            "file_type_detected": result.file_type_detected,
            "extractor_name": result.extractor_name,
            "report_date": result.report_date.isoformat(),
            "warnings": result.warnings,
            "items": [asdict(i) for i in result.items],
            "notes": [asdict(n) for n in result.notes],
        }
        args.json_out.parent.mkdir(parents=True, exist_ok=True)
        args.json_out.write_text(json.dumps(payload, indent=2, default=_json_default), encoding="utf-8")
        print(f"\nFull JSON written to: {args.json_out}")


if __name__ == "__main__":
    main()
