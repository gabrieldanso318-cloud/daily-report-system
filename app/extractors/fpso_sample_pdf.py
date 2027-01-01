"""Digital PDF extractor for the SAMPLE-FPSO Daily Field Production Report.

Uses coordinate-based table extraction (`pdfplumber`) instead of plain-text/OCR dumps
so wrapped column headers, numbers, and equipment tags like `S-4001` remain intact.

Matches tables by **heading titles** rather than hardcoded page numbers, and emits
the exact same Track A (`items`) and Track B (`notes`) contracts as the Excel reader.
"""

from datetime import date, datetime
from pathlib import Path
import re
from typing import Any

import pdfplumber

from app.extractors.base import ExtractedItem, ExtractedNote, ExtractionResult, LineageInfo
from app.extractors.fpso_sample_excel import (
    _DAILY_DATA_COLUMNS,
    _FIELD_SUMMARY_CROSS_CHECKS,
    _GAS_SUMMARY_LABELS,
    _OIL_SUMMARY_LABELS,
    _WATER_SUMMARY_LABELS,
    _WELL_COLUMNS,
)
from app.extractors.text_categorizer import categorize_note

_REPORT_DATE_RE = re.compile(r"report date:\s*([0-9]{1,2}\s+[A-Za-z]+\s+[0-9]{4})", re.I)


def _norm(value: Any) -> str:
    if value is None:
        return ""
    return " ".join(str(value).replace("\n", " ").strip().split()).lower()


def _clean_structured_label(value: Any) -> str | None:
    """Join soft PDF column wraps for Track A identifiers like 'S-\\n4001' -> 'S-4001'.

    Never used on Track B verbatim `raw_text` or `data_lineage.raw_value_text`.
    """
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None
    # Rejoin hyphenated equipment tags split across wrapped PDF lines.
    text = re.sub(r"-\s*\n\s*", "-", text)
    return " ".join(text.split())


def _to_float(value: Any) -> float | None:
    if value is None:
        return None
    text = str(value).strip().replace(",", "").rstrip("%")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def _to_date(value: Any) -> date | None:
    if value is None:
        return None
    text = " ".join(str(value).replace("\n", " ").strip().split())
    for fmt in ("%d-%b-%y", "%d %B %Y", "%d %b %Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _bbox_dict(bbox: tuple[float, float, float, float] | None) -> dict | None:
    if bbox is None:
        return None
    return {
        "x0": round(float(bbox[0]), 2),
        "top": round(float(bbox[1]), 2),
        "x1": round(float(bbox[2]), 2),
        "bottom": round(float(bbox[3]), 2),
    }


def _pdf_lineage(
    *,
    page_number: int,
    table_name: str,
    row_index: int,
    col_index: int,
    raw_value_text: str | None,
    raw_unit: str | None = None,
    bbox: dict | None = None,
) -> LineageInfo:
    return LineageInfo(
        location_type="pdf_table_cell",
        page_number=page_number,
        table_name=table_name,
        row_index=row_index,
        col_index=col_index,
        bbox_json=bbox,
        raw_value_text=raw_value_text,
        raw_unit=raw_unit,
        ocr_used=False,
        extraction_confidence=1.0,
    )


class SampleFPSODigitalPDFExtractor:
    """Extracts Track A numbers & Track B verbatim notes from digital SAMPLE-FPSO PDFs."""

    name = "sample_fpso_pdf_digital_v1"
    facility_code = "SAMPLE-FPSO"

    def extract(self, file_path: Path) -> ExtractionResult:
        path = Path(file_path).resolve()
        if not path.is_file():
            raise FileNotFoundError(f"PDF report not found: {path}")

        with pdfplumber.open(path) as pdf:
            report_date = self._detect_report_date(pdf)
            result = ExtractionResult(
                facility_code=self.facility_code,
                report_date=report_date,
                extractor_name=self.name,
                file_type_detected="pdf_digital",
            )

            for page_idx, page in enumerate(pdf.pages, start=1):
                found_tables = page.find_tables()
                extracted_tables = page.extract_tables()

                for tbl_idx, rows in enumerate(extracted_tables):
                    if not rows or not rows[0]:
                        continue
                    bbox = _bbox_dict(found_tables[tbl_idx].bbox) if tbl_idx < len(found_tables) else None
                    first_cell = _norm(rows[0][0])

                    if "oil production summary" in first_cell:
                        self._extract_summary_table(
                            rows, page_idx, bbox, _OIL_SUMMARY_LABELS, "oil_summary", result
                        )
                    elif "gas production summary" in first_cell:
                        self._extract_summary_table(
                            rows, page_idx, bbox, _GAS_SUMMARY_LABELS, "gas_summary", result
                        )
                    elif "water production and injection summary" in first_cell:
                        self._extract_summary_table(
                            rows, page_idx, bbox, _WATER_SUMMARY_LABELS, "water_summary", result
                        )
                    elif "production wells" in first_cell:
                        self._extract_oil_wells(rows, page_idx, bbox, result)
                    elif "gas production by well" in first_cell:
                        self._extract_well_checks(rows, page_idx, bbox, "gas_by_well", result)
                    elif "water production by well" in first_cell:
                        self._extract_well_checks(rows, page_idx, bbox, "water_by_well", result)
                    elif "top daily oil losses" in first_cell:
                        self._extract_loss_table(rows, page_idx, bbox, "oil", result)
                    elif "top daily gas production losses" in first_cell:
                        self._extract_loss_table(rows, page_idx, bbox, "gas", result)
                    elif "top daily water production losses" in first_cell:
                        self._extract_loss_table(rows, page_idx, bbox, "water", result)
                    elif "daily data" in first_cell:
                        self._extract_daily_data(rows, page_idx, bbox, result)
                    elif first_cell == "loss area":
                        # Determine fluid type from page text heading.
                        page_title = _norm(page.extract_text() or "")
                        fluid = (
                            "water"
                            if "2.3 water" in page_title
                            else "gas"
                            if "2.2 gas" in page_title
                            else "oil"
                        )
                        self._extract_loss_pivot_checks(rows, page_idx, bbox, fluid, result)
                    elif first_cell == "parameter" or "tsc daily forecast" in first_cell or "avg oil production" in first_cell:
                        self._extract_field_summary_checks(rows, page_idx, bbox, result)

            return result

    def _detect_report_date(self, pdf: pdfplumber.PDF) -> date:
        for page in pdf.pages:
            text = page.extract_text() or ""
            match = _REPORT_DATE_RE.search(text)
            if match:
                parsed = _to_date(match.group(1))
                if parsed is not None:
                    return parsed
        raise ValueError("Could not detect report date from digital PDF.")

    def _extract_field_summary_checks(
        self, rows: list[list[str | None]], page_idx: int, bbox: dict | None, result: ExtractionResult
    ) -> None:
        for ri, row in enumerate(rows):
            if len(row) < 3:
                continue
            label = _norm(row[0])
            mapping = _FIELD_SUMMARY_CROSS_CHECKS.get(label)
            if mapping is None and "tsc daily forecast" in label:
                mapping = ("tsc_oil_forecast", "stb/d")
            if mapping is None:
                continue
            metric_name, default_unit = mapping
            raw_unit = (row[1] or default_unit).strip()
            raw_text = row[2]
            raw_val = _to_float(raw_text)
            if raw_val is None:
                continue
            result.items.append(
                ExtractedItem(
                    target_table="cross_check",
                    entity_key=f"field_summary:{self.facility_code}",
                    metric_name=metric_name,
                    report_date=result.report_date,
                    value_numeric=raw_val,
                    value_text=None,
                    unit_raw=raw_unit,
                    unit_standard=default_unit,
                    value_standard=raw_val,
                    lineage=_pdf_lineage(
                        page_number=page_idx,
                        table_name="field_summary",
                        row_index=ri,
                        col_index=2,
                        raw_value_text=raw_text,
                        raw_unit=raw_unit,
                        bbox=bbox,
                    ),
                )
            )

    def _extract_summary_table(
        self,
        rows: list[list[str | None]],
        page_idx: int,
        bbox: dict | None,
        label_map: dict[str, tuple[str, str, bool]],
        table_name: str,
        result: ExtractionResult,
    ) -> None:
        for ri, row in enumerate(rows[1:], start=1):
            if len(row) < 2:
                continue
            label = _norm(row[0])
            if label not in label_map:
                continue
            metric_name, unit, is_cross_check = label_map[label]
            raw_text = row[1]
            raw_val = _to_float(raw_text)
            result.items.append(
                ExtractedItem(
                    target_table="cross_check" if is_cross_check else "field_daily_metrics",
                    entity_key=f"{table_name}:{self.facility_code}" if is_cross_check else self.facility_code,
                    metric_name=metric_name,
                    report_date=result.report_date,
                    value_numeric=raw_val,
                    value_text=None,
                    unit_raw=unit,
                    unit_standard=unit,
                    value_standard=raw_val,  # PDF already prints percentages as "92.8%" -> 92.8
                    lineage=_pdf_lineage(
                        page_number=page_idx,
                        table_name=table_name,
                        row_index=ri,
                        col_index=1,
                        raw_value_text=raw_text,
                        raw_unit=unit,
                        bbox=bbox,
                    ),
                )
            )
            # Track B: verbatim note text in column 2 (preserved word-for-word).
            if len(row) >= 3 and row[2] and row[2].strip():
                raw_note = row[2]
                result.notes.append(
                    ExtractedNote(
                        category=categorize_note(raw_note, default_category="general"),
                        section_name=f"{table_name} ({(row[0] or '').strip()})",
                        report_date=result.report_date,
                        raw_text=raw_note,
                        lineage=_pdf_lineage(
                            page_number=page_idx,
                            table_name=f"{table_name}_notes",
                            row_index=ri,
                            col_index=2,
                            raw_value_text=raw_note,
                            bbox=bbox,
                        ),
                    )
                )

    def _extract_oil_wells(
        self, rows: list[list[str | None]], page_idx: int, bbox: dict | None, result: ExtractionResult
    ) -> None:
        if len(rows) < 3:
            return
        headers = rows[1]
        col_map: dict[int, tuple[str, str]] = {}
        icv_col: int | None = None
        for ci, hdr_raw in enumerate(headers[1:], start=1):
            hdr = _norm(hdr_raw)
            if "icv position" in hdr:
                icv_col = ci
                continue
            for prefix, mapping in _WELL_COLUMNS.items():
                if hdr.startswith(prefix):
                    col_map[ci] = mapping
                    break

        for ri, row in enumerate(rows[2:], start=2):
            if not row or not row[0]:
                continue
            well_name = row[0].strip()
            if _norm(well_name) == "field total":
                for ci, (metric_name, unit) in col_map.items():
                    if ci >= len(row):
                        continue
                    raw_val = _to_float(row[ci])
                    if raw_val is None:
                        continue
                    result.items.append(
                        ExtractedItem(
                            target_table="cross_check",
                            entity_key="well_field_total",
                            metric_name=metric_name,
                            report_date=result.report_date,
                            value_numeric=raw_val,
                            value_text=None,
                            unit_raw=unit,
                            unit_standard=unit,
                            value_standard=raw_val,
                            lineage=_pdf_lineage(
                                page_number=page_idx,
                                table_name="production_wells_total",
                                row_index=ri,
                                col_index=ci,
                                raw_value_text=row[ci],
                                raw_unit=unit,
                                bbox=bbox,
                            ),
                        )
                    )
                continue

            for ci, (metric_name, unit) in col_map.items():
                if ci >= len(row):
                    continue
                raw_val = _to_float(row[ci])
                result.items.append(
                    ExtractedItem(
                        target_table="well_daily_metrics",
                        entity_key=well_name,
                        metric_name=metric_name,
                        report_date=result.report_date,
                        value_numeric=raw_val,
                        value_text=None,
                        unit_raw=unit,
                        unit_standard=unit,
                        value_standard=raw_val,
                        lineage=_pdf_lineage(
                            page_number=page_idx,
                            table_name="production_wells",
                            row_index=ri,
                            col_index=ci,
                            raw_value_text=row[ci],
                            raw_unit=unit,
                            bbox=bbox,
                        ),
                    )
                )

            if icv_col is not None and icv_col < len(row) and row[icv_col]:
                raw_icv = row[icv_col]
                result.items.append(
                    ExtractedItem(
                        target_table="well_daily_metrics",
                        entity_key=well_name,
                        metric_name="zonal_icv_position",
                        report_date=result.report_date,
                        value_numeric=None,
                        value_text=raw_icv.strip(),
                        unit_raw=None,
                        unit_standard=None,
                        value_standard=None,
                        lineage=_pdf_lineage(
                            page_number=page_idx,
                            table_name="production_wells",
                            row_index=ri,
                            col_index=icv_col,
                            raw_value_text=raw_icv,
                            bbox=bbox,
                        ),
                    )
                )
                result.notes.append(
                    ExtractedNote(
                        category="operating_setting",
                        section_name="Production Wells (Zonal ICV Position)",
                        report_date=result.report_date,
                        raw_text=raw_icv,
                        well_name=well_name,
                        equipment_tag="Zonal ICV",
                        lineage=_pdf_lineage(
                            page_number=page_idx,
                            table_name="production_wells_icv",
                            row_index=ri,
                            col_index=icv_col,
                            raw_value_text=raw_icv,
                            bbox=bbox,
                        ),
                    )
                )

    def _extract_well_checks(
        self,
        rows: list[list[str | None]],
        page_idx: int,
        bbox: dict | None,
        table_name: str,
        result: ExtractionResult,
    ) -> None:
        if len(rows) < 3:
            return
        headers = rows[1]
        for ri, row in enumerate(rows[2:], start=2):
            if not row or not row[0]:
                continue
            well_name = row[0].strip()
            for ci, hdr_raw in enumerate(headers[1:], start=1):
                if ci >= len(row):
                    continue
                hdr = _norm(hdr_raw)
                raw_val = _to_float(row[ci])
                if raw_val is None:
                    continue
                if "gor" in hdr:
                    metric, unit = "gor_scfstb", "scf/stb"
                elif "water cut" in hdr:
                    metric, unit = "water_cut_pct", "%"
                elif "share of field gas" in hdr:
                    metric, unit = "share_of_field_gas_pct", "%"
                elif "share of field water" in hdr:
                    metric, unit = "share_of_field_water_pct", "%"
                else:
                    continue
                result.items.append(
                    ExtractedItem(
                        target_table="cross_check",
                        entity_key=f"{table_name}:{well_name}",
                        metric_name=metric,
                        report_date=result.report_date,
                        value_numeric=raw_val,
                        value_text=None,
                        unit_raw=unit,
                        unit_standard=unit,
                        value_standard=raw_val,
                        lineage=_pdf_lineage(
                            page_number=page_idx,
                            table_name=table_name,
                            row_index=ri,
                            col_index=ci,
                            raw_value_text=row[ci],
                            raw_unit=unit,
                            bbox=bbox,
                        ),
                    )
                )

    def _extract_loss_table(
        self,
        rows: list[list[str | None]],
        page_idx: int,
        bbox: dict | None,
        fluid_type: str,
        result: ExtractionResult,
    ) -> None:
        table_name = f"{fluid_type}_losses"
        for ri, row in enumerate(rows[2:], start=2):
            if len(row) < 7:
                continue
            label_total = _norm(row[4])
            if label_total == "total losses":
                raw_qty = row[5]
                unit_text = (row[6] or "").strip()
                result.items.append(
                    ExtractedItem(
                        target_table="cross_check",
                        entity_key=f"{fluid_type}_loss_total",
                        metric_name="total_losses",
                        report_date=result.report_date,
                        value_numeric=_to_float(raw_qty),
                        value_text=None,
                        unit_raw=unit_text,
                        unit_standard=unit_text,
                        value_standard=_to_float(raw_qty),
                        lineage=_pdf_lineage(
                            page_number=page_idx,
                            table_name=table_name,
                            row_index=ri,
                            col_index=5,
                            raw_value_text=raw_qty,
                            raw_unit=unit_text,
                            bbox=bbox,
                        ),
                    )
                )
                continue

            rank_num = _to_float(row[0])
            if rank_num is None:
                continue
            entity_key = f"{fluid_type}:rank-{int(rank_num)}"
            unit_text = (row[6] or "").strip()

            loss_fields = [
                (1, "loss_area", None, False),
                (2, "wells_affected", None, False),
                (3, "equipment_name", None, False),
                (5, "quantity", unit_text, True),
                (7, "choke_pct", "%", True),
                (8, "category", None, False),
            ]
            for ci, field_name, unit, is_numeric in loss_fields:
                if ci >= len(row):
                    continue
                raw_cell = row[ci]
                if is_numeric:
                    raw_num = _to_float(raw_cell)
                    if field_name == "choke_pct" and raw_num is None:
                        continue
                    result.items.append(
                        ExtractedItem(
                            target_table="loss_events",
                            entity_key=entity_key,
                            metric_name=field_name,
                            report_date=result.report_date,
                            value_numeric=raw_num,
                            value_text=None,
                            unit_raw=unit,
                            unit_standard=unit,
                            value_standard=raw_num,
                            lineage=_pdf_lineage(
                                page_number=page_idx,
                                table_name=table_name,
                                row_index=ri,
                                col_index=ci,
                                raw_value_text=raw_cell,
                                raw_unit=unit,
                                bbox=bbox,
                            ),
                        )
                    )
                else:
                    result.items.append(
                        ExtractedItem(
                            target_table="loss_events",
                            entity_key=entity_key,
                            metric_name=field_name,
                            report_date=result.report_date,
                            value_numeric=None,
                            value_text=_clean_structured_label(raw_cell),
                            unit_raw=None,
                            unit_standard=None,
                            value_standard=None,
                            lineage=_pdf_lineage(
                                page_number=page_idx,
                                table_name=table_name,
                                row_index=ri,
                                col_index=ci,
                                raw_value_text=raw_cell,
                                bbox=bbox,
                            ),
                        )
                    )

            # Track B: verbatim Reason for Loss (col 4) and Comments / Actions (col 9).
            well_txt = _clean_structured_label(row[2])
            equip_txt = _clean_structured_label(row[3])
            for ci, default_cat, label in (
                (4, "loss_reason", "Reason for Loss"),
                (9, "loss_action", "Comments / Actions"),
            ):
                if ci < len(row) and row[ci] and row[ci].strip():
                    raw_note = row[ci]
                    result.notes.append(
                        ExtractedNote(
                            category=categorize_note(raw_note, default_category=default_cat),
                            section_name=f"{fluid_type.title()} Losses ({label}, Rank {int(rank_num)})",
                            report_date=result.report_date,
                            raw_text=raw_note,
                            well_name=well_txt,
                            equipment_tag=equip_txt,
                            lineage=_pdf_lineage(
                                page_number=page_idx,
                                table_name=f"{table_name}_notes",
                                row_index=ri,
                                col_index=ci,
                                raw_value_text=raw_note,
                                bbox=bbox,
                            ),
                        )
                    )

    def _extract_loss_pivot_checks(
        self,
        rows: list[list[str | None]],
        page_idx: int,
        bbox: dict | None,
        fluid_type: str,
        result: ExtractionResult,
    ) -> None:
        for ri, row in enumerate(rows[1:], start=1):
            if len(row) < 4 or not row[0]:
                continue
            area_key = _norm(row[0]).replace(" ", "_")
            for ci, bucket in ((1, "planned"), (2, "unplanned"), (3, "total")):
                raw_val = _to_float(row[ci])
                if raw_val is None:
                    continue
                result.items.append(
                    ExtractedItem(
                        target_table="cross_check",
                        entity_key=f"{fluid_type}_loss_pivot:{area_key}",
                        metric_name=bucket,
                        report_date=result.report_date,
                        value_numeric=raw_val,
                        value_text=None,
                        unit_raw=None,
                        unit_standard=None,
                        value_standard=raw_val,
                        lineage=_pdf_lineage(
                            page_number=page_idx,
                            table_name=f"{fluid_type}_loss_pivot",
                            row_index=ri,
                            col_index=ci,
                            raw_value_text=row[ci],
                            bbox=bbox,
                        ),
                    )
                )

    def _extract_daily_data(
        self, rows: list[list[str | None]], page_idx: int, bbox: dict | None, result: ExtractionResult
    ) -> None:
        if len(rows) < 3:
            return
        headers = rows[1]
        col_map: dict[int, tuple[str, str]] = {}
        for ci, hdr_raw in enumerate(headers[1:], start=1):
            hdr = _norm(hdr_raw)
            for prefix, mapping in _DAILY_DATA_COLUMNS.items():
                if hdr.startswith(prefix):
                    col_map[ci] = mapping
                    break

        for ri, row in enumerate(rows[2:], start=2):
            if not row or not row[0]:
                continue
            row_date = _to_date(row[0])
            if row_date is None:
                continue
            for ci, (metric_name, unit) in col_map.items():
                if ci >= len(row):
                    continue
                raw_val = _to_float(row[ci])
                result.items.append(
                    ExtractedItem(
                        target_table="field_daily_metrics",
                        entity_key=self.facility_code,
                        metric_name=metric_name,
                        report_date=row_date,
                        value_numeric=raw_val,
                        value_text=None,
                        unit_raw=unit,
                        unit_standard=unit,
                        value_standard=raw_val,
                        lineage=_pdf_lineage(
                            page_number=page_idx,
                            table_name="daily_data",
                            row_index=ri,
                            col_index=ci,
                            raw_value_text=row[ci],
                            raw_unit=unit,
                            bbox=bbox,
                        ),
                    )
                )
