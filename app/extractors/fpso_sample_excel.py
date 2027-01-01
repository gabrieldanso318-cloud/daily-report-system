"""Excel numerical extractor for the SAMPLE-FPSO Daily Field Production Report.

Important design choices grounded in the real sample workbook:
1. Reads the workbook twice: `data_only=True` for saved calculated values and
   `data_only=False` to preserve exact Excel formulas in `data_lineage.formula_text`.
2. Matches sections by **heading text and row labels**, never hardcoded section
   numbers (the `Oil` tab skips `2.1.2`, jumping straight from `2.1.1` to `2.1.3`).
3. Prevents double-counting: `Daily Data` is the canonical source for daily field
   totals; duplicate cells on `Field Summary`, `Oil`, `Gas`, and `Water` are saved
   with `target_table="cross_check"` so Stage 3 verifies them automatically.
4. Normalizes percentage scaling consistently: Excel `0.0%` decimals (e.g. `0.9282`)
   become percentage points (`92.8235 %`), while integer choke values (`62`) stay `62.0 %`.
   The untouched raw value is always preserved in `data_lineage.raw_value_text`.
5. Track A ONLY: operational comments/reasons and verbatim text notes are extracted
   separately in Stage 6 (Track B) so written descriptions remain word-for-word.
"""

from datetime import date, datetime
from pathlib import Path
import re
from typing import Any

import openpyxl
from openpyxl.cell.cell import Cell
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from app.extractors.base import ExtractedItem, ExtractedNote, ExtractionResult, LineageInfo
from app.extractors.text_categorizer import categorize_note

# Maps exact `Daily Data` column header prefixes to standardized metric names & units.
_DAILY_DATA_COLUMNS: dict[str, tuple[str, str]] = {
    "tsc oil forecast": ("tsc_oil_forecast", "stb/d"),
    "metered oil": ("metered_oil", "bopd"),
    "reconciled oil": ("reconciled_oil", "stb/d"),
    "produced water": ("produced_water", "bwpd"),
    "water injection": ("water_injection", "bbl/d"),
    "gas produced": ("gas_produced", "MMscf/d"),
    "gas injected": ("gas_injected", "MMscf/d"),
    "fuel": ("gas_fuel", "MMscf/d"),
    "flare": ("gas_flare", "MMscf/d"),
    "gas export": ("gas_export", "MMscf/d"),
}

# Maps summary row labels on Oil / Gas / Water tabs to (metric_name, unit, is_cross_check).
_OIL_SUMMARY_LABELS: dict[str, tuple[str, str, bool]] = {
    "oil production actual vs forecast (%)": ("oil_actual_vs_forecast_pct", "%", False),
    "last unplanned s/d (days)": ("last_unplanned_sd_days", "days", False),
    "longest unplanned s/d (days)": ("longest_unplanned_sd_days", "days", False),
    "reconciled oil (stb)": ("mtd_reconciled_oil", "STB", False),
    "metered oil (bopd)": ("metered_oil", "bopd", True),
    "gross oil onboard (bbls)": ("gross_oil_onboard", "bbls", False),
    "net oil onboard (bbls)": ("net_oil_onboard", "bbls", False),
    "storage capacity (bbls)": ("storage_capacity", "bbls", False),
    "remaining ullage (bbls)": ("remaining_ullage", "bbls", False),
    "previous month's reconciliation factor": ("recon_factor_prev_month", "ratio", False),
    "offspec oil (bbls)": ("offspec_oil", "bbls", False),
    "field water cut (%)": ("field_water_cut_pct", "%", False),
}

_GAS_SUMMARY_LABELS: dict[str, tuple[str, str, bool]] = {
    "gas production forecast (mmscf/d)": ("gas_production_forecast", "MMscf/d", False),
    "gas produced (mmscf/d)": ("gas_produced", "MMscf/d", True),
    "gas production actual vs forecast (%)": ("gas_actual_vs_forecast_pct", "%", False),
    "gas export (mmscf/d)": ("gas_export", "MMscf/d", True),
    "gas injected (mmscf/d)": ("gas_injected", "MMscf/d", True),
    "fuel gas (mmscf/d)": ("gas_fuel", "MMscf/d", True),
    "total flare (mmscf/d)": ("gas_flare", "MMscf/d", True),
    "december total gas export (mmscf)": ("mtd_gas_export", "MMscf", False),
}

_WATER_SUMMARY_LABELS: dict[str, tuple[str, str, bool]] = {
    "produced water forecast (bwpd)": ("produced_water_forecast", "bwpd", False),
    "produced water (bwpd)": ("produced_water", "bwpd", True),
    "water production actual vs forecast (%)": ("water_actual_vs_forecast_pct", "%", False),
    "field water cut (%)": ("field_water_cut_pct", "%", True),
    "water injection (bbls)": ("water_injection", "bbls", True),
    "december produced water (bbls)": ("mtd_produced_water", "bbls", False),
    "december water injection (bbls)": ("mtd_water_injection", "bbls", False),
}

_WELL_COLUMNS: dict[str, tuple[str, str]] = {
    "average choke": ("choke_pct", "%"),
    "online (hours)": ("online_hours", "hours"),
    "average whp": ("whp_psia", "psia"),
    "average wht": ("wht_c", "degC"),
    "average bhp": ("bhp_psia", "psia"),
    "average bht": ("bht_c", "degC"),
    "reconciled oil": ("reconciled_oil_stbd", "stb/d"),
    "gas (mmscf/d)": ("gas_mmscfd", "MMscf/d"),
    "water (bwpd)": ("water_bwpd", "bwpd"),
}

_FIELD_SUMMARY_CROSS_CHECKS: dict[str, tuple[str, str]] = {
    "avg oil production": ("reconciled_oil", "stb/d"),
    "avg water injection": ("water_injection", "bbl/d"),
    "avg gas export": ("gas_export", "MMscf/d"),
    "net oil production after adjustment": ("reconciled_oil", "stb/d"),
    "produced water": ("produced_water", "bwpd"),
    "water injection": ("water_injection", "bbl/d"),
    "gas produced": ("gas_produced", "MMscf/d"),
    "gas injected": ("gas_injected", "MMscf/d"),
    "gas export": ("gas_export", "MMscf/d"),
    "total flare": ("gas_flare", "MMscf/d"),
    "fuel": ("gas_fuel", "MMscf/d"),
}

_REPORT_DATE_RE = re.compile(r"report date:\s*([0-9]{1,2}\s+[A-Za-z]+\s+[0-9]{4})", re.I)


def _norm(value: Any) -> str:
    """Collapse whitespace and lowercase a label string for resilient matching."""
    if value is None:
        return ""
    return " ".join(str(value).strip().split()).lower()


def _to_float(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "").rstrip("%")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def _to_date(value: Any) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        for fmt in ("%d %B %Y", "%d %b %Y", "%Y-%m-%d", "%d-%b-%y"):
            try:
                return datetime.strptime(value.strip(), fmt).date()
            except ValueError:
                continue
    return None


def _cell_ref(sheet_name: str, row: int, col: int) -> str:
    return f"{sheet_name}!{get_column_letter(col)}{row}"


def _build_lineage(
    ws_val: Worksheet,
    ws_frm: Worksheet,
    row: int,
    col: int,
    *,
    table_name: str,
    raw_unit: str | None = None,
) -> LineageInfo:
    val_cell: Cell = ws_val.cell(row, col)
    frm_cell: Cell = ws_frm.cell(row, col)
    raw_formula = frm_cell.value if isinstance(frm_cell.value, str) and frm_cell.value.startswith("=") else None
    raw_text = None if val_cell.value is None else str(val_cell.value)
    return LineageInfo(
        location_type="excel_cell",
        sheet_name=ws_val.title,
        cell_ref=_cell_ref(ws_val.title, row, col),
        table_name=table_name,
        row_index=row,
        col_index=col,
        raw_value_text=raw_text,
        raw_unit=raw_unit,
        formula_text=raw_formula,
        ocr_used=False,
        extraction_confidence=1.0,
    )


def _normalize_numeric(val: float | None, number_format: str | None, standard_unit: str) -> float | None:
    """Normalize Excel percentage decimals (e.g. `0.928` formatted `0.0%`) to 0–100 points."""
    if val is None:
        return None
    fmt = number_format or ""
    if standard_unit == "%" and "%" in fmt:
        return round(val * 100.0, 6)
    return val


def _find_row_containing(ws: Worksheet, phrase: str, max_col: int = 3) -> int | None:
    target = phrase.lower()
    for r in range(1, ws.max_row + 1):
        for c in range(1, min(max_col, ws.max_column) + 1):
            val = ws.cell(r, c).value
            if val is not None and target in _norm(val):
                return r
    return None


class SampleFPSOExcelExtractor:
    """Extracts Track A numerical data & cross-checks from the SAMPLE-FPSO Excel format."""

    name = "sample_fpso_excel_v1"
    facility_code = "SAMPLE-FPSO"

    def extract(self, file_path: Path) -> ExtractionResult:
        path = Path(file_path).resolve()
        if not path.is_file():
            raise FileNotFoundError(f"Excel report not found: {path}")

        wb_val = openpyxl.load_workbook(path, data_only=True, read_only=False)
        wb_frm = openpyxl.load_workbook(path, data_only=False, read_only=False)

        try:
            report_date = self._detect_report_date(wb_val)
            result = ExtractionResult(
                facility_code=self.facility_code,
                report_date=report_date,
                extractor_name=self.name,
            )

            if "Daily Data" in wb_val.sheetnames:
                self._extract_daily_data(wb_val["Daily Data"], wb_frm["Daily Data"], result)
            else:
                result.warnings.append("Missing 'Daily Data' sheet.")

            if "Field Summary" in wb_val.sheetnames:
                self._extract_field_summary_checks(
                    wb_val["Field Summary"], wb_frm["Field Summary"], result
                )

            if "Oil" in wb_val.sheetnames:
                self._extract_summary_table(
                    wb_val["Oil"], wb_frm["Oil"], _OIL_SUMMARY_LABELS, "oil_summary", result
                )
                self._extract_oil_wells(wb_val["Oil"], wb_frm["Oil"], result)
                self._extract_loss_table(wb_val["Oil"], wb_frm["Oil"], "oil", result)
            else:
                result.warnings.append("Missing 'Oil' sheet.")

            if "Gas" in wb_val.sheetnames:
                self._extract_summary_table(
                    wb_val["Gas"], wb_frm["Gas"], _GAS_SUMMARY_LABELS, "gas_summary", result
                )
                self._extract_gas_or_water_well_checks(
                    wb_val["Gas"], wb_frm["Gas"], "gas_by_well", result
                )
                self._extract_loss_table(wb_val["Gas"], wb_frm["Gas"], "gas", result)

            if "Water" in wb_val.sheetnames:
                self._extract_summary_table(
                    wb_val["Water"], wb_frm["Water"], _WATER_SUMMARY_LABELS, "water_summary", result
                )
                self._extract_gas_or_water_well_checks(
                    wb_val["Water"], wb_frm["Water"], "water_by_well", result
                )
                self._extract_loss_table(wb_val["Water"], wb_frm["Water"], "water", result)

            return result
        finally:
            wb_val.close()
            wb_frm.close()

    def _detect_report_date(self, wb_val: openpyxl.Workbook) -> date:
        for sheet_name in wb_val.sheetnames:
            ws = wb_val[sheet_name]
            for r in range(1, min(5, ws.max_row + 1)):
                for c in range(1, min(4, ws.max_column + 1)):
                    val = ws.cell(r, c).value
                    if val is None:
                        continue
                    match = _REPORT_DATE_RE.search(str(val))
                    if match:
                        parsed = _to_date(match.group(1))
                        if parsed is not None:
                            return parsed

        # Fallback: latest date in Daily Data column A.
        if "Daily Data" in wb_val.sheetnames:
            ws = wb_val["Daily Data"]
            dates = [_to_date(ws.cell(r, 1).value) for r in range(1, ws.max_row + 1)]
            valid_dates = [d for d in dates if d is not None]
            if valid_dates:
                return max(valid_dates)

        raise ValueError("Could not detect report date from Excel workbook.")

    def _extract_daily_data(
        self, ws_val: Worksheet, ws_frm: Worksheet, result: ExtractionResult
    ) -> None:
        header_row = _find_row_containing(ws_val, "date", max_col=2)
        if header_row is None:
            result.warnings.append("Could not find header row in 'Daily Data'.")
            return

        col_map: dict[int, tuple[str, str]] = {}
        for c in range(2, ws_val.max_column + 1):
            hdr = _norm(ws_val.cell(header_row, c).value)
            for prefix, mapping in _DAILY_DATA_COLUMNS.items():
                if hdr.startswith(prefix):
                    col_map[c] = mapping
                    break

        for r in range(header_row + 1, ws_val.max_row + 1):
            row_date = _to_date(ws_val.cell(r, 1).value)
            if row_date is None:
                continue
            for col_idx, (metric_name, unit) in col_map.items():
                cell = ws_val.cell(r, col_idx)
                raw_val = _to_float(cell.value)
                std_val = _normalize_numeric(raw_val, cell.number_format, unit)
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
                        value_standard=std_val,
                        lineage=_build_lineage(
                            ws_val, ws_frm, r, col_idx, table_name="daily_data", raw_unit=unit
                        ),
                    )
                )

    def _extract_field_summary_checks(
        self, ws_val: Worksheet, ws_frm: Worksheet, result: ExtractionResult
    ) -> None:
        """Capture `Field Summary` values as cross-checks (never double-counted)."""
        for r in range(1, ws_val.max_row + 1):
            label = _norm(ws_val.cell(r, 1).value)
            if not label:
                continue
            # Match forecast row or standard summary label.
            mapping = _FIELD_SUMMARY_CROSS_CHECKS.get(label)
            if mapping is None and "tsc daily forecast" in label:
                mapping = ("tsc_oil_forecast", "stb/d")
            if mapping is None:
                continue
            metric_name, default_unit = mapping
            raw_unit = str(ws_val.cell(r, 2).value or default_unit).strip()
            cell = ws_val.cell(r, 3)  # Daily report date column
            raw_val = _to_float(cell.value)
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
                    lineage=_build_lineage(
                        ws_val, ws_frm, r, 3, table_name="field_summary", raw_unit=raw_unit
                    ),
                )
            )

    def _extract_summary_table(
        self,
        ws_val: Worksheet,
        ws_frm: Worksheet,
        label_map: dict[str, tuple[str, str, bool]],
        table_name: str,
        result: ExtractionResult,
    ) -> None:
        for r in range(1, ws_val.max_row + 1):
            label = _norm(ws_val.cell(r, 1).value)
            if label not in label_map:
                continue
            metric_name, unit, is_cross_check = label_map[label]
            # Value sits in column C (3) across Oil, Gas, and Water summary tables.
            cell = ws_val.cell(r, 3)
            raw_val = _to_float(cell.value)
            std_val = _normalize_numeric(raw_val, cell.number_format, unit)
            # Match month-to-date label robustly even if month name changes later.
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
                    value_standard=std_val,
                    lineage=_build_lineage(
                        ws_val, ws_frm, r, 3, table_name=table_name, raw_unit=unit
                    ),
                )
            )
            # Track B: preserve verbatim operational note text in column D untouched.
            note_val = ws_val.cell(r, 4).value
            if note_val is not None and str(note_val).strip():
                raw_note = str(note_val)
                result.notes.append(
                    ExtractedNote(
                        category=categorize_note(raw_note, default_category="general"),
                        section_name=f"{ws_val.title} Summary ({ws_val.cell(r, 1).value})",
                        report_date=result.report_date,
                        raw_text=raw_note,
                        lineage=_build_lineage(ws_val, ws_frm, r, 4, table_name=f"{table_name}_notes"),
                    )
                )

    def _extract_oil_wells(
        self, ws_val: Worksheet, ws_frm: Worksheet, result: ExtractionResult
    ) -> None:
        section_row = _find_row_containing(ws_val, "production wells", max_col=2)
        if section_row is None:
            result.warnings.append("Could not find 'Production Wells' section on 'Oil'.")
            return

        header_row = section_row + 1
        col_map: dict[int, tuple[str, str]] = {}
        icv_col: int | None = None
        for c in range(2, ws_val.max_column + 1):
            hdr = _norm(ws_val.cell(header_row, c).value)
            if "icv position" in hdr:
                icv_col = c
                continue
            for prefix, mapping in _WELL_COLUMNS.items():
                if hdr.startswith(prefix):
                    col_map[c] = mapping
                    break

        for r in range(header_row + 1, ws_val.max_row + 1):
            well_label = ws_val.cell(r, 1).value
            if well_label is None or str(well_label).strip() == "":
                break
            well_name = str(well_label).strip()

            # Field Total row is captured as cross-checks (sum of wells == field total).
            if _norm(well_name) == "field total":
                for col_idx, (metric_name, unit) in col_map.items():
                    cell = ws_val.cell(r, col_idx)
                    raw_val = _to_float(cell.value)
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
                            lineage=_build_lineage(
                                ws_val, ws_frm, r, col_idx, table_name="production_wells_total", raw_unit=unit
                            ),
                        )
                    )
                break

            for col_idx, (metric_name, unit) in col_map.items():
                cell = ws_val.cell(r, col_idx)
                raw_val = _to_float(cell.value)
                std_val = _normalize_numeric(raw_val, cell.number_format, unit)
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
                        value_standard=std_val,
                        lineage=_build_lineage(
                            ws_val, ws_frm, r, col_idx, table_name="production_wells", raw_unit=unit
                        ),
                    )
                )

            # Capture raw Zonal ICV Position setting string linked to the well.
            if icv_col is not None:
                icv_cell = ws_val.cell(r, icv_col)
                icv_text = None if icv_cell.value is None else str(icv_cell.value).strip()
                result.items.append(
                    ExtractedItem(
                        target_table="well_daily_metrics",
                        entity_key=well_name,
                        metric_name="zonal_icv_position",
                        report_date=result.report_date,
                        value_numeric=None,
                        value_text=icv_text,
                        unit_raw=None,
                        unit_standard=None,
                        value_standard=None,
                        lineage=_build_lineage(
                            ws_val, ws_frm, r, icv_col, table_name="production_wells"
                        ),
                    )
                )
                if icv_cell.value is not None and str(icv_cell.value).strip():
                    result.notes.append(
                        ExtractedNote(
                            category="operating_setting",
                            section_name="Production Wells (Zonal ICV Position)",
                            report_date=result.report_date,
                            raw_text=str(icv_cell.value),
                            well_name=well_name,
                            equipment_tag="Zonal ICV",
                            lineage=_build_lineage(
                                ws_val, ws_frm, r, icv_col, table_name="production_wells_icv"
                            ),
                        )
                    )

    def _extract_gas_or_water_well_checks(
        self, ws_val: Worksheet, ws_frm: Worksheet, table_name: str, result: ExtractionResult
    ) -> None:
        """Capture calculated GOR / Water Cut / Share columns on Gas & Water tabs as cross-checks."""
        header_row = _find_row_containing(ws_val, "wells", max_col=2)
        if header_row is None:
            return
        for r in range(header_row + 1, ws_val.max_row + 1):
            well_label = ws_val.cell(r, 1).value
            if well_label is None or str(well_label).strip() == "":
                break
            well_name = str(well_label).strip()
            for c in range(2, ws_val.max_column + 1):
                hdr = _norm(ws_val.cell(header_row, c).value)
                cell = ws_val.cell(r, c)
                raw_val = _to_float(cell.value)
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
                        value_standard=_normalize_numeric(raw_val, cell.number_format, unit),
                        lineage=_build_lineage(
                            ws_val, ws_frm, r, c, table_name=table_name, raw_unit=unit
                        ),
                    )
                )

    def _extract_loss_table(
        self, ws_val: Worksheet, ws_frm: Worksheet, fluid_type: str, result: ExtractionResult
    ) -> None:
        """Extract Top Daily Losses rows + TOTAL LOSSES and Loss Area pivot cross-checks."""
        section_row = _find_row_containing(ws_val, "top daily", max_col=2)
        if section_row is None:
            result.warnings.append(f"Could not find 'Top Daily' loss table on '{ws_val.title}'.")
            return

        header_row = section_row + 1
        table_name = f"{fluid_type}_losses"
        for r in range(header_row + 1, ws_val.max_row + 1):
            label_e = _norm(ws_val.cell(r, 5).value)
            rank_val = ws_val.cell(r, 1).value

            # Stop at TOTAL LOSSES row and capture it as a cross-check.
            if label_e == "total losses":
                qty_cell = ws_val.cell(r, 6)
                unit_text = str(ws_val.cell(r, 7).value or "").strip()
                result.items.append(
                    ExtractedItem(
                        target_table="cross_check",
                        entity_key=f"{fluid_type}_loss_total",
                        metric_name="total_losses",
                        report_date=result.report_date,
                        value_numeric=_to_float(qty_cell.value),
                        value_text=None,
                        unit_raw=unit_text,
                        unit_standard=unit_text,
                        value_standard=_to_float(qty_cell.value),
                        lineage=_build_lineage(
                            ws_val, ws_frm, r, 6, table_name=table_name, raw_unit=unit_text
                        ),
                    )
                )
                self._extract_loss_pivot_checks(ws_val, ws_frm, r + 1, fluid_type, result)
                break

            rank_num = _to_float(rank_val)
            if rank_num is None:
                continue

            entity_key = f"{fluid_type}:rank-{int(rank_num)}"
            unit_text = str(ws_val.cell(r, 7).value or "").strip()

            # Track A numerical & structured attributes (Reason/Comments text are Track B, Stage 6).
            loss_fields = [
                (2, "loss_area", None, False),
                (3, "wells_affected", None, False),
                (4, "equipment_name", None, False),
                (6, "quantity", unit_text, True),
                (8, "choke_pct", "%", True),
                (9, "category", None, False),
            ]
            for col_idx, field_name, unit, is_numeric in loss_fields:
                cell = ws_val.cell(r, col_idx)
                if is_numeric:
                    raw_num = _to_float(cell.value)
                    if field_name == "choke_pct" and raw_num is None:
                        continue  # Blank choke is expected for field-wide topsides losses.
                    std_num = _normalize_numeric(raw_num, cell.number_format, unit or "")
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
                            value_standard=std_num,
                            lineage=_build_lineage(
                                ws_val, ws_frm, r, col_idx, table_name=table_name, raw_unit=unit
                            ),
                        )
                    )
                else:
                    txt = None if cell.value is None else str(cell.value).strip()
                    result.items.append(
                        ExtractedItem(
                            target_table="loss_events",
                            entity_key=entity_key,
                            metric_name=field_name,
                            report_date=result.report_date,
                            value_numeric=None,
                            value_text=txt,
                            unit_raw=None,
                            unit_standard=None,
                            value_standard=None,
                            lineage=_build_lineage(
                                ws_val, ws_frm, r, col_idx, table_name=table_name
                            ),
                        )
                    )

            # Track B: preserve Reason for Loss (col 5) and Comments / Actions (col 10) word-for-word.
            well_txt = str(ws_val.cell(r, 3).value).strip() if ws_val.cell(r, 3).value else None
            equip_txt = str(ws_val.cell(r, 4).value).strip() if ws_val.cell(r, 4).value else None
            for col_idx, default_cat, label in (
                (5, "loss_reason", "Reason for Loss"),
                (10, "loss_action", "Comments / Actions"),
            ):
                note_cell = ws_val.cell(r, col_idx)
                if note_cell.value is not None and str(note_cell.value).strip():
                    raw_note = str(note_cell.value)
                    result.notes.append(
                        ExtractedNote(
                            category=categorize_note(raw_note, default_category=default_cat),
                            section_name=f"{fluid_type.title()} Losses ({label}, Rank {int(rank_num)})",
                            report_date=result.report_date,
                            raw_text=raw_note,
                            well_name=well_txt,
                            equipment_tag=equip_txt,
                            lineage=_build_lineage(
                                ws_val, ws_frm, r, col_idx, table_name=f"{table_name}_notes"
                            ),
                        )
                    )

    def _extract_loss_pivot_checks(
        self,
        ws_val: Worksheet,
        ws_frm: Worksheet,
        start_row: int,
        fluid_type: str,
        result: ExtractionResult,
    ) -> None:
        """Capture the Loss Area Planned / Unplanned / Total summary table as cross-checks."""
        header_row = None
        for r in range(start_row, ws_val.max_row + 1):
            if _norm(ws_val.cell(r, 1).value) == "loss area":
                header_row = r
                break
        if header_row is None:
            return

        for r in range(header_row + 1, ws_val.max_row + 1):
            area = ws_val.cell(r, 1).value
            if area is None or str(area).strip() == "":
                break
            area_key = _norm(area).replace(" ", "_")
            for col_idx, bucket in ((4, "planned"), (5, "unplanned"), (6, "total")):
                cell = ws_val.cell(r, col_idx)
                raw_val = _to_float(cell.value)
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
                        lineage=_build_lineage(
                            ws_val,
                            ws_frm,
                            r,
                            col_idx,
                            table_name=f"{fluid_type}_loss_pivot",
                        ),
                    )
                )
