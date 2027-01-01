"""Shared data contracts for all report extractors (Excel, Digital PDF, OCR).

Every facility/layout adapter translates its raw report into a uniform list of
`ExtractedItem` objects carrying exact source lineage. That way the Validation
Engine (Stage 3), Review Queue (Stage 4), and Dashboards (Stage 5) never need
to know how the original spreadsheet or PDF was laid out.
"""

from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Protocol


@dataclass(frozen=True)
class LineageInfo:
    """Exact coordinate pointing back to a cell, table entry, or PDF box."""

    location_type: str  # "excel_cell" | "pdf_table_cell" | "ocr_region"
    sheet_name: str | None = None
    cell_ref: str | None = None  # e.g. "Daily Data!D33"
    page_number: int | None = None
    table_name: str | None = None
    row_index: int | None = None
    col_index: int | None = None
    bbox_json: dict | None = None
    raw_value_text: str | None = None
    raw_unit: str | None = None
    formula_text: str | None = None
    ocr_used: bool = False
    extraction_confidence: float | None = 1.0


@dataclass(frozen=True)
class ExtractedItem:
    """One extracted numerical value (or structured loss attribute) with full lineage.

    `target_table` values:
    - "field_daily_metrics" : canonical field-level figure
    - "well_daily_metrics"  : canonical well-level figure
    - "loss_events"         : canonical loss row entry (entity_key groups row fields)
    - "cross_check"         : duplicate/total/pivot figure kept ONLY to verify
                              consistency in Stage 3 without double-counting!
    """

    target_table: str
    entity_key: str
    metric_name: str
    report_date: date
    value_numeric: float | None
    value_text: str | None
    unit_raw: str | None
    unit_standard: str | None
    value_standard: float | None
    lineage: LineageInfo


@dataclass
class ExtractionResult:
    """Complete output returned by a single report extraction run."""

    facility_code: str
    report_date: date
    extractor_name: str
    items: list[ExtractedItem] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def canonical_items(self) -> list[ExtractedItem]:
        return [item for item in self.items if item.target_table != "cross_check"]

    @property
    def cross_check_items(self) -> list[ExtractedItem]:
        return [item for item in self.items if item.target_table == "cross_check"]


class ReportExtractor(Protocol):
    """Common interface implemented by every facility/format extractor."""

    name: str
    facility_code: str

    def extract(self, file_path: Path) -> ExtractionResult:
        """Read `file_path` and return standardized items with full source lineage."""
        ...
