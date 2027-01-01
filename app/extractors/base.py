"""Shared data contracts for all report extractors (Excel, Digital PDF, Scanned OCR).

Track A (`items`): Numerical data & structured loss attributes — checked & gated.
Track B (`notes`): Verbatim operational descriptions — NEVER rewritten or summarized.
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
    """Track A: One extracted numerical value (or structured loss field) with lineage.

    `target_table` values:
    - "field_daily_metrics" : canonical field-level figure
    - "well_daily_metrics"  : canonical well-level figure
    - "loss_events"         : canonical loss row entry (entity_key groups row fields)
    - "cross_check"         : duplicate/total/pivot figure kept ONLY to verify
                              consistency without double-counting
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


@dataclass(frozen=True)
class ExtractedNote:
    """Track B: One verbatim written operational note preserved word-for-word."""

    category: str
    section_name: str
    report_date: date
    raw_text: str  # NEVER altered, rewritten, or summarized
    lineage: LineageInfo
    well_name: str | None = None
    equipment_tag: str | None = None


@dataclass
class ExtractionResult:
    """Complete output returned by a single report extraction run."""

    facility_code: str
    report_date: date
    extractor_name: str
    file_type_detected: str = "xlsx"  # "xlsx" | "pdf_digital" | "pdf_scanned"
    items: list[ExtractedItem] = field(default_factory=list)
    notes: list[ExtractedNote] = field(default_factory=list)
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
        """Read `file_path` and return standardized Track A items & Track B notes."""
        ...
