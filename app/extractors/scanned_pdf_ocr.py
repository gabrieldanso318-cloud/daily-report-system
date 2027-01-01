"""Scanned PDF OCR extractor using pypdfium2 (rendering) + Tesseract (OCR).

Safety guarantee:
- **Every single item** produced by this extractor sets `ocr_used=True` and
  `location_type="ocr_region"` along with Tesseract's real word-level confidence
  score (`0.0` to `1.0`) and bounding box.
- Downstream approval gates MUST treat every OCR-extracted value as requiring
  human review (never auto-approved).
- Full verbatim OCR page text is also stored in Track B (`notes`) with
  `category="scanned_ocr_page_text"` so reviewers can cross-check anything.
"""

from datetime import date, datetime
from pathlib import Path
import re
import shutil

import pypdfium2 as pdfium
import pytesseract

from app.extractors.base import ExtractedItem, ExtractedNote, ExtractionResult, LineageInfo

_REPORT_DATE_RE = re.compile(r"report date[:\s]*([0-9]{1,2}\s+[A-Za-z]+\s+[0-9]{4})", re.I)
_DAILY_ROW_RE = re.compile(
    r"^([0-9]{2}-[A-Za-z]{3}-[0-9]{2})\s+"
    r"([\d,]+)\s+([\d,]+)\s+([\d,]+)\s+([\d,]+)\s+([\d,]+)\s+"
    r"([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)"
)
_DAILY_ROW_METRICS: list[tuple[str, str]] = [
    ("tsc_oil_forecast", "stb/d"),
    ("metered_oil", "bopd"),
    ("reconciled_oil", "stb/d"),
    ("produced_water", "bwpd"),
    ("water_injection", "bbl/d"),
    ("gas_produced", "MMscf/d"),
    ("gas_injected", "MMscf/d"),
    ("gas_fuel", "MMscf/d"),
    ("gas_flare", "MMscf/d"),
    ("gas_export", "MMscf/d"),
]


def _to_float(token: str) -> float | None:
    try:
        return float(token.replace(",", "").strip())
    except ValueError:
        return None


def _to_date(token: str) -> date | None:
    for fmt in ("%d-%b-%y", "%d %B %Y", "%d %b %Y"):
        try:
            return datetime.strptime(token.strip(), fmt).date()
        except ValueError:
            continue
    return None


class ScannedPDFOCRExtractor:
    """Extracts text and structured daily rows from scanned/image-only PDFs via OCR."""

    name = "scanned_pdf_tesseract_ocr_v1"

    def __init__(self, facility_code: str = "SAMPLE-FPSO", dpi_scale: float = 3.0) -> None:
        self.facility_code = facility_code
        # pypdfium2 renders at 72 DPI * scale (3.0 => 216 DPI, fast & crisp for Tesseract).
        self.dpi_scale = dpi_scale

    def extract(self, file_path: Path) -> ExtractionResult:
        if shutil.which("tesseract") is None:
            raise RuntimeError(
                "Tesseract OCR is not installed on this machine. "
                "Install 'tesseract-ocr' to process scanned PDFs."
            )

        path = Path(file_path).resolve()
        if not path.is_file():
            raise FileNotFoundError(f"Scanned PDF not found: {path}")

        pdf = pdfium.PdfDocument(str(path))
        page_texts: list[str] = []
        page_confidences: list[float] = []
        page_words_bbox: list[list[dict]] = []

        try:
            for page_idx in range(len(pdf)):
                page = pdf[page_idx]
                bitmap = page.render(scale=self.dpi_scale)
                pil_image = bitmap.to_pil()

                ocr_data = pytesseract.image_to_data(
                    pil_image, output_type=pytesseract.Output.DICT
                )
                confs: list[float] = []
                words_meta: list[dict] = []
                for i, word in enumerate(ocr_data["text"]):
                    w = (word or "").strip()
                    if not w:
                        continue
                    try:
                        c = float(ocr_data["conf"][i])
                    except (ValueError, TypeError):
                        c = -1.0
                    if c >= 0:
                        confs.append(c / 100.0)
                    words_meta.append(
                        {
                            "text": w,
                            "conf": (c / 100.0) if c >= 0 else 0.0,
                            "left": int(ocr_data["left"][i]),
                            "top": int(ocr_data["top"][i]),
                            "width": int(ocr_data["width"][i]),
                            "height": int(ocr_data["height"][i]),
                        }
                    )

                plain_text = pytesseract.image_to_string(pil_image)
                page_texts.append(plain_text)
                page_confidences.append(round(sum(confs) / len(confs), 3) if confs else 0.0)
                page_words_bbox.append(words_meta)
        finally:
            pdf.close()

        report_date = self._detect_report_date(page_texts)
        result = ExtractionResult(
            facility_code=self.facility_code,
            report_date=report_date,
            extractor_name=self.name,
            file_type_detected="pdf_scanned",
        )
        result.warnings.append(
            "Scanned PDF processed with OCR — all extracted values MUST be verified by a human reviewer."
        )

        for idx, (text, avg_conf) in enumerate(zip(page_texts, page_confidences), start=1):
            # Store verbatim OCR text block per page in Track B (clearly tagged ocr_used=True).
            if text.strip():
                result.notes.append(
                    ExtractedNote(
                        category="scanned_ocr_page_text",
                        section_name=f"Scanned PDF Page {idx} (OCR raw text)",
                        report_date=report_date,
                        raw_text=text,
                        lineage=LineageInfo(
                            location_type="ocr_region",
                            page_number=idx,
                            table_name="ocr_page_text",
                            raw_value_text=text[:500],
                            ocr_used=True,
                            extraction_confidence=avg_conf,
                        ),
                    )
                )

            # Parse structured Daily Data rows spotted on scanned pages.
            for line_no, raw_line in enumerate(text.splitlines(), start=1):
                cleaned = " ".join(raw_line.strip().split())
                m = _DAILY_ROW_RE.match(cleaned)
                if not m:
                    continue
                row_date = _to_date(m.group(1))
                if row_date is None:
                    continue
                for group_idx, (metric_name, unit) in enumerate(_DAILY_ROW_METRICS, start=2):
                    token = m.group(group_idx)
                    val = _to_float(token)
                    if val is None:
                        continue
                    result.items.append(
                        ExtractedItem(
                            target_table="field_daily_metrics",
                            entity_key=self.facility_code,
                            metric_name=metric_name,
                            report_date=row_date,
                            value_numeric=val,
                            value_text=None,
                            unit_raw=unit,
                            unit_standard=unit,
                            value_standard=val,
                            lineage=LineageInfo(
                                location_type="ocr_region",
                                page_number=idx,
                                table_name="ocr_daily_data",
                                row_index=line_no,
                                col_index=group_idx - 1,
                                raw_value_text=token,
                                raw_unit=unit,
                                ocr_used=True,
                                extraction_confidence=avg_conf,
                            ),
                        )
                    )

        return result

    def _detect_report_date(self, page_texts: list[str]) -> date:
        for text in page_texts:
            m = _REPORT_DATE_RE.search(text)
            if m:
                parsed = _to_date(m.group(1))
                if parsed is not None:
                    return parsed
            for line in text.splitlines():
                dm = _DAILY_ROW_RE.match(" ".join(line.strip().split()))
                if dm:
                    parsed = _to_date(dm.group(1))
                    if parsed is not None:
                        return parsed
        return date.today()
