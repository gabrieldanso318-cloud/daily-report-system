"""Classifies a PDF as digital (selectable text) or scanned (image-only / OCR needed)."""

from dataclasses import dataclass
from pathlib import Path

import pdfplumber

from app.db.models import FileType


@dataclass(frozen=True)
class PDFClassification:
    file_type: FileType
    page_count: int
    total_chars: int
    chars_per_page: list[int]
    scanned_pages: list[int]  # 1-indexed page numbers with very little embedded text


def classify_pdf(file_path: Path, *, min_chars_per_page: int = 80) -> PDFClassification:
    """Inspect each PDF page to decide whether selectable text exists.

    A page with fewer than `min_chars_per_page` extracted characters is treated
    as scanned/image-based and routed to OCR.
    """
    chars_per_page: list[int] = []
    scanned_pages: list[int] = []

    with pdfplumber.open(file_path) as pdf:
        for idx, page in enumerate(pdf.pages, start=1):
            text = (page.extract_text() or "").strip()
            count = len(text)
            chars_per_page.append(count)
            if count < min_chars_per_page:
                scanned_pages.append(idx)

    total_chars = sum(chars_per_page)
    page_count = len(chars_per_page)

    # Treat PDF as scanned if majority of pages (or all pages) lack selectable text.
    if page_count == 0 or len(scanned_pages) >= max(1, (page_count + 1) // 2):
        detected = FileType.PDF_SCANNED
    else:
        detected = FileType.PDF_DIGITAL

    return PDFClassification(
        file_type=detected,
        page_count=page_count,
        total_chars=total_chars,
        chars_per_page=chars_per_page,
        scanned_pages=scanned_pages,
    )
