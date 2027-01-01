"""Unified extractor registry & auto-router (Excel, Digital PDF, Scanned PDF)."""

from pathlib import Path

from app.db.models import FileType
from app.extractors.base import ExtractionResult, ReportExtractor
from app.extractors.fpso_sample_excel import SampleFPSOExcelExtractor
from app.extractors.fpso_sample_pdf import SampleFPSODigitalPDFExtractor
from app.extractors.pdf_classifier import classify_pdf
from app.extractors.scanned_pdf_ocr import ScannedPDFOCRExtractor

_REGISTRY: dict[tuple[str, FileType], ReportExtractor] = {
    ("SAMPLE-FPSO", FileType.XLSX): SampleFPSOExcelExtractor(),
    ("SAMPLE-FPSO", FileType.PDF_DIGITAL): SampleFPSODigitalPDFExtractor(),
    ("SAMPLE-FPSO", FileType.PDF_SCANNED): ScannedPDFOCRExtractor("SAMPLE-FPSO"),
}


def detect_file_type(file_path: Path) -> FileType:
    """Automatically detect Excel, Digital PDF, or Scanned PDF from file content."""
    suffix = file_path.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        return FileType.XLSX
    if suffix == ".pdf":
        return classify_pdf(file_path).file_type
    raise ValueError(f"Unsupported report file format: '{suffix}'. Use .xlsx or .pdf.")


def get_extractor(facility_code: str, file_type: FileType) -> ReportExtractor:
    """Return the extractor registered for `(facility_code, file_type)`."""
    extractor = _REGISTRY.get((facility_code, file_type))
    if extractor is None:
        # Generic OCR fallback works across facilities for scanned PDFs.
        if file_type == FileType.PDF_SCANNED:
            return ScannedPDFOCRExtractor(facility_code=facility_code)
        raise LookupError(
            f"No extractor registered for facility '{facility_code}' "
            f"and file type '{file_type.value}'."
        )
    return extractor


def extract_report(facility_code: str, file_path: Path) -> tuple[FileType, ExtractionResult]:
    """Detect format automatically and extract Track A items + Track B notes."""
    path = Path(file_path).resolve()
    file_type = detect_file_type(path)
    extractor = get_extractor(facility_code, file_type)
    return file_type, extractor.extract(path)
