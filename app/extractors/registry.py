"""Registry mapping (facility_code, file_type) to the right report extractor."""

from app.db.models import FileType
from app.extractors.base import ReportExtractor
from app.extractors.fpso_sample_excel import SampleFPSOExcelExtractor

_REGISTRY: dict[tuple[str, FileType], ReportExtractor] = {
    ("SAMPLE-FPSO", FileType.XLSX): SampleFPSOExcelExtractor(),
}


def get_extractor(facility_code: str, file_type: FileType) -> ReportExtractor:
    """Return the extractor registered for `(facility_code, file_type)`."""
    extractor = _REGISTRY.get((facility_code, file_type))
    if extractor is None:
        raise LookupError(
            f"No extractor registered for facility '{facility_code}' "
            f"and file type '{file_type.value}'."
        )
    return extractor
