"""Simple keyword categorizer for Track B written operational descriptions.

Important: this ONLY assigns a category label (`category`) to make notes easy to
filter and search. It NEVER alters, rewrites, or summarizes the original text.
"""

_CATEGORY_RULES: list[tuple[str, tuple[str, ...]]] = [
    ("shutdown_trip", ("shutdown", "s/d", "trip", "power failure", "shut in", "offline")),
    ("maintenance", ("maintenance", "pigging", "inspection", "cleaning", "filter change", "scheduled", "reprocessed", "meter verification")),
    ("equipment_issue", ("failed", "failure", "vibration", "fault", "alarm", "turndown", "capacity limit", "hydrocyclone", "compressor", "dhsv", "scm")),
    ("sand_flow_assurance", ("sand", "choke restricted", "acoustic sand", "voidage", "water breakthrough")),
    ("operating_setting", ("icv", "choke", "zone 1", "zone 2", "fully open", "closed", "guideline")),
    ("inventory_note", ("cargo tanks", "slop tank", "water and sediment", "offspec", "capacity")),
]


def categorize_note(raw_text: str, *, default_category: str = "general") -> str:
    """Return a consistent category key based on plain keyword checks."""
    text = raw_text.lower()
    for category, keywords in _CATEGORY_RULES:
        if any(kw in text for kw in keywords):
            return category
    return default_category
