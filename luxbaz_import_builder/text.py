"""Shared text normalization helpers."""

import re

_DIGIT_MAP = str.maketrans(
    "۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩",
    "01234567890123456789",
)


def normalize(text):
    """Normalize Persian/Arabic digits and letters into a canonical form."""
    if not text:
        return ""
    return (
        text.translate(_DIGIT_MAP)
        .replace("ك", "ک")
        .replace("ي", "ی")
        .replace("ى", "ی")
        .replace("–", "-")
        .replace("—", "-")
    )


def color_key(value):
    """Normalize a Persian color name for lookups (ZWNJ/dash/spaces)."""
    key = normalize(str(value or "")).replace("\u200c", " ").replace("-", " ")
    return re.sub(r"\s+", " ", key).strip()
