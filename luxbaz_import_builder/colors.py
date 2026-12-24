"""Color parsing, color-map lookups, and image-to-color matching."""

import re
from pathlib import Path

import openpyxl

from .text import color_key, normalize


def parse_colors(value):
    """Parse رنگ into ``[(color_name, stock_int|None)]``.

    Accepted: ``"آبی ۱ | قرمز ۲"``, ``"مشکی۳ | قهوه‌ای۳"``, ``"آبی-2"``, ``"سبز"``.
    """
    out = []
    if value in (None, ""):
        return out
    for part in str(value).split("|"):
        part = part.strip().strip("،,")
        if not part:
            continue
        norm = normalize(part).strip()
        match = re.match(r"^(.*?)\s*-?\s*(\d+)\s*$", norm)
        if match:
            name = match.group(1).strip().strip("-").strip()
            if name:
                out.append((name, int(match.group(2))))
                continue
        out.append((part, None))
    return out


def load_color_map(path, sheet=None, persian_col=1, english_col=2, first_row=2):
    """Load Persian -> English colors from ``color_mapping.xlsx`` (fresh each run)."""
    p = Path(path)
    if not p.exists():
        print(f"WARNING: color mapping file not found: {p}")
        return {}
    wb = openpyxl.load_workbook(p, read_only=True)
    try:
        ws = wb[sheet] if sheet else wb.active
        pc, ec = int(persian_col) - 1, int(english_col) - 1
        mapping = {}
        for row in ws.iter_rows(min_row=int(first_row), values_only=True):
            if not row or len(row) <= max(pc, ec):
                continue
            fa, en = row[pc], row[ec]
            if fa in (None, "") or en in (None, ""):
                continue
            key = color_key(fa)
            if key:
                mapping.setdefault(key, str(en).strip().strip('"').strip())
        return mapping
    finally:
        wb.close()


def lookup_color(mapping, name, aliases=None):
    """Find the English name for a Persian color (exact, alias, prefix)."""
    aliases = aliases or {}
    key = color_key(name)
    if not key:
        return None
    if key in mapping:
        return mapping[key]

    alias = aliases.get(key)
    if alias and alias in mapping:
        return mapping[alias]
    lookup_key = alias or key

    # Color is more specific than a mapping key: "سبز زمردی" -> "سبز".
    longer = [k for k in mapping if len(k) >= 3 and lookup_key.startswith(k)]
    if longer:
        return mapping[max(longer, key=len)]

    # Color is an abbreviation: "نسکافه" -> "نسکافه ای".
    shorter = [k for k in mapping if len(lookup_key) >= 3 and k.startswith(lookup_key)]
    if shorter:
        return mapping[min(shorter, key=len)]
    return None


def slugify(value):
    s = str(value or "").lower().replace("\u200c", " ")
    return re.sub(r"[^a-z0-9]+", "-", s).strip("-")


def detect_filename_color(mapping, stem):
    """Detect a color in a filename (Persian keys or English values).

    The earliest color in the name wins, so ``"black-leather-on-white"`` is black.
    """
    text = color_key(stem)
    slug = slugify(stem)
    matches = []

    for key, english in mapping.items():
        if not key or not english:
            continue
        index = text.find(key)
        if index >= 0:
            matches.append((index, -len(key), english))

    seen_values = set()
    for english in mapping.values():
        if not english:
            continue
        value_slug = slugify(english)
        if not value_slug or value_slug in seen_values:
            continue
        seen_values.add(value_slug)
        match = re.search(rf"(^|-){re.escape(value_slug)}(?=$|-|\d)", slug)
        if match:
            matches.append((match.start(), -len(value_slug), english))

    if matches:
        return min(matches, key=lambda item: (item[0], item[1]))[2]
    return None


def image_keywords(mapping, color, aliases=None, stopwords=frozenset()):
    english = lookup_color(mapping, color, aliases)
    if not english:
        return []
    words = re.split(r"[^a-z0-9]+", english.lower())
    return [
        word for word in words
        if len(word) >= 3 and not word.isdigit() and word not in stopwords
    ]


def match_color_image(mapping, color, gallery, main=None, aliases=None,
                      stopwords=frozenset()):
    """Return ``(image, matched_by_color)``. First color-matching gallery image wins."""
    wanted = slugify(lookup_color(mapping, color, aliases) or "")
    if wanted:
        for path in gallery:
            found = detect_filename_color(mapping, path.stem)
            if found and slugify(found) == wanted:
                return path, True

    keywords = image_keywords(mapping, color, aliases, stopwords)
    if keywords:
        for path in gallery:
            if any(word in path.stem.lower() for word in keywords):
                return path, True
    if gallery:
        return gallery[0], False
    return main, False
