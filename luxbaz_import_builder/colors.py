"""Color parsing, color-map lookups, and image-to-color matching."""

import re
import unicodedata
from pathlib import Path

import openpyxl

from .text import color_key, normalize

# Filenames use a compact token for these two mapping display names.
FILENAME_COLOR_OVERRIDES = {
    "Café au Lait (Nescafé)": "Nescafe",
    "Dark Café au Lait (Nescafé)": "Dark_Nescafe",
}
_FILENAME_TOKEN_DISPLAY = {
    token.casefold(): display
    for display, token in FILENAME_COLOR_OVERRIDES.items()
}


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
    """Lowercase ASCII slug (accents folded, e.g. café -> cafe)."""
    s = unicodedata.normalize("NFKD", str(value or ""))
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = s.lower().replace("\u200c", " ").replace("&", " and ")
    return re.sub(r"[^a-z0-9]+", "-", s).strip("-")


def filename_color_token(english):
    """Mapping English display name -> filename color token."""
    name = str(english or "").strip()
    if name in FILENAME_COLOR_OVERRIDES:
        return FILENAME_COLOR_OVERRIDES[name]
    return re.sub(r"\s+", "_", name)


def display_color_from_token(token):
    """Filename color token -> display name (with special Nescafe overrides)."""
    raw = str(token or "").strip()
    if not raw:
        return ""
    display = _FILENAME_TOKEN_DISPLAY.get(raw.casefold())
    if display:
        return display
    return raw.replace("_", " ")


# Canonical color families mirror the Image Processing project's
# settings.json (color_families) so filename display names and auto-detected
# canonical color names compare consistently.
_COLOR_PRIMARY = frozenset(
    {
        "black", "white", "gray", "grey", "brown", "cream", "beige", "coffee",
        "honey", "caramel", "camel", "tan", "khaki", "sand", "red", "burgundy",
        "wine", "maroon", "pink", "rose", "coral", "orange", "fuchsia",
        "purple", "violet", "lilac", "blue", "navy", "teal", "turquoise",
        "green", "olive", "jade", "emerald", "sage", "pistachio", "yellow",
        "mustard", "gold", "copper", "silver", "ivory", "sky", "mocha",
        "walnut", "chocolate", "charcoal",
    }
)
_COLOR_MODIFIERS = frozenset({"light", "dark", "dusty", "stone", "burnt"})
_COLOR_SYNONYMS = {
    "navy-blue": "navy",
    "off-white": "white",
    "grey": "gray",
    "sky-blue": "sky",
    "crimson": "red",
    "leopard-print": "black",
    "snake-skin": "black",
    "vizon": "brown",
    "mink": "brown",
    "magenta": "pink",
    "cafe-au-lait-nescafe": "cafe-au-lait",
    "cafe-au-lait": "cafe-au-lait",
    "nescafe": "cafe-au-lait",
    "dark-nescafe": "dark-cafe-au-lait",
    "dark-cafe-au-lait-nescafe": "dark-cafe-au-lait",
    "dark-cafe-au-lait": "dark-cafe-au-lait",
}


def canonical_color_key(value):
    """Reduce a color name to its canonical family key (accent/space safe)."""
    slug = slugify(value)
    if not slug:
        return ""
    if slug in _COLOR_SYNONYMS and not set(_COLOR_SYNONYMS[slug].split("-")) & _COLOR_PRIMARY:
        return _COLOR_SYNONYMS[slug]
    text = _COLOR_SYNONYMS.get(slug, slug)
    tokens = [_COLOR_SYNONYMS.get(t, t) for t in text.split("-") if t]
    index = next(
        (i for i, token in enumerate(tokens) if token in _COLOR_PRIMARY),
        None,
    )
    if index is None:
        return "-".join(tokens)
    prefix = []
    for token in reversed(tokens[:index]):
        if token in _COLOR_MODIFIERS:
            prefix.insert(0, token)
        else:
            break
    return "-".join(prefix + [tokens[index]])


def _direct_color_slugs(value):
    """Exact slug variants for a color display name or filename token."""
    raw = str(value or "").strip()
    slugs = set()
    if not raw:
        return slugs
    slug = slugify(raw)
    if slug:
        slugs.add(slug)
    token = FILENAME_COLOR_OVERRIDES.get(raw)
    if token:
        token_slug = slugify(token)
        if token_slug:
            slugs.add(token_slug)
    display = _FILENAME_TOKEN_DISPLAY.get(raw.casefold())
    if display:
        display_slug = slugify(display)
        if display_slug:
            slugs.add(display_slug)
        display_token = FILENAME_COLOR_OVERRIDES.get(display)
        if display_token:
            token_slug = slugify(display_token)
            if token_slug:
                slugs.add(token_slug)
    return slugs


def _canonical_color_keys(value):
    raw = str(value or "").strip()
    keys = set()
    if not raw:
        return keys
    canonical = canonical_color_key(raw)
    if canonical:
        keys.add(canonical)
    display = _FILENAME_TOKEN_DISPLAY.get(raw.casefold())
    if display:
        canonical_display = canonical_color_key(display)
        if canonical_display:
            keys.add(canonical_display)
    return keys


def color_match_keys(value):
    """All comparison keys for a color name/token (direct + canonical)."""
    return _direct_color_slugs(value) | _canonical_color_keys(value)


def color_match_score(record_color, wanted_color):
    """Return 0 for an exact/direct match, 1 for a canonical match, else None."""
    record_direct = _direct_color_slugs(record_color)
    wanted_direct = _direct_color_slugs(wanted_color)
    if not record_direct or not wanted_direct:
        return None
    if record_direct & wanted_direct:
        return 0
    record_canonical = _canonical_color_keys(record_color)
    wanted_canonical = _canonical_color_keys(wanted_color)
    if (record_canonical & wanted_direct) or (wanted_canonical & record_direct):
        return 1
    return None


def match_variation_image(mapping, color, images, aliases=None):
    """Return ``(image_record, matched_by_color)`` for a variation color.

    ``images`` is an ordered sequence of image records (gallery first, main
    last).  Direct color matches win over canonical-family matches; when no
    color matches, the first candidate is used as a fallback.
    """
    images = list(images)
    if not images:
        return None, False

    english = lookup_color(mapping, color, aliases)
    if english:
        best = None
        best_score = None
        for record in images:
            score = color_match_score(getattr(record, "color", ""), english)
            if score is None:
                continue
            if best_score is None or score < best_score:
                best = record
                best_score = score
                if score == 0:
                    break
        if best is not None:
            return best, True
    return images[0], False


__all__ = [
    "FILENAME_COLOR_OVERRIDES",
    "canonical_color_key",
    "color_match_keys",
    "color_match_score",
    "display_color_from_token",
    "filename_color_token",
    "load_color_map",
    "lookup_color",
    "match_variation_image",
    "parse_colors",
    "slugify",
]
