"""Category standardization against ``standard_categories.xlsx``.

A category cell may hold several parts separated by ``|``, ``-``, ``–``, ``—``,
``،``, ``,``, or line breaks (``\\n`` / ``\\r\\n``); each part is stripped of the
``کیف`` prefix / ``زنانه`` suffix, run through the alias map, then matched
against the standard subcategory keywords.

    "کیف دستی | کیف مجسلی"  ->  "کیف دستی زنانه | کیف مجلسی زنانه"
    "کیف دستی\\nکیف دوشی"    ->  "کیف دستی زنانه | کیف دوشی زنانه"
"""

import re

import openpyxl

CATEGORY_SEP = re.compile(r"[|\-–—،,\r\n]+")


def strip_affixes(s):
    """``کیف دوشی زنانه`` -> ``دوشی``"""
    s = str(s).strip()
    if s.startswith("کیف "):
        s = s[4:].strip()
    elif s == "کیف":
        s = ""
    for suf in (" زنانه", "زنانه"):
        if s.endswith(suf):
            s = s[:-len(suf)].strip()
            break
    return re.sub(r"\s+", " ", s).strip()


def load_standard_categories(path):
    """Read ``standard_categories.xlsx`` -> ``{keyword: standard_subcategory}``."""
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        ws = wb.worksheets[0]
        mapping = {}
        for row in ws.iter_rows(min_row=2, values_only=True):
            sub = row[1] if len(row) > 1 else None
            if sub is None or str(sub).strip() in ("", "—", "-"):
                continue
            sub = str(sub).strip()
            kw = strip_affixes(sub)
            if kw:
                mapping[kw] = sub
        return mapping
    finally:
        wb.close()


def standardize_category(raw, keyword_map, aliases):
    """``کیف دستی | کیف دوشی`` -> ``(کیف دستی زنانه | کیف دوشی زنانه, unmatched)``.

    Returns ``(None, unmatched)`` when no part matches a standard subcategory.
    """
    parts = [p.strip() for p in CATEGORY_SEP.split(str(raw)) if p.strip()]
    matched, unmatched = [], []
    for part in parts:
        kw = strip_affixes(part)
        kw = aliases.get(kw, kw)
        if kw in keyword_map:
            matched.append(keyword_map[kw])
        else:
            unmatched.append(part)
    seen, out = set(), []
    for value in matched:
        if value not in seen:
            seen.add(value)
            out.append(value)
    return (" | ".join(out) if out else None), unmatched
