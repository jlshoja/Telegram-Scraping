"""Tests for category standardization."""

import openpyxl

from luxbaz_import_builder.categories import (
    load_standard_categories,
    standardize_category,
    strip_affixes,
)


def test_strip_affixes():
    assert strip_affixes("کیف دوشی زنانه") == "دوشی"
    assert strip_affixes("کیف زنانه") == ""
    assert strip_affixes("کیف") == ""
    assert strip_affixes("دسته\u200cبندی") == "دسته\u200cبندی"


def test_standardize_category_matches_and_strips_affixes():
    mapping = {
        "دستی": "کیف دستی زنانه",
        "مجلسی": "کیف مجلسی زنانه",
        "دوشی": "کیف دوشی زنانه",
    }
    result, unmatched = standardize_category(
        "کیف دستی | کیف مجسلی | کیف دوشی زنانه",
        mapping,
        {"مجسلی": "مجلسی"},
    )
    assert result == "کیف دستی زنانه | کیف مجلسی زنانه | کیف دوشی زنانه"
    assert unmatched == []


def test_standardize_category_deduplicates_and_reports_unmatched():
    mapping = {"دستی": "کیف دستی زنانه"}
    result, unmatched = standardize_category(
        "کیف دستی | کیف دستی زنانه | کیف عجیب",
        mapping,
        {},
    )
    assert result == "کیف دستی زنانه"
    assert unmatched == ["کیف عجیب"]


def test_standardize_category_splits_newline_and_mixed_separators():
    mapping = {
        "دستی": "کیف دستی زنانه",
        "مجلسی": "کیف مجلسی زنانه",
        "دوشی": "کیف دوشی زنانه",
        "روزمره": "کیف روزمره زنانه",
        "اداری": "کیف اداری زنانه",
    }
    result, unmatched = standardize_category(
        "کیف دستی\r\nکیف مجسلی\n کیف دوشی | کیف روزمره ، کیف اداری",
        mapping,
        {"مجسلی": "مجلسی"},
    )
    assert result == (
        "کیف دستی زنانه | کیف مجلسی زنانه | کیف دوشی زنانه | "
        "کیف روزمره زنانه | کیف اداری زنانه"
    )
    assert unmatched == []


def test_standardize_category_newline_only_with_extra_spaces():
    mapping = {"روزمره": "کیف روزمره زنانه", "دوشی": "کیف دوشی زنانه"}
    result, unmatched = standardize_category(
        "کیف  روزمره \n کیف  دوشی ",
        mapping,
        {},
    )
    assert result == "کیف روزمره زنانه | کیف دوشی زنانه"
    assert unmatched == []


def test_standardize_category_returns_none_when_nothing_matches():
    result, unmatched = standardize_category("نامعتبر", {}, {})
    assert result is None
    assert unmatched == ["نامعتبر"]


def test_load_standard_categories(tmp_path):
    path = tmp_path / "categories.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["parent", "sub"])
    ws.append(["کیف زنانه", "کیف دستی زنانه"])
    ws.append(["کیف زنانه", "—"])
    ws.append(["کیف زنانه", "کیف دوشی زنانه"])
    wb.save(path)
    wb.close()

    mapping = load_standard_categories(path)
    assert mapping == {
        "دستی": "کیف دستی زنانه",
        "دوشی": "کیف دوشی زنانه",
    }
