"""Tests for text normalization helpers."""

from luxbaz_import_builder.text import color_key, normalize


def test_normalize_translates_persian_and_arabic_digits():
    assert normalize("۱۲۳۴۵۶۷۸۹۰") == "1234567890"
    assert normalize("٠١٢٣٤٥٦٧٨٩") == "0123456789"


def test_normalize_normalizes_letters_and_dashes():
    assert normalize("كيف ى – —") == "کیف ی - -"


def test_normalize_empty_values():
    assert normalize(None) == ""
    assert normalize("") == ""


def test_color_key_collapses_zwnj_dash_and_spaces():
    assert color_key("سورمه\u200cای") == "سورمه ای"
    assert color_key("  آبی-روشن  ") == "آبی روشن"
    assert color_key(None) == ""
