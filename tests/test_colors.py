"""Tests for color parsing, lookups, and image matching."""

from pathlib import Path

import openpyxl

from luxbaz_import_builder.colors import (
    detect_filename_color,
    image_keywords,
    load_color_map,
    lookup_color,
    match_color_image,
    parse_colors,
    slugify,
)


def test_parse_colors_with_stock_and_missing_stock():
    assert parse_colors("مشکی 2 | آبی-3 | سبز") == [
        ("مشکی", 2),
        ("آبی", 3),
        ("سبز", None),
    ]
    assert parse_colors("مشکی۳ | کرمی ۱") == [("مشکی", 3), ("کرمی", 1)]
    assert parse_colors(None) == []


def test_lookup_color_exact_alias_prefix_and_abbreviation():
    mapping = {"مشکی": "Black", "نسکافه ای": "Coffee", "سبز": "Green"}
    aliases = {"سرمه ای": "مشکی"}
    assert lookup_color(mapping, "مشکی", aliases) == "Black"
    assert lookup_color(mapping, "سرمه ای", aliases) == "Black"
    assert lookup_color(mapping, "سبز زمردی", aliases) == "Green"
    assert lookup_color(mapping, "نسکافه", aliases) == "Coffee"
    assert lookup_color(mapping, "ناموجود", aliases) is None


def test_slugify_and_keywords():
    assert slugify("Light Blue") == "light-blue"
    assert slugify("قهوه\u200cای") == ""
    mapping = {"آبی": "Light Blue"}
    assert image_keywords(
        mapping, "آبی", aliases={}, stopwords=frozenset({"light"})
    ) == ["blue"]


def test_detect_filename_color_prefers_earliest_match():
    mapping = {
        "مشکی": "Black",
        "سفید": "White",
        "قهوه ای": "Brown",
    }
    assert detect_filename_color(mapping, "FA-1-black-leather-on-white") == "Black"
    assert detect_filename_color(mapping, "FA-1-brown-02") == "Brown"
    assert detect_filename_color(mapping, "FA-1-unknown") is None


def test_match_color_image_prefers_color_match_then_gallery_fallback(tmp_path):
    mapping = {"مشکی": "Black", "آبی": "Blue"}
    gallery = [
        tmp_path / "FA-1-blue-01.webp",
        tmp_path / "FA-1-black-01.webp",
    ]
    main = tmp_path / "FA-1-main.webp"
    image, matched = match_color_image(
        mapping, "مشکی", gallery, main, aliases={}, stopwords=frozenset()
    )
    assert image == gallery[1]
    assert matched is True

    image, matched = match_color_image(
        mapping, "قرمز", gallery, main, aliases={}, stopwords=frozenset()
    )
    assert image == gallery[0]
    assert matched is False


def test_load_color_map_reads_workbook_and_handles_missing(tmp_path):
    path = tmp_path / "colors.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Colors"
    ws.append(["Persian", "English"])
    ws.append(["مشکی", "Black"])
    ws.append(["سورمه\u200cای", "Navy"])
    ws.append([None, "Ignored"])
    wb.save(path)
    wb.close()

    mapping = load_color_map(path, sheet="Colors")
    assert mapping == {"مشکی": "Black", "سورمه ای": "Navy"}
    assert load_color_map(Path(tmp_path) / "missing.xlsx") == {}
