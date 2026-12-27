"""Tests for color parsing, lookups, canonical keys, and image matching."""

from pathlib import Path

import openpyxl

from luxbaz_import_builder.colors import (
    canonical_color_key,
    color_match_keys,
    display_color_from_token,
    filename_color_token,
    load_color_map,
    lookup_color,
    match_variation_image,
    parse_colors,
    slugify,
)
from luxbaz_import_builder.images import ImageRecord


def _record(name, color):
    return ImageRecord(
        path=Path(name),
        relative=name,
        code="FA-1",
        color=color,
        view="",
        featured=False,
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


def test_slugify_folds_accents_and_builds_filename_tokens():
    assert slugify("Light Blue") == "light-blue"
    assert slugify("Café au Lait (Nescafé)") == "cafe-au-lait-nescafe"
    assert slugify("قهوه\u200cای") == ""
    assert filename_color_token("Café au Lait (Nescafé)") == "Nescafe"
    assert filename_color_token("Dark Café au Lait (Nescafé)") == "Dark_Nescafe"
    assert filename_color_token("Pistachio Green") == "Pistachio_Green"


def test_display_color_from_token_handles_nescafe_overrides():
    assert display_color_from_token("Nescafe") == "Café au Lait (Nescafé)"
    assert display_color_from_token("Dark_Nescafe") == "Dark Café au Lait (Nescafé)"
    assert display_color_from_token("Pistachio_Green") == "Pistachio Green"
    assert display_color_from_token("") == ""


def test_canonical_color_key_maps_filenames_to_product_list_colors():
    assert canonical_color_key("Pistachio Green") == "pistachio"
    assert canonical_color_key("Pistachio_Green") == "pistachio"
    assert canonical_color_key("Navy Blue") == "navy"
    assert canonical_color_key("Navy_Blue") == "navy"
    assert canonical_color_key("Mocha") == "mocha"
    assert canonical_color_key("Café au Lait (Nescafé)") == "cafe-au-lait"
    assert canonical_color_key("Dark Café au Lait (Nescafé)") == (
        "dark-cafe-au-lait"
    )
    assert canonical_color_key("Dark_Nescafe") == "dark-cafe-au-lait"
    assert "pistachio" in color_match_keys("Pistachio_Green")


def test_match_variation_image_prefers_direct_then_canonical_match():
    mapping = {
        "مشکی": "Black",
        "آبی": "Blue",
        "سبز مغز پسته ای": "Pistachio Green",
        "سورمه ای": "Navy Blue",
    }
    gallery_first = [
        _record("FA-1_Blue_Front.webp", "Blue"),
        _record("FA-1_Pistachio_Green.webp", "Pistachio Green"),
        _record("FA-1_Black_Side.webp", "Black"),
    ]
    main = _record("FA-1_Black_Main.webp", "Black")
    images = gallery_first + [main]

    record, matched = match_variation_image(mapping, "مشکی", images)
    assert record is gallery_first[2]
    assert matched is True

    # Direct match wins even when canonical match also exists.
    record, matched = match_variation_image(mapping, "آبی", images)
    assert record is gallery_first[0]
    assert matched is True

    # Canonical DB color pistachio matches filename display name.
    candidates = [
        _record("FA-1_pistachio.webp", "pistachio"),
        _record("FA-1_black.webp", "black"),
    ]
    record, matched = match_variation_image(
        mapping, "سبز مغز پسته ای", candidates
    )
    assert record is candidates[0]
    assert matched is True

    # No color match falls back to the first candidate (gallery first).
    record, matched = match_variation_image(mapping, "قرمز", images)
    assert record is gallery_first[0]
    assert matched is False


def test_match_variation_image_nescafe_token_matches_mapping_name():
    mapping = {
        "نسکافه ای": "Café au Lait (Nescafé)",
        "نسکافه ای پر رنگ": "Dark Café au Lait (Nescafé)",
    }
    candidates = [
        _record("FA-1_Black.webp", "Black"),
        _record("FA-1_Nescafe.webp", "Nescafe"),
        _record("FA-1_Dark_Nescafe.webp", "Dark_Nescafe"),
    ]
    record, matched = match_variation_image(mapping, "نسکافه ای", candidates)
    assert record is candidates[1]
    assert matched is True
    record, matched = match_variation_image(
        mapping, "نسکافه ای پر رنگ", candidates
    )
    assert record is candidates[2]
    assert matched is True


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
