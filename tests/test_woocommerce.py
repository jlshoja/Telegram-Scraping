"""Tests for the WooCommerce import sheet builder."""

import openpyxl

from conftest import read_rows
from luxbaz_import_builder.woocommerce import build_import_sheet, main


def header_index(rows):
    return {name: i for i, name in enumerate(rows[0])}


def row_by_sku(rows, sku):
    idx = header_index(rows)["sku"]
    return next(row for row in rows[1:] if row[idx] == sku)


def value(rows, sku, column):
    return row_by_sku(rows, sku)[header_index(rows)[column]]


def test_build_requires_images_by_default(sample_project):
    settings = sample_project["settings"]
    stats = build_import_sheet(settings)
    rows = read_rows(settings.output)

    assert rows[0] == list(settings.output_headers)
    assert len(rows) == 4  # header + FA-1001 parent + 2 variations
    assert stats["products"] == 1
    assert stats["variations"] == 2
    assert stats["no_images"] == 4
    assert stats["discounted"] == 1
    assert stats["category_fixed"] == 1

    assert value(rows, "FA-1001", "post_title") == "کیف تست کد FA-1001"
    assert value(rows, "FA-1001", "regular_price") == 1000
    assert value(rows, "FA-1001", "sale_price") == 800
    assert value(rows, "FA-1001", "sale_tag") == "تخفیف خورده‌ها"
    assert value(rows, "FA-1001", "categories") == (
        "کیف زنانه>کیف دستی زنانه | کیف زنانه>کیف مجلسی زنانه"
    )
    assert value(rows, "FA-1001", "attribute:color") == "مشکی|آبی"
    assert value(rows, "FA-1001", "attribute_name:color") == "رنگ"
    assert value(rows, "FA-1001", "attribute:application") == "اداری|روزمره"
    assert value(rows, "FA-1001", "attribute:material") == "چرم"
    assert value(rows, "FA-1001", "attribute:dimention") == "20*25"
    assert value(rows, "FA-1001", "attribute:strap") == "بند بلند"
    assert value(rows, "FA-1001", "images") == (
        "https://example.test/uploads/2026/12/FA-1001_Black_Main.webp"
    )
    assert value(rows, "FA-1001", "gallery_images") == (
        "https://example.test/uploads/2026/12/FA-1001_Blue_Front.webp|"
        "https://example.test/uploads/2026/12/FA-1001_Black_Side.webp|"
        "https://example.test/uploads/2026/12/FA-1001_Blue.webp"
    )
    assert value(rows, "FA-1001", "image_filename") == (
        "FA-1001_Black_Main.webp|FA-1001_Blue_Front.webp|"
        "FA-1001_Black_Side.webp|FA-1001_Blue.webp"
    )

    assert value(rows, "FA-1001-black", "post_type") == "product_variation"
    assert value(rows, "FA-1001-black", "parent_sku") == "FA-1001"
    assert value(rows, "FA-1001-black", "stock_quantity") == 2
    assert value(rows, "FA-1001-black", "images") == (
        "https://example.test/uploads/2026/12/FA-1001_Black_Side.webp"
    )
    assert value(rows, "FA-1001-black", "image_titles") == (
        "کیف تست کد FA-1001 - مشکی"
    )
    assert value(rows, "FA-1001-blue", "stock_quantity") == 3
    assert value(rows, "FA-1001-blue", "images") == (
        "https://example.test/uploads/2026/12/FA-1001_Blue_Front.webp"
    )


def test_allow_no_images_exports_and_validates_rows(sample_project):
    base = sample_project["settings"]
    settings = base.with_overrides(require_images=False)
    stats = build_import_sheet(settings)
    rows = read_rows(settings.output)

    assert len(rows) == 11  # header + 5 parents + 5 variations
    assert stats["products"] == 5
    assert stats["variations"] == 5
    assert stats["duplicate"] == 1
    assert stats["invalid"] == 1
    assert stats["no_code"] == 1
    assert stats["no_name"] == 1
    assert stats["unknown_slug"] == 1
    assert stats["missing_image_reports"] == 1
    assert stats["discounted"] == 1
    assert stats["category_fixed"] == 5

    # Invalid discount is ignored (no sale price/tag).
    assert value(rows, "FA-1002", "regular_price") == 500
    assert value(rows, "FA-1002", "sale_price") is None
    assert value(rows, "FA-1002", "sale_tag") is None
    assert value(rows, "FA-1002", "categories") == "کیف زنانه>کیف دوشی زنانه"
    assert value(rows, "FA-1002-blue", "stock_quantity") == 1

    # Product without images is exported with empty image cells.
    assert value(rows, "FA-1004", "images") is None
    assert value(rows, "FA-1004", "gallery_images") is None

    # Unknown color keeps the parent and skips the variation.
    assert value(rows, "FA-1005", "attribute:color") == "بنفش"
    assert not any(row[header_index(rows)["sku"]] == "FA-1005-"
                   for row in rows[1:])

    # Missing stock quantity falls back to out-of-stock label.
    assert value(rows, "FA-1006", "stock_quantity") is None
    assert value(rows, "FA-1006-black", "stock_quantity") == "ناموجود"


def test_codes_filter_limits_exported_products(sample_project):
    settings = sample_project["settings"].with_overrides(require_images=False)
    stats = build_import_sheet(settings, codes="fa-1002")
    rows = read_rows(settings.output)

    assert stats["products"] == 1
    assert stats["variations"] == 1
    assert len(rows) == 3
    assert row_by_sku(rows, "FA-1002") is not None
    assert value(rows, "FA-1002-blue", "sku") == "FA-1002-blue"


def test_standard_category_without_کیف_prefix_does_not_warn(
    sample_project, capsys
):
    std_path = sample_project["standard_categories"]
    wb = openpyxl.load_workbook(std_path)
    ws = wb.active
    ws.append(("کیف زنانه", "کوله پشتی زنانه"))
    wb.save(std_path)
    wb.close()

    source = sample_project["source"]
    wb = openpyxl.load_workbook(source)
    ws = wb.active
    ws.append([
        "FA-1007", "کوله تست", None, 500, None, "کوله پشتی",
        None, None, None, "مشکی 1", None,
    ])
    wb.save(source)
    wb.close()

    settings = sample_project["settings"].with_overrides(require_images=False)
    build_import_sheet(settings, codes="FA-1007")
    output = capsys.readouterr().out

    assert "unusual category value" not in output
    rows = read_rows(settings.output)
    assert value(rows, "FA-1007", "categories") == "کیف زنانه>کوله پشتی زنانه"


def test_category_not_in_standard_list_warns_and_clears(sample_project, capsys):
    source = sample_project["source"]
    wb = openpyxl.load_workbook(source)
    ws = wb.active
    ws.append([
        "FA-1009", "دسته ناشناس", None, 500, None, "کیف عجیب",
        None, None, None, "مشکی 1", None,
    ])
    wb.save(source)
    wb.close()

    settings = sample_project["settings"].with_overrides(require_images=False)
    stats = build_import_sheet(settings, codes="FA-1009")
    output = capsys.readouterr().out

    assert "category not in standard_categories: کیف عجیب" in output
    assert "category cleared, no standard match" in output
    assert stats["category_unmatched"] == 1
    assert stats["category_cleared"] == 1
    rows = read_rows(settings.output)
    assert value(rows, "FA-1009", "categories") is None


def test_no_fix_categories_still_reports_unusual_prefix(sample_project, capsys):
    source = sample_project["source"]
    wb = openpyxl.load_workbook(source)
    ws = wb.active
    ws.append([
        "FA-1008", "کوله خام", None, 500, None, "کوله پشتی",
        None, None, None, None, None,
    ])
    wb.save(source)
    wb.close()

    settings = sample_project["settings"].with_overrides(require_images=False)
    build_import_sheet(settings, codes="FA-1008", no_fix_categories=True)
    output = capsys.readouterr().out

    assert "unusual category value: 'کوله پشتی'" in output


def test_no_fix_categories_keeps_raw_category_value(sample_project):
    settings = sample_project["settings"].with_overrides(require_images=False)
    build_import_sheet(settings, codes="FA-1002", no_fix_categories=True)
    rows = read_rows(settings.output)
    assert value(rows, "FA-1002", "categories") == "کیف زنانه>کیف دوشی"


def test_blank_rows_are_ignored_but_nonempty_missing_code_rows_counted(
    sample_project,
):
    source = sample_project["source"]
    wb = openpyxl.load_workbook(source)
    ws = wb.active
    ws.append([None] * 11)
    ws.append(["", "   ", None, None, None, None, None, None, None, None, None])
    ws.append([None, "ردیف بدون کد", None, 100, None, None, None, None, None, None, None])
    wb.save(source)
    wb.close()

    settings = sample_project["settings"].with_overrides(require_images=False)
    stats = build_import_sheet(settings, codes="FA-1001")

    # Fixture already has one non-empty no-code row ("بدون کد"), plus the
    # non-empty row appended above; the two completely blank rows must not
    # increment no_code.
    assert stats["no_code"] == 2
    assert stats["products"] == 1


def test_summary_stats_ignore_products_skipped_for_missing_images(
    sample_project,
):
    source = sample_project["source"]
    wb = openpyxl.load_workbook(source)
    ws = wb.active
    ws.append([
        "FA-1010", "بدون عکس با تخفیف", None, 1000, 800, "کیف عجیب",
        None, None, None, "مشکی 1", None,
    ])
    wb.save(source)
    wb.close()

    settings = sample_project["settings"]
    stats = build_import_sheet(settings, codes="FA-1010")
    rows = read_rows(settings.output)

    assert len(rows) == 1  # header only, product skipped for no images
    assert stats["products"] == 0
    assert stats["no_images"] == 1
    assert stats["discounted"] == 0
    assert stats["category_fixed"] == 0
    assert stats["category_unmatched"] == 0
    assert stats["category_cleared"] == 0


def test_manifest_fallback_scan_still_builds_images(sample_project, capsys):
    settings = sample_project["settings"].with_overrides(
        manifest=sample_project["tmp_path"] / "missing-manifest.json"
    )
    stats = build_import_sheet(settings, codes="FA-1001")
    output = capsys.readouterr().out
    rows = read_rows(settings.output)

    assert stats["products"] == 1
    assert "manifest not found" in output
    assert "folder scan" in output
    assert "Build report" in output
    assert value(rows, "FA-1001", "images") == (
        "https://example.test/uploads/2026/12/FA-1001_Black_Main.webp"
    )
    assert value(rows, "FA-1001", "gallery_images") == (
        "https://example.test/uploads/2026/12/FA-1001_Blue_Front.webp|"
        "https://example.test/uploads/2026/12/FA-1001_Black_Side.webp|"
        "https://example.test/uploads/2026/12/FA-1001_Blue.webp"
    )


def test_missing_image_report_is_surfaced_for_product(sample_project, capsys):
    settings = sample_project["settings"].with_overrides(require_images=False)
    stats = build_import_sheet(settings, codes="FA-1004")
    output = capsys.readouterr().out

    assert stats["missing_image_reports"] == 1
    assert "FA-1004 missing image for مشکی: conversion failed" in output


def test_cli_entrypoint_with_temp_settings(sample_project):
    settings_path = sample_project["settings_path"]
    out_path = sample_project["tmp_path"] / "cli_out.xlsx"
    stats = main(
        [
            "--settings",
            str(settings_path),
            "--out",
            str(out_path),
            "--allow-no-images",
            "--codes",
            "FA-1001,FA-1002",
        ]
    )
    assert stats["products"] == 2
    rows = read_rows(out_path)
    assert rows[0][0] == "post_type"
    assert len(rows) == 6  # header + 2 parents + 3 variations


def test_cli_can_override_source_and_color_map(sample_project):
    settings_path = sample_project["settings_path"]
    out_path = sample_project["tmp_path"] / "cli_out_override.xlsx"
    stats = main(
        [
            "--settings",
            str(settings_path),
            "--src",
            str(sample_project["source"]),
            "--color-map",
            str(sample_project["color_map"]),
            "--images-dir",
            str(sample_project["images_dir"]),
            "--manifest",
            str(sample_project["manifest"]),
            "--color-report",
            str(sample_project["color_report"]),
            "--out",
            str(out_path),
            "--allow-no-images",
        ]
    )
    assert stats["products"] == 5
    assert out_path.exists()
