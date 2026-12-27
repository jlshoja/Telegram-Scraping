"""Tests for site-ready image catalog, filename parsing, and report loading."""

import json
from pathlib import Path

import openpyxl

from luxbaz_import_builder.images import (
    ImageCatalog,
    image_url,
    load_missing_report,
    natural_key,
    parse_output_filename,
)


def _write_files(folder, names):
    folder.mkdir(parents=True, exist_ok=True)
    for name in names:
        (folder / name).write_bytes(b"test")


def test_natural_key_orders_numbers_numerically():
    names = [
        "FA-2_Black.webp",
        "FA-10_Black.webp",
        "FA-1_Black.webp",
    ]
    assert sorted(names, key=natural_key) == [
        "FA-1_Black.webp", "FA-2_Black.webp", "FA-10_Black.webp"
    ]


def test_parse_output_filename_handles_underscore_codes_and_views():
    parsed = parse_output_filename(
        Path("AB_100_Black_Main.webp"), code="AB_100"
    )
    assert parsed.code == "AB_100"
    assert parsed.color_token == "Black"
    assert parsed.color == "Black"
    assert parsed.view == "Main"
    assert parsed.duplicate == 1
    assert parsed.featured is True

    parsed = parse_output_filename(
        Path("AB_100_Navy_Blue_Gallery_01.webp"), code="AB_100"
    )
    assert parsed.color == "Navy Blue"
    assert parsed.view == "Gallery_01"
    assert parsed.featured is False

    parsed = parse_output_filename(
        Path("AB_100_Black_Top_01.webp"), code="AB_100"
    )
    assert parsed.color == "Black"
    assert parsed.view == "Top_01"
    assert parsed.duplicate == 1

    parsed = parse_output_filename(
        Path("AB_100_Black_02.webp"), code="AB_100"
    )
    assert parsed.color == "Black"
    assert parsed.view == ""
    assert parsed.duplicate == 2

    parsed = parse_output_filename(
        Path("AB_100_Black_Detail.webp"), code="AB_100"
    )
    assert parsed.color == "Black Detail"
    assert parsed.view == ""


def test_parse_output_filename_applies_nescafe_display_names():
    assert parse_output_filename(
        Path("FA-1_Nescafe.webp"), code="FA-1"
    ).color == "Café au Lait (Nescafé)"
    parsed = parse_output_filename(
        Path("FA-1_Dark_Nescafe_Main.webp"), code="FA-1"
    )
    assert parsed.color == "Dark Café au Lait (Nescafé)"
    assert parsed.view == "Main"
    assert parsed.featured is True


def test_catalog_uses_manifest_and_sorts_gallery(tmp_path):
    images_dir = tmp_path / "site-ready"
    folder = images_dir / "FA-2"
    _write_files(
        folder,
        [
            "FA-2_Black_Main.webp",
            "FA-2_Blue_Back.webp",
            "FA-2_Blue_Front.webp",
            "FA-2_Blue_Gallery_01.webp",
            "FA-2_Blue_Top_01.webp",
            "FA-2_Blue.webp",
        ],
    )
    manifest = tmp_path / "manifest.json"
    entries = {}
    for name, color, view, featured in (
        ("FA-2_Black_Main.webp", "Black", "Main", True),
        ("FA-2_Blue_Back.webp", "Blue", "Back", False),
        ("FA-2_Blue_Front.webp", "Blue", "Front", False),
        ("FA-2_Blue_Gallery_01.webp", "Blue", "Gallery_01", False),
        ("FA-2_Blue_Top_01.webp", "Blue", "Top_01", False),
        ("FA-2_Blue.webp", "Blue", "", False),
    ):
        entries[f"FA-2/{name}"] = {
            "output": f"FA-2/{name}",
            "code": "FA-2",
            "color": color,
            "view": view,
            "featured": featured,
            "matched": True,
            "uncertain": False,
        }
    manifest.write_text(json.dumps(entries), encoding="utf-8")

    catalog = ImageCatalog(images_dir, manifest)
    assert catalog.using_manifest is True
    product = catalog.get("fa-2")
    assert product.main.name == "FA-2_Black_Main.webp"
    assert [p.name for p in product.gallery] == [
        "FA-2_Blue_Gallery_01.webp",
        "FA-2_Blue_Front.webp",
        "FA-2_Blue_Back.webp",
        "FA-2_Blue_Top_01.webp",
        "FA-2_Blue.webp",
    ]
    assert product.main_record.featured is True


def test_catalog_falls_back_to_scan_and_surfaces_manifest_warnings(tmp_path):
    images_dir = tmp_path / "site-ready"
    folder = images_dir / "FA-3"
    _write_files(
        folder,
        [
            "FA-3_Blue_Back.webp",
            "FA-3_Blue_02.webp",
            "FA-3_Blue_Front.webp",
            "ignore.txt",
        ],
    )
    manifest = tmp_path / "manifest.json"
    manifest.write_text(
        json.dumps(
            {
                "missing": {
                    "output": "FA-3/FA-3_Ghost_Main.webp",
                    "code": "FA-3",
                    "color": "Ghost",
                    "view": "Main",
                    "featured": True,
                }
            }
        ),
        encoding="utf-8",
    )

    catalog = ImageCatalog(images_dir, manifest)
    product = catalog.get("FA-3")
    # No featured image on disk: first image in gallery order becomes main.
    assert product.main.name == "FA-3_Blue_Front.webp"
    assert [p.name for p in product.gallery] == [
        "FA-3_Blue_Back.webp",
        "FA-3_Blue_02.webp",
    ]
    assert not any("Ghost" in path.name for path in product.gallery)
    assert any("manifest: output file missing on disk" in w for w in catalog.warnings)
    assert any("FA-3 not in manifest" in w for w in catalog.warnings)

    missing_manifest = ImageCatalog(images_dir, tmp_path / "absent.json")
    assert missing_manifest.using_manifest is False
    scanned = missing_manifest.get("FA-3")
    assert scanned.main.name == "FA-3_Blue_Front.webp"
    assert any("manifest not found" in w for w in missing_manifest.warnings)


def test_catalog_surfaces_uncertain_and_unmatched_manifest_colors(tmp_path):
    images_dir = tmp_path / "site-ready"
    folder = images_dir / "FA-4"
    _write_files(folder, ["FA-4_Black_Main.webp"])
    manifest = tmp_path / "manifest.json"
    manifest.write_text(
        json.dumps(
            {
                "FA-4/FA-4_Black_Main.webp": {
                    "output": "FA-4/FA-4_Black_Main.webp",
                    "code": "FA-4",
                    "color": "Mystery",
                    "view": "Main",
                    "featured": True,
                    "matched": False,
                    "uncertain": True,
                    "allowed": "black, blue",
                }
            }
        ),
        encoding="utf-8",
    )
    catalog = ImageCatalog(images_dir, manifest)
    catalog.get("FA-4")
    assert any("color uncertain" in w for w in catalog.warnings)
    assert any("not in allowed colors" in w for w in catalog.warnings)
    assert any("black, blue" in w for w in catalog.warnings)


def test_load_missing_report_groups_rows_by_code(tmp_path):
    report = tmp_path / "color-report.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "missing"
    ws.append(["product code", "color", "problem"])
    ws.append(["FA-10", "نقره ای", "unrecognized Persian label"])
    ws.append(["fa-10", "طلایی", "failed conversion"])
    ws.append([None, "x", "ignored"])
    wb.save(report)
    wb.close()

    missing, warnings = load_missing_report(report)
    assert warnings == []
    assert missing == {
        "FA-10": [
            ("نقره ای", "unrecognized Persian label"),
            ("طلایی", "failed conversion"),
        ]
    }
    assert load_missing_report(tmp_path / "absent.xlsx") == ({}, [])
    assert load_missing_report(None) == ({}, [])


def test_image_url_quotes_filename():
    assert image_url(Path("photo name.webp"), "https://x.test/u/") == (
        "https://x.test/u/photo%20name.webp"
    )
