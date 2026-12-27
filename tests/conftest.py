"""Shared pytest fixtures and temporary project builders."""

import json
import sys
from pathlib import Path

import openpyxl
import pytest

REPO_ROOT = Path(__file__).resolve().parents[1]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from luxbaz_import_builder.config import Settings  # noqa: E402


def _write_workbook(path, headers, rows, sheet_title="Sheet1"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_title
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)


def create_sample_project(tmp_path):
    """Create a self-contained miniature project in ``tmp_path``."""
    color_map = tmp_path / "color_mapping.xlsx"
    _write_workbook(
        color_map,
        ["Persian", "English"],
        [("مشکی", "Black"), ("آبی", "Blue"), ("کرمی", "Cream")],
        "Colors",
    )
    standard_categories = tmp_path / "standard_categories.xlsx"
    _write_workbook(
        standard_categories,
        ["Category Level 1 (دسته اصلی)", "Category Level 2 (دسته فرعی)"],
        [
            ("کیف زنانه", "کیف دستی زنانه"),
            ("کیف زنانه", "کیف مجلسی زنانه"),
            ("کیف زنانه", "کیف دوشی زنانه"),
        ],
    )

    headers = [
        "کد محصول",
        "نام محصول ",
        "اسامی محصولات",
        "قیمت فروش اصلی",
        "قیمت تخفیف خورده",
        "دسته بندی",
        "ابعاد",
        "جنس",
        "کاربرد",
        "رنگ",
        "نوع بند",
    ]
    rows = [
        [
            "FA-1001", "کیف تست", None, 1000, 800,
            "کیف دستی | کیف مجسلی", "20*25", "چرم", "اداری | روزمره",
            "مشکی 2 | آبی 3", "بند بلند",
        ],
        [
            "FA-1002", "تخفیف نامعتبر", None, 500, 700,
            "کیف دوشی", "18*22", "چرم", "روزمره", "آبی 1", None,
        ],
        ["FA-1003", None, None, 100, None, "کیف دستی", None, None, None, None, None],
        ["???", "کد خراب", None, 100, None, "کیف دستی", None, None, None, None, None],
        [None, "بدون کد", None, 100, None, "کیف دستی", None, None, None, None, None],
        [
            "FA-1001", "تکراری", None, 900, None,
            "کیف دستی", None, None, None, None, None,
        ],
        [
            "FA-1004", "بدون عکس", None, 200, None,
            "کیف دستی", None, None, None, "مشکی 1", None,
        ],
        [
            "FA-1005", "رنگ ناشناس", None, 300, None,
            "کیف دستی", None, None, None, "بنفش 1", None,
        ],
        [
            "FA-1006", "بدون موجودی", None, 400, None,
            "کیف دستی", None, None, None, "مشکی", None,
        ],
    ]
    source = tmp_path / "Product Database.xlsx"
    _write_workbook(source, headers, rows, "Products")

    images_dir = tmp_path / "images"
    product_images = images_dir / "FA-1001"
    product_images.mkdir(parents=True)
    for name in (
        "FA-1001_Black_Main.webp",
        "FA-1001_Black_Side.webp",
        "FA-1001_Blue_Front.webp",
        "FA-1001_Blue.webp",
    ):
        (product_images / name).write_bytes(b"test")

    reports_dir = tmp_path / "reports"
    reports_dir.mkdir()
    manifest = reports_dir / "manifest.json"
    manifest.write_text(
        json.dumps(
            {
                f"FA-1001/{name}": {
                    "output": f"FA-1001/{name}",
                    "code": "FA-1001",
                    "color": color,
                    "view": view,
                    "featured": featured,
                    "matched": True,
                    "uncertain": False,
                }
                for name, color, view, featured in (
                    ("FA-1001_Black_Main.webp", "Black", "Main", True),
                    ("FA-1001_Black_Side.webp", "Black", "Side", False),
                    ("FA-1001_Blue_Front.webp", "Blue", "Front", False),
                    ("FA-1001_Blue.webp", "Blue", "", False),
                )
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    color_report = reports_dir / "color-report.xlsx"
    wb = openpyxl.Workbook()
    detected = wb.active
    detected.title = "detected"
    detected.append(["product code", "color", "source", "value"])
    missing = wb.create_sheet("missing")
    missing.append(["product code", "color", "problem"])
    missing.append(["FA-1004", "مشکی", "conversion failed"])
    wb.save(color_report)
    wb.close()

    base_cfg = json.loads((REPO_ROOT / "settings.json").read_text(encoding="utf-8"))
    base_cfg["files"].update(
        {
            "source": str(source),
            "source_sheet": "Products",
            "output": str(tmp_path / "out.xlsx"),
            "color_map": str(color_map),
            "standard_categories": str(standard_categories),
            "images_dir": str(images_dir),
            "manifest": str(manifest),
            "color_report": str(color_report),
        }
    )
    base_cfg["images"]["url_base"] = "https://example.test/uploads/{year}/{month}/"
    base_cfg["images"]["url_base_date"] = "2026-12"
    base_cfg["color_map"]["sheet"] = "Colors"
    settings_path = tmp_path / "settings.json"
    settings_path.write_text(
        json.dumps(base_cfg, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    settings = Settings.from_file(settings_path, base_dir=tmp_path)
    return {
        "tmp_path": tmp_path,
        "settings_path": settings_path,
        "settings": settings,
        "source": source,
        "color_map": color_map,
        "standard_categories": standard_categories,
        "images_dir": images_dir,
        "manifest": manifest,
        "color_report": color_report,
        "reports_dir": reports_dir,
        "output": tmp_path / "out.xlsx",
    }


@pytest.fixture
def sample_project(tmp_path):
    return create_sample_project(tmp_path)


def read_rows(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        return [list(row) for row in ws.iter_rows(values_only=True)]
    finally:
        wb.close()
