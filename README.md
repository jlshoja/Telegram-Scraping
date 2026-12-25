# Luxbaz WooCommerce Import Builder

This project builds the WooCommerce import workbook `woocommerce_import.xlsx`
from the Persian product database (`Product Database.xlsx`), the color mapping
workbook, the standard category list, and the local product-image folders.

> The old Telegram scraping, post matching/filling, and Telegram image-download
> pipeline has been removed. The builder works completely offline from local
> Excel files and local product images.

## Features

- Generates the 39-column WooCommerce import layout defined in `settings.json`.
- Exports one parent product per valid product code plus one variation per color.
- Reads prices from `قیمت فروش اصلی` and optional discounts from
  `قیمت تخفیف خورده` (a discount is used only when it is lower than the regular
  price).
- Standardizes `دسته بندی` values against `standard_categories.xlsx` with
  configurable aliases and `کیف زنانه>` parent prefixes.
- Writes attributes for color, application, material, dimensions, and strap.
- Builds featured/gallery image URLs from local product image folders and
  matches variation images to colors.
- Skips products without a name, price, valid code, duplicate code, or images
  (unless `--allow-no-images` is used).
- Settings-driven — edit `settings.json` instead of code for paths, headers,
  labels, formats, and aliases.
- Covered by an offline pytest suite.

## Requirements

- Python 3.10 or newer
- Windows PowerShell / `run.bat` (the Python CLI also works on other systems)
- Runtime dependency: `openpyxl>=3.1` (`requirements.txt`)
- Development/test dependency: `pytest>=8` (`requirements-dev.txt`)

## Setup

```powershell
pip install -r requirements.txt
# optional, for tests:
pip install -r requirements-dev.txt
```

### Data locations

All paths in `settings.json` are relative to this project's root folder unless
they are absolute:

| Setting | Default | Purpose |
|---|---|---|
| `files.source` | `../Common Data/Product Database.xlsx` | Input product database |
| `files.color_map` | `../Common Data/color_mapping.xlsx` | Persian → English color map |
| `files.standard_categories` | `../Common Data/standard_categories.xlsx` | Standard category list |
| `files.images_dir` | `../Image Processing/data/output/site-ready` | Product image folders (`<CODE>/...webp`) |
| `files.output` | `woocommerce_import.xlsx` | Generated WooCommerce import sheet |

The source, color-map, category, and image folders are shared project data and
are intentionally kept outside this repository.

## Usage

```powershell
python build_woocommerce.py
```

Double-click `run.bat` for the menu:

| Option | Action |
|---|---|
| `1` | Build `woocommerce_import.xlsx` (images required) |
| `2` | Build `woocommerce_import.xlsx` with `--allow-no-images` |
| `0` | Exit |

You can also call the menu directly: `run.bat 1`, `run.bat 2`.

### Common commands

| Task | Command |
|---|---|
| Build import sheet (require images) | `python build_woocommerce.py` |
| Build import sheet without requiring images | `python build_woocommerce.py --allow-no-images` |
| Test only specific product codes | `python build_woocommerce.py --codes FA-1959,TR-402` |
| Build without category standardization | `python build_woocommerce.py --no-fix-categories` |
| Override source/output files | `python build_woocommerce.py --src path.xlsx --out path.xlsx` |
| Override color map / images dir | `python build_woocommerce.py --color-map path.xlsx --images-dir path` |
| Override image URL base | `python build_woocommerce.py --image-base "https://luxbaz.com/wp-content/uploads/2026/12/"` |
| Use another settings file | `python build_woocommerce.py --settings other.json` |
| Run tests | `python -m pytest -q` |

## Build Rules

- **Product selection:** only rows with a valid code matching `code_pattern`
  (`PREFIX-NUMBER`), a product name (or fallback `اسامی محصولات`), and a regular
  price are exported. Duplicate codes are skipped after the first occurrence.
- **Discounts:** `قیمت تخفیف خورده` is written as `sale_price` with
  `sale_tag` only when `0 < sale < regular_price`; otherwise it is ignored with
  a warning and the row is exported without a discount.
- **Categories:** parts of `دسته بندی` are split on `|`, `-`, `–`, `—`, `،`,
  `,`, or line breaks (`\n` / `\r\n`), stripped of `کیف` / `زنانه`, normalized
  through `category_aliases`, and
  matched against `standard_categories.xlsx`. Output parts are prefixed with
  `کیف زنانه>` and joined with ` | `. Unmatched parts are dropped and reported;
  when no part matches, the category is cleared. The `unusual category value`
  prefix warning only applies when standardization is off
  (`--no-fix-categories`).
- **Variations:** one variation per unique color is created using the English
  color slug from `color_mapping.xlsx` (or `colors.extra_slugs`), with stock
  parsed from values like `مشکی 2 | آبی 3`. Missing stock becomes `ناموجود`;
  unknown colors skip their variation with a warning.
- **Images:** main image is detected by `images.main_name_pattern`; other images
  form the gallery in natural order. Image URLs use `images.url_base` with
  `{year}/{month}/{day}` substituted from today or `images.url_base_date`.
  Variation images are color-matched from gallery filenames, then keywords, then
  fallback to the first gallery image (or main image).
- **Default image requirement:** products without any images are skipped unless
  `options.require_images` is `false` or `--allow-no-images` is passed.

## Project Structure

```
build_woocommerce.py           # Thin CLI wrapper (existing command preserved)
run.bat                        # Windows menu wrapper
settings.json                  # All fixed parameters and column mappings
requirements.txt               # Runtime dependencies
requirements-dev.txt           # Test dependencies
luxbaz_import_builder/
  __init__.py
  config.py                    # Settings loading/validation/path resolution
  text.py                      # Persian/Arabic normalization and color keys
  categories.py                # Category standardization
  colors.py                    # Color parsing, lookup, image matching
  images.py                    # Local image folder discovery/URL helpers
  woocommerce.py               # Import sheet builder + CLI
tests/                         # Offline pytest suite
```

## Troubleshooting

| Symptom | Cause / Fix |
|---|---|
| Output has header only / `0 products` | Products were skipped for missing images or no valid name/price. Check `files.images_dir`, or run with `--allow-no-images`. |
| `missing column: ...` | The source workbook header does not match `settings.json` → `source_columns`. Keep Persian headers exact (including trailing spaces). |
| `unknown color ..., variation skipped` | Add the color to `color_mapping.xlsx` or `colors.extra_slugs` in `settings.json`. |
| `discount price ... sale price ignored` | Sale price was zero, negative, equal to, or higher than the regular price. |
| `category not in standard_categories` | Add the subcategory to `standard_categories.xlsx` or an alias to `category_aliases`. |
| No images in output but images exist | Verify `files.images_dir` points to the folder containing `<CODE>/` subfolders. |

See `ARCHITECTURE.md`, `DEVELOPMENT.md`, and `CHANGELOG.md` for more detail.
