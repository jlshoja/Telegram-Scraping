# Architecture

## Overview

The project is a small, offline Python CLI application that converts a Persian
product database workbook into a WooCommerce import sheet. It has no network,
Telegram, or database server dependencies; all inputs are local files.

```
settings.json
     │
     ▼
config.Settings ──────────────────────────────────────────────┐
     │                                                        │
     ├──► categories.load_standard_categories ──┐             │
     ├──► colors.load_color_map ────────────────┤             │
     ├──► images.ImageCatalog ──────────────────┤             │
     ├──► images.load_missing_report ───────────┤             │
     │                                          ▼             │
     └──► woocommerce.build_import_sheet ◄── source workbook  │
                    │                                         │
                    ▼                                         │
          woocommerce_import.xlsx ◄───────────────────────────┘
```

## Module Responsibilities

| Module | Responsibility | I/O |
|---|---|---|
| `luxbaz_import_builder/config.py` | Load `settings.json`, validate required keys, resolve relative paths from the project root, resolve image URL date placeholders, expose an immutable `Settings` dataclass. | Reads JSON |
| `luxbaz_import_builder/text.py` | Normalize Persian/Arabic digits and letters; build lookup keys for colors. Pure functions. | None |
| `luxbaz_import_builder/categories.py` | Strip `کیف`/`زنانه` affixes, load standard categories, split/standardize category values, report unmatched parts. | Reads category workbook |
| `luxbaz_import_builder/colors.py` | Parse `رنگ` values with optional stock, load the color map, resolve Persian colors to English, build accent-folded slugs and filename tokens (including Nescafé overrides), compute canonical color keys, match variation images against image record colors. | Reads color-map workbook |
| `luxbaz_import_builder/images.py` | Parse the v3.0.0 output filename standard, build an `ImageCatalog` from `manifest.json` with site-ready folder-scan fallback, validate manifest outputs against disk, surface uncertain/unmatched/missing warnings, select main and ordered gallery images, load `color-report.xlsx` `missing` rows, build encoded image URLs. | Reads manifest, image filenames, color report |
| `luxbaz_import_builder/report.py` | Format and print aligned ASCII tables for the build summary, images, categories, skipped rows, and warnings. Pure formatting helpers. | stdout |
| `luxbaz_import_builder/woocommerce.py` | Orchestrate parsing, validation, category/color/attribute/image logic, parent/variation row generation, warnings/stats, workbook output, CLI argument handling. | Reads source workbook, writes output workbook |
| `build_woocommerce.py` (root) | Thin compatibility CLI wrapper: `python build_woocommerce.py ...`. | None |
| `run.bat` | Windows menu wrapper around the CLI with exit-code propagation. | None |

## Data Flow

1. CLI arguments are parsed in `woocommerce.main()`.
2. `Settings.from_file()` loads `settings.json` and resolves project-relative
   paths to absolute `Path` values; CLI overrides build a new immutable
   `Settings` via `with_overrides()`.
3. Color map and standard categories are loaded fresh for each run. One
   `ImageCatalog` is created from `files.manifest` + `files.images_dir`, and the
   optional `files.color_report` `missing` sheet is loaded once.
4. The source workbook is opened read-only and rows are read once into memory;
   headers are resolved by exact Persian name (not fixed column numbers).
5. For each row: code validation → duplicate check → name, price, discount →
   category standardization → attribute parsing → image lookup → parent row and
   variation rows.
6. Output rows are written to a new workbook with the exact `output_headers`
   order from `settings.json`.

## Key Design Decisions

- **Single configuration contract:** `settings.json` owns paths, headers,
  output layout, labels, formats, aliases, and image URL rules. The old global
  module state (`configure()` mutating ~20 globals) was replaced by a frozen
  `Settings` dataclass passed explicitly, making the builder testable and
  re-entrant.
- **No Telegram dependencies:** scraping, authentication, cached posts,
  post-text extraction/filling, and Telegram image downloading were removed.
  The project is now an offline import builder only.
- **Shared category rules:** category standardization lives in one module used
  by the builder; there is no second copy in a filler script.
- **External shared data:** product database, color map, standard categories,
  and processed product images remain in sibling folders. `settings.json`
  points to the Image Processing v3.0.0 output
  (`../Image Processing/data/output/site-ready`) plus its reports
  (`manifest.json` and `color-report.xlsx`). Nothing under
  `Image Processing/data/` is modified by this project.
- **Manifest-first, scan fallback:** the manifest is authoritative for product
  code, color, view, featured flag, and output path; entries whose file is
  missing on disk are excluded with a warning. If the manifest is absent,
  invalid, or lacks a product, the catalog scans the product's site-ready folder
  and parses `<ProductCode>_<Color>[_<View>][_NN].webp`. The product code comes
  from the manifest/folder so codes with underscores stay intact, only known
  view tokens are treated as views, and trailing `_NN` is a duplicate counter.
- **Deterministic image selection:** main image is `featured == true` or
  `view == Main`; otherwise the first image in gallery order. Gallery order is
  view rank (`Gallery_01`, `Front`, `Side`, `Back`, `Top`, `Top_01`, `Top_02`,
  unlabeled) then natural filename order.
- **Color matching without blind token lowercasing:** variation colors resolve
  Persian → English via `color_mapping.xlsx`, then compare direct slugs first
  and canonical color families second (e.g. `Pistachio_Green`/`Pistachio Green`
  ↔ `pistachio`, `Navy_Blue` ↔ `navy`, `Mocha` ↔ `mocha`). `Café au Lait
  (Nescafé)` and `Dark Café au Lait (Nescafé)` use the filename tokens
  `Nescafe` and `Dark_Nescafe`. Candidate order is gallery first, then main.
- **Missing report surfacing:** `color-report.xlsx` `missing` rows (unrecognized
  Persian labels / failed conversions) become per-code warnings and increment
  `missing_image_reports`; the builder never assumes a missing image exists.
- **Preserved CLI contract:** `python build_woocommerce.py` and its existing
  flags (`--settings`, `--codes`, `--src`, `--out`, `--color-map`,
  `--images-dir`, `--manifest`, `--color-report`, `--image-base`,
  `--allow-no-images`, `--no-fix-categories`) remain supported. `--manifest` and
  `--color-report` are additive overrides for the new settings file paths.
- **Reserved output columns:** 13 of the 39 headers in `output_headers` are
  reserved/always empty placeholders (for example closure style, pockets,
  outer material). They are preserved to keep WooCommerce import compatibility.

## Settings Contract

- `files`: input/output paths, optional sheet names, optional `manifest` and
  `color_report` paths (missing/empty values disable them; images then fall
  back to scanning).
- `color_map`: sheet, Persian/English column numbers, first data row.
- `images`: URL base template/date, supported extensions.
- `colors`: Persian→Persian aliases and extra Persian→slug overrides.
- `category_aliases`: keyword spelling fixes.
- `source_columns` / `optional_source_columns`: logical input fields mapped to
  Persian headers. `sale_price` and `alt_name` are optional.
- `output_columns` / `output_headers`: logical output fields mapped to the exact
  39-column WooCommerce header order.
- `values`: fixed labels, formats, regex patterns, missing-name values.
- `options.require_images`: default image requirement.

## Error Handling and Reporting

- Missing/invalid settings and missing required columns raise `SystemExit`
  with a clear message.
- Missing optional columns are treated as empty; optional `alt_name` no longer
  triggers a noisy warning when absent.
- Data issues (invalid discounts, unknown colors, unmatched categories,
  duplicates, missing stock, manifest uncertainty/unmatched colors, missing
  manifest outputs, color-report missing rows) are collected and printed in a
  `Warnings` table after the build summary tables.
- `build_import_sheet()` returns a `collections.Counter` of stats, allowing
  tests to assert behavior without parsing stdout.

## Removed Components (2026-12-24)

| Removed | Reason |
|---|---|
| `scrape.py` | Telegram channel scraping is no longer needed. |
| `download_images.py` | Telegram image downloading is no longer needed; images are processed locally by the sibling `Image Processing` project. |
| `fill.py` | Filled the database from cached Telegram posts; Telegram pipeline removed. |
| `tgcommon.py` | Telegram post text/code extraction; only `normalize` remained and moved to `text.py`. |
| `categories.py` (root) | Moved into `luxbaz_import_builder/categories.py`. |
| `Telegram channels.XLSX`, `.env.example`, `report.txt` | Inputs/outputs of the removed Telegram pipeline. |
| `telethon`, `python-dotenv`, Pillow dependencies | Only needed by removed Telegram/image-download code. |
