# Changelog

## 2026-12-27 — Image Processing v3.0.0 manifest-first images

### Changed
- Image discovery now uses the Image Processing v3.0.0 layout: one
  `ImageCatalog` reads `data/reports/manifest.json` (`output`, `code`, `color`,
  `view`, `featured`, `matched`, `uncertain`, `allowed`) and validates outputs
  against `data/output/site-ready/<CODE>/`, filtering missing files and
  surfacing manifest warnings. Missing/invalid manifests or products fall back
  to scanning site-ready folders.
- Product image filenames follow the new standard
  `<ProductCode>_<Color>[_<View>][_NN].webp`: product code is authoritative from
  manifest/folder (underscores preserved), only known view tokens (`Main`,
  `Gallery_01`, `Front`, `Side`, `Back`, `Top`, `Top_01`, `Top_02`) are
  recognized, and a trailing `_NN` is a duplicate counter.
- Main image is the manifest `featured` entry / `view == Main` (fallback first
  image in gallery order); gallery is ordered by view rank then natural
  filename order.
- Variation color matching uses `color_mapping.xlsx` plus direct slugs and
  canonical color families (e.g. `Pistachio_Green`/`Pistachio Green` ↔
  `pistachio`, `Navy_Blue` ↔ `navy`, `Mocha` ↔ `mocha`), with `Nescafe` and
  `Dark_Nescafe` filename token mappings for `Café au Lait (Nescafé)` and
  `Dark Café au Lait (Nescafé)`. Gallery candidates are preferred over main.
- `color-report.xlsx` `missing` rows are surfaced as per-code warnings and
  counted in `stats["missing_image_reports"]` instead of assuming an image
  exists.
- Slug generation now folds accents (e.g. `Café` → `cafe`).
- `settings.json`: added `files.manifest` and `files.color_report`; removed the
  obsolete `images.main_name_pattern` and `images.stopwords` settings.
- CLI: added additive `--manifest` and `--color-report` overrides; preserved
  existing flags and the 39-column output layout.
- Build output now prints aligned ASCII tables (`Build report`, `Images`,
  `Categories`, `Skipped rows`, and `Warnings`) via the new
  `luxbaz_import_builder/report.py` helper instead of mixed summary lines.

### Removed
- Old filename heuristics: `find_product_images`, `is_main_filename`,
  `detect_filename_color`, `image_keywords`, `match_color_image`, and the
  main-name regex/stopwords settings.

### Fixed
- Discounted-product and category-standardization summary counters now only
  include products that are actually exported; products skipped for missing
  images no longer inflate those counts or emit category warnings.
- Completely blank source rows are ignored silently instead of inflating the
  `No code` skipped count; non-empty rows without a product code are still
  counted and reported.

### Tests
- Updated and expanded the offline pytest suite for the filename parser,
  manifest-first catalog and scan fallback, gallery ordering, canonical color
  matching, Nescafé overrides, missing-report warnings, settings fields,
  exported-only stats, blank-row handling, table report formatting, and
  end-to-end builder behavior (46 tests).

## 2026-12-25 — Multi-format category cell parsing

### Fixed
- `دسته بندی` values are now split on line breaks (`\n` / `\r\n`) in addition
  to `|`, `-`, `–`, `—`, `،`, and `,`, so the Product Database's new
  newline-separated category format standardizes correctly.
- The `unusual category value` prefix warning is only emitted for
  unstandardized values; valid standard categories without the `کیف ` prefix
  (e.g. `کوله پشتی زنانه`, `مینی بگ زنانه`) no longer warn.

## 2026-12-24 — Refactor to offline WooCommerce import builder

### Removed
- Telegram scraping pipeline (`scrape.py`) and Telegram image downloader
  (`download_images.py`), including Telethon and python-dotenv dependencies.
- Database fill-from-cached-posts workflow (`fill.py`) and its text/code
  extraction module (`tgcommon.py`), plus obsolete generated `report.txt`.
- Telegram-specific inputs and docs: `Telegram channels.XLSX`, `.env.example`,
  old `PROJECT_DOC.md`, old `RUNNING.md`.
- Unused `Pillow` runtime dependency (only used by the removed image downloader).

### Added
- `luxbaz_import_builder` package with clear module boundaries:
  - `config.py` — immutable `Settings` dataclass, validation, root-relative path
    resolution, URL date template handling.
  - `text.py` — Persian/Arabic normalization and color keys.
  - `categories.py` — category standardization (moved from root `categories.py`).
  - `colors.py` — color parsing, mapping lookups, filename color detection,
    variation image matching.
  - `images.py` — local product image discovery and URL helpers.
  - `woocommerce.py` — WooCommerce import sheet builder and CLI.
- `requirements-dev.txt` with pytest; offline test suite in `tests/` (29 tests).
- Documentation: `README.md`, `ARCHITECTURE.md`, `DEVELOPMENT.md`,
  `CHANGELOG.md`.

### Changed
- `build_woocommerce.py` is now a thin CLI wrapper preserving the existing
  command and flags; logic moved into the package.
- Replaced module-level globals/`configure()` state with an immutable `Settings`
  object passed explicitly; `build_import_sheet()` now returns stats.
- `settings.json`:
  - Updated `files.images_dir` to the current sibling output directory
    `../Image Processing/data/output/site-ready` (was stale
    `../Image Processing/final image renamed`).
  - Marked `alt_name` as optional to avoid a permanent warning when the source
    workbook has no `اسامی محصولات` column.
  - Removed Telegram/download-only `images.max_webp_kb` and unused `seller`
    source column.
- `run.bat` simplified to import-builder options, propagates exit codes, and no
  longer contains login/scrape/download menu options.
- `.gitignore`: added `UNIVERSAL_REFACTORING_PROMPT.md` (local prompt, not a
  project file), test/venv artifacts; removed legacy media ignore entry.
- Tracked `AGENTS.md` as project instructions.

### Preserved
- Output workbook schema (39 headers) and workbook-building behavior; a
  generated sheet with `--allow-no-images` was verified cell-for-cell identical
  to the pre-refactor output (197 rows).
- Existing CLI flag names and `run.bat` convenience.
- External shared data files and local `.env` / `cache/` files on disk
  (untouched; ignored by Git).
