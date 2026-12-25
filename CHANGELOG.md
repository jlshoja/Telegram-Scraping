# Changelog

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
