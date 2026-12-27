# Development Guide

## Environment Setup

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements-dev.txt
```

Runtime only:

```powershell
pip install -r requirements.txt
```

Requires Python 3.10+ and `openpyxl>=3.1`.

## Running the Builder

```powershell
python build_woocommerce.py
python build_woocommerce.py --allow-no-images
python build_woocommerce.py --codes FA-1959,TR-402
```

All paths in `settings.json` are resolved relative to the repository root
(`parent` of the `luxbaz_import_builder` package), independent of the current
working directory.

## Tests and Quality Checks

```powershell
python -m pytest -q
python -m compileall -q luxbaz_import_builder build_woocommerce.py tests
```

The test suite is fully offline and uses temporary mini workbooks/images built
in `tests/conftest.py`. It covers:

- Persian/Arabic text normalization and color keys
- Category affix stripping, matching, aliases, unmatched handling
- Color parsing, color-map loading, lookup rules, accent-folded slugs, filename
  color tokens (Nescafé overrides), canonical color keys, variation color
  matching (direct then canonical, gallery-first fallback)
- Image Processing v3.0.0 filename parsing (`<Code>_<Color>[_<View>][_NN]`,
  codes with underscores, known view tokens, duplicate counters), manifest-first
  catalog with missing-output filtering, folder-scan fallback, gallery ordering,
  manifest uncertainty/mismatch warnings, `color-report.xlsx` `missing` loading
- Settings loading, path resolution, URL date resolution, optional
  manifest/color-report fields
- Plain-text build report table formatting and alignment
- End-to-end builder behavior: required images, `--allow-no-images`, discount
  guard, duplicate/invalid/no-name handling, unknown colors, missing stock,
  category standardization, code filtering, manifest fallback scan, missing
  image report warnings, CLI overrides

Telegram/network integration is intentionally not tested because that code has
been removed.

## Code Conventions

- Keep modules small and single-purpose; pure logic belongs in `text.py`,
  `categories.py`, `colors.py`, or `images.py`.
- Do not reintroduce module-level mutable configuration. Pass `Settings` (or
  explicit parameters) to functions.
- Preserve exact Persian Excel headers (including trailing spaces such as
  `نام محصول `).
- Preserve the 39-column `output_headers` order in `settings.json`.
- Prefer standard library + `openpyxl`; do not add dependencies without a clear
  need.

## Common Maintenance Tasks

### Change an output column or label
Edit `settings.json` (`output_columns`, `output_headers`, `values`). The builder
validates that every mapped output header exists in `output_headers`.

### Add a color or color alias
Add Persian→English to `color_mapping.xlsx`, or add an alias in
`settings.json` → `colors.aliases`. For a Persian-only slug override use
`colors.extra_slugs`.

### Add a category alias or subcategory
Edit `standard_categories.xlsx` or `settings.json` → `category_aliases`.

### Change the images directory or Image Processing reports
Edit `settings.json` → `files.images_dir` (default
`../Image Processing/data/output/site-ready`), `files.manifest` (default
`../Image Processing/data/reports/manifest.json`), and `files.color_report`
(default `../Image Processing/data/reports/color-report.xlsx`). For a single
run pass `--images-dir`, `--manifest`, or `--color-report`. Never edit or delete
files under `Image Processing/data/` from this project.

### Debug one product
Run with `--codes <CODE> --allow-no-images --out temp.xlsx` and inspect the
output and printed warnings/summary. When a manifest is available, the printed
`image source: manifest ...` line confirms it was used; otherwise the builder
reports why it fell back to folder scanning.

## Git Workflow

- The pre-refactor recovery point is tag `backup/pre-refactoring-2026-12-24`
  (and branch `backup/pre-refactoring-2026-12-24-branch`) at
  `fa87ace35707e096e80e2b2b0c651cf1400a2333`.
- Never commit `.env`, `cache/`, `*.session`, product images, or generated
  `woocommerce_import.xlsx`.
- `UNIVERSAL_REFACTORING_PROMPT.md` is a local task prompt, not a project file,
  and is ignored by Git.
