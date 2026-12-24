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
- Color parsing, color-map loading, lookup rules, filename color detection,
  variation image matching
- Local image discovery, natural sorting, URL encoding
- Settings loading, path resolution, URL date resolution
- End-to-end builder behavior: required images, `--allow-no-images`, discount
  guard, duplicate/invalid/no-name handling, unknown colors, missing stock,
  category standardization, code filtering, CLI overrides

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

### Change the images directory
Edit `settings.json` → `files.images_dir` (default
`../Image Processing/data/output/site-ready`), or pass `--images-dir` for a
single run.

### Debug one product
Run with `--codes <CODE> --allow-no-images` and inspect `woocommerce_import.xlsx`
and the printed warnings/summary. For temporary output use `--out`.

## Git Workflow

- The pre-refactor recovery point is tag `backup/pre-refactoring-2026-12-24`
  (and branch `backup/pre-refactoring-2026-12-24-branch`) at
  `fa87ace35707e096e80e2b2b0c651cf1400a2333`.
- Never commit `.env`, `cache/`, `*.session`, product images, or generated
  `woocommerce_import.xlsx`.
- `UNIVERSAL_REFACTORING_PROMPT.md` is a local task prompt, not a project file,
  and is ignored by Git.
