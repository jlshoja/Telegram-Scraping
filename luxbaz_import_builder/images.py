"""Product-image catalog and URL helpers.

The Image Processing project writes finalized WebP files to
``data/output/site-ready/<product-code>/`` using the filename standard
``<ProductCode>_<Color>[_<View>][_NN].webp`` and records every output in
``data/reports/manifest.json``.

Discovery prefers the manifest (authoritative code, color, view and featured
status).  When the manifest is unavailable it falls back to scanning the
site-ready product folders and parsing the filename standard.
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import quote

import openpyxl

from .colors import display_color_from_token
from .text import normalize

KNOWN_VIEWS = (
    "Main",
    "Gallery_01",
    "Front",
    "Side",
    "Back",
    "Top",
    "Top_01",
    "Top_02",
)
_VIEWS_BY_LENGTH = sorted(KNOWN_VIEWS, key=len, reverse=True)
# Gallery order: Gallery_01, Front, Side, Back, Top, Top_01, Top_02, unlabeled.
_GALLERY_VIEW_RANK = {
    "Gallery_01": 0,
    "Front": 1,
    "Side": 2,
    "Back": 3,
    "Top": 4,
    "Top_01": 5,
    "Top_02": 6,
    "": 7,
}


def natural_key(value):
    parts = re.split(r"(\d+)", normalize(str(value)).lower())
    return [(0, int(p)) if p.isdigit() else (1, p) for p in parts]


def image_url(path, base):
    return base.rstrip("/") + "/" + quote(Path(path).name)


def _code_key(value):
    return normalize(str(value or "")).strip().upper()


def _canonical_view(value):
    text = str(value or "").strip()
    if not text:
        return ""
    for view in KNOWN_VIEWS:
        if view.casefold() == text.casefold():
            return view
    return text


def _split_known_view(text):
    """Split a trailing known view token from ``text``.

    Only the standard view tokens are recognized; arbitrary tokens are part of
    the color name.  Longer tokens (``Gallery_01``, ``Top_01``, ``Top_02``) are
    checked before shorter ones (``Top``).
    """
    low = text.lower()
    for view in _VIEWS_BY_LENGTH:
        token = view.lower()
        if low == token:
            return "", view
        suffix = "_" + token
        if low.endswith(suffix):
            return text[: -len(suffix)], view
    return None


@dataclass(frozen=True)
class ParsedOutputFilename:
    code: str
    color_token: str
    color: str
    view: str
    duplicate: int
    featured: bool


def parse_output_filename(path, code=None):
    """Parse ``<ProductCode>_<Color>[_<View>][_NN].webp``.

    ``code`` is the authoritative product code (manifest ``code`` field or
    parent folder name); using it instead of guessing from the filename keeps
    product codes containing underscores intact.
    """
    stem = Path(path).stem
    code_text = str(code or "").strip()
    remainder = stem
    if code_text:
        prefix = code_text + "_"
        if stem.casefold() == code_text.casefold():
            remainder = ""
        elif stem[: len(prefix)].casefold() == prefix.casefold():
            remainder = stem[len(prefix):]

    view = ""
    duplicate = 1
    matched = _split_known_view(remainder)
    if matched is not None:
        color_part, view = matched
    else:
        counter = re.search(r"_(\d+)$", remainder)
        if counter:
            duplicate = int(counter.group(1))
            base = remainder[: counter.start()]
            matched = _split_known_view(base)
            if matched is not None:
                color_part, view = matched
            else:
                color_part = base
        else:
            color_part = remainder

    color_token = color_part.strip("_")
    color = display_color_from_token(color_token)
    return ParsedOutputFilename(
        code=code_text,
        color_token=color_token,
        color=color,
        view=view,
        duplicate=duplicate,
        featured=view == "Main",
    )


@dataclass(frozen=True)
class ImageRecord:
    path: Path
    relative: str
    code: str
    color: str
    view: str
    featured: bool
    duplicate: int = 1
    source: str = "manifest"


@dataclass(frozen=True)
class ProductImages:
    records: tuple[ImageRecord, ...] = ()
    main_record: ImageRecord | None = None
    gallery_records: tuple[ImageRecord, ...] = ()

    @property
    def main(self):
        return self.main_record.path if self.main_record is not None else None

    @property
    def gallery(self):
        return [record.path for record in self.gallery_records]

    @property
    def all_records(self):
        return self.records

    @property
    def has_images(self):
        return bool(self.records)


EMPTY_PRODUCT_IMAGES = ProductImages()


def _gallery_sort_key(record):
    return (
        _GALLERY_VIEW_RANK.get(record.view, 7),
        natural_key(record.path.name),
    )


def build_product_images(records):
    """Select the featured/main image and sort the remaining gallery images."""
    records = tuple(records)
    if not records:
        return EMPTY_PRODUCT_IMAGES

    ordered_natural = sorted(records, key=lambda r: natural_key(r.path.name))
    featured_records = [r for r in ordered_natural if r.featured]
    if featured_records:
        main_record = featured_records[0]
    else:
        main_record = sorted(ordered_natural, key=_gallery_sort_key)[0]
    gallery = tuple(
        sorted((r for r in records if r is not main_record), key=_gallery_sort_key)
    )
    return ProductImages(
        records=(main_record,) + gallery,
        main_record=main_record,
        gallery_records=gallery,
    )


class ImageCatalog:
    """Per-run image lookup backed by the manifest or a folder scan."""

    def __init__(self, images_dir, manifest_path=None, extensions=frozenset({".webp"})):
        self.images_dir = Path(images_dir)
        self.manifest_path = Path(manifest_path) if manifest_path else None
        self.extensions = frozenset(str(ext).lower() for ext in extensions)
        self.warnings: list[str] = []
        self.using_manifest = False
        self._manifest_records: dict[str, tuple[ImageRecord, ...]] = {}
        self._scanned: dict[str, ProductImages] = {}
        self._load_manifest()

    def _load_manifest(self):
        path = self.manifest_path
        if path is None:
            self.warnings.append(
                "manifest not configured; scanning site-ready folders"
            )
            return
        if not path.is_file():
            self.warnings.append(
                f"manifest not found: {path}; scanning site-ready folders"
            )
            return
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            self.warnings.append(
                f"manifest could not be read ({path}): {exc}; "
                "scanning site-ready folders"
            )
            return
        if not isinstance(data, dict):
            self.warnings.append(
                f"manifest has unexpected format ({path}); scanning site-ready folders"
            )
            return

        self.using_manifest = True
        grouped: dict[str, list[ImageRecord]] = {}
        root_resolved = self.images_dir.resolve()
        for entry in data.values():
            if not isinstance(entry, dict):
                continue
            output = str(entry.get("output") or "").strip().replace("\\", "/")
            if not output:
                continue
            rel = Path(output)
            if rel.is_absolute() or ".." in rel.parts:
                self.warnings.append(f"manifest: invalid output path {output!r}")
                continue
            candidate = self.images_dir / rel
            try:
                resolved = candidate.resolve()
                resolved.relative_to(root_resolved)
            except (OSError, ValueError):
                self.warnings.append(
                    f"manifest: output outside image folder {output!r}"
                )
                continue
            if not resolved.is_file():
                self.warnings.append(
                    f"manifest: output file missing on disk: {output}"
                )
                continue
            if resolved.suffix.lower() not in self.extensions:
                continue

            code_key = _code_key(
                entry.get("code")
                or (rel.parts[0] if len(rel.parts) > 1 else "")
            )
            if not code_key:
                continue

            parsed = parse_output_filename(resolved, code_key)
            view = _canonical_view(entry.get("view")) or parsed.view
            color = str(entry.get("color") or "").strip() or parsed.color
            featured = bool(entry.get("featured")) or view == "Main"
            record = ImageRecord(
                path=resolved,
                relative=rel.as_posix(),
                code=code_key,
                color=color,
                view=view,
                featured=featured,
                duplicate=parsed.duplicate,
                source="manifest",
            )
            grouped.setdefault(code_key, []).append(record)

            if entry.get("uncertain") is True:
                self.warnings.append(
                    f"manifest: color uncertain for {output} ({color})"
                )
            if entry.get("matched") is False:
                allowed = str(entry.get("allowed") or "").strip()
                suffix = f" (allowed: {allowed})" if allowed else ""
                self.warnings.append(
                    f"manifest: color {color!r} not in allowed colors "
                    f"for {output}{suffix}"
                )

        self._manifest_records = {
            code: tuple(records) for code, records in grouped.items()
        }

    def _find_folder(self, code_key):
        folder = self.images_dir / code_key
        if folder.is_dir():
            return folder
        if self.images_dir.is_dir():
            for child in self.images_dir.iterdir():
                if child.is_dir() and child.name.casefold() == code_key.casefold():
                    return child
        return None

    def _scan_product(self, code_key):
        cached = self._scanned.get(code_key)
        if cached is not None:
            return cached
        folder = self._find_folder(code_key)
        if folder is None:
            self._scanned[code_key] = EMPTY_PRODUCT_IMAGES
            return EMPTY_PRODUCT_IMAGES

        records = []
        for path in sorted(folder.iterdir(), key=lambda p: natural_key(p.name)):
            if not path.is_file() or path.suffix.lower() not in self.extensions:
                continue
            parsed = parse_output_filename(path, folder.name)
            if not parsed.color_token:
                self.warnings.append(
                    "ignoring image with unrecognized filename: "
                    f"{path.relative_to(self.images_dir).as_posix()}"
                )
                continue
            records.append(
                ImageRecord(
                    path=path.resolve(),
                    relative=path.relative_to(self.images_dir).as_posix(),
                    code=code_key,
                    color=parsed.color,
                    view=parsed.view,
                    featured=parsed.featured,
                    duplicate=parsed.duplicate,
                    source="scan",
                )
            )
        if records and self.using_manifest:
            self.warnings.append(
                f"images for {code_key} not in manifest; scanned site-ready folder"
            )
        product = build_product_images(records)
        self._scanned[code_key] = product
        return product

    def get(self, code):
        code_key = _code_key(code)
        if not code_key:
            return EMPTY_PRODUCT_IMAGES
        if self.using_manifest and code_key in self._manifest_records:
            return build_product_images(self._manifest_records[code_key])
        return self._scan_product(code_key)


def load_missing_report(path):
    """Read ``color-report.xlsx`` ``missing`` rows grouped by product code.

    Returns ``(missing_by_code, warnings)`` where each entry is a tuple
    ``(color, problem)``.  Missing report files are simply treated as empty.
    """
    warnings: list[str] = []
    result: dict[str, list[tuple[str, str]]] = {}
    if path is None:
        return result, warnings
    report_path = Path(path)
    if not report_path.is_file():
        return result, warnings
    try:
        wb = openpyxl.load_workbook(report_path, read_only=True, data_only=True)
    except Exception as exc:
        warnings.append(f"color report could not be read ({report_path}): {exc}")
        return result, warnings
    try:
        if "missing" not in wb.sheetnames:
            return result, warnings
        ws = wb["missing"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or len(row) < 3:
                continue
            raw_code, raw_color, raw_problem = row[0], row[1], row[2]
            if raw_code in (None, "") or raw_problem in (None, ""):
                continue
            code_key = _code_key(raw_code)
            if not code_key:
                continue
            result.setdefault(code_key, []).append(
                (
                    str(raw_color or "").strip(),
                    str(raw_problem).strip(),
                )
            )
    finally:
        wb.close()
    return result, warnings


__all__ = [
    "EMPTY_PRODUCT_IMAGES",
    "ImageCatalog",
    "ImageRecord",
    "KNOWN_VIEWS",
    "ParsedOutputFilename",
    "ProductImages",
    "build_product_images",
    "image_url",
    "load_missing_report",
    "natural_key",
    "parse_output_filename",
]
