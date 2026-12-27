"""Settings loading, validation, and path resolution."""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, replace
from datetime import date
from pathlib import Path
from typing import Any

from .text import color_key

BASE_DIR = Path(__file__).resolve().parent.parent
DEFAULT_SETTINGS_FILE = "settings.json"


def project_path(value, base_dir=BASE_DIR):
    """Resolve a path: absolute stays as is, relative to the project root."""
    path = Path(value)
    return path if path.is_absolute() else (Path(base_dir) / path)


def resolve_url_base(template, fixed_date=None):
    """Fill ``{year}/{month}/{day}`` in an uploads URL prefix.

    fixed_date: "YYYY-MM" or "YYYY-MM-DD" to pin the date, None = today.
    """
    if fixed_date:
        parts = [int(p) for p in str(fixed_date).split("-") if p]
        year = parts[0] if parts else date.today().year
        month = parts[1] if len(parts) > 1 else 1
        day = parts[2] if len(parts) > 2 else 1
    else:
        today = date.today()
        year, month, day = today.year, today.month, today.day
    return (str(template)
            .replace("{year}", f"{year:04d}")
            .replace("{month}", f"{month:02d}")
            .replace("{day}", f"{day:02d}"))


@dataclass(frozen=True)
class Settings:
    """Immutable runtime configuration parsed from ``settings.json``."""

    base_dir: Path
    source: Path
    source_sheet: str | None
    output: Path
    color_map: Path
    images_dir: Path
    manifest: Path | None
    color_report: Path | None
    standard_categories: Path | None
    category_aliases: dict[str, str]

    color_map_sheet: str | None
    color_map_persian_col: int
    color_map_english_col: int
    color_map_first_row: int

    image_url_base: str
    image_extensions: frozenset[str]

    color_aliases: dict[str, str]
    extra_color_slugs: dict[str, str]

    source_columns: dict[str, str]
    optional_source_columns: frozenset[str]
    output_columns: dict[str, str]
    output_headers: tuple[str, ...]

    values: dict[str, Any]
    require_images: bool
    sale_tag: str
    code_pattern: re.Pattern[str]
    missing_names: frozenset[str]

    def resolve(self, value) -> Path:
        """Resolve a CLI override relative to the project root."""
        return project_path(value, self.base_dir)

    @classmethod
    def from_file(cls, path=DEFAULT_SETTINGS_FILE, base_dir=BASE_DIR):
        settings_path = project_path(path, base_dir)
        if not settings_path.exists():
            raise SystemExit(f"settings file not found: {settings_path}")
        try:
            with settings_path.open(encoding="utf-8") as fh:
                cfg = json.load(fh)
        except json.JSONDecodeError as exc:
            raise SystemExit(
                f"invalid settings file {settings_path}: {exc}"
            ) from None
        try:
            return cls.from_dict(cfg, base_dir=base_dir)
        except KeyError as exc:
            raise SystemExit(
                f"settings file {settings_path} is missing required key: {exc}"
            ) from None

    @classmethod
    def from_dict(cls, cfg, base_dir=BASE_DIR):
        base_dir = Path(base_dir)
        files = cfg["files"]
        standard_raw = files.get("standard_categories") or ""
        manifest_raw = files.get("manifest") or ""
        color_report_raw = files.get("color_report") or ""

        color_map_cfg = cfg["color_map"]
        images_cfg = cfg["images"]
        colors_cfg = cfg["colors"]
        values = dict(cfg["values"])
        options = dict(cfg.get("options", {}))

        return cls(
            base_dir=base_dir,
            source=project_path(files["source"], base_dir),
            source_sheet=files.get("source_sheet"),
            output=project_path(files["output"], base_dir),
            color_map=project_path(files["color_map"], base_dir),
            images_dir=project_path(files["images_dir"], base_dir),
            manifest=project_path(manifest_raw, base_dir) if manifest_raw else None,
            color_report=(
                project_path(color_report_raw, base_dir) if color_report_raw else None
            ),
            standard_categories=(
                project_path(standard_raw, base_dir) if standard_raw else None
            ),
            category_aliases=dict(cfg.get("category_aliases", {})),
            color_map_sheet=color_map_cfg.get("sheet"),
            color_map_persian_col=color_map_cfg.get("persian_column", 1),
            color_map_english_col=color_map_cfg.get("english_column", 2),
            color_map_first_row=color_map_cfg.get("first_data_row", 2),
            image_url_base=resolve_url_base(
                images_cfg["url_base"], images_cfg.get("url_base_date")
            ),
            image_extensions=frozenset(
                str(ext).lower() for ext in images_cfg["extensions"]
            ),
            color_aliases={
                color_key(k): v for k, v in colors_cfg["aliases"].items()
            },
            extra_color_slugs=dict(colors_cfg["extra_slugs"]),
            source_columns=dict(cfg["source_columns"]),
            optional_source_columns=frozenset(
                cfg.get("optional_source_columns", [])
            ),
            output_columns=dict(cfg["output_columns"]),
            output_headers=tuple(cfg["output_headers"]),
            values=values,
            require_images=bool(options.get("require_images", True)),
            sale_tag=values["sale_tag"],
            code_pattern=re.compile(values["code_pattern"]),
            missing_names=frozenset(values["missing_names"]),
        )

    def with_overrides(self, **changes):
        """Return a copy with explicit field changes (e.g. CLI overrides)."""
        return replace(self, **changes)
