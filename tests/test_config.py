"""Tests for settings loading and path resolution."""

import json
from pathlib import Path

import pytest

from conftest import REPO_ROOT
from luxbaz_import_builder.config import (
    Settings,
    project_path,
    resolve_url_base,
)


def test_resolve_url_base_pins_date_or_uses_today():
    template = "https://x.test/uploads/{year}/{month}/{day}/"
    assert resolve_url_base(template, "2026-12") == (
        "https://x.test/uploads/2026/12/01/"
    )
    assert resolve_url_base(template, "2026-12-24") == (
        "https://x.test/uploads/2026/12/24/"
    )
    today_url = resolve_url_base("https://x.test/{year}/{month}/{day}")
    assert today_url.count("/") == 5


def test_project_path_keeps_absolute_and_resolves_relative(tmp_path):
    base = Path(tmp_path)
    assert project_path("data/file.xlsx", base) == base / "data/file.xlsx"
    absolute = tmp_path / "abs.xlsx"
    assert project_path(absolute, base) == absolute


def test_settings_from_file_missing_or_invalid(tmp_path):
    with pytest.raises(SystemExit, match="settings file not found"):
        Settings.from_file(tmp_path / "missing.json", base_dir=tmp_path)

    broken = tmp_path / "broken.json"
    broken.write_text("{bad json", encoding="utf-8")
    with pytest.raises(SystemExit, match="invalid settings file"):
        Settings.from_file(broken, base_dir=tmp_path)

    incomplete = tmp_path / "incomplete.json"
    incomplete.write_text(json.dumps({"files": {}}), encoding="utf-8")
    with pytest.raises(SystemExit, match="missing required key"):
        Settings.from_file(incomplete, base_dir=tmp_path)


def test_settings_resolve_and_overrides(sample_project):
    settings = sample_project["settings"]
    assert settings.source == sample_project["source"]
    assert settings.resolve("relative/path.xlsx") == (
        settings.base_dir / "relative/path.xlsx"
    )
    assert settings.manifest == sample_project["manifest"]
    assert settings.color_report == sample_project["color_report"]
    updated = settings.with_overrides(require_images=False, image_url_base="https://x/")
    assert updated.require_images is False
    assert updated.image_url_base == "https://x/"
    assert settings.require_images is True


def test_settings_manifest_and_color_report_are_optional(tmp_path):
    cfg = json.loads((REPO_ROOT / "settings.json").read_text(encoding="utf-8"))
    cfg["files"].pop("manifest")
    cfg["files"].pop("color_report")
    settings = Settings.from_dict(cfg, base_dir=tmp_path)
    assert settings.manifest is None
    assert settings.color_report is None
