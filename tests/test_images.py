"""Tests for local product image discovery."""

import re
from pathlib import Path

from luxbaz_import_builder.images import (
    find_product_images,
    image_url,
    is_main_filename,
    natural_key,
)

MAIN_PATTERN = re.compile(
    r"(^main([-_\s]|$))|([-_\s]main([-_\s]|$))", re.IGNORECASE
)


def test_natural_key_orders_numbers_numerically():
    names = ["FA-2-main.webp", "FA-10-main.webp", "FA-1-main.webp"]
    assert sorted(names, key=natural_key) == [
        "FA-1-main.webp", "FA-2-main.webp", "FA-10-main.webp"
    ]


def test_find_product_images_detects_main_and_gallery(tmp_path):
    folder = tmp_path / "FA-1"
    folder.mkdir()
    for name in (
        "FA-1-main.webp",
        "FA-1-black-02.webp",
        "FA-1-black-01.webp",
        "ignore.txt",
    ):
        (folder / name).write_bytes(b"x")

    main, gallery = find_product_images(
        tmp_path, "FA-1", frozenset({".webp"}), MAIN_PATTERN
    )
    assert main == folder / "FA-1-main.webp"
    assert [p.name for p in gallery] == [
        "FA-1-black-01.webp", "FA-1-black-02.webp"
    ]


def test_find_product_images_falls_back_to_first_file(tmp_path):
    folder = tmp_path / "FA-2"
    folder.mkdir()
    (folder / "FA-2-a.webp").write_bytes(b"x")
    (folder / "FA-2-b.webp").write_bytes(b"x")

    main, gallery = find_product_images(
        tmp_path, "FA-2", frozenset({".webp"}), MAIN_PATTERN
    )
    assert main.name == "FA-2-a.webp"
    assert [p.name for p in gallery] == ["FA-2-b.webp"]


def test_find_product_images_missing_folder_and_helpers():
    assert find_product_images(
        Path("/nonexistent"), "FA-3", frozenset({".webp"}), MAIN_PATTERN
    ) == (None, [])
    assert is_main_filename(Path("FA-1-main.webp"), MAIN_PATTERN)
    assert not is_main_filename(Path("FA-1-black.webp"), MAIN_PATTERN)
    assert image_url(Path("photo name.webp"), "https://x.test/u/") == (
        "https://x.test/u/photo%20name.webp"
    )
