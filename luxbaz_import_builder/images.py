"""Local product-image discovery and URL helpers."""

import re
from pathlib import Path
from urllib.parse import quote

from .text import normalize


def natural_key(value):
    parts = re.split(r"(\d+)", normalize(str(value)).lower())
    return [(0, int(p)) if p.isdigit() else (1, p) for p in parts]


def image_url(path, base):
    return base.rstrip("/") + "/" + quote(path.name)


def is_main_filename(path, main_pattern):
    return bool(main_pattern.search(path.stem))


def find_product_images(images_dir, code, extensions, main_pattern):
    folder = Path(images_dir) / code
    if not folder.is_dir():
        return None, []
    files = sorted(
        (p for p in folder.iterdir()
         if p.is_file() and p.suffix.lower() in extensions),
        key=lambda p: natural_key(p.name),
    )
    main = next((p for p in files if is_main_filename(p, main_pattern)), None)
    if main is None and files:
        main = files[0]
        files = files[1:]
    return main, [p for p in files if p != main]
