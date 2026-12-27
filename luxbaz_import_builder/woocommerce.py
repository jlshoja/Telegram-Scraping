"""Build a WooCommerce import sheet from the product database workbook.

Every fixed parameter (file paths, sheet names, source/output column headers,
the full output header row, attribute labels, category prefix, title/SKU
formats, image URL base, color aliases, ...) lives in ``settings.json``.
Edit that file instead of this code when something changes; this module only
holds logic.

Only products with a name and a price end up in the output file. Products
without pictures are additionally required by default (``options.require_images``);
pass ``--allow-no-images`` to export them too, leaving image columns empty.
"""

from __future__ import annotations

import argparse
import collections
import re

import openpyxl

from .categories import load_standard_categories, standardize_category
from .colors import (
    load_color_map,
    lookup_color,
    match_variation_image,
    parse_colors,
    slugify,
)
from .config import DEFAULT_SETTINGS_FILE, Settings
from .images import ImageCatalog, image_url, load_missing_report
from .report import print_table
from .text import color_key, normalize


def col_index(header):
    """Map header name -> 0-based column index (first occurrence)."""
    return {v: i for i, v in enumerate(header) if v not in (None, "")}


def cell(row, header_index, name):
    i = header_index.get(name)
    if i is None or i >= len(row):
        return None
    value = row[i]
    if isinstance(value, str):
        value = value.strip()
        return value if value else None
    return value


def is_empty_row(row):
    """Return True when every cell is None or blank text."""
    for value in row:
        if value is None:
            continue
        if isinstance(value, str):
            if value.strip():
                return False
        else:
            return False
    return True


def as_number(value):
    """Return int/float for numeric cells (or numeric strings), else None."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return value
    if isinstance(value, str):
        try:
            text = value.strip().replace(",", "").replace("٬", "")
            return float(text) if "." in text else int(text)
        except ValueError:
            return None
    return None


def build_import_sheet(settings: Settings, codes="", no_fix_categories=False):
    """Build the WooCommerce import workbook described by ``settings``."""
    require_images = settings.require_images
    src_cols = settings.source_columns
    values = settings.values

    color_map = load_color_map(
        settings.color_map,
        sheet=settings.color_map_sheet,
        persian_col=settings.color_map_persian_col,
        english_col=settings.color_map_english_col,
        first_row=settings.color_map_first_row,
    )
    slugs = {
        color_key(key): slugify(value)
        for key, value in settings.extra_color_slugs.items()
        if value
    }
    catalog = ImageCatalog(
        settings.images_dir,
        manifest_path=settings.manifest,
        extensions=settings.image_extensions,
    )
    missing_report, report_warnings = load_missing_report(settings.color_report)

    # Categories are always standardized here by default so the import sheet
    # is correct even if the database was not pre-processed.
    std_map = {}
    std_path = None
    if not no_fix_categories:
        std_path = settings.standard_categories
        if std_path is not None and std_path.exists():
            std_map = load_standard_categories(std_path)
        else:
            print(
                f"WARNING: standard categories not loaded "
                f"({std_path or 'files.standard_categories missing'}); "
                f"دسته بندی values used as-is"
            )

    out_headers = list(settings.output_headers)
    index_of = {value: i for i, value in enumerate(out_headers)}
    out_fields = {}
    for logical, header in settings.output_columns.items():
        if header not in index_of:
            raise SystemExit(
                f"output_headers in settings is missing: {header}"
            )
        out_fields[logical] = index_of[header]

    swb = openpyxl.load_workbook(settings.source, read_only=True)
    try:
        sws = swb[settings.source_sheet] if settings.source_sheet else swb.active
        src_headers = [c.value for c in sws[1]]
        header_index = col_index(src_headers)
        rows = list(sws.iter_rows(min_row=2, values_only=True))
    finally:
        swb.close()

    for required in ("code", "price"):
        if src_cols[required] not in header_index:
            raise SystemExit(
                f"missing column: {src_cols[required]} "
                f"(settings.json source_columns.{required})"
            )
    for logical, header in src_cols.items():
        if (
            logical != "code"
            and logical not in settings.optional_source_columns
            and header not in header_index
        ):
            print(f"WARNING: column missing, treated as empty: {header}")

    wanted = None
    if codes:
        wanted = {c.strip().upper() for c in codes.split(",") if c.strip()}

    out_rows = []
    stats = collections.Counter()
    warnings = list(report_warnings)
    seen_codes = set()
    missing_colors = set()

    for excel_row, row in enumerate(rows, 2):
        if is_empty_row(row):
            continue
        raw_code = cell(row, header_index, src_cols["code"])
        if raw_code in (None, ""):
            stats["no_code"] += 1
            continue
        code = normalize(str(raw_code)).strip().upper()
        if not settings.code_pattern.match(code):
            stats["invalid"] += 1
            continue
        if wanted is not None and code not in wanted:
            continue
        if code in seen_codes:
            warnings.append(f"row {excel_row}: duplicate code {code}, skipped")
            stats["duplicate"] += 1
            continue
        seen_codes.add(code)

        for missing_color, problem in missing_report.get(code, ()):
            warnings.append(
                f"row {excel_row}: {code} missing image"
                + (f" for {missing_color}" if missing_color else "")
                + f": {problem}"
            )
            stats["missing_image_reports"] += 1

        name = cell(row, header_index, src_cols["name"])
        if name in (None, "") or str(name).strip() in settings.missing_names:
            name = cell(row, header_index, src_cols["alt_name"])
        if name in (None, "") or str(name).strip() in settings.missing_names:
            warnings.append(
                f"row {excel_row}: {code} has no product name, skipped"
            )
            stats["no_name"] += 1
            continue
        title = values["title_format"].format(name=str(name).strip(), code=code)

        price = as_number(cell(row, header_index, src_cols["price"]))
        if price is None:
            stats["no_price"] += 1
            continue
        sale = as_number(cell(row, header_index, src_cols["sale_price"]))
        if sale is not None and (sale <= 0 or sale >= price):
            warnings.append(
                f"row {excel_row}: {code} discount price {sale!r} is not below "
                f"regular price {price!r}, sale price ignored"
            )
            stats["bad_discount"] += 1
            sale = None
        discounted = sale is not None
        tag = settings.sale_tag if sale is not None else None

        cats = cell(row, header_index, src_cols["category"])
        categories = None
        standardized = False
        category_stats = collections.Counter()
        category_warnings = []
        if cats not in (None, ""):
            if std_map:
                cats, unmatched = standardize_category(
                    cats, std_map, settings.category_aliases
                )
                standardized = cats is not None
                if unmatched:
                    category_warnings.append(
                        f"row {excel_row}: {code} category not in "
                        f"standard_categories: {', '.join(unmatched)}"
                    )
                    category_stats["category_unmatched"] += 1
                if cats is None:
                    category_warnings.append(
                        f"row {excel_row}: {code} category cleared, "
                        f"no standard match"
                    )
                    category_stats["category_cleared"] += 1
                else:
                    category_stats["category_fixed"] += 1
            if cats:
                parts = [p.strip() for p in str(cats).split("|") if p.strip()]
                if not standardized:
                    required_prefix = values["category_required_prefix"]
                    for part in parts:
                        if not part.startswith(required_prefix):
                            warnings.append(
                                f"row {excel_row}: {code} unusual category value: "
                                f"{part!r}"
                            )
                categories = " | ".join(
                    f"{values['category_parent']}>{part}" for part in parts
                ) or None

        # --- attributes (only non-empty ones are written) ---
        colors = parse_colors(cell(row, header_index, src_cols["color"]))
        color_names, stocks = [], {}
        seen_colors = set()
        for color_name, quantity in colors:
            ckey = color_key(color_name)
            if ckey in seen_colors:
                warnings.append(
                    f"row {excel_row}: {code} duplicate color "
                    f"{color_name!r}, kept first"
                )
                continue
            seen_colors.add(ckey)
            stocks[color_name] = quantity
            color_names.append(color_name)
        if colors and not color_names:
            warnings.append(
                f"row {excel_row}: {code} has رنگ but no usable colors"
            )

        usage = cell(row, header_index, src_cols["usage"])
        if usage in (None, ""):
            usage = None
        else:
            usage = "|".join(
                p.strip() for p in str(usage).split("|") if p.strip()
            ) or None
        material = cell(row, header_index, src_cols["material"])
        dimension = cell(row, header_index, src_cols["dimension"])
        if isinstance(dimension, (int, float)):
            dimension = str(dimension)
        strap = cell(row, header_index, src_cols.get("strap"))

        product_images = catalog.get(code)
        main_image = product_images.main
        gallery_images = product_images.gallery
        if not main_image and not gallery_images:
            stats["no_images"] += 1
            if require_images:
                continue
            stats["products_without_images"] += 1
        else:
            stats["products_with_images"] += 1

        # Count discount/category stats only for products that are exported.
        if discounted:
            stats["discounted"] += 1
        stats.update(category_stats)
        warnings.extend(category_warnings)

        def new_row():
            return [None] * len(out_headers)

        parent = new_row()
        parent[out_fields["post_type"]] = values["product_type"]
        parent[out_fields["post_title"]] = title
        parent[out_fields["post_status"]] = values["post_status"]
        parent[out_fields["sku"]] = code
        parent[out_fields["regular_price"]] = price
        if sale is not None:
            parent[out_fields["sale_price"]] = sale
            parent[out_fields["sale_tag"]] = tag
        parent[out_fields["manage_stock"]] = values["manage_stock"]
        if categories is not None:
            parent[out_fields["categories"]] = categories
        if color_names:
            parent[out_fields["attribute_color"]] = "|".join(color_names)
            parent[out_fields["attribute_name_color"]] = values["color_attribute_name"]
        if usage is not None:
            parent[out_fields["attribute_application"]] = usage
            parent[out_fields["attribute_name_application"]] = (
                values["application_attribute_name"]
            )
        if material is not None:
            parent[out_fields["attribute_material"]] = material
            parent[out_fields["attribute_name_material"]] = (
                values["material_attribute_name"]
            )
        if dimension is not None:
            parent[out_fields["attribute_dimention"]] = dimension
            parent[out_fields["attribute_name_dimention"]] = (
                values["dimention_attribute_name"]
            )
        if strap is not None:
            parent[out_fields["attribute_strap"]] = strap
            parent[out_fields["attribute_name_strap"]] = values["strap_attribute_name"]
        if main_image:
            parent[out_fields["images"]] = image_url(
                main_image, settings.image_url_base
            )
            parent[out_fields["image_alt"]] = title
            stats["featured_images"] += 1
        if gallery_images:
            parent[out_fields["gallery_images"]] = "|".join(
                image_url(p, settings.image_url_base) for p in gallery_images
            )
        image_files = ([main_image] if main_image else []) + gallery_images
        if image_files:
            parent[out_fields["image_filename"]] = "|".join(
                p.name for p in image_files
            )
        out_rows.append(parent)
        stats["products"] += 1

        for color_name in color_names:
            if lookup_color(color_map, color_name, settings.color_aliases) is None:
                missing_colors.add(color_name)
            slug = slugs.get(color_key(color_name))
            if not slug:
                slug = slugify(
                    lookup_color(color_map, color_name, settings.color_aliases) or ""
                )
            if not slug:
                warnings.append(
                    f"row {excel_row}: {code} unknown color {color_name!r}, "
                    f"variation skipped (add it to {settings.color_map})"
                )
                stats["unknown_slug"] += 1
                continue
            quantity = stocks[color_name]
            if quantity is None:
                warnings.append(
                    f"row {excel_row}: {code} color {color_name!r} has no "
                    f"stock number, used {values['out_of_stock']!r}"
                )
                quantity = values["out_of_stock"]
            variation = new_row()
            variation[out_fields["post_type"]] = values["variation_type"]
            variation[out_fields["post_status"]] = values["post_status"]
            variation[out_fields["sku"]] = values["variation_sku_format"].format(
                code=code, slug=slug
            )
            variation[out_fields["parent_sku"]] = code
            variation[out_fields["regular_price"]] = price
            if sale is not None:
                variation[out_fields["sale_price"]] = sale
                variation[out_fields["sale_tag"]] = tag
            variation[out_fields["manage_stock"]] = values["manage_stock"]
            variation[out_fields["stock_quantity"]] = quantity
            variation[out_fields["attribute_color"]] = color_name
            variation[out_fields["attribute_name_color"]] = (
                values["color_attribute_name"]
            )
            candidates = list(product_images.gallery_records)
            if product_images.main_record is not None:
                candidates.append(product_images.main_record)
            variation_record, color_matched = match_variation_image(
                color_map,
                color_name,
                candidates,
                settings.color_aliases,
            )
            variation_image = (
                variation_record.path if variation_record is not None else None
            )
            if variation_image:
                variation[out_fields["images"]] = image_url(
                    variation_image, settings.image_url_base
                )
                variation[out_fields["image_filename"]] = variation_image.name
                variation_title = values["variation_image_title_format"].format(
                    title=title, color=color_name
                )
                variation[out_fields["image_titles"]] = variation_title
                variation[out_fields["image_alt"]] = variation_title
                stats[
                    "variation_images_color"
                    if color_matched
                    else "variation_images_fallback"
                ] += 1
            out_rows.append(variation)
            stats["variations"] += 1

    warnings.extend(catalog.warnings)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = values["sheet_name"]
    ws.append(out_headers)
    for row in out_rows:
        ws.append(row)
    settings.output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(settings.output)

    if stats["products"] == 0:
        warnings.append(
            "the sheet has no product rows (header only). "
            "Check name/price columns and run with --allow-no-images "
            "if the pictures are not downloaded yet."
        )
    if missing_colors:
        warnings.append(
            f"colors missing from {settings.color_map}: "
            + ", ".join(sorted(missing_colors))
        )

    print()
    print(f"Saved workbook: {settings.output}")
    print_table(
        "Build report",
        ["Metric", "Value"],
        [
            ["Products", stats["products"]],
            ["Variations", stats["variations"]],
            ["Discounted products", stats["discounted"]],
            ["Products with images", stats["products_with_images"]],
            ["Products without images", stats["products_without_images"]],
            ["Featured images", stats["featured_images"]],
            ["Variations color-matched", stats["variation_images_color"]],
            ["Variations fallback", stats["variation_images_fallback"]],
        ],
        aligns=["left", "right"],
    )
    image_source = (
        f"manifest: {settings.manifest}"
        if catalog.using_manifest
        else f"folder scan: {settings.images_dir}"
    )
    print_table(
        "Images",
        ["Item", "Value"],
        [
            [
                "Mode",
                "images required"
                if require_images
                else "--allow-no-images (image columns left empty when missing)",
            ],
            ["Image catalog", image_source],
            ["Image URL base", settings.image_url_base],
            ["Missing image report entries", stats["missing_image_reports"]],
        ],
    )
    print_table(
        "Categories",
        ["Item", "Value"],
        [
            ["Standard category list", std_path.name if std_map else "not used"],
            ["Standardized", stats["category_fixed"]],
            ["Cleared", stats["category_cleared"]],
            ["With unmatched parts", stats["category_unmatched"]],
        ],
        aligns=["left", "right"],
    )
    print_table(
        "Skipped rows",
        ["Reason", "Count"],
        [
            ["No code", stats["no_code"]],
            ["Invalid code", stats["invalid"]],
            ["No name", stats["no_name"]],
            ["No price", stats["no_price"]],
            ["No images", stats["no_images"]],
            ["Duplicate code", stats["duplicate"]],
            ["Unknown color", stats["unknown_slug"]],
        ],
        aligns=["left", "right"],
    )
    if warnings:
        print_table(
            f"Warnings ({len(warnings)})",
            ["#", "Message"],
            [[index, warning] for index, warning in enumerate(warnings, 1)],
            aligns=["right", "left"],
        )
    else:
        print()
        print("Warnings: none")

    return stats


def main(argv=None):
    ap = argparse.ArgumentParser(
        description=__doc__,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    ap.add_argument(
        "--settings",
        default=DEFAULT_SETTINGS_FILE,
        help="JSON file holding every fixed parameter",
    )
    ap.add_argument(
        "--codes",
        default="",
        help="only process these product codes, comma-separated (for testing)",
    )
    ap.add_argument("--src", help="override settings.files.source")
    ap.add_argument("--out", help="override settings.files.output")
    ap.add_argument("--color-map", help="override settings.files.color_map")
    ap.add_argument("--images-dir", help="override settings.files.images_dir")
    ap.add_argument("--manifest", help="override settings.files.manifest")
    ap.add_argument("--color-report", help="override settings.files.color_report")
    ap.add_argument("--image-base", help="override settings.images.url_base")
    ap.add_argument(
        "--allow-no-images",
        action="store_true",
        help="export products even when no picture is downloaded "
             "(image columns stay empty); same as "
             "options.require_images = false",
    )
    ap.add_argument(
        "--no-fix-categories",
        action="store_true",
        help="use دسته بندی values as-is; by default they are standardized "
             "with files.standard_categories + category_aliases",
    )
    args = ap.parse_args(argv)

    settings = Settings.from_file(args.settings)
    overrides = {}
    if args.src:
        overrides["source"] = settings.resolve(args.src)
    if args.out:
        overrides["output"] = settings.resolve(args.out)
    if args.color_map:
        overrides["color_map"] = settings.resolve(args.color_map)
    if args.images_dir:
        overrides["images_dir"] = settings.resolve(args.images_dir)
    if args.manifest:
        overrides["manifest"] = settings.resolve(args.manifest)
    if args.color_report:
        overrides["color_report"] = settings.resolve(args.color_report)
    if args.image_base:
        overrides["image_url_base"] = args.image_base
    if args.allow_no_images:
        overrides["require_images"] = False
    if overrides:
        settings = settings.with_overrides(**overrides)

    return build_import_sheet(
        settings,
        codes=args.codes,
        no_fix_categories=args.no_fix_categories,
    )


if __name__ == "__main__":
    main()
