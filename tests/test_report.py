"""Tests for the plain-text build report table formatter."""

from luxbaz_import_builder.report import format_table


def test_format_table_aligns_columns_and_pads_rows():
    table = format_table(
        ["Name", "Count"],
        [["Products", 1], ["Longer name", 23], ["Short"]],
        aligns=["left", "right"],
    )
    lines = table.splitlines()

    assert lines[0] == lines[2] == lines[-1]
    assert lines[0] == "+-------------+-------+"
    assert lines[1] == "| Name        | Count |"
    assert lines[3] == "| Products    |     1 |"
    assert lines[4] == "| Longer name |    23 |"
    assert lines[5] == "| Short       |       |"
