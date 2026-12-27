"""Plain-text table formatting for the build report."""

from __future__ import annotations


def format_table(headers, rows, aligns=None):
    """Render a simple ASCII table with aligned columns.

    ``aligns`` is an optional per-column sequence of ``"left"``/``"right"``.
    """
    headers = [str(header) for header in headers]
    aligns = list(aligns or ["left"] * len(headers))
    normalized = []
    for row in rows:
        cells = ["" if value is None else str(value) for value in row]
        if len(cells) < len(headers):
            cells.extend([""] * (len(headers) - len(cells)))
        normalized.append(cells[: len(headers)])

    widths = [len(header) for header in headers]
    for cells in normalized:
        for index, cell in enumerate(cells):
            widths[index] = max(widths[index], len(cell))

    separator = "+" + "+".join("-" * (width + 2) for width in widths) + "+"

    def render(cells):
        parts = []
        for index, cell in enumerate(cells):
            if aligns[index] == "right":
                padding = cell.rjust(widths[index])
            else:
                padding = cell.ljust(widths[index])
            parts.append(f" {padding} ")
        return "|" + "|".join(parts) + "|"

    lines = [separator, render(headers), separator]
    lines.extend(render(cells) for cells in normalized)
    lines.append(separator)
    return "\n".join(lines)


def print_table(title, headers, rows, aligns=None):
    """Print a titled table section."""
    print()
    print(title)
    print(format_table(headers, rows, aligns=aligns))


__all__ = ["format_table", "print_table"]
