"""Validation shared by the CLI and the MCP server."""
from __future__ import annotations

from .model import AREA_TYPES, Document


def validate(doc: Document) -> dict:
    errors, warnings = [], []
    palette = len(doc.formats)
    widths = {cs.id: cs.size for cs in doc.column_sets}
    row_sets = {r.index: r.columns_id for r in doc.rows}
    if len(widths) != len(doc.column_sets):
        errors.append("duplicate columnSet id")
    if doc.height < 0:
        errors.append("negative document height")

    def format_ref(ref, source):
        if ref is not None and not 0 <= ref <= palette:
            errors.append(f"{source}: format {ref} outside 0..{palette}")

    def check_set(cid, source):
        if cid is not None and cid not in widths:
            errors.append(f"{source}: unknown columnSet {cid}")

    format_ref(doc.default_format_index, "document")
    refs = dict.fromkeys(("leftBorder", "topBorder", "rightBorder", "bottomBorder",
                          "border", "drawingBorder"), len(doc.lines))
    refs["font"] = len(doc.fonts)
    for i, fmt in enumerate(doc.formats, 1):
        for key, limit in refs.items():
            if key not in fmt.props:
                continue
            try:
                ref = int(fmt.props[key])
            except (TypeError, ValueError):
                ref = -1
            if not 0 <= ref < limit:
                errors.append(f"format {i}: invalid {key} ref {fmt.props[key]!r}")
    for cs in doc.column_sets:
        if cs.size < 0:
            errors.append(f"columnSet {cs.id}: negative size")
        format_ref(cs.format_index, f"columnSet {cs.id}")
        for col, idx in cs.columns.items():
            format_ref(idx, f"column {col}")
            # 1C may retain width overrides beyond the last visible column.
            if col < 0:
                errors.append(f"negative column {col} in columnSet {cs.id}")

    previous = -1
    for row in doc.rows:
        label = f"row {row.index}"
        last = row.index_to if row.index_to is not None else row.index
        if row.index <= previous or last < row.index:
            errors.append(f"{label}: overlapping or unordered row range")
        if doc.height_present and last >= doc.height:
            errors.append(f"{label}: outside document height {doc.height}")
        previous = last
        check_set(row.columns_id, label)
        format_ref(row.f, label)
        width = widths.get(row.columns_id)
        prev_col = -1
        for col, cell in row.cells:
            label = f"cell ({row.index},{col})"
            if col <= prev_col or (width is not None and col >= width):
                errors.append(f"{label}: invalid column (width {width}, previous {prev_col})")
            prev_col = col
            format_ref(cell.f, label)
            fmt = doc.format(cell.f)
            if cell.parameter and (not fmt or fmt.fill_type != "Parameter"):
                warnings.append(f"{label}: parameter without fillType=Parameter")
            elif fmt and fmt.fill_type == "Parameter" and cell.parameter is None and cell.text():
                warnings.append(f"{label}: fillType=Parameter without a parameter name")

    seen = set()
    for item in doc.named_items:
        key = item.name.casefold()
        if key in seen:
            errors.append(f"duplicate area name {item.name}")
        seen.add(key)
        a = item.area
        if not a:
            continue
        label = f"area {item.name}"
        check_set(a.columns_id, label)
        if a.type not in AREA_TYPES:
            errors.append(f"{label}: unknown type {a.type}")
        if a.type in ("Rows", "Rectangle"):
            if not 0 <= a.begin_row <= a.end_row:
                warnings.append(f"{label}: invalid row range {a.begin_row}..{a.end_row}")
            elif doc.height_present and a.end_row >= doc.height:
                warnings.append(f"{label}: endRow {a.end_row} >= height {doc.height}")
        if a.type in ("Columns", "Rectangle"):
            width = widths.get(a.columns_id or row_sets.get(a.begin_row))
            if not 0 <= a.begin_column <= a.end_column:
                warnings.append(f"{label}: invalid column range {a.begin_column}..{a.end_column}")
            elif width is not None and a.end_column >= width:
                warnings.append(f"{label}: endColumn {a.end_column} >= width {width}")

    # Compare only active bounded rectangles. Unbound merges use -1 on one
    # axis and can have explicit unmerge exceptions in a separate table.
    active = []
    for m in sorted(doc.merges, key=lambda x: x.r):
        label = f"merge ({m.r},{m.c})"
        check_set(m.columns_id, label)
        if (min(m.r, m.c) < -1 or min(m.h, m.w) < 0 or (m.r == m.c == -1)
                or (m.r == -1 and m.h) or (m.c == -1 and m.w)):
            errors.append(f"{label}: invalid coordinates or span")
            continue
        width = widths.get(m.columns_id or row_sets.get(m.r))
        if doc.height_present and m.r >= 0 and m.r + m.h >= doc.height:
            errors.append(f"{label}: extends beyond height {doc.height}")
        if width is not None and m.c >= 0 and m.c + m.w >= width:
            errors.append(f"{label}: extends beyond width {width}")
        if m.r < 0 or m.c < 0:
            continue
        active = [other for other in active if other.r + other.h >= m.r]
        for other in active:
            if other.c <= m.c + m.w and m.c <= other.c + other.w:
                errors.append(f"{label}: overlaps merge ({other.r},{other.c})")
                break
        active.append(m)

    return {"valid": not errors, "errors": errors, "warnings": warnings,
            "height": doc.height, "formats": palette, "fonts": len(doc.fonts),
            "lines": len(doc.lines), "column_sets": len(widths), "areas": len(doc.named_items)}
