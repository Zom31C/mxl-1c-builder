"""Verify MXL layouts via the platform's own MXL->XLSX converter.

Pipeline: build .mxl -> 1C COM Прочитать -> Записать(XLSX) -> openpyxl ->
compare cells/merges/widths/fonts against the source model. A faithful export
proves the layout is structurally and semantically correct.
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Optional

from .model import Document
from .parameters import _strip_markup

_MARKUP = re.compile(r"\[([A-Za-zА-Яа-яЁё_][\w.]*)\]")


def _expected_text(cell) -> str:
    if cell.parameter is not None:
        return cell.parameter  # platform renders parameter cells as their name
    src = cell.tfl if cell.tfl is not None else cell.tl
    if not src:
        return ""
    return _strip_markup(next(iter(src.values())))


def platform_to_xlsx(mxl_path: str, xlsx_path: str, ib: str = r"D:\Projects\mxlbuilder\testib") -> bool:
    import win32com.client
    c = win32com.client.Dispatch("V83.COMConnector")
    conn = c.Connect('File="' + ib + '";')
    td = conn.NewObject("ТабличныйДокумент")
    td.Очистить()
    td.Прочитать(str(mxl_path))
    xlsx_type = conn.ТипФайлаТабличногоДокумента.XLSX
    td.Записать(str(xlsx_path), xlsx_type)
    return Path(xlsx_path).exists()


def _resolve_fmt(model: Document, fi: int) -> dict:
    """Resolve a format index to a comparable dict (font object, line styles, colors)."""
    f = model.format(fi)
    if not f:
        return {}
    out = {}
    for tag, v in f.ordered().items():
        if tag == "font":
            fo = model.fonts[int(v)] if int(v) < len(model.fonts) else None
            out["font"] = (fo.face, round(fo.height, 2), fo.bold, fo.italic, fo.underline) if fo else None
        elif tag in ("leftBorder", "topBorder", "rightBorder", "bottomBorder", "border"):
            ln = model.lines[int(v)] if int(v) < len(model.lines) else None
            val = (ln.style, ln.width) if ln else None
            if tag == "border":
                for side in ("leftBorder", "topBorder", "rightBorder", "bottomBorder"):
                    out.setdefault(side, val)
            else:
                out[tag] = val
        elif isinstance(v, dict):
            out[tag] = tuple(sorted(v.items()))
        elif tag == "valueType":
            out[tag] = re.sub(r">\s+<", "><", str(v)).strip()
        elif tag == "horizontalAlignment" and str(v) == "Auto":
            continue  # Auto is the binary default (bit absent)
        else:
            out[tag] = v
    return out


def verify_roundtrip(model: Document, mxl_path: Optional[str] = None) -> dict:
    """Write model -> binary -> read back; compare text, resolved formats, merges,
    widths cell-by-cell. Independent of the lossy XLSX export — proves codec fidelity."""
    import tempfile
    from .binary_mxl import write_binary, read_binary
    mxl_path = mxl_path or tempfile.mktemp(suffix=".mxl")
    Path(mxl_path).write_bytes(write_binary(model))
    back = read_binary(mxl_path)
    issues = []
    # text + resolved format per cell
    brows = {r.index: r for r in back.rows}
    checked = 0
    for r in model.rows:
        br = brows.get(r.index)
        for col, cell in r.cells:
            bc = br.cell(col) if br else None
            if bc is None:
                if cell.text() or cell.parameter:
                    issues.append(f"cell ({r.index},{col}) missing in binary")
                continue
            checked += 1
            if cell.parameter != bc.parameter:
                issues.append(f"param ({r.index},{col}): {cell.parameter!r} vs {bc.parameter!r}")
            if _strip_markup(cell.text()) != _strip_markup(bc.text()):
                issues.append(f"text ({r.index},{col}): {cell.text()!r} vs {bc.text()!r}")
            if _resolve_fmt(model, cell.f) != _resolve_fmt(back, bc.f):
                issues.append(f"fmt ({r.index},{col}): {_resolve_fmt(model, cell.f)} vs {_resolve_fmt(back, bc.f)}")
    # merges
    em = sorted((m.r, m.c, m.h, m.w) for m in model.merges)
    bm = sorted((m.r, m.c, m.h, m.w) for m in back.merges)
    if em != bm:
        issues.append(f"merges differ: {len(em)} vs {len(bm)}")
    # column widths
    if model.column_sets and back.column_sets:
        for col, fi in model.column_sets[0].columns.items():
            mf = model.format(fi)
            bfi = back.column_sets[0].columns.get(col)
            bf = back.format(bfi) if bfi else None
            mw = mf.props.get("width") if mf else None
            bw = bf.props.get("width") if bf else None
            if mw != bw:
                issues.append(f"width col {col}: {mw} vs {bw}")
    return {"ok": not issues, "cells_checked": checked, "issues": issues[:30]}


def verify(mxl_path: str, model: Document, xlsx_path: Optional[str] = None,
           ib: str = r"D:\Projects\mxlbuilder\testib", check_fonts: bool = True) -> dict:
    import openpyxl
    from openpyxl.utils import get_column_letter
    xlsx_path = xlsx_path or str(Path(mxl_path).with_suffix(".verify.xlsx"))
    ok = platform_to_xlsx(mxl_path, xlsx_path, ib)
    if not ok:
        return {"ok": False, "error": "platform conversion failed"}
    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb.active
    issues = []

    # expected grid from model
    expected = {}
    for r in model.rows:
        for col, cell in r.cells:
            t = _expected_text(cell)
            if t:
                expected[(r.index, col)] = t
    # compare text
    matched = 0
    for (r, c), t in expected.items():
        xc = ws.cell(row=r + 1, column=c + 1).value
        xs = "" if xc is None else str(xc)
        if xs == t:
            matched += 1
        else:
            issues.append(f"text ({r},{c}): expected {t!r} got {xs!r}")
    # extra non-empty xlsx cells not in model
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None and (cell.row - 1, cell.column - 1) not in expected:
                issues.append(f"extra xlsx cell {cell.coordinate}: {cell.value!r}")

    # merges
    exp_merges = set()
    for m in model.merges:
        if m.w or m.h:
            exp_merges.add((m.r, m.c, m.r + m.h, m.c + m.w))
    got_merges = set()
    for mr in ws.merged_cells.ranges:
        got_merges.add((mr.min_row - 1, mr.min_col - 1, mr.max_row - 1, mr.max_col - 1))
    missing_m = exp_merges - got_merges
    extra_m = got_merges - exp_merges
    for m in sorted(missing_m):
        issues.append(f"merge missing in xlsx: {m}")
    for m in sorted(extra_m):
        issues.append(f"merge extra in xlsx: {m}")

    # column widths (model MXL units /8 ~ xlsx chars; tolerance)
    main = model.column_sets[0] if model.column_sets else None
    width_issues = 0
    if main:
        for col, fi in main.columns.items():
            f = model.format(fi)
            if f and "width" in f.props:
                exp_chars = int(f.props["width"]) / 8.0
                letter = get_column_letter(col + 1)
                dim = ws.column_dimensions.get(letter)
                got = dim.width if dim and dim.width else None
                if got is None or abs(got - exp_chars) > max(1.5, exp_chars * 0.25):
                    width_issues += 1
                    if width_issues <= 5:
                        issues.append(f"width col {col}: expected ~{exp_chars:.1f} got {got}")

    # fonts (bold/size) for cells with a font
    font_issues = 0
    if check_fonts:
        for r in model.rows:
            for col, cell in r.cells:
                f = model.format(cell.f)
                if not f or "font" not in f.props:
                    continue
                fo = model.fonts[int(f.props["font"])] if int(f.props["font"]) < len(model.fonts) else None
                if not fo:
                    continue
                xc = ws.cell(row=r.index + 1, column=col + 1)
                if bool(xc.font.bold) != bool(fo.bold):
                    font_issues += 1
                    if font_issues <= 5:
                        issues.append(f"bold ({r.index},{col}): expected {fo.bold} got {xc.font.bold}")
                if xc.font.sz and abs(float(xc.font.sz) - fo.height) > 0.6:
                    font_issues += 1
                    if font_issues <= 5:
                        issues.append(f"size ({r.index},{col}): expected {fo.height} got {xc.font.sz}")

    return {
        "ok": not issues,
        "cells_expected": len(expected),
        "cells_matched": matched,
        "merges_expected": len(exp_merges),
        "merges_matched": len(exp_merges & got_merges),
        "width_issues": width_issues,
        "font_issues": font_issues,
        "issues": issues[:40],
        "xlsx": xlsx_path,
    }