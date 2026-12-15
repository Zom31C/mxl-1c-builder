"""Parameter and named-area helpers for 1C spreadsheet layouts.

In 1C a print form is filled via areas and parameters:
    Область = Макет.ПолучитьОбласть("Строка");
    Область.Параметры.Товар = ...;
    ТабДок.Вывести(Область);

Cell fill types:
  * Parameter — cell holds a parameter name (<parameter>), value substituted whole;
  * Template  — cell text contains [Parameter] placeholders replaced inline;
  * Text      — static text.
"""
from __future__ import annotations

import re
from typing import Optional

from .model import Area, Cell, Document, NamedItem

_TEMPLATE_RE = re.compile(r"\[([A-Za-zА-Яа-яЁё_][\w.]*)\]")
_PARAM_RE = re.compile(r"\{([A-Za-zА-Яа-яЁё_][\w.]*)\}")


def set_content(doc: Document, cell: Cell, *, text: Optional[str] = None,
                tfl: Optional[str] = None, parameter: Optional[str] = None,
                fill_type: str = "Text") -> None:
    """Replace the visible content and its fill mode, keeping independent metadata."""
    lang = doc.languages.current or doc.languages.default
    cell.tl = {lang: text} if text is not None else None
    cell.tfl = {lang: tfl} if tfl is not None else None
    cell.parameter = parameter
    cell.value = cell.value_raw = cell.typed = None
    cell.f = doc.derive_format(cell.f, fillType=fill_type)


def set_parameter(doc: Document, row: int, col: int, name: str,
                  detail: Optional[str] = None) -> Cell:
    """Make cell (row, col) a Parameter cell with the given name."""
    cell = doc.ensure_cell(row, col)
    set_content(doc, cell, parameter=name, fill_type="Parameter")
    if detail is not None:
        cell.detail_parameter = detail
    return cell


def set_template(doc: Document, row: int, col: int, text: str) -> Cell:
    """Make cell (row, col) a Template cell with [Parameter] placeholders."""
    cell = doc.ensure_cell(row, col)
    set_content(doc, cell, text=text, fill_type="Template")
    return cell


def is_template(doc: Document, cell: Cell) -> bool:
    fmt = doc.format(cell.f)
    return bool(fmt and fmt.fill_type == "Template")


def cell_parameters(doc: Document, cell: Cell) -> list[str]:
    """Unique names in all localizations, excluding literal Text cells."""
    if cell.parameter is not None:
        return [cell.parameter]
    if not is_template(doc, cell):
        return []
    return list(dict.fromkeys(name for src in (cell.tfl, cell.tl) if src
                              for text in src.values() for name in _TEMPLATE_RE.findall(text)))


def auto_parameterize(doc: Document) -> list[str]:
    """Recognize whole {Name} cells and inline {Name}/[Name] in localized text."""
    found = {}
    for row in doc.rows:
        for _, cell in row.cells:
            if cell.parameter is not None:
                # Older generated .mxl files used a reversed enum or a style
                # without fillType. Fix them only on explicit auto-parameterization.
                cell.f = doc.derive_format(cell.f, fillType="Parameter")
                found[cell.parameter] = None
                continue
            if not (cell.tl or cell.tfl):
                continue
            texts = (cell.tl or cell.tfl).values()
            matches = [_PARAM_RE.fullmatch((_strip_markup(t) if cell.tfl else t).strip()) for t in texts]
            if all(matches) and len({m[1] for m in matches}) == 1:
                name = matches[0][1]
                set_content(doc, cell, parameter=name, fill_type="Parameter")
                found[name] = None
                continue
            for src in (cell.tl, cell.tfl):
                if src:
                    for lang, text in src.items():
                        src[lang] = _PARAM_RE.sub(lambda m: f"[{m[1]}]", text)
            if any(_TEMPLATE_RE.search(t) for t in (cell.tfl or cell.tl).values()):
                cell.f = doc.derive_format(cell.f, fillType="Template")
                found.update(dict.fromkeys(cell_parameters(doc, cell)))
    return list(found)


def rename_parameter(doc: Document, old: str, new: str) -> int:
    """Rename exact placeholders and parameter cells in all languages."""
    if not _PARAM_RE.fullmatch("{" + new + "}"):
        raise ValueError(f"invalid parameter name: {new!r}")
    count = 0
    for row in doc.rows:
        for _, cell in row.cells:
            if old not in cell_parameters(doc, cell):
                continue
            count += 1
            if cell.parameter == old:
                cell.parameter = new
            else:
                for src in (cell.tl, cell.tfl):
                    if src:
                        for lang, text in src.items():
                            src[lang] = text.replace(f"[{old}]", f"[{new}]")
    if not count:
        raise ValueError(f"unknown parameter: {old}")
    return count


def add_area(doc: Document, name: str, rows: Optional[tuple] = None,
             rect: Optional[tuple] = None, columns: Optional[tuple] = None) -> NamedItem:
    if rows is not None:
        a = Area(type="Rows", begin_row=rows[0], end_row=rows[1], begin_column=-1, end_column=-1)
    elif columns is not None:
        a = Area(type="Columns", begin_row=-1, end_row=-1, begin_column=columns[0], end_column=columns[1])
    elif rect is not None:
        a = Area(type="Rectangle", begin_row=rect[0], end_row=rect[1], begin_column=rect[2], end_column=rect[3])
    else:
        raise ValueError("need rows=, columns= or rect=")
    ni = NamedItem(name=name, area=a)
    doc.named_items = [n for n in doc.named_items if n.name != name]
    doc.named_items.append(ni)
    doc.named_items.sort(key=lambda n: n.name.lower())
    return ni


def includes(area: Area, row: int, col: int, columns_id: Optional[str]) -> bool:
    if area.columns_id and area.columns_id != columns_id:
        return False
    if area.type in ("Rows", "Rectangle") and not area.begin_row <= row <= area.end_row:
        return False
    if area.type in ("Columns", "Rectangle") and not area.begin_column <= col <= area.end_column:
        return False
    return True


def parameter_map(doc: Document) -> list[dict]:
    """Map unique parameter names to cells and all containing areas."""
    out = {}
    for row in doc.rows:
        for col, cell in row.cells:
            names = cell_parameters(doc, cell)
            if not names:
                continue
            areas = [n.name for n in doc.named_items if n.area and
                     includes(n.area, row.index, col, row.columns_id)]
            for name in names:
                out.setdefault(name, []).append({"row": row.index, "col": col,
                                                 "area": areas[0] if areas else None,
                                                 "areas": areas})
    return [{"parameter": k, "cells": v} for k, v in out.items()]


def template_parameters(doc: Document) -> dict:
    """Map area name -> list of parameter names used inside that area."""
    out = {ni.name: {} for ni in doc.named_items if ni.area}
    for row in doc.rows:
        for col, cell in row.cells:
            names = cell_parameters(doc, cell)
            if names:
                for ni in doc.named_items:
                    if ni.area and includes(ni.area, row.index, col, row.columns_id):
                        out[ni.name].update(dict.fromkeys(names))
    return {k: list(v) for k, v in out.items()}


_MARKUP_RE = re.compile(r"</?(?:b|i|u|s|font|fontsize|color|bgcolor|colorstyle)(?:\s+[^>]*)?>|</>")


def _strip_markup(text: str) -> str:
    return _MARKUP_RE.sub("", text)


def value_text(value) -> str:
    return "" if value is None else str(value)


def preview(doc: Document, values: dict, max_rows: Optional[int] = None) -> list[list[str]]:
    """Render a plain-text grid, limiting allocation before expanding sparse rows."""
    height = doc.height or max((r.index + 1 for r in doc.rows), default=0)
    if max_rows is not None:
        if max_rows < 0:
            raise ValueError("max_rows must be non-negative")
        height = min(height, max_rows)
    rows = [r for r in doc.rows if r.index < height]
    width = max((col + 1 for r in rows for col, _ in r.cells), default=0)
    grid = [[""] * width for _ in range(height)]
    for row in rows:
        for col, cell in row.cells:
            if cell.parameter is not None:
                txt = value_text(values.get(cell.parameter, f"[{cell.parameter}]"))
            else:
                txt = cell.text(doc.languages.current or doc.languages.default)
                if cell.tfl:
                    txt = _strip_markup(txt)
                if is_template(doc, cell):
                    txt = _TEMPLATE_RE.sub(lambda m: value_text(values.get(m[1], m[0])), txt)
            grid[row.index][col] = txt
    return grid
