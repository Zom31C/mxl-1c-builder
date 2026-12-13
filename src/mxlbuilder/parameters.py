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

from .model import Area, Cell, Document, Format, NamedItem, Row

_TEMPLATE_RE = re.compile(r"\[([A-Za-zА-Яа-яЁё_][\w.]*)\]")
_PARAM_RE = re.compile(r"\{([A-Za-zА-Яа-яЁё_][\w.]*)\}")


def _fill_format(doc: Document, fill_type: str) -> int:
    for i, f in enumerate(doc.formats):
        if f.props.get("fillType") == fill_type and len(f.props) == 1:
            return i + 1
    f = Format()
    f.props["fillType"] = fill_type
    return doc.add_format(f)


def set_parameter(doc: Document, row: int, col: int, name: str,
                  detail: Optional[str] = None) -> Cell:
    """Make cell (row, col) a Parameter cell with the given name."""
    r = doc.row(row)
    if r is None:
        r = Row(index=row)
        doc.rows.append(r)
        doc.rows.sort(key=lambda x: x.index)
        doc.height = max(doc.height, row + 1)
    cell = r.cell(col)
    if cell is None:
        cell = Cell()
        r.set_cell(col, cell)
    cell.parameter = name
    cell.tl = None
    cell.f = _fill_format(doc, "Parameter")
    if detail:
        cell.detail_parameter = detail
    return cell


def set_template(doc: Document, row: int, col: int, text: str) -> Cell:
    """Make cell (row, col) a Template cell with [Parameter] placeholders."""
    r = doc.row(row)
    if r is None:
        r = Row(index=row)
        doc.rows.append(r)
        doc.rows.sort(key=lambda x: x.index)
        doc.height = max(doc.height, row + 1)
    cell = r.cell(col)
    if cell is None:
        cell = Cell()
        r.set_cell(col, cell)
    cell.tl = {"ru": text}
    cell.parameter = None
    cell.f = _fill_format(doc, "Template")
    return cell


def auto_parameterize(doc: Document) -> list[str]:
    """Convert {Name} cells to Parameter and mark [Name] cells as Template.
    Returns the list of parameter names found."""
    found: list[str] = []
    for r in doc.rows:
        for col, cell in r.cells:
            text = cell.text()
            if not text:
                continue
            m = _PARAM_RE.match(text.strip())
            if m:
                cell.parameter = m.group(1)
                cell.tl = None
                cell.f = _fill_format(doc, "Parameter")
                if m.group(1) not in found:
                    found.append(m.group(1))
                continue
            for tm in _TEMPLATE_RE.finditer(text):
                if tm.group(1) not in found:
                    found.append(tm.group(1))
            if _TEMPLATE_RE.search(text):
                fmt = doc.format(cell.f)
                if fmt is not None:
                    fmt.props["fillType"] = "Template"
                else:
                    cell.f = _fill_format(doc, "Template")
    return found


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


def template_parameters(doc: Document) -> dict:
    """Map area name -> list of parameter names used inside that area."""
    out: dict[str, list[str]] = {}
    for ni in doc.named_items:
        if ni.area is None:
            continue
        names: list[str] = []
        a = ni.area
        for r in doc.rows:
            if a.type == "Rows" and not (a.begin_row <= r.index <= a.end_row):
                continue
            if a.type == "Rectangle" and not (a.begin_row <= r.index <= a.end_row):
                continue
            for col, cell in r.cells:
                if a.type in ("Rectangle", "Columns") and a.begin_column >= 0:
                    if not (a.begin_column <= col <= a.end_column):
                        continue
                if cell.parameter and cell.parameter not in names:
                    names.append(cell.parameter)
                for m in _TEMPLATE_RE.finditer(cell.text()):
                    if m.group(1) not in names:
                        names.append(m.group(1))
        out[ni.name] = names
    return out


_MARKUP_RE = re.compile(r"</?(?:b|i|u|s|font|fontsize|color|bgcolor|colorstyle)(?:\s+[^>]*)?>|</>")


def _strip_markup(text: str) -> str:
    return _MARKUP_RE.sub("", text)


def preview(doc: Document, values: dict[str, str]) -> list[list[str]]:
    """Render a plain-text grid with parameters substituted (for inspection)."""
    grid: dict[int, dict[int, str]] = {}
    for r in doc.rows:
        for col, cell in r.cells:
            if cell.parameter is not None:
                txt = str(values.get(cell.parameter, "[" + cell.parameter + "]"))
            else:
                txt = _strip_markup(cell.text())
                txt = _TEMPLATE_RE.sub(lambda m: str(values.get(m.group(1), "[" + m.group(1) + "]")), txt)
            grid.setdefault(r.index, {})[col] = txt
    height = doc.height or (max(grid) + 1 if grid else 0)
    width = max((max(c) + 1 for c in grid.values()), default=0)
    return [[grid.get(r, {}).get(c, "") for c in range(width)] for r in range(height)]