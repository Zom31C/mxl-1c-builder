"""High-level builder for 1C spreadsheet layouts (MXL).

Manages format/font/line palettes with deduplication, rows, merges, named
areas and parameters. Serializes to/from a compact JSON DSL so an LLM can
describe a layout declaratively.

Example:
    b = Builder(columns=6)
    b.font("title", face="Arial", size=14, bold=True)
    b.style("header", font="title", hAlign="Center", border="Solid")
    b.row([b.cell("Накладная № [Номер]", style="header", merge=5)], height=40)
    b.row([b.cell(parameter="Сумма")])
    b.area("Шапка", rows=(0, 0))
    b.save("layout.mxl")
"""
from __future__ import annotations

import uuid
from pathlib import Path
from typing import Optional, Union

from .model import (
    Area, Cell, ColumnSet, Document, Font, Format, LangInfo,
    LanguageSettings, Line, Merge, NamedItem, Row,
)
from .parameters import _TEMPLATE_RE

# DSL style property aliases -> canonical format tags
_STYLE_ALIASES = {
    "font": "font", "bold": None, "italic": None,
    "hAlign": "horizontalAlignment", "horizontalAlignment": "horizontalAlignment",
    "vAlign": "verticalAlignment", "verticalAlignment": "verticalAlignment",
    "border": "border",
    "leftBorder": "leftBorder", "topBorder": "topBorder",
    "rightBorder": "rightBorder", "bottomBorder": "bottomBorder",
    "borderColor": "borderColor", "textColor": "textColor",
    "backColor": "backColor", "patternColor": "patternColor", "pattern": "pattern",
    "textPlacement": "textPlacement", "wrap": None,
    "fillType": "fillType", "protection": "protection", "hidden": "hidden",
    "width": "width", "height": "height",
    "textOrientation": "textOrientation", "indent": "indent",
    "format": "format", "mask": "mask", "editFormat": "editFormat",
    "hyperLink": "hyperLink", "containsValue": "containsValue",
}


class Builder:
    def __init__(self, columns: int = 0, language: str = "ru"):
        self.doc = Document()
        self.doc.languages = LanguageSettings(
            current=language, default=language,
            languages=[LangInfo(language, "Русский" if language == "ru" else language,
                                "Русский" if language == "ru" else language)],
        )
        self.doc.column_sets = [ColumnSet(size=columns)]
        self.doc.template_mode = True
        self._fonts: dict[str, int] = {}
        self._styles: dict[str, int] = {}
        self._lines: dict[str, int] = {}
        self._rows: list[Row] = []
        self._next_row = 0

    # ---- palettes ---------------------------------------------------------
    def font(self, name: str, face: str = "Arial", size: float = 10, bold: bool = False,
             italic: bool = False, underline: bool = False, strikeout: bool = False) -> int:
        f = Font(face=face, height=size, bold=bold, italic=italic,
                 underline=underline, strikeout=strikeout)
        idx = self.doc.add_font(f)
        self._fonts[name] = idx
        return idx

    def line(self, style: str = "Solid", width: int = 1, drawing: bool = False) -> int:
        key = f"{style}:{width}:{drawing}"
        if key in self._lines:
            return self._lines[key]
        idx = self.doc.add_line(Line(width=width, style=style, drawing=drawing))
        self._lines[key] = idx
        return idx

    def style(self, name: str, font: Optional[str] = None, **props) -> int:
        fmt = Format()
        if font is not None:
            fmt.props["font"] = str(self._fonts[font])
        for k, v in props.items():
            self._apply_style_prop(fmt, k, v)
        idx = self.doc.add_format(fmt)
        self._styles[name] = idx
        return idx

    def _apply_style_prop(self, fmt: Format, key: str, value) -> None:
        if value is None:
            return
        if key in ("bold", "italic"):
            return  # handled via font
        if key == "wrap":
            fmt.props["textPlacement"] = "Wrap" if value else "Auto"
            return
        tag = _STYLE_ALIASES.get(key, key)
        if tag is None:
            return
        if tag in ("border", "leftBorder", "topBorder", "rightBorder", "bottomBorder"):
            li = self.line(value if isinstance(value, str) else "Solid")
            fmt.props[tag] = str(li)
        elif tag == "font":
            fmt.props[tag] = str(self._fonts[value]) if isinstance(value, str) else str(value)
        elif tag in ("horizontalAlignment", "verticalAlignment", "textPlacement", "fillType", "pattern"):
            fmt.props[tag] = str(value)
        elif tag in ("protection", "hidden", "containsValue"):
            fmt.props[tag] = "true" if str(value).lower() in ("true", "1") else "false"
        elif tag in ("width", "height", "textOrientation", "indent"):
            fmt.props[tag] = str(int(value))
        elif tag in ("format", "mask", "editFormat"):
            fmt.props[tag] = value if isinstance(value, dict) else {"ru": str(value)}
        elif tag == "controlType":
            from .model import CONTROL_CHECK_BOX, CONTROL_INPUT_FIELD
            s = str(value)
            # accept friendly names; the platform requires the control-type GUID
            if s.lower() in ("checkbox", "check-box", "поле-флажка"):
                fmt.props[tag] = CONTROL_CHECK_BOX
            elif s.lower() in ("input", "inputfield", "поле-ввода"):
                fmt.props[tag] = CONTROL_INPUT_FIELD
            else:
                fmt.props[tag] = s  # already a GUID
        else:
            fmt.props[tag] = str(value)

    def _resolve_style(self, style: Union[str, int, None]) -> int:
        if style is None:
            return 0
        if isinstance(style, int):
            return style
        if style not in self._styles:
            raise ValueError(f"unknown style {style!r}")
        return self._styles[style]

    # ---- columns ----------------------------------------------------------
    def column_width(self, col: int, width: int, **style) -> None:
        fmt = Format()
        fmt.props["width"] = str(int(width))
        for k, v in style.items():
            self._apply_style_prop(fmt, k, v)
        idx = self.doc.add_format(fmt)
        cs = self.doc.column_sets[0]
        cs.columns[col] = idx
        cs.size = max(cs.size, col + 1)

    def set_columns(self, widths: dict) -> None:
        for key, w in widths.items():
            for col in _expand_range(key):
                self.column_width(col, w)

    # ---- column sets (раскладки колонок) ----------------------------------
    def add_column_set(self, size: int, widths: Optional[dict] = None,
                       cid: Optional[str] = None) -> str:
        """Create an additional column layout; returns its UUID (columnsID)."""
        cid = cid or str(uuid.uuid4())
        cs = ColumnSet(size=size, id=cid)
        self.doc.column_sets.append(cs)
        if widths:
            for key, w in widths.items():
                for col in _expand_range(key):
                    self.column_width_in(cid, col, w)
        return cid

    def column_width_in(self, cid: str, col: int, width: int) -> None:
        cs = next((c for c in self.doc.column_sets if c.id == cid), None)
        if cs is None:
            raise ValueError(f"column set {cid} not found")
        fmt = Format()
        fmt.props["width"] = str(int(width))
        cs.columns[col] = self.doc.add_format(fmt)
        cs.size = max(cs.size, col + 1)

    # ---- cells / rows -----------------------------------------------------
    def cell(self, text: Optional[str] = None, parameter: Optional[str] = None,
             style: Union[str, int, None] = None, merge: int = 0,
             detail_parameter: Optional[str] = None, lang: Optional[str] = None,
             fill_type: Optional[str] = None, value: Optional[tuple] = None,
             tfl: Optional[str] = None, col: Optional[int] = None) -> Cell:
        c = Cell(f=self._resolve_style(style))
        lang = lang or self.doc.languages.default
        if parameter is not None:
            c.parameter = parameter
            fill_type = "Parameter"
        elif text is not None or tfl is not None:
            if tfl is not None:
                c.tfl = {lang: tfl}
            else:
                c.tl = {lang: text}
            if fill_type is None and _TEMPLATE_RE.search(tfl if tfl is not None else text):
                fmt = self.doc.format(c.f)
                if not fmt or not fmt.fill_type:
                    fill_type = "Template"
        if fill_type is not None:
            c.f = self.doc.derive_format(c.f, fillType=fill_type)
        if detail_parameter is not None:
            c.detail_parameter = detail_parameter
        if value is not None:
            c.value = value
        c._col = col  # type: ignore[attr-defined]
        c._merge = merge  # type: ignore[attr-defined]
        return c

    def row(self, cells: list[Cell], height: Optional[int] = None,
            style: Union[str, int, None] = None, index: Optional[int] = None,
            columns_id: Optional[str] = None) -> Row:
        ridx = self._next_row if index is None else index
        r = Row(index=ridx)
        r.columns_id = columns_id
        r.f = self._resolve_style(style)
        if height is not None:
            r.f = self.doc.derive_format(r.f, height=int(height))
        col = 0
        for c in cells:
            m = getattr(c, "_merge", 0)
            position = getattr(c, "_col", None)
            if position is not None:
                if position < col:
                    raise ValueError(f"overlapping or unordered column {position} in row {ridx}")
                col = position
            r.cells.append((col, c))
            if m:
                self.doc.merges.append(Merge(r=ridx, c=col, w=m, columns_id=columns_id))
            col += 1 + m
        cs = next((cs for cs in self.doc.column_sets if cs.id == columns_id), None)
        if cs is None:
            raise ValueError(f"unknown column set {columns_id}")
        cs.size = max(cs.size, col)
        self._rows.append(r)
        self._next_row = max(self._next_row, ridx + 1)
        return r

    def empty_row(self, height: Optional[int] = None) -> Row:
        return self.row([], height=height)

    # ---- areas / merges ---------------------------------------------------
    def area(self, name: str, rows: Optional[tuple] = None,
             rect: Optional[tuple] = None, columns: Optional[tuple] = None,
             columns_id: Optional[str] = None) -> NamedItem:
        if rows is not None:
            a = Area(type="Rows", begin_row=rows[0], end_row=rows[1],
                     begin_column=-1, end_column=-1)
        elif columns is not None:
            a = Area(type="Columns", begin_row=-1, end_row=-1,
                     begin_column=columns[0], end_column=columns[1])
        elif rect is not None:
            a = Area(type="Rectangle", begin_row=rect[0], end_row=rect[1],
                     begin_column=rect[2], end_column=rect[3])
        else:
            raise ValueError("area needs rows=, columns= or rect=")
        a.columns_id = columns_id
        ni = NamedItem(name=name, area=a)
        self.doc.named_items = [n for n in self.doc.named_items if n.name != name]
        self.doc.named_items.append(ni)
        return ni

    def merge(self, r: int, c: int, h: int = 0, w: int = 0) -> None:
        self.doc.merges.append(Merge(r=r, c=c, h=h, w=w))

    # ---- finalize ---------------------------------------------------------
    def build(self) -> Document:
        self.doc.rows = sorted(self._rows, key=lambda r: r.index)
        self.doc.height = max((r.index + 1 for r in self.doc.rows), default=0)
        self.doc.height = max(self.doc.height, self._next_row)
        self.doc.vg_rows = self.doc.height
        self.doc.named_items.sort(key=lambda n: n.name.lower())
        return self.doc

    def save(self, path: Union[str, Path]) -> Document:
        from . import write_document
        doc = self.build()
        write_document(doc, path)
        return doc

    # ---- DSL --------------------------------------------------------------
    @classmethod
    def from_dict(cls, spec: dict) -> "Builder":
        if "schemaVersion" in spec or "mode" in spec:
            from .json_v2 import check_spec
            check_spec(spec)
            if spec["mode"] != "compact":
                raise ValueError("Builder accepts compact specs only. Use document_from_dict for full JSON")
        b = cls(columns=spec.get("columns", 0), language=spec.get("language", "ru"))
        b.doc.template_mode = spec.get("templateMode", True)
        df = spec.get("defaultFont")
        if df:
            b.font("default", **df)
        for name, f in spec.get("fonts", {}).items():
            b.font(name, **f)
        for name, s in spec.get("styles", {}).items():
            b.style(name, **s)
        if "columnWidths" in spec or "page" in spec:
            from .dsl_cc import compute_widths
            widths, _ = compute_widths(spec.get("columns", 0), spec.get("columnWidths", {}),
                                       spec.get("defaultWidth", 10), spec.get("page"), base=0)
            for c, w in widths.items():
                b.column_width(c, w)
        # additional column layouts (раскладки колонок)
        set_ids: dict = {}
        for set_name, cs in spec.get("columnSets", {}).items():
            from .dsl_cc import compute_widths, layout_id
            cid = layout_id(set_name)
            set_ids[set_name] = cid
            wm, _ = compute_widths(cs.get("columns", spec.get("columns", 0)),
                                   cs.get("columnWidths", {}), spec.get("defaultWidth", 10),
                                   spec.get("page"), base=0)
            b.add_column_set(cs.get("columns", spec.get("columns", 0)),
                             {str(c): w for c, w in wm.items()}, cid=cid)
        def load_column_styles(cs, data):
            for col, style in data.get("columnStyles", {}).items():
                cs.columns[int(col)] = b._resolve_style(style)

        load_column_styles(b.doc.column_sets[0], spec)
        for cs, data in zip(b.doc.column_sets[1:], spec.get("columnSets", {}).values()):
            load_column_styles(cs, data)
        if "defaultStyle" in spec:
            b.doc.default_format_index = b._resolve_style(spec["defaultStyle"])

        for rspec in spec.get("rows", []):
            cells = []
            for entry in rspec.get("cells", []):
                data = dict(entry)
                if "detailParameter" in data:
                    data["detail_parameter"] = data.pop("detailParameter")
                if "value" in data:
                    data["value"] = tuple(data["value"])
                cells.append(b.cell(**data))
            cid = set_ids.get(rspec.get("columnSet")) if rspec.get("columnSet") else None
            row = b.row(cells, height=rspec.get("height"), style=rspec.get("style"),
                  index=rspec.get("index"), columns_id=cid)
            row.index_to = rspec.get("indexTo")
            row.empty = rspec.get("empty", False)
        b._next_row = max(b._next_row, spec.get("height", 0))
        for m in spec.get("merges", []):
            b.doc.merges.append(Merge(m["r"], m["c"], m.get("h", 0), m.get("w", 0),
                                      set_ids.get(m.get("columnSet"))))
        for name, a in spec.get("areas", {}).items():
            cid = set_ids.get(a.get("columnSet")) if a.get("columnSet") else None
            if "rows" in a:
                b.area(name, rows=tuple(a["rows"]), columns_id=cid)
            elif "columns" in a:
                b.area(name, columns=tuple(a["columns"]), columns_id=cid)
            elif "rect" in a:
                b.area(name, rect=tuple(a["rect"]), columns_id=cid)
        if "print" in spec:
            _apply_print(b.doc, spec["print"])
        return b

    def to_dict(self) -> dict:
        return document_to_dict(self.build())


def _expand_range(key: str) -> list[int]:
    out: list[int] = []
    for part in str(key).split(","):
        part = part.strip()
        if "-" in part:
            a, z = part.split("-", 1)
            out.extend(range(int(a), int(z) + 1))
        else:
            out.append(int(part))
    return out


def _apply_print(doc: Document, p: dict) -> None:
    mapping = {
        "orientation": "pageOrientation", "scale": "scale", "collate": "collate",
        "copies": "copies", "perPage": "perPage", "topMargin": "topMargin",
        "leftMargin": "leftMargin", "bottomMargin": "bottomMargin",
        "rightMargin": "rightMargin", "headerSize": "headerSize",
        "footerSize": "footerSize", "fitToPage": "fitToPage",
        "blackAndWhite": "blackAndWhite", "paper": "paper", "paperSource": "paperSource",
        "pageWidth": "pageWidth", "pageHeight": "pageHeight",
    }
    for k, v in p.items():
        tag = mapping.get(k, k)
        if isinstance(v, bool):
            v = "true" if v else "false"
        doc.print_settings[tag] = str(v)


def document_to_dict(doc: Document, mode: str = "compact") -> dict:
    from .json_export import export_document
    return export_document(doc, mode)


def _compact(doc: Document) -> dict:
    """Serialize a Document to the compact JSON DSL (for LLM inspection/edit)."""
    fonts = {}
    for i, f in enumerate(doc.fonts):
        fonts[str(i)] = {"face": f.face, "size": f.height, "bold": f.bold,
                         "italic": f.italic, "underline": f.underline, "strikeout": f.strikeout}
    styles = {}
    for i, fmt in enumerate(doc.formats):
        s = {}
        for tag, v in fmt.ordered().items():
            if tag == "font":
                s["font"] = str(v)
            elif tag in ("leftBorder", "topBorder", "rightBorder", "bottomBorder", "border"):
                li = int(v)
                s[tag] = doc.lines[li].style if li < len(doc.lines) else "Solid"
            elif isinstance(v, dict):
                s[tag] = v
            else:
                s[tag] = v
        styles[str(i + 1)] = s
    rows = []
    for r in doc.rows:
        cells = []
        for col, c in r.cells:
            cs: dict = {"col": col}
            if c.f:
                cs["style"] = str(c.f)
            if c.parameter is not None:
                cs["parameter"] = c.parameter
            elif c.tfl or c.tl:
                lang, text = next(iter((c.tfl or c.tl).items()))
                cs["tfl" if c.tfl else "text"] = text
                cs["lang"] = lang
            if c.value is not None:
                cs["value"] = list(c.value)
            if c.detail_parameter:
                cs["detailParameter"] = c.detail_parameter
            cells.append(cs)
        rd: dict = {"index": r.index, "cells": cells}
        if r.f:
            rd["style"] = str(r.f)
        if r.columns_id:
            rd["columnSet"] = r.columns_id
        if r.index_to is not None:
            rd["indexTo"] = r.index_to
        if r.empty:
            rd["empty"] = True
        rows.append(rd)
    areas = {}
    for ni in doc.named_items:
        if ni.area is not None:
            a = ni.area
            if a.type == "Rows":
                areas[ni.name] = {"rows": [a.begin_row, a.end_row]}
            elif a.type == "Columns":
                areas[ni.name] = {"columns": [a.begin_column, a.end_column]}
            else:
                areas[ni.name] = {"rect": [a.begin_row, a.end_row, a.begin_column, a.end_column]}
            if a.columns_id:
                areas[ni.name]["columnSet"] = a.columns_id

    def columns(cs):
        return {"columns": cs.size,
                "columnStyles": {str(c): str(fi) if fi else 0 for c, fi in cs.columns.items()}}

    return {
        **columns(doc.column_sets[0] if doc.column_sets else ColumnSet()),
        "columnSets": {cs.id: columns(cs) for cs in doc.column_sets[1:]},
        "language": doc.languages.default,
        "templateMode": doc.template_mode,
        "defaultStyle": str(doc.default_format_index) if doc.default_format_index else 0,
        "height": doc.height,
        "fonts": fonts,
        "styles": styles,
        "rows": rows,
        "merges": [{"r": m.r, "c": m.c, "h": m.h, "w": m.w,
                    **({"columnSet": m.columns_id} if m.columns_id else {})} for m in doc.merges],
        "areas": areas,
        "print": dict(doc.print_settings),
        "parameters": doc.parameters(include_templates=True),
    }
