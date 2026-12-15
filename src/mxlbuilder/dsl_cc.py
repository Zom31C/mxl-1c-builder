"""Compatibility with the cc-1c-skills MXL JSON DSL (MIT, Nikolay-Shirokov).

Import (from_cc_dsl) and export (to_cc_dsl) the area-centric, 1-based DSL used by
/mxl-compile and /mxl-decompile, so layouts can be reused across the ecosystem.
Width values are MXL units (1/8 char), same as this project; keys are 1-based.
Also provides page presets (A4-landscape=780, A4-portrait=540) and "Nx" widths.

Reference: github.com/Nikolay-Shirokov/cc-1c-skills docs/mxl-dsl-spec.md
"""
from __future__ import annotations

import hashlib
import re
import uuid
from collections import OrderedDict
from typing import Optional

from .model import (
    Area, Cell, ColumnSet, Document, Font, Format, Group, HeaderFooter, Line,
    Merge, NamedItem, Note, Picture, Drawing, Row,
)

PAGE_TARGETS = {"A4-landscape": 780, "A4-portrait": 540, "A3-landscape": 1120, "A3-portrait": 780}

_STYLE_SYNONYMS = {
    "align": "horizontalAlignment", "halign": "horizontalAlignment", "textalign": "horizontalAlignment",
    "valign": "verticalAlignment", "verticalalign": "verticalAlignment",
    "background": "backColor", "bgcolor": "backColor", "color": "textColor", "forecolor": "textColor",
    "borderleft": "leftBorder", "bordertop": "topBorder", "borderright": "rightBorder", "borderbottom": "bottomBorder",
    "protected": "protection", "wrap": "textPlacement",
}
_LINE_STYLES = ["None", "Solid", "Dashed", "Dotted", "DashDotted", "DashDottedDotted",
                "ThinDashed", "LargeDashed", "ThickDashed", "Double"]
_ML_TAGS = {"format", "editFormat", "mask"}
_BOOL_TAGS = {"protection", "hidden", "print", "hyperLink", "markNegatives", "autoMarkIncomplete",
              "bySelectedColumns", "autoWidthCalculation", "containsValue"}
_INT_TAGS = {"font", "height", "width", "indent", "autoIndent", "textOrientation", "picIndex", "widthWeightFactor"}
_COLOR_TAGS = {"textColor", "backColor", "borderColor", "patternColor"}
_LINE_TAGS = {"border", "leftBorder", "topBorder", "rightBorder", "bottomBorder"}


def parse_range(spec: str) -> list[int]:
    """'1', '3-14', '5,7,9' -> list of ints (1-based keys stay 1-based here)."""
    out: list[int] = []
    for part in str(spec).split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            out.extend(range(int(a), int(b) + 1))
        else:
            out.append(int(part))
    return out


def layout_id(name: str) -> str:
    """Deterministic UUID v3 from a readable columnSet name (as cc-1c-skills)."""
    if re.match(r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$", name):
        return name
    b = bytearray(hashlib.md5(name.encode("utf-8")).digest())
    b[6] = (b[6] & 0x0F) | 0x30
    b[8] = (b[8] & 0x3F) | 0x80
    h = b.hex()
    return f"{h[0:8]}-{h[8:12]}-{h[12:16]}-{h[16:20]}-{h[20:32]}"


def compute_widths(columns: int, column_widths: dict, default_width: int = 10,
                   page: Optional[str] = None, base: int = 1) -> tuple[dict[int, int], int]:
    """Resolve columnWidths with 'Nx' proportions and page preset.
    base=1 for cc-1c-skills DSL (1-based keys), base=0 for this project's DSL.
    Returns (col->width map, default_width). Widths in MXL units."""
    dw = default_width
    target = None
    if page:
        target = PAGE_TARGETS.get(str(page))
        if target is None and re.match(r"^\d+$", str(page)):
            target = int(page)
    if target:
        total_units = 0.0
        absolute_sum = 0
        specified = set()
        for key, val in (column_widths or {}).items():
            for c in parse_range(key):
                specified.add(c)
                m = re.match(r"^([0-9.]+)x$", str(val))
                if m:
                    total_units += float(m.group(1))
                else:
                    absolute_sum += int(val)
        for c in range(base, columns + base):
            if c not in specified:
                total_units += 1.0
        if total_units > 0:
            dw = round((target - absolute_sum) / total_units)
    out: dict[int, int] = {}
    for key, val in (column_widths or {}).items():
        m = re.match(r"^([0-9.]+)x$", str(val))
        w = round(float(m.group(1)) * dw) if m else int(val)
        for c in parse_range(key):
            out[c] = w
    return out, dw


def _canon_line(val) -> tuple[str, int]:
    if isinstance(val, dict):
        style = str(val.get("style", "Solid"))
        width = int(val.get("width", 1))
    else:
        style, width = str(val), 1
    if style == "thin":
        style, width = "Solid", 1
    elif style == "thick":
        style, width = "Solid", 2
    canon = next((s for s in _LINE_STYLES if s.lower() == style.lower()), "Solid")
    return canon, width


def _norm_style_key(k: str) -> str:
    kn = k.lower().replace(" ", "").replace("-", "")
    return _STYLE_SYNONYMS.get(kn, k)


class _Palette:
    def __init__(self, doc: Document):
        self.doc = doc
        self.fonts: dict[str, int] = {}
        self.styles: dict[str, int] = {}
        self.lines: dict[tuple, int] = {}

    def line(self, style: str, width: int) -> int:
        key = (style, width)
        if key not in self.lines:
            self.lines[key] = self.doc.add_line(Line(width=width, style=style))
        return self.lines[key]

    def font(self, name: str, spec: dict) -> int:
        if name in self.fonts:
            return self.fonts[name]
        if "ref" in spec:
            ref = spec["ref"]
            kind = "StyleItem" if ref.startswith("style:") else "WindowsFont"
            f = Font(kind=kind, ref=ref)
        else:
            f = Font(face=spec.get("face", "Arial"), height=float(spec.get("size", 10)),
                     bold=bool(spec.get("bold", False)), italic=bool(spec.get("italic", False)),
                     underline=bool(spec.get("underline", False)), strikeout=bool(spec.get("strikeout", False)))
        idx = self.doc.add_font(f)
        self.fonts[name] = idx
        return idx

    def style(self, name: str, spec: dict) -> int:
        if name in self.styles:
            return self.styles[name]
        fmt = Format()
        for k, v in spec.items():
            tag = _norm_style_key(k)
            if v is None:
                continue
            if tag == "font":
                fmt.props["font"] = str(self.fonts.get(str(v), 0))
            elif tag in _LINE_TAGS:
                st, w = _canon_line(v)
                fmt.props[tag] = str(self.line(st, w))
            elif tag in _COLOR_TAGS:
                fmt.props[tag] = str(v)
            elif tag in _ML_TAGS:
                fmt.props[tag] = v if isinstance(v, dict) else {"ru": str(v)}
            elif tag in _BOOL_TAGS:
                fmt.props[tag] = "true" if v in (True, "true", "True", 1, "1", "да", "истина") else "false"
            elif tag in _INT_TAGS:
                fmt.props[tag] = str(int(v))
            elif tag == "textPlacement":
                sv = str(v)
                fmt.props[tag] = "Wrap" if sv.lower() in ("wrap", "переносить") else ("Cut" if sv.lower() == "cut" else sv)
            else:
                fmt.props[tag] = str(v)
        idx = self.doc.add_format(fmt)
        self.styles[name] = idx
        return idx


def _value_type_xml(vt: str) -> str:
    """Build <valueType> inner XML from compact type string (Number(15,3), String(10), ...)."""
    from .model import CONTROL_INPUT_FIELD
    types, quals = [], {}
    for raw in re.split(r"[+|]", vt):
        p = raw.strip()
        if not p:
            continue
        pl = p.lower()
        m_num = re.match(r"^(?:number|число|decimal)(?:\((\d+)(?:,(\d+))?(?:,(nonneg|any))?\))?$", pl)
        m_str = re.match(r"^(?:string|строка)(?:\((\d+)(?:,(fixed|variable))?\))?$", pl)
        if pl in ("boolean", "булево", "bool"):
            types.append("<v8:Type>xs:boolean</v8:Type>")
        elif m_num:
            d = m_num.group(1) or "0"
            f = m_num.group(2) or "0"
            sign = "Nonnegative" if m_num.group(3) == "nonneg" else "Any"
            types.append("<v8:Type>xs:decimal</v8:Type>")
            quals["Number"] = f"<v8:NumberQualifiers><v8:Digits>{d}</v8:Digits><v8:FractionDigits>{f}</v8:FractionDigits><v8:AllowedSign>{sign}</v8:AllowedSign></v8:NumberQualifiers>"
        elif m_str:
            ln = m_str.group(1) or "0"
            al = "Fixed" if m_str.group(2) == "fixed" else "Variable"
            types.append("<v8:Type>xs:string</v8:Type>")
            quals["String"] = f"<v8:StringQualifiers><v8:Length>{ln}</v8:Length><v8:AllowedLength>{al}</v8:AllowedLength></v8:StringQualifiers>"
        elif pl in ("date", "дата", "datetime", "датавремя", "time", "время"):
            frac = "DateTime" if pl in ("datetime", "датавремя") else ("Time" if pl in ("time", "время") else "Date")
            types.append("<v8:Type>xs:dateTime</v8:Type>")
            quals["Date"] = f"<v8:DateQualifiers><v8:DateFractions>{frac}</v8:DateFractions></v8:DateQualifiers>"
        elif "." in p:
            types.append(f'<v8:Type xmlns:d4p1="http://v8.1c.ru/8.1/data/enterprise/current-config">d4p1:{p}</v8:Type>')
        else:
            types.append(f'<v8:TypeSet xmlns:d4p1="http://v8.1c.ru/8.1/data/enterprise/current-config">d4p1:{p}</v8:TypeSet>')
    inner = "".join(types) + "".join(quals[q] for q in ("Number", "String", "Date") if q in quals)
    return inner


def from_cc_dsl(spec: dict) -> Document:
    """Import a cc-1c-skills MXL DSL specification into a Document."""
    doc = Document()
    doc.template_mode = True
    langs = spec.get("textLanguages", ["ru"])
    from .model import LanguageSettings, LangInfo
    doc.languages = LanguageSettings(current=langs[0], default=langs[0],
                                     languages=[LangInfo(l, l, l) for l in langs])
    pal = _Palette(doc)

    # fonts
    fonts = spec.get("fonts", {})
    if "default" not in fonts:
        fonts = dict(fonts, default={"face": "Arial", "size": 10})
    for name, fspec in fonts.items():
        pal.font(name, fspec)

    # styles
    for name, sspec in spec.get("styles", {}).items():
        pal.style(name, sspec)

    columns = int(spec.get("columns", 0))
    width_map, dw = compute_widths(columns, spec.get("columnWidths", {}),
                                   int(spec.get("defaultWidth", 10)), spec.get("page"))
    # main column set
    main = ColumnSet(size=columns)
    for c, w in width_map.items():
        fmt = Format(); fmt.props["width"] = str(w)
        main.columns[c - 1] = doc.add_format(fmt)
    for key, sname in (spec.get("columnStyles") or {}).items():
        for c in parse_range(key):
            si = pal.styles.get(str(sname))
            if si:
                # merge width + style into one format
                cur = main.columns.get(c - 1)
                fmt = Format()
                if cur:
                    fmt.props = dict(doc.formats[cur - 1].props)
                sf = doc.formats[si - 1]
                for k, v in sf.props.items():
                    if k != "width":
                        fmt.props[k] = v
                main.columns[c - 1] = doc.add_format(fmt)
    doc.column_sets = [main]

    # additional column sets
    set_ids: dict[str, str] = {}
    for set_name, cs in (spec.get("columnSets") or {}).items():
        cid = layout_id(set_name)
        set_ids[set_name] = cid
        size = int(cs.get("columns", columns))
        wm, _ = compute_widths(size, cs.get("columnWidths", {}), dw, spec.get("page"))
        cset = ColumnSet(size=size, id=cid)
        for c, w in wm.items():
            fmt = Format(); fmt.props["width"] = str(w)
            cset.columns[c - 1] = doc.add_format(fmt)
        doc.column_sets.append(cset)

    # areas -> rows
    row_idx = 0
    occupied_until: dict[int, int] = {}

    def make_cell(cspec: dict, col0: int, row_style: Optional[int], area_set: Optional[str]) -> tuple[Cell, int, int]:
        style = cspec.get("style")
        f = pal.styles.get(str(style)) if style else (row_style or 0)
        cell = Cell(f=f or 0)
        span = int(cspec.get("span", 1))
        rowspan = int(cspec.get("rowspan", 1))
        if "param" in cspec:
            cell.parameter = cspec["param"]
            cell.f = doc.derive_format(cell.f, fillType="Parameter")
        elif "template" in cspec:
            t = cspec["template"]
            cell.tl = t if isinstance(t, dict) else {langs[0]: t}
            cell.f = doc.derive_format(cell.f, fillType="Template")
        elif "text" in cspec:
            t = cspec["text"]
            cell.tl = t if isinstance(t, dict) else {l: t for l in langs}
        if "detail" in cspec:
            cell.detail_parameter = cspec["detail"]
        if "pictureParameter" in cspec:
            cell.picture_parameter = cspec["pictureParameter"]
        if cspec.get("valueType") is not None:
            vt = cspec["valueType"]
            fmt = Format()
            if cell.f:
                fmt.props = dict(doc.formats[cell.f - 1].props)
            fmt.props["containsValue"] = "true"
            if vt:
                fmt.props["valueType"] = "<valueType>" + _value_type_xml(vt) + "</valueType>"
            ctl = cspec.get("controlType", "input")
            from .model import CONTROL_INPUT_FIELD, CONTROL_CHECK_BOX
            fmt.props["controlType"] = CONTROL_CHECK_BOX if str(ctl).lower() == "checkbox" else CONTROL_INPUT_FIELD
            cell.f = doc.add_format(fmt)
            if "value" in cspec:
                cell.value = _cell_value(cspec["value"], vt)
        if "note" in cspec:
            n = cspec["note"]
            txt = n if isinstance(n, str) else (n.get("text", "") if isinstance(n, dict) else "")
            cell.note = Note(text={langs[0]: txt} if isinstance(txt, str) else txt)
        return cell, span - 1, rowspan - 1

    for area in spec.get("areas", []):
        area_set = area.get("columnSet")
        cid = set_ids.get(area_set) if area_set else None
        start_row = row_idx
        for rspec in area.get("rows", []):
            # short form: a bare list is the cells
            if isinstance(rspec, list):
                rspec = {"cells": rspec}
            empty_n = int(rspec.get("empty", 0))
            if empty_n:
                for _ in range(empty_n):
                    doc.rows.append(Row(index=row_idx, empty=True, columns_id=cid))
                    row_idx += 1
                continue
            row = Row(index=row_idx, columns_id=cid)
            if rspec.get("height") is not None:
                fmt = Format(); fmt.props["height"] = str(int(rspec["height"]))
                row.f = doc.add_format(fmt)
            if rspec.get("hidden"):
                fmt = Format(); fmt.props["hidden"] = "true"
                row.f = doc.add_format(fmt)
            row_style = pal.styles.get(str(rspec["rowStyle"])) if rspec.get("rowStyle") else None
            if row_style and not row.f:
                row.f = row_style
            cells = rspec.get("cells", [])
            col0 = 0
            for el in cells:
                if el is None:
                    col0 += 1
                    continue
                if isinstance(el, str):
                    if el == ">":
                        # extend previous cell span
                        if row.cells:
                            pc, pcell = row.cells[-1]
                            m = next((m for m in doc.merges if m.r == row_idx and m.c == pc), None)
                            if m:
                                m.w += 1
                            else:
                                doc.merges.append(Merge(r=row_idx, c=pc, w=1, columns_id=cid))
                        col0 += 1
                        continue
                    if el == "|":
                        col0 += 1
                        continue
                    if re.match(r"^\{.+\}$", el):
                        el = {"param": el[1:-1]}
                    else:
                        el = {"text": el}
                elif isinstance(el, dict) and not any(k in el for k in ("span", "rowspan", "style", "param", "detail", "text", "template", "valueType", "controlType", "value", "control", "col", "note", "pictureParameter")):
                    el = {"text": el}  # lang->text object
                cspec = dict(el)
                if "col" in cspec:
                    col0 = int(cspec["col"]) - 1
                else:
                    while occupied_until.get(col0, -1) >= row_idx:
                        col0 += 1
                cell, w, h = make_cell(cspec, col0, row_style, area_set)
                if min(col0, w, h) < 0:
                    raise ValueError("col, span and rowspan must be positive")
                for col in range(col0, col0 + w + 1):
                    if occupied_until.get(col, -1) >= row_idx:
                        raise ValueError(f"overlapping cells at row {row_idx + 1}, col {col + 1}")
                    occupied_until[col] = row_idx + h
                row.cells.append((col0, cell))
                if w or h:
                    doc.merges.append(Merge(r=row_idx, c=col0, h=h, w=w, columns_id=cid))
                col0 += 1 + w
            doc.rows.append(row)
            row_idx += 1
        if area.get("name"):
            doc.named_items.append(NamedItem(name=area["name"],
                                             area=Area(type="Rows", begin_row=start_row, end_row=row_idx - 1,
                                                       begin_column=-1, end_column=-1, columns_id=cid)))

    # namedAreas by coordinates (1-based)
    for na in spec.get("namedAreas", []):
        rows = na.get("rows")
        cols = na.get("cols")
        r0 = r1 = c0 = c1 = -1
        if rows is not None:
            rr = parse_range(rows) if isinstance(rows, str) else [int(rows)]
            r0, r1 = min(rr) - 1, max(rr) - 1
        if cols is not None:
            cc = parse_range(cols) if isinstance(cols, str) else [int(cols)]
            c0, c1 = min(cc) - 1, max(cc) - 1
        if rows is not None and cols is not None:
            atype = "Rectangle"
        elif rows is not None:
            atype = "Rows"
        else:
            atype = "Columns"
        cid = set_ids.get(na.get("columnSet")) if na.get("columnSet") else None
        doc.named_items.append(NamedItem(name=na["name"],
                                         area=Area(type=atype, begin_row=r0, end_row=r1,
                                                   begin_column=c0, end_column=c1, columns_id=cid)))

    # print settings
    for k, v in (spec.get("printSettings") or {}).items():
        doc.print_settings[k] = "true" if v is True else ("false" if v is False else str(v))

    doc.height = row_idx
    doc.vg_rows = row_idx
    doc.named_items.sort(key=lambda n: n.name.lower())
    return doc


def _cell_value(v, vt: str) -> tuple[str, str]:
    if isinstance(v, bool):
        return ("xs:boolean", "true" if v else "false")
    if isinstance(v, (int, float)):
        return ("xs:decimal", str(int(v)) if isinstance(v, float) and v.is_integer() else str(v))
    s = str(v)
    if s and re.match(r"^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}$", s) and vt.lower() in ("date", "datetime", "time", "дата", "датавремя", "время"):
        return ("xs:dateTime", s)
    return ("xs:string", s)


def to_cc_dsl(doc: Document) -> dict:
    """Export a Document to cc-1c-skills DSL (best-effort, area-centric)."""
    fonts = {}
    for i, f in enumerate(doc.fonts):
        if f.kind != "Absolute":
            fonts[f"font{i}"] = {"ref": f.ref}
        else:
            fonts[f"font{i}"] = {"face": f.face, "size": f.height, "bold": f.bold,
                                 "italic": f.italic, "underline": f.underline, "strikeout": f.strikeout}
    styles = {}
    for i, fmt in enumerate(doc.formats):
        s = {}
        for tag, v in fmt.ordered().items():
            if tag in _LINE_TAGS:
                li = int(v)
                s[tag] = doc.lines[li].style if li < len(doc.lines) else "Solid"
            elif tag == "font":
                s[tag] = f"font{int(v)}"
            elif isinstance(v, dict):
                s[tag] = v
            else:
                s[tag] = v
        styles[f"style{i + 1}"] = s
    # group rows into areas by named Rows areas, else one unnamed area
    areas = []
    named_rows = [n for n in doc.named_items if n.area and n.area.type == "Rows"]
    covered = set()
    rows_by_idx = {r.index: r for r in doc.rows}

    def row_to_spec(r):
        cells = []
        for col, c in r.cells:
            cs: dict = {"col": col + 1}
            f = doc.format(c.f)
            if f and f.props:
                cs["style"] = f"style{c.f}"
            if c.parameter is not None:
                cs["param"] = c.parameter
            elif c.tl:
                key = "template" if (f and f.props.get("fillType") == "Template") else "text"
                cs[key] = next(iter(c.tl.values())) if len(c.tl) == 1 else c.tl
            if c.detail_parameter:
                cs["detail"] = c.detail_parameter
            m = next((m for m in doc.merges if m.r == r.index and m.c == col), None)
            if m and m.w:
                cs["span"] = m.w + 1
            cells.append(cs)
        spec: dict = {"cells": cells}
        if r.f:
            rf = doc.format(r.f)
            if rf and "height" in rf.props:
                spec["height"] = int(rf.props["height"])
        return spec

    for n in named_rows:
        a = n.area
        rs = [rows_by_idx[i] for i in range(a.begin_row, a.end_row + 1) if i in rows_by_idx]
        areas.append({"name": n.name, "rows": [row_to_spec(r) for r in rs]})
        covered.update(range(a.begin_row, a.end_row + 1))
    leftover = [r for r in doc.rows if r.index not in covered]
    if leftover:
        areas.append({"rows": [row_to_spec(r) for r in leftover]})
    out = {
        "columns": doc.column_sets[0].size if doc.column_sets else 0,
        "fonts": fonts,
        "styles": styles,
        "areas": areas,
    }
    if doc.print_settings:
        out["printSettings"] = dict(doc.print_settings)
    return out
