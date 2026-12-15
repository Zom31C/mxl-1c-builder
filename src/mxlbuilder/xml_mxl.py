"""Read/write the XML serialization of a 1C spreadsheet document.

This is the ``Ext/Template.xml`` file of a SpreadsheetDocument template in a
configuration dump (namespace ``http://v8.1c.ru/8.2/data/spreadsheet``).

The writer reproduces the platform's byte-level conventions:
UTF-8 BOM, CRLF line endings, tab indentation, canonical tag order,
self-closing empty elements, bare LF inside multiline cell text.
"""
from __future__ import annotations

import base64
import re
from collections import OrderedDict
from pathlib import Path
from typing import Optional, Union

from lxml import etree

from .model import (
    DOCUMENT_TAG_ORDER, FORMAT_TAG_ORDER, HEADER_SLOTS, PRINT_SETTINGS_ORDER,
    Area, Cell, ColumnSet, Document, Drawing, Font, Format, Group, HeaderFooter,
    HorizontalUnmerge, LangInfo, LanguageSettings, Line, Merge, NamedItem, Note,
    Picture, Row, VerticalUnmerge,
)

NS_D = "http://v8.1c.ru/8.2/data/spreadsheet"
NS_V8 = "http://v8.1c.ru/8.1/data/core"
NS_V8UI = "http://v8.1c.ru/8.1/data/ui"
NS_STYLE = "http://v8.1c.ru/8.1/data/ui/style"
NS_XS = "http://www.w3.org/2001/XMLSchema"
NS_XSI = "http://www.w3.org/2001/XMLSchema-instance"
NS_WEB = "http://v8.1c.ru/8.1/data/ui/colors/web"
NS_WIN = "http://v8.1c.ru/8.1/data/ui/colors/windows"
NS_SYS = "http://v8.1c.ru/8.1/data/ui/fonts/system"
NS_CFG = "http://v8.1c.ru/8.1/data/enterprise/current-config"

ROOT_NSMAP = OrderedDict([
    (None, NS_D),
    ("style", NS_STYLE),
    ("v8", NS_V8),
    ("v8ui", NS_V8UI),
    ("xs", NS_XS),
    ("xsi", NS_XSI),
])

XML_DECL = '<?xml version="1.0" encoding="UTF-8"?>'


def _d(tag: str) -> str:
    return f"{{{NS_D}}}{tag}"


def _local(el) -> str:
    return etree.QName(el).localname


def _text(el) -> str:
    return el.text or ""


def _find(el, tag: str):
    return el.find(_d(tag))


def _findall(el, tag: str):
    return el.findall(_d(tag))


def _opt_text(el, tag: str) -> Optional[str]:
    ch = _find(el, tag)
    return None if ch is None else _text(ch)


def _opt_int(el, tag: str) -> Optional[int]:
    v = _opt_text(el, tag)
    return None if v is None or v == "" else int(v)


def _ml(el) -> dict[str, str]:
    """Read a localized string element (v8:item list). Empty element -> {}."""
    out: dict[str, str] = {}
    for item in el.findall(f"{{{NS_V8}}}item"):
        lang = item.find(f"{{{NS_V8}}}lang")
        content = item.find(f"{{{NS_V8}}}content")
        out[_text(lang)] = _text(content)
    return out


def _color_read(el) -> str:
    """Resolve a color value to '#RRGGBB' | 'style:X' | 'web:X' | 'win:X'."""
    v = _text(el)
    if v.startswith("d3p1:"):
        ns = el.nsmap.get("d3p1")
        name = v[5:]
        if ns == NS_WEB:
            return f"web:{name}"
        if ns == NS_WIN:
            return f"win:{name}"
        return v
    return v


def _font_height(s: str) -> float:
    return float(s)


def _fmt_height(h: float) -> str:
    if h == int(h):
        return str(int(h))
    return str(h)


# ---------------------------------------------------------------------------
# Reader
# ---------------------------------------------------------------------------

def _protect_cr(data: bytes) -> bytes:
    """The XML parser normalizes literal CR in text content to LF, but the
    platform writes CRLF inside some <v8:content> and <control> blobs.
    Escape CR as &#13; before parsing so it survives verbatim."""
    def repl(m: re.Match) -> bytes:
        return m.group(0).replace(b"\r", b"&#13;")

    data = re.sub(rb"<v8:content>.*?</v8:content>", repl, data, flags=re.S)
    data = re.sub(rb"<control[^>]*>.*?</control>", repl, data, flags=re.S)
    return data


def read_xml(source: Union[str, Path, bytes]) -> Document:
    if isinstance(source, (str, Path)):
        data = Path(source).read_bytes()
    else:
        data = source
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    root = etree.fromstring(_protect_cr(data), parser)
    if root.getroottree().docinfo.doctype:
        raise ValueError("DTD declarations are not supported in spreadsheet XML")
    if root.tag != _d("document"):
        raise ValueError(
            f"not a spreadsheet document: root <{_local(root)}> "
            "(DataCompositionSchema / AppearanceTemplate / Help are other template types)"
        )
    doc = Document()
    doc.template_mode = False
    doc.column_sets = []
    doc.rows = []
    doc.height_present = False
    for el in root:
        tag = _local(el)
        if tag == "languageSettings":
            doc.languages = _read_languages(el)
        elif tag == "columns":
            doc.column_sets.append(_read_columns(el))
        elif tag == "rowsItem":
            doc.rows.append(_read_row(el))
        elif tag == "drawing":
            doc.drawings.append(_read_drawing(el))
        elif tag in HEADER_SLOTS:
            doc.headers[tag] = _read_header(el)
        elif tag == "templateMode":
            doc.template_mode = _text(el) == "true"
        elif tag == "defaultFormatIndex":
            doc.default_format_index = int(_text(el) or 0)
        elif tag == "height":
            doc.height = int(_text(el) or 0)
            doc.height_present = True
        elif tag == "vgLevels":
            doc.vg_levels = int(_text(el))
        elif tag == "vgRows":
            doc.vg_rows = int(_text(el))
        elif tag in ("vg", "hg"):
            (doc.vg if tag == "vg" else doc.hg).append(_read_group(el))
        elif tag == "merge":
            doc.merges.append(Merge(
                r=int(_text(_find(el, "r"))),
                c=int(_text(_find(el, "c"))),
                h=_opt_int(el, "h") or 0,
                w=_opt_int(el, "w") or 0,
                columns_id=_opt_text(el, "columnsID"),
            ))
        elif tag == "verticalUnmerge":
            doc.vertical_unmerges.append(VerticalUnmerge(
                r=int(_text(_find(el, "r"))),
                c=int(_text(_find(el, "c"))),
                w=_opt_int(el, "w") or 0,
                h=_opt_int(el, "h") or 0,
            ))
        elif tag == "horizontalUnmerge":
            doc.horizontal_unmerges.append(HorizontalUnmerge(
                r=int(_text(_find(el, "r"))),
                c=int(_text(_find(el, "c"))),
                h=_opt_int(el, "h") or 0,
                w=_opt_int(el, "w") or 0,
            ))
        elif tag == "verticalPageBreak":
            doc.vertical_page_breaks.append(int(_text(_find(el, "position"))))
        elif tag == "horizontalPageBreak":
            doc.horizontal_page_breaks.append(int(_text(_find(el, "position"))))
        elif tag == "printArea":
            doc.print_area = _read_area(el)
        elif tag == "repeatRows":
            doc.repeat_rows = _read_area(el)
        elif tag == "stepDirection":
            doc.step_direction = _text(el)
        elif tag in ("groupsBackColor", "groupsColor", "headersBackColor", "headersColor"):
            setattr(doc, _camel_to_snake(tag), _color_read(el))
        elif tag == "embeddedTable":
            doc.embedded_tables.append(_raw_element(el))
        elif tag == "namedItem":
            doc.named_items.append(_read_named(el))
        elif tag == "printSettings":
            ps: OrderedDict[str, str] = OrderedDict()
            for ch in el:
                ps[_local(ch)] = _text(ch)
            doc.print_settings = ps
        elif tag == "line":
            doc.lines.append(_read_line(el))
        elif tag == "font":
            doc.fonts.append(_read_font(el))
        elif tag == "format":
            doc.formats.append(_read_format(el))
        elif tag == "picture":
            doc.pictures.append(_read_picture(el))
        else:
            raise ValueError(f"unknown document element <{tag}>")
    if not doc.column_sets:
        doc.column_sets = [ColumnSet()]
    return doc


def _read_languages(el) -> LanguageSettings:
    ls = LanguageSettings(current=None, default="ru", languages=[])
    ls.current = _opt_text(el, "currentLanguage")
    dl = _opt_text(el, "defaultLanguage")
    ls.default = "ru" if dl is None else dl
    for li in _findall(el, "languageInfo"):
        ls.languages.append(LangInfo(
            id=_opt_text(li, "id") or "",
            code=_opt_text(li, "code") or "",
            description=_opt_text(li, "description") or "",
        ))
    return ls


def _read_columns(el) -> ColumnSet:
    cs = ColumnSet(
        size=int(_text(_find(el, "size")) or 0),
        id=_opt_text(el, "id"),
        format_index=_opt_int(el, "formatIndex"),
    )
    for item in _findall(el, "columnsItem"):
        idx = int(_text(_find(item, "index")))
        col = _find(item, "column")
        fi = int(_text(_find(col, "formatIndex")) or 0)
        cs.columns[idx] = fi
    return cs


def _read_area(el) -> Area:
    area = Area()
    area.type = _opt_text(el, "type") or "Rows"
    area.begin_row = _opt_int(el, "beginRow")
    area.end_row = _opt_int(el, "endRow")
    area.begin_column = _opt_int(el, "beginColumn")
    area.end_column = _opt_int(el, "endColumn")
    area.columns_id = _opt_text(el, "columnsID")
    for f in ("beginRow", "endRow", "beginColumn", "endColumn"):
        if getattr(area, _camel_to_snake(f)) is None:
            setattr(area, _camel_to_snake(f), -1)
    return area


def _read_row(el) -> Row:
    idx = int(_text(_find(el, "index")))
    index_to = _opt_int(el, "indexTo")
    row_el = _find(el, "row")
    row = Row(index=idx, index_to=index_to)
    if row_el is None:
        return row
    row.columns_id = _opt_text(row_el, "columnsID")
    row.f = int(_opt_text(row_el, "formatIndex") or 0)
    empty = _opt_text(row_el, "empty")
    row.empty = empty == "true"
    prev_col = -1
    for group in _findall(row_el, "c"):
        i_el = _find(group, "i")
        if i_el is not None:
            col = int(_text(i_el))
        else:
            col = prev_col + 1
        prev_col = col
        content = _find(group, "c")
        cell = _read_cell(content) if content is not None else Cell()
        row.cells.append((col, cell))
    return row


def _read_cell(el) -> Cell:
    cell = Cell()
    for ch in el:
        tag = _local(ch)
        if tag == "f":
            cell.f = int(_text(ch) or 0)
        elif tag == "parameter":
            cell.parameter = _text(ch)
        elif tag == "detailParameter":
            cell.detail_parameter = _text(ch)
        elif tag == "pictureParameter":
            cell.picture_parameter = _text(ch)
        elif tag == "tl":
            cell.tl = _ml(ch)
        elif tag == "tfl":
            cell.tfl = _ml(ch)
        elif tag == "v":
            if len(ch) or ch.get(f"{{{NS_XSI}}}nil"):
                cell.value_raw = _raw_element(ch)
            else:
                xsi_type = ch.get(f"{{{NS_XSI}}}type") or ""
                cell.value = (xsi_type, _text(ch))
        elif tag == "d":
            if len(ch) or ch.get(f"{{{NS_XSI}}}nil"):
                cell.default_raw = _raw_element(ch)
            else:
                xsi_type = ch.get(f"{{{NS_XSI}}}type") or ""
                cell.default = (xsi_type, _text(ch))
        elif tag == "r":
            cell.r = int(_text(ch))
        elif tag == "control":
            cell.control = (ch.get(f"{{{NS_XSI}}}type") or "", ch.text or "")
        elif tag == "note":
            cell.note = _read_note(ch)
        else:
            raise ValueError(f"unknown cell element <{tag}>")
    return cell


def _read_note(el) -> Note:
    n = Note()
    n.drawing_type = _opt_text(el, "drawingType") or "Comment"
    n.id = _opt_int(el, "id") or 0
    n.format_index = _opt_int(el, "formatIndex") or 0
    t = _find(el, "text")
    n.text = _ml(t) if t is not None else {}
    for f in ("beginRow", "beginRowOffset", "endRow", "endRowOffset",
              "beginColumn", "beginColumnOffset", "endColumn", "endColumnOffset"):
        setattr(n, _camel_to_snake(f), _opt_int(el, f) or 0)
    n.auto_size = (_opt_text(el, "autoSize") or "true") == "true"
    n.picture_size = _opt_text(el, "pictureSize") or "Stretch"
    return n


def _camel_to_snake(name: str) -> str:
    out = []
    for ch in name:
        if ch.isupper():
            out.append("_")
            out.append(ch.lower())
        else:
            out.append(ch)
    return "".join(out)


def _read_drawing(el) -> Drawing:
    kind = _opt_text(el, "drawingType") or "Picture"
    dr = Drawing(drawing_type=kind)
    if kind not in ("Picture", "Rectangle", "Text", "Comment"):
        dr.raw = _raw_element(el)
        return dr
    dr.id = _opt_int(el, "id") or 0
    dr.z_order = _opt_int(el, "zOrder") or 0
    for f in ("beginRow", "beginRowOffset", "endRow", "endRowOffset",
              "beginColumn", "beginColumnOffset", "endColumn", "endColumnOffset"):
        setattr(dr, _camel_to_snake(f), _opt_int(el, f) or 0)
    dr.format_index = _opt_int(el, "formatIndex") or 0
    dr.picture_size = _opt_text(el, "pictureSize") or "Stretch"
    dr.picture_index = _opt_int(el, "pictureIndex")
    az = _opt_text(el, "autoSize")
    dr.auto_size = None if az is None else az == "true"
    dr.detail_parameter = _opt_text(el, "detailParameter")
    tl = _find(el, "tl")
    if tl is not None:
        dr.text = _ml(tl)
    # keep unknown children for fidelity
    known = {"drawingType", "id", "zOrder", "beginRow", "beginRowOffset", "endRow",
             "endRowOffset", "beginColumn", "beginColumnOffset", "endColumn",
             "endColumnOffset", "formatIndex", "pictureSize", "pictureIndex",
             "autoSize", "detailParameter", "tl"}
    if any(_local(ch) not in known for ch in el):
        dr.raw = _raw_element(el)
    return dr


def _read_group(el) -> Group:
    g = Group(b=int(_text(_find(el, "b"))))
    g.e = _opt_int(el, "e")
    t = _find(el, "t")
    g.t = _ml(t) if t is not None else None
    o = _opt_text(el, "o")
    g.o = None if o is None else o == "true"
    g.g = _opt_text(el, "g")
    return g


def _read_named(el) -> NamedItem:
    xsi_type = el.get(f"{{{NS_XSI}}}type") or ""
    name = _opt_text(el, "name") or ""
    if xsi_type.endswith("NamedItemDrawing"):
        return NamedItem(name=name, drawing_id=_opt_int(el, "drawingID"))
    area_el = _find(el, "area")
    area = _read_area(area_el) if area_el is not None else Area()
    if xsi_type.endswith("NamedItemEmbeddedTable"):
        return NamedItem(name=name, area=area, embedded_table_id=_opt_int(el, "embeddedTableID"))
    return NamedItem(name=name, area=area)


def _read_line(el) -> Line:
    style_el = el.find(f"{{{NS_V8UI}}}style")
    xsi_type = style_el.get(f"{{{NS_XSI}}}type") if style_el is not None else ""
    return Line(
        width=int(el.get("width") or 0),
        gap=(el.get("gap") or "false") == "true",
        style=_text(style_el) if style_el is not None else None,
        drawing=bool(xsi_type and xsi_type.endswith("DrawingLineType")),
    )


def _read_font(el) -> Font:
    kind = el.get("kind") or "Absolute"
    f = Font(kind=kind)
    if kind == "Absolute":
        face = el.get("faceName")
        f.face = "Arial" if face is None else face
        f.height = _font_height(el.get("height") or "0")
        f.bold = (el.get("bold") or "false") == "true"
        f.italic = (el.get("italic") or "false") == "true"
        f.underline = (el.get("underline") or "false") == "true"
        f.strikeout = (el.get("strikeout") or "false") == "true"
        f.scale = int(el.get("scale") or 100)
    else:
        f.ref = el.get("ref")
        f.raw_attrs = OrderedDict(el.attrib)
        for k, v in el.attrib.items():
            if k in ("ref", "kind"):
                continue
            f.extra[k] = v
    return f


def _raw_element(el) -> str:
    """Serialize an element verbatim, dropping ns declarations that the
    document root already provides (lxml re-declares them on the subtree)."""
    raw = etree.tostring(el, encoding="unicode", with_tail=False)
    end = raw.index(">")
    head = raw[:end]
    for prefix, ns in ROOT_NSMAP.items():
        decl = f'xmlns="{ns}"' if prefix is None else f'xmlns:{prefix}="{ns}"'
        head = head.replace(" " + decl, "")
    # markup inside raw subtrees uses the file-wide CRLF; the XML parser
    # normalized it to LF on read. Restore CRLF for structural newlines only
    # (followed by indentation or a tag); text-content newlines stay bare LF.
    return re.sub(r"(?<!\r)\n(?=[\t<])", "\r\n", head + raw[end:])


def _read_format(el) -> Format:
    fmt = Format()
    for ch in el:
        tag = _local(ch)
        if tag in ("format", "mask", "editFormat"):
            fmt.props[tag] = _ml(ch)
        elif tag == "valueType":
            fmt.props[tag] = _raw_element(ch)
        elif tag in ("textColor", "backColor", "patternColor", "borderColor"):
            fmt.props[tag] = _color_read(ch)
        else:
            fmt.props[tag] = _text(ch)
    return fmt


def _read_picture(el) -> Picture:
    pic = Picture(index=int(_text(_find(el, "index")) or 0))
    inner = _find(el, "picture")
    if inner is None:
        return pic
    pic.ref = inner.get("ref")
    t = inner.get("t")
    pic.t = None if t is None else t == "true"
    pic.tx = int(inner.get("tx")) if inner.get("tx") is not None else None
    pic.ty = int(inner.get("ty")) if inner.get("ty") is not None else None
    if inner.text and inner.text.strip():
        pic.data = base64.b64decode("".join(inner.text.split()))
        pic.b64_trailing = inner.text.endswith("\n")
    return pic


def _read_header(el) -> HeaderFooter:
    hf = HeaderFooter(f=int(_opt_text(el, "f") or 0))
    tl = _find(el, "tl")
    if tl is not None:
        hf.tl = _ml(tl)
    tfl = _find(el, "tfl")
    if tfl is not None:
        hf.tfl = _ml(tfl)
    return hf


# ---------------------------------------------------------------------------
# Writer
# ---------------------------------------------------------------------------

def _esc(s: str) -> str:
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _esc_attr(s: str) -> str:
    return _esc(s).replace('"', "&quot;")


class _Writer:
    def __init__(self) -> None:
        self.lines: list[str] = []

    def line(self, depth: int, text: str) -> None:
        self.lines.append("\t" * depth + text)

    def scalar(self, depth: int, tag: str, value) -> None:
        if value is None or value == "":
            self.line(depth, f"<{tag}/>")
        else:
            self.line(depth, f"<{tag}>{_esc(str(value))}</{tag}>")

    def ml(self, depth: int, tag: str, items: Optional[dict[str, str]]) -> None:
        if items is None:
            return
        if not items:
            self.line(depth, f"<{tag}/>")
            return
        self.line(depth, f"<{tag}>")
        for lang, content in items.items():
            self.line(depth + 1, "<v8:item>")
            self.scalar(depth + 2, "v8:lang", lang)
            self.scalar(depth + 2, "v8:content", content)
            self.line(depth + 1, "</v8:item>")
        self.line(depth, f"</{tag}>")

    def color(self, depth: int, tag: str, value: str) -> None:
        if value.startswith("web:"):
            self.line(depth, f'<{tag} xmlns:d3p1="{NS_WEB}">d3p1:{_esc(value[4:])}</{tag}>')
        elif value.startswith("win:"):
            self.line(depth, f'<{tag} xmlns:d3p1="{NS_WIN}">d3p1:{_esc(value[4:])}</{tag}>')
        else:
            self.scalar(depth, tag, value)


def write_xml(doc: Document) -> bytes:
    w = _Writer()
    w.line(0, XML_DECL)
    attrs = " ".join(
        f'xmlns="{NS_D}"' if p is None else f'xmlns:{p}="{ns}"'
        for p, ns in ROOT_NSMAP.items()
    )
    w.line(0, f"<document {attrs}>")

    # languageSettings
    ls = doc.languages
    w.line(1, "<languageSettings>")
    if ls.current is not None:
        w.scalar(2, "currentLanguage", ls.current)
    w.scalar(2, "defaultLanguage", ls.default)
    for li in ls.languages:
        w.line(2, "<languageInfo>")
        w.scalar(3, "id", li.id)
        w.scalar(3, "code", li.code)
        w.scalar(3, "description", li.description)
        w.line(2, "</languageInfo>")
    w.line(1, "</languageSettings>")

    # columns
    for cs in doc.column_sets:
        w.line(1, "<columns>")
        if cs.id is not None:
            w.scalar(2, "id", cs.id)
        if cs.format_index is not None:
            w.scalar(2, "formatIndex", cs.format_index)
        w.scalar(2, "size", cs.size)
        for idx, fi in cs.columns.items():
            w.line(2, "<columnsItem>")
            w.scalar(3, "index", idx)
            w.line(3, "<column>")
            w.scalar(4, "formatIndex", fi)
            w.line(3, "</column>")
            w.line(2, "</columnsItem>")
        w.line(1, "</columns>")

    # rows
    for row in doc.rows:
        w.line(1, "<rowsItem>")
        w.scalar(2, "index", row.index)
        if row.index_to is not None:
            w.scalar(2, "indexTo", row.index_to)
        w.line(2, "<row>")
        if row.columns_id is not None:
            w.scalar(3, "columnsID", row.columns_id)
        if row.f:
            w.scalar(3, "formatIndex", row.f)
        if row.empty:
            w.scalar(3, "empty", "true")
        prev_col = -1
        for col, cell in row.cells:
            w.line(3, "<c>")
            if col != prev_col + 1:
                w.scalar(4, "i", col)
            prev_col = col
            _write_cell(w, 4, cell)
            w.line(3, "</c>")
        w.line(2, "</row>")
        w.line(1, "</rowsItem>")

    # drawings
    for dr in doc.drawings:
        _write_drawing(w, dr)

    # headers / footers
    for slot in HEADER_SLOTS:
        hf = doc.headers.get(slot)
        if hf is None:
            continue
        w.line(1, f"<{slot}>")
        w.scalar(2, "f", hf.f)
        if hf.tfl is not None:
            w.ml(2, "tfl", hf.tfl)
        else:
            w.ml(2, "tl", hf.tl)
        w.line(1, f"</{slot}>")

    if doc.template_mode:
        w.scalar(1, "templateMode", "true")
    if doc.step_direction is not None:
        w.scalar(1, "stepDirection", doc.step_direction)
    if doc.default_format_index:
        w.scalar(1, "defaultFormatIndex", doc.default_format_index)
    if doc.height_present:
        w.scalar(1, "height", doc.height)
    if doc.vg_levels is not None:
        w.scalar(1, "vgLevels", doc.vg_levels)
    if doc.vg_rows is not None:
        w.scalar(1, "vgRows", doc.vg_rows)
    for pos in doc.vertical_page_breaks:
        w.line(1, "<verticalPageBreak>")
        w.scalar(2, "position", pos)
        w.line(1, "</verticalPageBreak>")
    for pos in doc.horizontal_page_breaks:
        w.line(1, "<horizontalPageBreak>")
        w.scalar(2, "position", pos)
        w.line(1, "</horizontalPageBreak>")
    for g in doc.vg:
        _write_group(w, "vg", g)
    for g in doc.hg:
        _write_group(w, "hg", g)

    for m in doc.merges:
        w.line(1, "<merge>")
        w.scalar(2, "r", m.r)
        w.scalar(2, "c", m.c)
        if m.h:
            w.scalar(2, "h", m.h)
        if m.w:
            w.scalar(2, "w", m.w)
        if m.columns_id is not None:
            w.scalar(2, "columnsID", m.columns_id)
        w.line(1, "</merge>")

    for vu in doc.vertical_unmerges:
        w.line(1, "<verticalUnmerge>")
        w.scalar(2, "r", vu.r)
        w.scalar(2, "c", vu.c)
        if vu.h:
            w.scalar(2, "h", vu.h)
        if vu.w:
            w.scalar(2, "w", vu.w)
        w.line(1, "</verticalUnmerge>")

    for hu in doc.horizontal_unmerges:
        w.line(1, "<horizontalUnmerge>")
        w.scalar(2, "r", hu.r)
        w.scalar(2, "c", hu.c)
        if hu.h:
            w.scalar(2, "h", hu.h)
        if hu.w:
            w.scalar(2, "w", hu.w)
        w.line(1, "</horizontalUnmerge>")

    for ni in sorted(doc.named_items, key=lambda n: n.name.lower()):
        if ni.drawing_id is not None:
            w.line(1, '<namedItem xsi:type="NamedItemDrawing">')
            w.scalar(2, "name", ni.name)
            w.scalar(2, "drawingID", ni.drawing_id)
            w.line(1, "</namedItem>")
            continue
        if ni.embedded_table_id is not None:
            w.line(1, '<namedItem xsi:type="NamedItemEmbeddedTable">')
        else:
            w.line(1, '<namedItem xsi:type="NamedItemCells">')
        w.scalar(2, "name", ni.name)
        a = ni.area or Area()
        w.line(2, "<area>")
        w.scalar(3, "type", a.type)
        w.scalar(3, "beginRow", a.begin_row)
        w.scalar(3, "endRow", a.end_row)
        w.scalar(3, "beginColumn", a.begin_column)
        w.scalar(3, "endColumn", a.end_column)
        if a.columns_id is not None:
            w.scalar(3, "columnsID", a.columns_id)
        w.line(2, "</area>")
        if ni.embedded_table_id is not None:
            w.scalar(2, "embeddedTableID", ni.embedded_table_id)
        w.line(1, "</namedItem>")

    if doc.print_settings:
        w.line(1, "<printSettings>")
        ordered = OrderedDict()
        for tag in PRINT_SETTINGS_ORDER:
            if tag in doc.print_settings:
                ordered[tag] = doc.print_settings[tag]
        for tag, v in doc.print_settings.items():
            if tag not in ordered:
                ordered[tag] = v
        for tag, v in ordered.items():
            w.scalar(2, tag, v)
        w.line(1, "</printSettings>")

    if doc.print_area is not None:
        _write_area(w, "printArea", doc.print_area)
    if doc.repeat_rows is not None:
        _write_area(w, "repeatRows", doc.repeat_rows)
    for tag in ("groupsBackColor", "groupsColor", "headersBackColor", "headersColor"):
        v = getattr(doc, _camel_to_snake(tag))
        if v is not None:
            w.color(1, tag, v)

    for raw in doc.embedded_tables:
        w.line(1, raw.rstrip())

    for ln in doc.lines:
        if ln.style is None:
            w.line(1, f'<line width="{ln.width}" gap="{"true" if ln.gap else "false"}"/>')
            continue
        xsi = "v8ui:SpreadsheetDocumentDrawingLineType" if ln.drawing else "v8ui:SpreadsheetDocumentCellLineType"
        w.line(1, f'<line width="{ln.width}" gap="{"true" if ln.gap else "false"}">')
        w.line(2, f'<v8ui:style xsi:type="{xsi}">{_esc(ln.style)}</v8ui:style>')
        w.line(1, "</line>")

    for f in doc.fonts:
        if f.kind == "Absolute":
            w.line(1, (
                f'<font faceName="{_esc_attr(f.face)}" height="{_fmt_height(f.height)}"'
                f' bold="{"true" if f.bold else "false"}" italic="{"true" if f.italic else "false"}"'
                f' underline="{"true" if f.underline else "false"}" strikeout="{"true" if f.strikeout else "false"}"'
                f' kind="Absolute" scale="{f.scale}"/>'
            ))
        elif f.raw_attrs is not None:
            attrs = "".join(f' {k}="{_esc_attr(v)}"' for k, v in f.raw_attrs.items())
            ns = f' xmlns:sys="{NS_SYS}"' if f.kind == "WindowsFont" else ""
            w.line(1, f"<font{ns}{attrs}/>")
        elif f.kind == "WindowsFont":
            extra = "".join(f' {k}="{_esc_attr(v)}"' for k, v in f.extra.items())
            ref = f' ref="{_esc_attr(f.ref)}"' if f.ref is not None else ""
            w.line(1, f'<font xmlns:sys="{NS_SYS}"{ref}{extra} kind="WindowsFont"/>')
        else:
            extra = "".join(f' {k}="{_esc_attr(v)}"' for k, v in f.extra.items())
            ref = f' ref="{_esc_attr(f.ref)}"' if f.ref is not None else ""
            w.line(1, f'<font{ref}{extra} kind="{f.kind}"/>')

    for fmt in doc.formats:
        ordered = fmt.ordered()
        if not ordered:
            w.line(1, "<format/>")
            continue
        w.line(1, "<format>")
        for tag, v in ordered.items():
            if tag in ("format", "mask", "editFormat"):
                w.ml(2, tag, v)  # type: ignore[arg-type]
            elif tag == "valueType":
                raw = str(v).rstrip()
                w.line(2, raw)
            elif tag in ("textColor", "backColor", "patternColor", "borderColor"):
                w.color(2, tag, str(v))
            else:
                w.scalar(2, tag, v)
        w.line(1, "</format>")

    for pic in doc.pictures:
        w.line(1, "<picture>")
        w.scalar(2, "index", pic.index)
        attrs = ""
        if pic.t is not None:
            attrs += f' t="{"true" if pic.t else "false"}"'
        if pic.tx is not None:
            attrs += f' tx="{pic.tx}"'
        if pic.ty is not None:
            attrs += f' ty="{pic.ty}"'
        if pic.ref is not None:
            attrs += f' ref="{_esc_attr(pic.ref)}"'
        if pic.data is None:
            w.line(2, f"<picture{attrs}/>")
        else:
            b64 = base64.b64encode(pic.data).decode("ascii")
            chunks = [b64[i:i + 64] for i in range(0, len(b64), 64)]
            text = "\r\n".join(chunks)
            if pic.b64_trailing:
                text += "\r\n"
            w.line(2, f"<picture{attrs}>" + text + "</picture>")
        w.line(1, "</picture>")

    w.line(0, "</document>")
    text = "\r\n".join(w.lines)
    return b"\xef\xbb\xbf" + text.encode("utf-8")


def _write_cell(w: _Writer, depth: int, cell: Cell) -> None:
    w.line(depth, "<c>")
    d = depth + 1
    w.scalar(d, "f", cell.f)
    if cell.tfl is not None:
        w.ml(d, "tfl", cell.tfl)
    if cell.parameter is not None:
        w.scalar(d, "parameter", cell.parameter)
    if cell.tl is not None:
        w.ml(d, "tl", cell.tl)
    if cell.value_raw is not None:
        w.line(d, cell.value_raw.rstrip())
    elif cell.value is not None:
        _write_typed(w, d, "v", cell.value)
    if cell.detail_parameter is not None:
        w.scalar(d, "detailParameter", cell.detail_parameter)
    if cell.picture_parameter is not None:
        w.scalar(d, "pictureParameter", cell.picture_parameter)
    if cell.r is not None:
        w.scalar(d, "r", cell.r)
    if cell.default_raw is not None:
        w.line(d, cell.default_raw.rstrip())
    elif cell.default is not None:
        _write_typed(w, d, "d", cell.default)
    if cell.note is not None:
        _write_note(w, d, cell.note)
    if cell.control is not None:
        ctype, ctext = cell.control
        attr = f' xsi:type="{ctype}"' if ctype else ""
        w.line(d, f"<control{attr}>{ctext}</control>")
    w.line(depth, "</c>")


def _write_typed(w: _Writer, depth: int, tag: str, tv: tuple[str, str]) -> None:
    xsi_type, text = tv
    if text == "":
        w.line(depth, f'<{tag} xsi:type="{xsi_type}"/>')
    else:
        w.line(depth, f'<{tag} xsi:type="{xsi_type}">{_esc(text)}</{tag}>')


def _write_note(w: _Writer, depth: int, n: Note) -> None:
    w.line(depth, "<note>")
    d = depth + 1
    w.scalar(d, "drawingType", n.drawing_type)
    w.scalar(d, "id", n.id)
    w.scalar(d, "formatIndex", n.format_index)
    w.ml(d, "text", n.text)
    w.scalar(d, "beginRow", n.begin_row)
    w.scalar(d, "beginRowOffset", n.begin_row_offset)
    w.scalar(d, "endRow", n.end_row)
    w.scalar(d, "endRowOffset", n.end_row_offset)
    w.scalar(d, "beginColumn", n.begin_column)
    w.scalar(d, "beginColumnOffset", n.begin_column_offset)
    w.scalar(d, "endColumn", n.end_column)
    w.scalar(d, "endColumnOffset", n.end_column_offset)
    w.scalar(d, "autoSize", "true" if n.auto_size else "false")
    w.scalar(d, "pictureSize", n.picture_size)
    w.line(depth, "</note>")


def _write_drawing(w: _Writer, dr: Drawing) -> None:
    if dr.raw is not None:
        w.line(1, dr.raw.rstrip())
        return
    w.line(1, "<drawing>")
    w.scalar(2, "drawingType", dr.drawing_type)
    w.scalar(2, "id", dr.id)
    w.scalar(2, "formatIndex", dr.format_index)
    if dr.detail_parameter is not None:
        w.scalar(2, "detailParameter", dr.detail_parameter)
    w.scalar(2, "beginRow", dr.begin_row)
    w.scalar(2, "beginRowOffset", dr.begin_row_offset)
    w.scalar(2, "endRow", dr.end_row)
    w.scalar(2, "endRowOffset", dr.end_row_offset)
    w.scalar(2, "beginColumn", dr.begin_column)
    w.scalar(2, "beginColumnOffset", dr.begin_column_offset)
    w.scalar(2, "endColumn", dr.end_column)
    w.scalar(2, "endColumnOffset", dr.end_column_offset)
    if dr.auto_size is not None:
        w.scalar(2, "autoSize", "true" if dr.auto_size else "false")
    w.scalar(2, "pictureSize", dr.picture_size)
    w.scalar(2, "zOrder", dr.z_order)
    if dr.picture_index is not None:
        w.scalar(2, "pictureIndex", dr.picture_index)
    if dr.text is not None:
        w.ml(2, "tl", dr.text)
    w.line(1, "</drawing>")


def _write_area(w: _Writer, tag: str, a: Area) -> None:
    w.line(1, f"<{tag}>")
    w.scalar(2, "type", a.type)
    w.scalar(2, "beginRow", a.begin_row)
    w.scalar(2, "endRow", a.end_row)
    w.scalar(2, "beginColumn", a.begin_column)
    w.scalar(2, "endColumn", a.end_column)
    if a.columns_id is not None:
        w.scalar(2, "columnsID", a.columns_id)
    w.line(1, f"</{tag}>")


def _write_group(w: _Writer, tag: str, g: Group) -> None:
    w.line(1, f"<{tag}>")
    w.scalar(2, "b", g.b)
    if g.e is not None:
        w.scalar(2, "e", g.e)
    if g.t is not None:
        w.ml(2, "t", g.t)
    if g.o is not None:
        w.scalar(2, "o", "true" if g.o else "false")
    if g.g is not None:
        w.scalar(2, "g", g.g)
    w.line(1, f"</{tag}>")


def save_xml(doc: Document, path: Union[str, Path]) -> None:
    Path(path).write_bytes(write_xml(doc))
