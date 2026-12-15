"""Converters from office/document formats to 1C MXL layouts.

    from_xlsx(path, ...)      Excel (.xlsx) via openpyxl
    from_markdown(src, ...)   Markdown tables / headings
    from_docx(path, ...)      Word (.docx) via python-docx
    from_html(src, ...)       HTML tables via lxml

All return a Document. Parameter detection: text containing [Name] becomes a
Template cell; {Name} becomes a Parameter cell (configurable).
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Optional, Union

from ..model import Document
from ..parameters import _PARAM_RE, _TEMPLATE_RE


def detect_parameters(text: str) -> tuple[Optional[str], Optional[str]]:
    """Recognize whole parameters and convert inline braces to template syntax."""
    m = _PARAM_RE.fullmatch(text.strip())
    if m:
        return m[1], None
    normalized = _PARAM_RE.sub(lambda m: f"[{m[1]}]", text)
    return None, normalized if _TEMPLATE_RE.search(normalized) else None


def _text_cell(builder, text, parameters, **kwargs):
    if parameters:
        name, template = detect_parameters(text)
        if name:
            return builder.cell(parameter=name, **kwargs)
        text = template or text
    literal = not parameters and _TEMPLATE_RE.search(text)
    return builder.cell(text=text or None, fill_type="Text" if literal else None, **kwargs)


def _source_text(source):
    if isinstance(source, Path):
        return source.read_text(encoding="utf-8-sig")
    if "\n" not in source and "<" not in source:
        path = Path(source)
        try:
            is_file = path.is_file()
        except (OSError, ValueError):
            is_file = False  # long inline text or characters illegal in a path
        if is_file:
            return path.read_text(encoding="utf-8-sig")
    return source


def convert(source: Union[str, Path], target: Union[str, Path],
            kind: Optional[str] = None, **opts) -> Document:
    """Convert a source file to MXL (.mxl) or Template.xml (.xml)."""
    import inspect
    from .. import write_document
    src = Path(source)
    kind = kind or src.suffix.lower().lstrip(".")

    def call(fn, *args):
        # pass only the options the converter accepts (e.g. `sheet` is xlsx-only)
        sig = inspect.signature(fn)
        if any(p.kind == p.VAR_KEYWORD for p in sig.parameters.values()):
            return fn(*args, **opts)
        accepted = {k: v for k, v in opts.items() if k in sig.parameters}
        return fn(*args, **accepted)

    if kind in ("mxl", "xml"):
        # serialization conversion (.mxl <-> Template.xml)
        from .. import read_document
        doc = read_document(src)
    elif kind in ("xlsx", "xlsm", "excel"):
        doc = call(from_xlsx, src)
    elif kind in ("md", "markdown"):
        doc = call(from_markdown, src)
    elif kind in ("docx", "word"):
        from .word import from_docx_rich
        doc = call(from_docx_rich, src)
    elif kind in ("html", "htm"):
        doc = call(from_html, src)
    else:
        raise ValueError(f"unsupported source kind: {kind}")
    write_document(doc, target)
    return doc


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------

def from_xlsx(path: Union[str, Path], sheet: Optional[str] = None,
              max_row: Optional[int] = None, max_col: Optional[int] = None,
              parameters: bool = True, header_rows: int = 0,
              area_name: Optional[str] = None) -> Document:
    import openpyxl
    from openpyxl.utils import get_column_letter
    from ..builder import Builder

    wb = openpyxl.load_workbook(str(path), data_only=True)
    ws = wb[sheet] if sheet else wb.active
    nrows = max_row or ws.max_row
    ncols = max_col or ws.max_column
    b = Builder(columns=ncols)

    # column widths (Excel width ~ chars; MXL width = 1/8 char ≈ chars*8)
    for col_idx in range(1, ncols + 1):
        letter = get_column_letter(col_idx)
        dim = ws.column_dimensions.get(letter)
        w = dim.width if dim and dim.width else 9
        b.column_width(col_idx - 1, max(1, int(round(w * 8))))

    font_cache: dict = {}
    style_cache: dict = {}

    def get_font(xf):
        f = xf.font
        if f is None:
            return None, None
        key = (f.name, f.sz, f.b, f.i, f.u, f.strike,
               f.color.rgb if f.color and f.color.type == "rgb" else None)
        if key not in font_cache:
            name = f"font{len(font_cache)}"
            color = None
            if f.color and f.color.type == "rgb" and isinstance(f.color.rgb, str):
                color = "#" + f.color.rgb[-6:]
            b.font(name, face=f.name or "Arial", size=float(f.sz or 10),
                   bold=bool(f.b), italic=bool(f.i),
                   underline=bool(f.u and f.u != "none"), strikeout=bool(f.strike))
            font_cache[key] = (name, color)
        return font_cache[key]

    def get_style(xf) -> int:
        key = xf.style_id
        if key in style_cache:
            return style_cache[key]
        props: dict = {}
        fname, color = get_font(xf)
        if color:
            props["textColor"] = color
        if fname:
            props["font"] = fname
        al = xf.alignment
        if al:
            hmap = {"left": "Left", "center": "Center", "right": "Right", "justify": "Justify"}
            vmap = {"top": "Top", "center": "Center", "bottom": "Bottom"}
            if al.horizontal in hmap:
                props["hAlign"] = hmap[al.horizontal]
            if al.vertical in vmap:
                props["vAlign"] = vmap[al.vertical]
            if al.wrap_text:
                props["wrap"] = True
        fill = xf.fill
        if fill and fill.patternType == "solid":
            fg = fill.fgColor
            if fg and fg.type == "rgb" and isinstance(fg.rgb, str) and fg.rgb not in ("00000000",):
                props["backColor"] = "#" + fg.rgb[-6:]
        bd = xf.border
        if bd:
            smap = {"thin": "Solid", "medium": "Solid", "thick": "Solid", "dotted": "Dotted",
                    "dashed": "ThinDashed", "double": "Double", "hair": "Solid"}
            for side in ("left", "top", "right", "bottom"):
                s = getattr(bd, side)
                if s and s.style:
                    props[side + "Border"] = smap.get(s.style, "Solid")
        if xf.number_format and xf.number_format != "General":
            fmt = _excel_number_format(xf.number_format)
            if fmt:
                props["format"] = {"ru": fmt}
        sname = f"style{len(style_cache)}"
        idx = b.style(sname, **props)
        style_cache[key] = idx
        return idx

    # Grid coordinates already include covered cells. Attach the rectangle
    # separately so the builder does not advance by the span a second time.
    for mr in sorted(ws.merged_cells.ranges, key=lambda a: (a.min_row, a.min_col)):
        h = min(mr.max_row, nrows) - mr.min_row
        w = min(mr.max_col, ncols) - mr.min_col
        if min(h, w) >= 0 and (h or w):
            b.merge(mr.min_row - 1, mr.min_col - 1, h=h, w=w)

    for r in range(1, nrows + 1):
        cells = []
        rd = ws.row_dimensions.get(r)
        height = int(round(rd.height * 4)) if rd and rd.height else None  # pt -> 1/288" ≈ *4
        for c in range(1, ncols + 1):
            xc = ws.cell(row=r, column=c)
            val = xc.value
            text = "" if val is None else str(val)
            style = get_style(xc) if xc.has_style else None
            if text or style is not None:
                cells.append(_text_cell(b, text, parameters, style=style, col=c - 1))
        b.row(cells, height=height, index=r - 1)

    wb.close()
    if area_name:
        b.area(area_name, rows=(0, max(0, nrows - 1)))
    return b.build()


def _excel_number_format(fmt: str) -> str:
    """Best-effort Excel number format -> 1C format string."""
    # common cases
    if fmt in ("0", "#,##0"):
        return "ЧЦ=15; ЧДЦ=0; ЧГ=3"
    if fmt in ("0.00", "#,##0.00"):
        return "ЧЦ=15; ЧДЦ=2; ЧГ=3"
    if "0.00" in fmt:
        return "ЧЦ=15; ЧДЦ=2"
    if "%" in fmt:
        return "ЧЦ=15; ЧДЦ=2"
    return ""


# ---------------------------------------------------------------------------
# Markdown
# ---------------------------------------------------------------------------

def from_markdown(source: Union[str, Path], parameters: bool = True,
                  title_area: str = "Заголовок", table_area: str = "Таблица") -> Document:
    from ..builder import Builder
    text = _source_text(source)
    lines = text.splitlines()
    b = Builder(columns=0)
    b.font("title", face="Arial", size=14, bold=True)
    b.font("bold", face="Arial", size=10, bold=True)
    b.style("title", font="title", hAlign="Center")
    b.style("header", font="bold", border="Solid", hAlign="Center", wrap=True)
    b.style("cell", border="Solid", wrap=True)

    row_idx = 0
    title_rows = []
    table_rows = []
    i = 0
    maxcols = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        if not stripped:
            i += 1
            continue
        # heading
        mh = re.match(r"^(#{1,6})\s+(.*)$", stripped)
        if mh:
            level = len(mh.group(1))
            txt = _md_inline(mh.group(2))
            b.row([_text_cell(b, txt, parameters, style="title" if level <= 2 else None)],
                  height=40 if level <= 2 else 28, index=row_idx)
            title_rows.append(row_idx)
            row_idx += 1
            i += 1
            continue
        # table: current line has |, next line is separator
        if "|" in stripped and i + 1 < len(lines) and re.match(r"^\s*\|?[\s:|-]+\|?\s*$", lines[i + 1]) and "-" in lines[i + 1]:
            header = _split_md_row(stripped)
            maxcols = max(maxcols, len(header))
            hcells = [_text_cell(b, _md_inline(h), parameters, style="header") for h in header]
            b.row(hcells, height=30, index=row_idx)
            table_rows.append(row_idx)
            row_idx += 1
            i += 2
            while i < len(lines) and "|" in lines[i]:
                vals = _split_md_row(lines[i].strip())
                maxcols = max(maxcols, len(vals))
                cells = [_text_cell(b, _md_inline(v), parameters, style="cell") for v in vals]
                b.row(cells, index=row_idx)
                table_rows.append(row_idx)
                row_idx += 1
                i += 1
            continue
        # paragraph
        txt = _md_inline(stripped)
        b.row([_text_cell(b, txt, parameters)], index=row_idx)
        row_idx += 1
        i += 1

    b.doc.column_sets[0].size = maxcols or 1
    for c in range(maxcols):
        b.column_width(c, 120)
    if title_rows:
        b.area(title_area, rows=(title_rows[0], title_rows[-1]))
    if table_rows:
        b.area(table_area, rows=(table_rows[0], table_rows[-1]))
    return b.build()


def _split_md_row(line: str) -> list[str]:
    line = line.strip()
    if line.startswith("|"):
        line = line[1:]
    if line.endswith("|"):
        line = line[:-1]
    return [c.strip() for c in line.split("|")]


def _md_inline(text: str) -> str:
    text = re.sub(r"\*\*(.+?)\*\*", r"\1", text)
    text = re.sub(r"\*(.+?)\*", r"\1", text)
    text = re.sub(r"`(.+?)`", r"\1", text)
    text = re.sub(r"\[(.+?)\]\(.+?\)", r"\1", text)
    return text.strip()


# ---------------------------------------------------------------------------
# Word
# ---------------------------------------------------------------------------

def from_docx(path: Union[str, Path], parameters: bool = True) -> Document:
    import docx
    from ..builder import Builder
    d = docx.Document(str(path))
    b = Builder(columns=0)
    b.font("bold", face="Arial", size=10, bold=True)
    b.style("header", font="bold", border="Solid", hAlign="Center", wrap=True)
    b.style("cell", border="Solid", wrap=True)
    b.style("title", font="bold", hAlign="Center")
    row_idx = 0
    maxcols = 0
    for block in d.element.body:
        tag = block.tag.split("}")[-1]
        if tag == "p":
            from docx.text.paragraph import Paragraph
            p = Paragraph(block, d)
            txt = p.text.strip()
            if not txt:
                continue
            style = "title" if (p.style and p.style.name and p.style.name.startswith("Heading")) else None
            b.row([_text_cell(b, txt, parameters, style=style)], height=30 if style else None, index=row_idx)
            row_idx += 1
        elif tag == "tbl":
            from docx.table import Table
            t = Table(block, d)
            for ri, row in enumerate(t.rows):
                cells = []
                for cell in row.cells:
                    txt = cell.text.strip()
                    cells.append(_text_cell(b, txt, parameters, style="header" if ri == 0 else "cell"))
                maxcols = max(maxcols, len(cells))
                b.row(cells, index=row_idx)
                row_idx += 1
    b.doc.column_sets[0].size = maxcols or 1
    for c in range(maxcols):
        b.column_width(c, 120)
    return b.build()


# ---------------------------------------------------------------------------
# HTML
# ---------------------------------------------------------------------------

def from_html(source: Union[str, Path], parameters: bool = True) -> Document:
    from lxml import html as lhtml
    from ..builder import Builder
    raw = _source_text(source)
    root = lhtml.fromstring(raw)
    b = Builder(columns=0)
    b.font("bold", face="Arial", size=10, bold=True)
    b.style("header", font="bold", border="Solid", hAlign="Center", wrap=True)
    b.style("cell", border="Solid", wrap=True)
    b.style("title", font="bold", hAlign="Center")
    row_idx = 0
    maxcols = 0
    tables = root.xpath("//table[not(ancestor::table)]")
    if not tables:
        # no tables: paragraphs as rows
        for p in root.xpath("//p|//h1|//h2|//h3|//div"):
            txt = p.text_content().strip()
            if txt:
                b.row([_text_cell(b, txt, parameters, style="title" if p.tag in ("h1", "h2", "h3") else None)], index=row_idx)
                row_idx += 1
    for table in tables:
        occupied = {}
        rows = table.xpath("./tr|./thead/tr|./tbody/tr|./tfoot/tr")
        for i, tr in enumerate(rows):
            cells = []
            col = 0
            for td in tr.xpath("./td|./th"):
                while occupied.get(col, -1) >= i:
                    col += 1
                width = max(1, int(td.get("colspan", 1)))
                height = int(td.get("rowspan", 1)) or len(rows) - i
                height = min(max(1, height), len(rows) - i)
                cells.append(_text_cell(b, td.text_content().strip(), parameters, col=col,
                                        style="header" if td.tag == "th" else "cell"))
                if width > 1 or height > 1:
                    b.merge(row_idx, col, h=height - 1, w=width - 1)
                    if height > 1:
                        for c in range(col, col + width):
                            occupied[c] = i + height - 1
                col += width
            maxcols = max(maxcols, col)
            b.row(cells, index=row_idx)
            row_idx += 1
    b.doc.column_sets[0].size = maxcols or 1
    for c in range(maxcols):
        b.column_width(c, 120)
    return b.build()
