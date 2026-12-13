"""Rich Word (.docx) -> 1C MXL conversion preserving formatting.

Maps Word runs to MXL rich-text (tfl) markup so inline mixed formatting
(bold/italic/underline/font/size/color) is preserved in a single cell:
    <font Arial><fontsize 12><color #FF0000><b>bold</><i>italic</>
Plain paragraphs become text rows; tables become bordered grids; headings
can auto-create named areas; {Name} -> parameter, [Name] -> template.
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Optional, Union

from ..builder import Builder
from ..model import Document

_PARAM_RE = re.compile(r"^\{([A-Za-zА-Яа-яЁё_][\w.]*)\}$")
_TEMPLATE_RE = re.compile(r"\[([A-Za-zА-Яа-яЁё_][\w.]*)\]")

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

_ALIGN = {"left": "Left", "center": "Center", "right": "Right", "justify": "Justify",
          "both": "Justify", "distribute": "Justify"}


# ---------------------------------------------------------------------------
# run formatting
# ---------------------------------------------------------------------------

def _run_fmt(run) -> dict:
    f = run.font
    fmt: dict = {"text": run.text}
    if f.name:
        fmt["face"] = f.name
    if f.size is not None:
        fmt["size"] = int(round(f.size.pt))
    if f.bold:
        fmt["bold"] = True
    if f.italic:
        fmt["italic"] = True
    if f.underline:
        fmt["underline"] = True
    if f.strike:
        fmt["strike"] = True
    try:
        if f.color and f.color.type is not None and f.color.rgb is not None:
            fmt["color"] = "#" + str(f.color.rgb)
    except Exception:
        pass
    # highlight -> bgcolor
    try:
        if f.highlight_color is not None:
            from docx.enum.text import WD_COLOR_INDEX
            hl = str(f.highlight_color).split(" ")[0].lower()
            mapping = {"yellow": "#FFFF00", "green": "#00FF00", "cyan": "#00FFFF",
                       "magenta": "#FF00FF", "red": "#FF0000", "blue": "#0000FF",
                       "gray": "#C0C0C0", "darkgray": "#808080", "lightgray": "#D3D3D3"}
            if hl in mapping:
                fmt["bgcolor"] = mapping[hl]
    except Exception:
        pass
    return fmt


def _para_runs(para) -> list[dict]:
    runs = [_run_fmt(r) for r in para.runs if r.text]
    if not runs and para.text:
        runs = [{"text": para.text}]
    return runs


def runs_to_tfl(runs: list[dict]) -> str:
    """Convert formatted runs to MXL tfl rich-text markup."""
    out = []
    for r in runs:
        t = r.get("text", "")
        if not t:
            continue
        state = ""
        if r.get("face"):
            state += f"<font {r['face']}>"
        if r.get("size"):
            state += f"<fontsize {r['size']}>"
        if r.get("color"):
            state += f"<color {r['color']}>"
        if r.get("bgcolor"):
            state += f"<bgcolor {r['bgcolor']}>"
        opens, closes = "", ""
        if r.get("bold"):
            opens += "<b>"; closes = "</>" + closes
        if r.get("italic"):
            opens += "<i>"; closes = "</>" + closes
        if r.get("underline"):
            opens += "<u>"; closes = "</>" + closes
        out.append(state + opens + t + closes)
    return "".join(out)


def _has_format(runs: list[dict]) -> bool:
    return any(r.get(k) for r in runs for k in ("face", "size", "bold", "italic", "underline", "color", "bgcolor"))


_INLINE_PARAM_RE = re.compile(r"\{([A-Za-zА-Яа-яЁё_][\w.]*)\}")


def _normalize_inline_params(runs: list[dict]) -> list[dict]:
    """Convert inline {Name} (not whole-cell) to [Name] template placeholders."""
    out = []
    for r in runs:
        nr = dict(r)
        nr["text"] = _INLINE_PARAM_RE.sub(lambda m: "[" + m.group(1) + "]", r.get("text", ""))
        out.append(nr)
    return out


def _para_align(para) -> Optional[str]:
    try:
        a = para.alignment
        if a is not None:
            return _ALIGN.get(str(a).split(" ")[0].lower())
    except Exception:
        pass
    return None


# ---------------------------------------------------------------------------
# table cell formatting (borders / shading via XML)
# ---------------------------------------------------------------------------

def _cell_shading(cell) -> Optional[str]:
    tcPr = cell._tc.find(W + "tcPr")
    if tcPr is None:
        return None
    shd = tcPr.find(W + "shd")
    if shd is not None:
        fill = shd.get(W + "fill")
        if fill and fill not in ("auto", "FFFFFF"):
            return "#" + fill
    return None


def _cell_borders(cell) -> dict:
    tcPr = cell._tc.find(W + "tcPr")
    out = {}
    if tcPr is None:
        return out
    borders = tcPr.find(W + "tcBorders")
    if borders is None:
        return out
    smap = {"single": "Solid", "double": "Double", "dotted": "Dotted",
            "dashed": "ThinDashed", "dashSmallGap": "ThinDashed", "thick": "Solid",
            "wave": "Solid", "none": None, "nil": None}
    for side in ("left", "top", "right", "bottom"):
        el = borders.find(W + side)
        if el is not None:
            val = el.get(W + "val")
            st = smap.get(val, "Solid")
            if st:
                out[side + "Border"] = st
    return out


def _table_col_widths(table) -> list[int]:
    grid = table._tbl.find(W + "tblGrid")
    widths = []
    if grid is not None:
        for gc in grid.findall(W + "gridCol"):
            w = gc.get(W + "w")
            widths.append(int(w) if w else 1440)
    else:
        ncols = len(table.columns)
        widths = [1440] * ncols
    # twips -> MXL width (1/8 char): 1 char ≈ 120 twips; MXL 8 units ≈ 1 char
    return [max(4, int(round(w / 120 * 8))) for w in widths]


def _cell_span(cell) -> int:
    tcPr = cell._tc.find(W + "tcPr")
    if tcPr is not None:
        gs = tcPr.find(W + "gridSpan")
        if gs is not None:
            return int(gs.get(W + "val", 1)) - 1
    return 0


# ---------------------------------------------------------------------------
# converter
# ---------------------------------------------------------------------------

def from_docx_rich(path: Union[str, Path], parameters: bool = True,
                   auto_areas: bool = True, area_prefix: str = "",
                   default_font: str = "Arial", default_size: int = 10,
                   table_borders: bool = True) -> Document:
    import docx
    from docx.text.paragraph import Paragraph
    from docx.table import Table

    d = docx.Document(str(path))
    b = Builder(columns=0)
    b.font("default", face=default_font, size=default_size)

    style_cache: dict = {}

    def cell_style(align=None, borders=None, shading=None) -> int:
        key = (align, tuple(sorted((borders or {}).items())), shading)
        if key in style_cache:
            return style_cache[key]
        props = {}
        if align:
            props["hAlign"] = align
        if borders:
            props.update(borders)
        if shading:
            props["backColor"] = shading
        name = f"s{len(style_cache)}"
        idx = b.style(name, **props)
        style_cache[key] = idx
        return idx

    def make_cell(runs, align=None, borders=None, shading=None, merge=0):
        text = "".join(r.get("text", "") for r in runs)
        param = None
        if parameters:
            m = _PARAM_RE.match(text.strip())
            if m:
                param = m.group(1)
        style = cell_style(align, borders, shading)
        if param is not None:
            return b.cell(parameter=param, style=style, merge=merge)
        if parameters:
            runs = _normalize_inline_params(runs)
            text = "".join(r.get("text", "") for r in runs)
        if _has_format(runs):
            tfl = runs_to_tfl(runs)
            ft = "Template" if (parameters and _TEMPLATE_RE.search(tfl)) else None
            return b.cell(tfl=tfl, style=style, merge=merge, fill_type=ft)
        ft = "Template" if (parameters and _TEMPLATE_RE.search(text)) else None
        return b.cell(text=text, style=style, merge=merge, fill_type=ft)

    row_idx = 0
    maxcols = 1
    section_rows: list[tuple[str, int]] = []  # (heading, start_row)
    cur_heading = None
    cur_start = 0

    def close_section(end_row):
        nonlocal cur_heading, cur_start
        if auto_areas and cur_heading is not None and end_row >= cur_start:
            name = (area_prefix + cur_heading).strip()
            name = re.sub(r"\s+", "_", name)[:60]
            b.area(name, rows=(cur_start, end_row))
            section_rows.append((name, cur_start))

    body = d.element.body
    for child in body:
        tag = child.tag.split("}")[-1]
        if tag == "p":
            para = Paragraph(child, d)
            text = para.text.strip()
            is_heading = bool(para.style and para.style.name and para.style.name.startswith("Heading"))
            if is_heading and text:
                close_section(row_idx - 1)
                cur_heading = text
                cur_start = row_idx
            if not text:
                row_idx += 1  # keep blank line as empty row
                continue
            runs = _para_runs(para)
            align = _para_align(para)
            if is_heading:
                b.font("h", face=default_font, size=default_size + 2, bold=True)
                st = b.style("heading", font="h", hAlign=align or "Left")
                cell = b.cell(text=text, style=st)
            else:
                cell = make_cell(runs, align=align)
            b.row([cell], index=row_idx)
            row_idx += 1
        elif tag == "tbl":
            table = Table(child, d)
            widths = _table_col_widths(table)
            ncols = len(widths)
            maxcols = max(maxcols, ncols)
            # ensure main column set wide enough
            b.doc.column_sets[0].size = max(b.doc.column_sets[0].size, ncols)
            for ri, row in enumerate(table.rows):
                cells = []
                seen = set()
                for cell in row.cells:
                    if cell._tc in seen:
                        continue
                    seen.add(cell._tc)
                    runs = []
                    for p in cell.paragraphs:
                        runs.extend(_para_runs(p))
                    if not runs:
                        runs = [{"text": ""}]
                    align = _para_align(cell.paragraphs[0]) if cell.paragraphs else None
                    borders = _cell_borders(cell)
                    if table_borders and not borders:
                        borders = {"leftBorder": "Solid", "topBorder": "Solid",
                                   "rightBorder": "Solid", "bottomBorder": "Solid"}
                    shading = _cell_shading(cell)
                    if ri == 0 and not shading:
                        shading = None
                    span = _cell_span(cell)
                    cells.append(make_cell(runs, align=align, borders=borders,
                                           shading=shading, merge=span))
                b.row(cells, index=row_idx)
                row_idx += 1

    close_section(row_idx - 1)
    b.doc.column_sets[0].size = maxcols
    # default column widths if none set
    cs = b.doc.column_sets[0]
    for c in range(maxcols):
        if c not in cs.columns:
            b.column_width(c, 120)
    return b.build()


def word_structure(path: Union[str, Path]) -> dict:
    """Inspect a Word document: paragraphs (with runs/formatting) and tables."""
    import docx
    from docx.text.paragraph import Paragraph
    from docx.table import Table
    d = docx.Document(str(path))
    blocks = []
    for child in d.element.body:
        tag = child.tag.split("}")[-1]
        if tag == "p":
            p = Paragraph(child, d)
            blocks.append({
                "type": "paragraph",
                "style": p.style.name if p.style else None,
                "text": p.text,
                "alignment": _para_align(p),
                "runs": [_run_fmt(r) for r in p.runs if r.text],
            })
        elif tag == "tbl":
            t = Table(child, d)
            rows = []
            for row in t.rows:
                seen = set()
                cells = []
                for cell in row.cells:
                    if cell._tc in seen:
                        continue
                    seen.add(cell._tc)
                    cells.append({"text": cell.text, "span": _cell_span(cell) + 1,
                                  "shading": _cell_shading(cell)})
                rows.append(cells)
            blocks.append({"type": "table", "rows": rows,
                           "col_widths_twips": [int(gc.get(W + "w", 1440)) for gc in t._tbl.find(W + "tblGrid").findall(W + "gridCol")] if t._tbl.find(W + "tblGrid") is not None else []})
    return {"blocks": blocks}