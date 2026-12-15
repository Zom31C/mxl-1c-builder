"""Self-contained HTML preview of an MXL layout (visual verification).

Renders the grid with fonts, borders, colors, alignment, merges and rich-text
(tfl) markup. Parameters can be substituted with sample values. No 1C needed.
"""
from __future__ import annotations

import html
import re
from pathlib import Path
from typing import Optional

from .model import Document
from .parameters import _TEMPLATE_RE, is_template, value_text

_MARKUP_RE = re.compile(r"<(/?)(b|i|u|s|font|fontsize|color|bgcolor|colorstyle)(?:\s+([^>]*))?>|</>")


def _escape_text(text: str, values: Optional[dict] = None) -> str:
    if values:
        text = _TEMPLATE_RE.sub(lambda m: value_text(values.get(m[1], m[0])), text)
    return html.escape(text).replace("\n", "<br>")


def _tfl_to_html(text: str, values: Optional[dict] = None) -> str:
    """Convert MXL tfl markup to HTML (paired b/i/u close with </>)."""
    out = []
    stack = []
    pos = 0
    for m in _MARKUP_RE.finditer(text):
        out.append(_escape_text(text[pos:m.start()], values))
        pos = m.end()
        whole = m.group(0)
        if whole == "</>":
            if stack:
                out.append(f"</{stack.pop()}>")
            continue
        closing, tag, arg = m.group(1), m.group(2), m.group(3)
        if tag in ("b", "i", "u", "s"):
            if closing:
                if stack and stack[-1] == tag:
                    out.append(f"</{stack.pop()}>")
            else:
                out.append(f"<{tag}>")
                stack.append(tag)
        elif tag == "font" and re.fullmatch(r"[\w .-]+", arg or ""):
            out.append(f'<span style="font-family:{html.escape(arg or "")}">')
            stack.append("span")
        elif tag == "fontsize" and re.fullmatch(r"\d+(?:\.\d+)?", arg or ""):
            out.append(f'<span style="font-size:{html.escape(arg or "")}pt">')
            stack.append("span")
        elif tag in ("color", "bgcolor") and _color_css(arg or ""):
            prop = "color" if tag == "color" else "background-color"
            out.append(f'<span style="{prop}:{_color_css(arg)}">')
            stack.append("span")
    out.append(_escape_text(text[pos:], values))
    while stack:
        out.append(f"</{stack.pop()}>")
    return "".join(out)


def _cell_html(doc: Document, cell, values: dict) -> str:
    if cell.parameter is not None:
        if cell.parameter in values:
            return _escape_text(value_text(values[cell.parameter]))
        return f'<span style="color:#0a7">[{html.escape(cell.parameter)}]</span>'
    lang = doc.languages.current or doc.languages.default
    substitutions = values if is_template(doc, cell) else {}
    if cell.tfl:
        text = cell.tfl.get(lang, next(iter(cell.tfl.values())))
        return _tfl_to_html(text, substitutions)
    return _escape_text(cell.text(lang), substitutions)


def _color_css(v: str) -> str:
    v = v.removeprefix("web:")
    return v if re.fullmatch(r"#[\dA-Fa-f]{6}|#[\dA-Fa-f]{3}|[A-Za-z]+", v) else ""


def save_preview(doc: Document, output, values=None, title="MXL preview") -> None:
    path = Path(output)
    if path.suffix.lower() not in (".html", ".htm"):
        raise ValueError("preview output must be an HTML file")
    path.write_text(render_html(doc, values, title), encoding="utf-8")


def render_html(doc: Document, values: Optional[dict] = None, title: str = "MXL preview") -> str:
    values = values or {}
    main = doc.column_sets[0] if doc.column_sets else None
    sets_by_id = {cs.id: cs for cs in doc.column_sets if cs.id}

    def col_width(cs, col):
        if cs and col in cs.columns:
            f = doc.format(cs.columns[col])
            if f and "width" in f.props:
                return int(f.props["width"])
        return 72

    height = doc.height or (max((r.index for r in doc.rows), default=-1) + 1)
    width = max((cs.size for cs in doc.column_sets), default=0)
    merge_at = {}
    covered = set()
    for m in doc.merges:
        if m.r < 0 or m.c < 0 or min(m.w, m.h) < 0:
            continue
        merge_at[(m.r, m.c)] = m
        for r in range(m.r, min(height, m.r + m.h + 1)):
            for c in range(m.c, min(width, m.c + m.w + 1)):
                if (r, c) != (m.r, m.c):
                    covered.add((r, c))

    rows_html = []
    rows_by_idx = {r.index: r for r in doc.rows}
    for ri in range(height):
        r = rows_by_idx.get(ri)
        cs = sets_by_id.get(r.columns_id) if r and r.columns_id else main
        ncols = cs.size if cs else (main.size if main else 1)
        rh = ""
        if r and r.f:
            rf = doc.format(r.f)
            if rf and "height" in rf.props:
                rh = f"height:{int(rf.props['height']) / 4:.0f}px;"  # 1/288" -> px approx
        cells_html = []
        cells_by_col = dict(r.cells) if r else {}
        ci = 0
        while ci < ncols:
            if (ri, ci) in covered:
                ci += 1
                continue
            cell = cells_by_col.get(ci)
            m = merge_at.get((ri, ci))
            span = min(ncols - ci, m.w + 1) if m else 1
            rowspan = min(height - ri, m.h + 1) if m else 1
            total_width = sum(col_width(cs, c) for c in range(ci, ci + span))
            style = f"width:{total_width / 8 * 7:.0f}px;"
            inner = ""
            if cell:
                f = doc.format(cell.f)
                if f:
                    p = f.props
                    if "font" in p:
                        fo = doc.fonts[int(p["font"])] if int(p["font"]) < len(doc.fonts) else None
                        if fo:
                            if re.fullmatch(r"[\w .-]+", fo.face):
                                style += f"font-family:{fo.face};"
                            style += f"font-size:{float(fo.height):g}pt;"
                            if fo.bold:
                                style += "font-weight:bold;"
                            if fo.italic:
                                style += "font-style:italic;"
                            if fo.underline:
                                style += "text-decoration:underline;"
                    if p.get("horizontalAlignment") in ("Left", "Right", "Center", "Justify"):
                        style += f"text-align:{p['horizontalAlignment'].lower()};"
                    va = {"Top": "top", "Center": "middle", "Bottom": "bottom"}.get(p.get("verticalAlignment"))
                    if va:
                        style += f"vertical-align:{va};"
                    if "backColor" in p:
                        cc = _color_css(p["backColor"])
                        if cc:
                            style += f"background:{cc};"
                    if "textColor" in p:
                        cc = _color_css(p["textColor"])
                        if cc:
                            style += f"color:{cc};"
                    for side in ("left", "top", "right", "bottom"):
                        if side + "Border" in p:
                            li = int(p[side + "Border"])
                            ln = doc.lines[li] if li < len(doc.lines) else None
                            st = ln.style if ln else "Solid"
                            if st != "None":
                                style += f"border-{side}:1px solid #000;"
                    if "border" in p:
                        li = int(p["border"])
                        ln = doc.lines[li] if li < len(doc.lines) else None
                        if ln and ln.style != "None":
                            style += "border:1px solid #000;"
                inner = _cell_html(doc, cell, values)
            attrs = f' colspan="{span}"' if span > 1 else ""
            attrs += f' rowspan="{rowspan}"' if rowspan > 1 else ""
            cells_html.append(f'<td{attrs} style="{html.escape(style)}">{inner}</td>')
            ci += span
        rows_html.append(f'<tr style="{rh}">{"".join(cells_html)}</tr>')

    return f"""<!DOCTYPE html>
<html><head><meta charset="utf-8"><title>{html.escape(title)}</title>
<style>
body{{font-family:Arial,sans-serif;margin:16px;background:#fff}}
table{{border-collapse:collapse;table-layout:fixed}}
td{{border:1px solid #ddd;padding:2px 4px;overflow:hidden;word-wrap:break-word;vertical-align:top;font-size:10pt}}
h1{{font-size:14px;color:#333}}
</style></head><body>
<h1>{html.escape(title)} — {doc.height} строк, {main.size if main else 0} колонок, областей: {len(doc.named_items)}</h1>
<table>{''.join(rows_html)}</table>
</body></html>"""
