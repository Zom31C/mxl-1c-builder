"""MCP stdio server exposing mxlbuilder to an LLM.

Run:  python -m mxlbuilder.server   (stdio transport)

Tools let an LLM build 1C MXL print-form layouts from Excel/Markdown/Word/HTML,
inspect existing layouts, add parameters and named areas, and convert between
the binary .mxl and the configuration-dump Template.xml serializations.
"""
from __future__ import annotations

import json
from pathlib import Path
from typing import Optional

try:  # mcp 2.x
    from mcp.server.mcpserver import MCPServer as FastMCP
except ImportError:  # mcp 1.x
    from mcp.server.fastmcp import FastMCP

from . import read_document, write_document
from .builder import Builder, document_to_dict
from .convert import from_xlsx, from_markdown, from_docx, from_html
from . import parameters as P

mcp = FastMCP("mxlbuilder")


def _save(doc, output: str) -> dict:
    write_document(doc, output)
    return {
        "output": str(Path(output).resolve()),
        "format": "mxl" if Path(output).suffix.lower() == ".mxl" else "xml",
        "rows": doc.height,
        "columns": doc.column_sets[0].size if doc.column_sets else 0,
        "parameters": doc.parameters(),
        "areas": [n.name for n in doc.named_items],
    }


@mcp.tool()
def mxl_from_excel(source: str, output: str, sheet: Optional[str] = None,
                   parameters: bool = True, area_name: Optional[str] = None) -> dict:
    """Convert an Excel .xlsx file to a 1C MXL layout (.mxl or Template.xml).
    Maps fonts, borders, fills, alignment, merges, column widths and row heights.
    Cells written as {Name} become parameters; [Name] becomes a template placeholder."""
    doc = from_xlsx(source, sheet=sheet, parameters=parameters, area_name=area_name)
    return _save(doc, output)


@mcp.tool()
def mxl_from_markdown(source: str, output: str, parameters: bool = True) -> dict:
    """Convert Markdown (file path or raw text) to a 1C MXL layout.
    Tables become bordered grids, headings become title rows. {Name} -> parameter."""
    doc = from_markdown(source, parameters=parameters)
    return _save(doc, output)


@mcp.tool()
def mxl_from_docx(source: str, output: str, parameters: bool = True) -> dict:
    """Convert a Word .docx file to a 1C MXL layout (tables and paragraphs)."""
    doc = from_docx(source, parameters=parameters)
    return _save(doc, output)


@mcp.tool()
def mxl_from_word(source: str, output: str, parameters: bool = True,
                  auto_areas: bool = True, area_prefix: str = "",
                  default_font: str = "Arial", default_size: int = 10) -> dict:
    """Convert Word .docx to MXL PRESERVING FORMATTING via rich-text (tfl):
    bold/italic/underline/font/size/color inline in one cell, plain-text paragraphs,
    table borders/shading/alignment/merges/column widths. {Name} -> parameter,
    inline {Name}/[Name] -> template. Headings auto-create named areas (auto_areas)."""
    from .convert.word import from_docx_rich
    doc = from_docx_rich(source, parameters=parameters, auto_areas=auto_areas,
                         area_prefix=area_prefix, default_font=default_font, default_size=default_size)
    return _save(doc, output)


@mcp.tool()
def mxl_merge_words(sources: list, output: str, names: Optional[list] = None,
                    parameters: bool = True, auto_areas: bool = True) -> dict:
    """Merge SEVERAL Word variants into ONE MXL layout. Each variant gets its own
    column layout (columnSet) for its column count (e.g. 4/5/6) and its own prefixed
    areas (different headers); variants are stacked so 1C outputs only the chosen one.
    sources: list of .docx paths; names: variant labels (default = file stems)."""
    from .convert.merge import merge_words
    doc = merge_words(sources, names=names, parameters=parameters, auto_areas=auto_areas)
    return _save(doc, output)


@mcp.tool()
def mxl_edit(path: str, operations: list, output: Optional[str] = None) -> dict:
    """Lossless edit of an MXL/XML layout (preserves untouched formats/drawings).
    operations: list of {op:...}. Ops: set_text/set_tfl/set_template/set_parameter
    {row,col,...}; set_format {row,col,props}; set_cell_font {row,col,face,size,bold,...};
    set_row_height {row,height}; add_area {name,rows|rect|columns,columns_id?};
    remove_area {name}; rename_area {old,new}; add_merge {r,c,h,w};
    set_column_width {col,width,columns_id?}; delete_row {row}; clear_cell {row,col}."""
    from .edit import edit_mxl
    return edit_mxl(path, operations, output)


@mcp.tool()
def word_inspect(path: str) -> dict:
    """Inspect a Word document structure: paragraphs (style/text/alignment/runs with
    formatting) and tables (cells/span/shading/widths). Use before fixing/building."""
    from .convert.word import word_structure
    return word_structure(path)


@mcp.tool()
def word_edit(path: str, operations: list, output: Optional[str] = None) -> dict:
    """Fix/edit a Word document. Ops: replace_text {find,replace};
    set_paragraph_text {index,text}; set_cell_text {table,row,col,text};
    add_paragraph {text,bold?}; delete_paragraph {index};
    set_run_format {para,run,bold?,italic?,underline?,size?,face?,color?};
    delete_table_row {table,row}."""
    from .edit import edit_word
    return edit_word(path, operations, output)


@mcp.tool()
def mxl_from_html(source: str, output: str, parameters: bool = True) -> dict:
    """Convert HTML (file path or raw markup) to a 1C MXL layout (tables)."""
    doc = from_html(source, parameters=parameters)
    return _save(doc, output)


@mcp.tool()
def mxl_build(spec: dict, output: str) -> dict:
    """Build a 1C MXL layout from a JSON DSL specification.
    spec keys: columns, defaultFont, fonts{name:{face,size,bold,...}},
    styles{name:{font,hAlign,vAlign,border,wrap,backColor,fillType,...}},
    columnWidths{"0":80,"1-3":40}, rows[{height,cells:[{text|parameter,style,merge}]}],
    merges[{r,c,h,w}], areas{name:{rows:[a,b]|rect:[r0,r1,c0,c1]}}, print{orientation,paper,...}."""
    b = Builder.from_dict(spec)
    return _save(b.build(), output)


@mcp.tool()
def mxl_inspect(path: str) -> dict:
    """Inspect a .mxl or Template.xml: dimensions, named areas, parameters,
    per-area parameter usage, and a summary of formats/fonts."""
    doc = read_document(path)
    return {
        "path": str(Path(path).resolve()),
        "height": doc.height,
        "columns": doc.column_sets[0].size if doc.column_sets else 0,
        "column_sets": len(doc.column_sets),
        "rows_with_data": len(doc.rows),
        "formats": len(doc.formats),
        "fonts": [{"face": f.face, "size": f.height, "bold": f.bold} for f in doc.fonts],
        "areas": [
            {"name": n.name, "type": n.area.type if n.area else "Drawing",
             "rows": [n.area.begin_row, n.area.end_row] if n.area else None,
             "cols": [n.area.begin_column, n.area.end_column] if n.area else None}
            for n in doc.named_items
        ],
        "parameters": doc.parameters(),
        "area_parameters": P.template_parameters(doc),
        "parameter_map": _parameter_map(doc),
        "merges": len(doc.merges),
        "drawings": len(doc.drawings),
    }


def _parameter_map(doc) -> list:
    """parameter -> source cells (row,col) and the area it belongs to (wiring map for 1C)."""
    def area_of(row, col):
        for ni in doc.named_items:
            a = ni.area
            if a is None:
                continue
            rok = a.begin_row < 0 or (a.begin_row <= row <= a.end_row)
            cok = a.begin_column < 0 or (a.begin_column <= col <= a.end_column)
            if a.type == "Rows" and rok:
                return ni.name
            if a.type == "Columns" and cok:
                return ni.name
            if a.type == "Rectangle" and rok and cok:
                return ni.name
        return None
    out = {}
    for r in doc.rows:
        for col, c in r.cells:
            names = []
            if c.parameter:
                names.append(c.parameter)
            import re as _re
            for m in _re.finditer(r"\[([A-Za-zА-Яа-яЁё_][\w.]*)\]", c.text()):
                names.append(m.group(1))
            for nm in names:
                out.setdefault(nm, []).append({"row": r.index, "col": col, "area": area_of(r.index, col)})
    return [{"parameter": k, "cells": v} for k, v in out.items()]


@mcp.tool()
def mxl_to_json(path: str) -> dict:
    """Decompile a .mxl or Template.xml into the JSON DSL for editing."""
    return document_to_dict(read_document(path))


@mcp.tool()
def mxl_from_json(spec: dict, output: str) -> dict:
    """Compile a JSON DSL specification (as produced by mxl_to_json) to .mxl/.xml."""
    b = Builder.from_dict(spec)
    return _save(b.build(), output)


@mcp.tool()
def mxl_from_cc_dsl(spec: dict, output: str) -> dict:
    """Import a cc-1c-skills MXL DSL (/mxl-compile format: 1-based, area-centric,
    areas[].rows[].cells[], param/span/rowspan/detail/template, columnSets, page+Nx,
    valueType) and build .mxl/.xml. Reuses layouts from the cc-1c-skills ecosystem."""
    from .dsl_cc import from_cc_dsl
    return _save(from_cc_dsl(spec), output)


@mcp.tool()
def mxl_to_cc_dsl(path: str) -> dict:
    """Export a .mxl/.xml layout to the cc-1c-skills MXL DSL (/mxl-compile format)."""
    from .dsl_cc import to_cc_dsl
    return to_cc_dsl(read_document(path))


@mcp.tool()
def mxl_preview_html(path: str, output: str, values: Optional[dict] = None) -> dict:
    """Render a visual HTML preview of the layout (fonts/borders/colors/merges/rich-text),
    optionally substituting parameter values. Open the .html to verify what you built."""
    from .preview import render_html
    doc = read_document(path)
    html_text = render_html(doc, values or {}, title=Path(path).stem)
    Path(output).write_text(html_text, encoding="utf-8")
    return {"output": str(Path(output).resolve()), "rows": doc.height,
            "parameters": doc.parameters()}


@mcp.tool()
def mxl_add_parameters(path: str, output: Optional[str] = None,
                       parameters: Optional[list] = None,
                       areas: Optional[dict] = None,
                       auto: bool = False) -> dict:
    """Add parameters and named areas to an existing layout.
    parameters: [{name,row,col,detail?}] sets Parameter cells.
    areas: {name:{rows:[a,b]|rect:[r0,r1,c0,c1]|columns:[a,b]}}.
    auto=True converts {Name}/[Name] text cells into parameters/templates."""
    doc = read_document(path)
    added = []
    for p in parameters or []:
        P.set_parameter(doc, int(p["row"]), int(p["col"]), p["name"], p.get("detail"))
        added.append(p["name"])
    for name, a in (areas or {}).items():
        if "rows" in a:
            P.add_area(doc, name, rows=tuple(a["rows"]))
        elif "rect" in a:
            P.add_area(doc, name, rect=tuple(a["rect"]))
        elif "columns" in a:
            P.add_area(doc, name, columns=tuple(a["columns"]))
    if auto:
        added.extend(P.auto_parameterize(doc))
    out = output or path
    write_document(doc, out)
    return {"output": str(Path(out).resolve()), "parameters_added": added,
            "parameters": doc.parameters(), "areas": [n.name for n in doc.named_items]}


@mcp.tool()
def mxl_convert(path: str, output: str) -> dict:
    """Convert between binary .mxl and configuration-dump Template.xml (by output extension)."""
    doc = read_document(path)
    return _save(doc, output)


@mcp.tool()
def mxl_preview(path: str, values: Optional[dict] = None, max_rows: int = 60) -> dict:
    """Render a plain-text preview grid of the layout with parameters substituted."""
    doc = read_document(path)
    grid = P.preview(doc, values or {})
    return {"grid": grid[:max_rows], "total_rows": len(grid),
            "parameters": doc.parameters()}


@mcp.tool()
def mxl_verify_roundtrip(path: str) -> dict:
    """Verify a layout's binary codec fidelity: write .mxl -> read back -> compare
    text, parameters, resolved formats (fonts/borders/colors), merges, column widths.
    No 1C needed. ok=true means the layout survives the binary round-trip exactly."""
    from .verify_xlsx import verify_roundtrip
    return verify_roundtrip(read_document(path))


@mcp.tool()
def mxl_verify_platform(path: str, xlsx_output: Optional[str] = None) -> dict:
    """Verify a layout with the 1C PLATFORM's own MXL->XLSX converter (requires installed
    1C + COM): Прочитать -> Записать(XLSX) -> openpyxl -> compare text/parameters/merges.
    Proves the platform accepts and correctly renders the layout. Note: the platform XLSX
    export itself transforms fractional fonts and multi-columnSet grids (export artifacts)."""
    from .verify_xlsx import verify
    doc = read_document(path)
    return verify(path, doc, xlsx_path=xlsx_output)


@mcp.tool()
def mxl_validate(path: str) -> dict:
    """Validate a layout: palette references, columnSet refs, area bounds, merge consistency."""
    doc = read_document(path)
    errors = []
    warnings = []
    nf = len(doc.formats)
    nfont = len(doc.fonts)
    nline = len(doc.lines)
    set_ids = {cs.id for cs in doc.column_sets if cs.id}
    for r in doc.rows:
        if r.f > nf:
            errors.append(f"row {r.index}: format {r.f} > palette {nf}")
        if r.columns_id and r.columns_id not in set_ids:
            errors.append(f"row {r.index}: unknown columnSet {r.columns_id}")
        for col, c in r.cells:
            if c.f > nf:
                errors.append(f"cell ({r.index},{col}): format {c.f} > palette {nf}")
            f = doc.format(c.f)
            if f:
                if "font" in f.props and int(f.props["font"]) >= nfont:
                    errors.append(f"cell ({r.index},{col}): font ref {f.props['font']} >= {nfont}")
                for side in ("leftBorder", "topBorder", "rightBorder", "bottomBorder", "border"):
                    if side in f.props and int(f.props[side]) >= nline:
                        errors.append(f"cell ({r.index},{col}): {side} ref {f.props[side]} >= {nline}")
    for ni in doc.named_items:
        a = ni.area
        if a is None:
            continue
        if a.columns_id and a.columns_id not in set_ids:
            errors.append(f"area {ni.name}: unknown columnSet {a.columns_id}")
        if a.type in ("Rows", "Rectangle") and a.begin_row >= 0 and a.end_row >= 0 and a.begin_row > a.end_row:
            warnings.append(f"area {ni.name}: beginRow {a.begin_row} > endRow {a.end_row}")
        if a.type in ("Columns", "Rectangle") and a.begin_column >= 0 and a.end_column >= 0 and a.begin_column > a.end_column:
            warnings.append(f"area {ni.name}: beginColumn {a.begin_column} > endColumn {a.end_column}")
        if a.end_row >= doc.height and a.end_row >= 0:
            warnings.append(f"area {ni.name}: endRow {a.end_row} >= height {doc.height}")
    for m in doc.merges:
        if m.r < 0 or m.c < 0:
            errors.append(f"merge negative coords r={m.r} c={m.c}")
        if m.columns_id and m.columns_id not in set_ids:
            errors.append(f"merge ({m.r},{m.c}): unknown columnSet {m.columns_id}")
    # duplicate area names
    names = [n.name for n in doc.named_items]
    for nm in set(names):
        if names.count(nm) > 1:
            errors.append(f"duplicate area name {nm}")
    return {"valid": not errors, "errors": errors, "warnings": warnings,
            "height": doc.height, "formats": nf, "fonts": nfont, "lines": nline,
            "column_sets": len(doc.column_sets), "areas": len(doc.named_items)}


def main() -> None:
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()