"""Lossless editing of MXL layouts and Word documents.

MXL edits operate directly on the model (read -> modify -> write), preserving
everything not touched (formats, drawings, palettes). Word edits use python-docx.
"""
from __future__ import annotations

from pathlib import Path
from typing import Optional, Union

from . import read_document, write_document
from .model import Merge
from . import parameters as P


# ---------------------------------------------------------------------------
# MXL editing
# ---------------------------------------------------------------------------

def edit_mxl(path: Union[str, Path], operations: list, output: Optional[str] = None) -> dict:
    """Apply lossless edit operations to an MXL/XML layout.

    Operation types:
      set_text {row,col,text}            set_template {row,col,text}
      set_tfl {row,col,tfl}              set_parameter {row,col,name,detail?}
      set_format {row,col,props:{...}}   set_row_height {row,height}
      set_cell_font {row,col,face?,size?,bold?,italic?,underline?}
      rename_parameter {old,new}
      add_area {name,rows?|rect?|columns?,columns_id?}
      remove_area {name}                 rename_area {old,new}
      add_merge {r,c,h?,w?}              set_column_width {col,width,columns_id?}
      delete_row {row,shift?}            clear_cell {row,col}
    """
    doc = read_document(path)
    applied = []
    for op in operations:
        if not isinstance(op, dict):
            raise ValueError("each edit operation must be an object")
        t = op.get("op") or op.get("type")
        if t == "set_text":
            c = doc.ensure_cell(op["row"], op["col"])
            P.set_content(doc, c, text=op["text"])
        elif t == "set_tfl":
            c = doc.ensure_cell(op["row"], op["col"])
            text = op["tfl"]
            mode = "Template" if P._TEMPLATE_RE.search(text) else "Text"
            P.set_content(doc, c, tfl=text, fill_type=mode)
        elif t == "rename_parameter":
            P.rename_parameter(doc, op["old"], op["new"])
        elif t == "set_template":
            P.set_template(doc, op["row"], op["col"], op["text"])
        elif t == "set_parameter":
            P.set_parameter(doc, op["row"], op["col"], op["name"], op.get("detail"))
        elif t == "set_format":
            c = doc.ensure_cell(op["row"], op["col"])
            c.f = doc.derive_format(c.f, **op.get("props", {}))
        elif t == "set_cell_font":
            c = doc.ensure_cell(op["row"], op["col"])
            from .model import Font
            cur = doc.format(c.f)
            fi = int(cur.props["font"]) if cur and "font" in cur.props else None
            base = doc.fonts[fi] if fi is not None and 0 <= fi < len(doc.fonts) else Font()
            nf = Font(face=op.get("face", base.face), height=op.get("size", base.height),
                      bold=op.get("bold", base.bold), italic=op.get("italic", base.italic),
                      underline=op.get("underline", base.underline), strikeout=base.strikeout)
            nfi = doc.add_font(nf)
            c.f = doc.derive_format(c.f, font=nfi)
        elif t == "set_row_height":
            r = doc.ensure_row(op["row"])
            r.f = doc.derive_format(r.f, height=int(op["height"]))
        elif t == "add_area":
            P.add_area(doc, op["name"], rows=tuple(op["rows"]) if "rows" in op else None,
                       rect=tuple(op["rect"]) if "rect" in op else None,
                       columns=tuple(op["columns"]) if "columns" in op else None)
            if op.get("columns_id"):
                doc.named(op["name"]).area.columns_id = op["columns_id"]
        elif t == "remove_area":
            if not doc.named(op["name"]):
                raise ValueError(f"unknown area {op['name']}")
            doc.named_items = [n for n in doc.named_items if n.name != op["name"]]
        elif t == "rename_area":
            ni = doc.named(op["old"])
            if not ni:
                raise ValueError(f"unknown area {op['old']}")
            if any(n is not ni and n.name.casefold() == op["new"].casefold() for n in doc.named_items):
                raise ValueError(f"duplicate area {op['new']}")
            ni.name = op["new"]
            doc.named_items.sort(key=lambda n: n.name.lower())
        elif t == "add_merge":
            doc.merges.append(Merge(r=op["r"], c=op["c"], h=op.get("h", 0), w=op.get("w", 0),
                                    columns_id=op.get("columns_id")))
        elif t == "set_column_width":
            cid = op.get("columns_id")
            cs = next((c for c in doc.column_sets if c.id == cid), None) if cid else doc.column_sets[0]
            if cs is None or op["col"] < 0:
                raise ValueError(f"invalid column or column set: {op}")
            idx = cs.columns.get(op["col"], 0)
            cs.columns[op["col"]] = doc.derive_format(idx, width=int(op["width"]))
            cs.size = max(cs.size, op["col"] + 1)
        elif t == "delete_row":
            index = op["row"]
            if op.get("shift", False):
                from .fill import delete_row
                delete_row(doc, index)
            elif doc.row(index) is not None:
                target = doc.ensure_row(index)
                doc.rows.remove(target)
        elif t == "clear_cell":
            r = doc.row(op["row"])
            if r:
                r.cells = [(c, cell) for c, cell in r.cells if c != op["col"]]
        else:
            raise ValueError(f"unknown edit op: {t}")
        applied.append(t)
    out = output or str(path)
    write_document(doc, out)
    return {"output": str(Path(out).resolve()), "applied": applied,
            "parameters": doc.parameters(include_templates=True), "areas": [n.name for n in doc.named_items]}


# ---------------------------------------------------------------------------
# Word editing
# ---------------------------------------------------------------------------

def edit_word(path: Union[str, Path], operations: list, output: Optional[str] = None) -> dict:
    """Edit a Word document (fix correctness).

    Operation types:
      replace_text {find,replace}        set_paragraph_text {index,text}
      set_cell_text {table,row,col,text} add_paragraph {text,after?}
      delete_paragraph {index}           set_run_format {para,run,bold?,italic?,underline?,size?,face?,color?}
      set_table_cols {table,cols}        delete_table_row {table,row}
    """
    import docx
    from docx.shared import Pt, RGBColor
    from docx.text.paragraph import Paragraph
    from docx.table import Table
    d = docx.Document(str(path))
    applied = []

    def paragraphs():
        return [Paragraph(c, d) for c in d.element.body if c.tag.endswith("}p")]

    def tables():
        return [Table(c, d) for c in d.element.body if c.tag.endswith("}tbl")]

    for op in operations:
        t = op.get("op") or op.get("type")
        if t == "replace_text":
            find, repl = op["find"], op["replace"]
            import re
            from .convert.word import replace_runs
            if not find:
                raise ValueError("find must not be empty")
            pattern = re.compile(re.escape(find))

            def replace_paragraph(p):
                runs = p.runs
                texts = replace_runs([r.text for r in runs], pattern, lambda m: repl)
                for run, text in zip(runs, texts):
                    if run.text != text:
                        run.text = text

            for p in paragraphs():
                replace_paragraph(p)
            for tb in tables():
                seen = set()
                for row in tb.rows:
                    for cell in row.cells:
                        if cell._tc in seen:
                            continue
                        seen.add(cell._tc)
                        for p in cell.paragraphs:
                            replace_paragraph(p)
        elif t == "set_paragraph_text":
            ps = paragraphs()
            p = ps[op["index"]]
            for run in list(p.runs):
                run.text = ""
            if p.runs:
                p.runs[0].text = op["text"]
            else:
                p.add_run(op["text"])
        elif t == "set_cell_text":
            tb = tables()[op["table"]]
            cell = tb.cell(op["row"], op["col"])
            cell.text = op["text"]
        elif t == "add_paragraph":
            p = d.add_paragraph(op["text"])
            if op.get("bold"):
                for run in p.runs:
                    run.bold = True
        elif t == "delete_paragraph":
            ps = paragraphs()
            el = ps[op["index"]]._element
            el.getparent().remove(el)
        elif t == "set_run_format":
            ps = paragraphs()
            run = ps[op["para"]].runs[op["run"]]
            if "bold" in op:
                run.bold = op["bold"]
            if "italic" in op:
                run.italic = op["italic"]
            if "underline" in op:
                run.underline = op["underline"]
            if "size" in op:
                run.font.size = Pt(op["size"])
            if "face" in op:
                run.font.name = op["face"]
            if "color" in op:
                run.font.color.rgb = RGBColor.from_string(op["color"].lstrip("#"))
        elif t == "delete_table_row":
            tb = tables()[op["table"]]
            row = tb.rows[op["row"]]
            row._element.getparent().remove(row._element)
        else:
            raise ValueError(f"unknown word edit op: {t}")
        applied.append(t)
    out = output or str(path)
    d.save(out)
    return {"output": str(Path(out).resolve()), "applied": applied}
