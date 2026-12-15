"""Merge several layout variants into ONE MXL document.

Each variant gets its own column layout (columnSet / раскладка колонок) and its
rows are bound to it via columnsID; areas are prefixed per variant and bound to
the same columnSet. Variants are stacked vertically so the 1C code can output
only the relevant variant's areas (different column counts / headers).
"""
from __future__ import annotations

import uuid
from copy import deepcopy
from pathlib import Path
from typing import Optional, Union

from ..model import (
    Area, ColumnSet, Document, Format, Merge, NamedItem, Row,
)


def _merge_into(target: Document, src: Document, columns_id: Optional[str],
                row_offset: int, area_prefix: str) -> int:
    """Append src into target with palette remapping; returns rows added."""
    # font map (0-based)
    fmap: dict[int, int] = {}
    for i, f in enumerate(src.fonts):
        fmap[i] = target.add_font(f)
    # line map (0-based)
    lmap: dict[int, int] = {}
    for i, ln in enumerate(src.lines):
        lmap[i] = target.add_line(ln)

    def remap_format(fmt: Format) -> Format:
        nf = Format()
        for tag, v in fmt.props.items():
            if tag == "font":
                nf.props[tag] = str(fmap.get(int(v), 0))
            elif tag in ("leftBorder", "topBorder", "rightBorder", "bottomBorder", "border", "drawingBorder"):
                nf.props[tag] = str(lmap.get(int(v), 0))
            else:
                nf.props[tag] = v
        return nf

    # format map (1-based)
    fmtmap: dict[int, int] = {}
    for i, fmt in enumerate(src.formats):
        fmtmap[i + 1] = target.add_format(remap_format(fmt))

    def rf(idx: int) -> int:
        return fmtmap.get(idx, 0)

    # column set
    if columns_id is None and src.column_sets:
        main = src.column_sets[0]
        columns_id = str(uuid.uuid4())
        cs = ColumnSet(size=main.size, id=columns_id)
        for col, fi in main.columns.items():
            cs.columns[col] = rf(fi)
        target.column_sets.append(cs)

    # rows
    added = 0
    for r in src.rows:
        nr = Row(index=r.index + row_offset, index_to=(r.index_to + row_offset if r.index_to is not None else None),
                 f=rf(r.f), columns_id=columns_id, empty=r.empty)
        for col, cell in r.cells:
            nc = deepcopy(cell)
            nc.f = rf(cell.f)
            nr.cells.append((col, nc))
        target.rows.append(nr)
        added = max(added, r.index + 1)

    # merges
    for m in src.merges:
        target.merges.append(Merge(r=m.r + row_offset if m.r >= 0 else -1, c=m.c,
                                   h=m.h, w=m.w, columns_id=columns_id))
    for vu in src.vertical_unmerges:
        from ..model import VerticalUnmerge
        target.vertical_unmerges.append(VerticalUnmerge(r=vu.r + row_offset, c=vu.c, w=vu.w, h=vu.h))

    # areas
    for ni in src.named_items:
        name = (area_prefix + ni.name) if area_prefix else ni.name
        if ni.area is not None:
            a = ni.area
            na = Area(type=a.type,
                      begin_row=(a.begin_row + row_offset if a.begin_row >= 0 else -1),
                      end_row=(a.end_row + row_offset if a.end_row >= 0 else -1),
                      begin_column=a.begin_column, end_column=a.end_column,
                      columns_id=columns_id)
            target.named_items = [n for n in target.named_items if n.name != name]
            target.named_items.append(NamedItem(name=name, area=na))
        elif ni.drawing_id is not None:
            target.named_items.append(NamedItem(name=name, drawing_id=ni.drawing_id))
    return added


def merge_documents(docs: list[Document], names: Optional[list[str]] = None,
                    shared_header: bool = False) -> Document:
    """Stack variant documents vertically, each with its own columnSet + areas."""
    if names is None:
        names = [f"Вариант{i + 1}" for i in range(len(docs))]
    if len(names) != len(docs) or not docs:
        raise ValueError("provide exactly one name per document and at least one document")
    if len({n.casefold() for n in names}) != len(names):
        raise ValueError("variant names must be unique")
    target = Document()
    target.languages = deepcopy(docs[0].languages)
    target.template_mode = True
    # main column set = widest variant (for shared content)
    maxcols = max((d.column_sets[0].size if d.column_sets else 0) for d in docs) if docs else 0
    target.column_sets = [ColumnSet(size=maxcols)]
    offset = 0
    for doc, name in zip(docs, names):
        prefix = name + "_"
        added = _merge_into(target, doc, None, offset, prefix)
        offset += max(added, doc.height)
    target.rows.sort(key=lambda r: r.index)
    target.height = offset
    target.vg_rows = offset
    target.named_items.sort(key=lambda n: n.name.lower())
    return target


def merge_words(sources: list, names: Optional[list[str]] = None,
                parameters: bool = True, auto_areas: bool = True) -> Document:
    """Convert several Word files and merge into one MXL (variant columnSets)."""
    from .word import from_docx_rich
    docs = [from_docx_rich(s, parameters=parameters, auto_areas=auto_areas) for s in sources]
    if names is None:
        names = [Path(s).stem for s in sources]
    return merge_documents(docs, names)
