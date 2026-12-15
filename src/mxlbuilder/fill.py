"""Fill a print layout with JSON values and repeat named row sections."""
from __future__ import annotations

from copy import deepcopy
from dataclasses import dataclass
from pathlib import Path

from . import parameters as P
from .model import Document, Row


def check_output(path, output):
    dest = Path(output)
    if dest.suffix.lower() not in (".mxl", ".xml"):
        raise ValueError("fill output must be .mxl or .xml")
    if dest.resolve() == Path(path).resolve():
        raise ValueError("fill requires an output file separate from the template")


@dataclass
class _Section:
    name: str
    start: int
    end: int
    records: list[dict]

    @property
    def size(self):
        return self.end - self.start + 1

    @property
    def shift(self):
        return self.size * (len(self.records) - 1)


def _mapping(data, label):
    if not isinstance(data, dict):
        raise ValueError(f"{label} must be a JSON object")
    for key, value in data.items():
        if not isinstance(key, str) or isinstance(value, (dict, list)):
            raise ValueError(f"{label}.{key} must be a scalar")


def _sections(doc, repeat):
    if not isinstance(repeat, dict):
        raise ValueError("repeat must map Rows area names to lists of records")
    sections = []
    for name, records in repeat.items():
        items = [n for n in doc.named_items if n.name == name]
        if len(items) != 1 or not items[0].area or items[0].area.type != "Rows":
            raise ValueError(f"repeat requires a unique Rows area: {name}")
        a = items[0].area
        if not 0 <= a.begin_row <= a.end_row < doc.height:
            raise ValueError(f"area outside document: {name}")
        if not isinstance(records, list):
            raise ValueError(f"repeat.{name} must be a list")
        for i, record in enumerate(records):
            _mapping(record, f"repeat.{name}[{i}]")
        sections.append(_Section(name, a.begin_row, a.end_row, records))
    sections.sort(key=lambda s: s.start)
    for left, right in zip(sections, sections[1:]):
        if left.end >= right.start:
            raise ValueError(f"overlapping repeat areas: {left.name}, {right.name}")
    _check_shifts(doc, sections)
    return sections


def _check_shifts(doc, sections):
    if any(s.shift for s in sections):
        # Opaque anchors cannot safely be translated when the grid changes.
        if (doc.drawings or doc.embedded_tables or doc.vg or doc.vertical_unmerges
                or doc.horizontal_unmerges or doc.horizontal_page_breaks
                or any(getattr(doc, "_raw_drawings", []))
                or any(c.note or c.binary_note for r in doc.rows for _, c in r.cells)):
            raise ValueError("cannot shift rows with drawings, notes, groups, breaks or unmerges")
        for section in sections:
            if not section.shift:
                continue
            for m in doc.merges:
                if m.r < 0:
                    continue
                if m.r < section.start <= m.r + m.h or m.r <= section.end < m.r + m.h:
                    raise ValueError(f"merge ({m.r},{m.c}) crosses repeat area {section.name}")
            for a in _areas(doc):
                if a.end_row < section.start or a.begin_row > section.end:
                    continue
                if a.begin_row > section.start or a.end_row < section.end:
                    raise ValueError(f"another area partially overlaps repeat area {section.name}")


def _areas(doc):
    for item in doc.named_items:
        if item.area and item.area.type != "Columns":
            yield item.area
    for area in (doc.print_area, doc.repeat_rows):
        if area is not None and area.type != "Columns":
            yield area


def _check(doc, values, sections):
    _mapping(values, "values")
    required = {s.name: set() for s in sections}
    shared = set()
    for row in doc.rows:
        target = next((required[s.name] for s in sections if s.start <= row.index <= s.end), shared)
        for _, cell in row.cells:
            target.update(P.cell_parameters(doc, cell))
    missing = [{"parameter": k} for k in sorted(shared - values.keys())]
    used = set(shared)
    unused = []
    for s in sections:
        keys = required[s.name]
        for i, record in enumerate(s.records):
            used.update(keys - record.keys())
            for key in sorted(keys - record.keys() - values.keys()):
                missing.append({"area": s.name, "index": i, "parameter": key})
            for key in sorted(record.keys() - keys):
                unused.append({"area": s.name, "index": i, "parameter": key})
    unused.extend({"parameter": k} for k in sorted(values.keys() - used))
    return {"valid": not missing, "missing": missing, "unused": unused,
            "rows": doc.height + sum(s.shift for s in sections)}


def check_data(doc: Document, values: dict | None = None, repeat: dict | None = None) -> dict:
    """Check all records before producing output. Unused keys are advisory."""
    sections = _sections(doc, {} if repeat is None else repeat)
    return _check(doc, {} if values is None else values, sections)


def _fill_row(doc: Document, row: Row, values: dict):
    for _, cell in row.cells:
        if cell.parameter is not None:
            P.set_content(doc, cell, text=P.value_text(values[cell.parameter]))
        elif P.is_template(doc, cell):
            for src in (cell.tl, cell.tfl):
                if src:
                    for lang, text in src.items():
                        src[lang] = P._TEMPLATE_RE.sub(lambda m: P.value_text(values[m[1]]), text)
            cell.f = doc.derive_format(cell.f, fillType="Text")


def _expand(doc: Document, section: _Section, values: dict):
    """Expand bottom-up so coordinates of earlier sections remain valid."""
    start, end, size, delta = section.start, section.end, section.size, section.shift
    before, block, after = [], [], []
    for row in doc.rows:
        last = row.index_to if row.index_to is not None else row.index
        # A compressed blank range can straddle either edge of a section.
        for lo, hi, dest, offset in ((row.index, min(last, start - 1), before, 0),
                                     (max(row.index, start), min(last, end), block, 0),
                                     (max(row.index, end + 1), last, after, delta)):
            if hi < lo:
                continue
            part = deepcopy(row) if lo != row.index or hi != last else row
            part.index = lo + offset
            part.index_to = hi + offset if hi > lo else None
            dest.append(part)
    for i, record in enumerate(section.records):
        data = values | record
        for row in deepcopy(block):
            row.index += i * size
            if row.index_to is not None:
                row.index_to += i * size
            _fill_row(doc, row, data)
            before.append(row)
    doc.rows = before + after
    if not delta:
        return
    merges = []
    for m in doc.merges:
        if start <= m.r <= end:
            for i in range(len(section.records)):
                clone = deepcopy(m)
                clone.r += i * size
                merges.append(clone)
        else:
            if m.r > end:
                m.r += delta
            merges.append(m)
    doc.merges = merges
    if not section.records:
        def removed(area):
            return area and area.begin_row == start and area.end_row == end

        doc.named_items = [n for n in doc.named_items if not removed(n.area)]
        for attr in ("print_area", "repeat_rows"):
            if removed(getattr(doc, attr)):
                setattr(doc, attr, None)
    for area in _areas(doc):
        if area.begin_row > end:
            area.begin_row += delta
        if area.end_row >= end:
            area.end_row += delta
    doc.height += delta
    doc.vg_rows = doc.height


def delete_row(doc: Document, index: int) -> None:
    """Remove a grid row and shift following coordinates without filling the layout."""
    if not 0 <= index < doc.height:
        raise ValueError(f"row {index} outside document")
    section = _Section(str(index), index, index, [])
    _check_shifts(doc, [section])
    _expand(doc, section, {})


def fill_document(doc: Document, values: dict | None = None, repeat: dict | None = None) -> Document:
    """Return a static copy. Shared values are overridden by each repeat record."""
    values = {} if values is None else values
    sections = _sections(doc, {} if repeat is None else repeat)
    report = _check(doc, values, sections)
    if report["missing"]:
        raise ValueError(f"missing parameters: {report['missing']}")
    out = deepcopy(doc)
    for row in out.rows:
        if not any(s.start <= row.index <= s.end for s in sections):
            _fill_row(out, row, values)
    for s in reversed(sections):
        _expand(out, s, values)
    out.template_mode = False
    return out
