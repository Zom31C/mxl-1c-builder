"""Verification tests: built layouts must survive the binary round-trip exactly.

The platform MXL->XLSX converter test (verify) requires installed 1C + COM and is
exercised by scripts/verify_all.py; here we assert the codec-level fidelity that
does not depend on the platform being present.
"""
from __future__ import annotations

import pytest

from mxlbuilder.builder import Builder
from mxlbuilder.dsl_cc import from_cc_dsl
from mxlbuilder.convert import from_markdown, from_html
from mxlbuilder.verify_xlsx import verify_roundtrip


def test_builder_roundtrip():
    b = Builder(columns=4)
    b.font("t", face="Arial", size=14, bold=True)
    b.style("h", font="t", hAlign="Center", border="Solid")
    b.column_width(0, 40); b.column_width(1, 160)
    b.row([b.cell("Накладная", style="h", merge=3)], height=40)
    b.row([b.cell(parameter="Товар", style="h"), b.cell(parameter="Сумма", style="h")])
    b.area("Шапка", rows=(0, 0)); b.area("Строка", rows=(1, 1))
    rep = verify_roundtrip(b.build())
    assert rep["ok"], rep["issues"]


def test_cc_dsl_roundtrip():
    doc = from_cc_dsl({"columns": 5, "fonts": {"h": {"face": "Arial", "size": 12, "bold": True}},
        "styles": {"h": {"font": "h", "border": "Solid", "hAlign": "Center"}},
        "areas": [{"name": "Заголовок", "rows": [{"cells": [{"col": 1, "span": 5, "style": "h", "param": "Текст"}]}]},
                  {"name": "Строка", "rows": [{"rowStyle": "h", "cells": [{"col": 1, "param": "А"}, {"col": 2, "param": "Б"}]}]}]})
    rep = verify_roundtrip(doc)
    assert rep["ok"], rep["issues"]


def test_markdown_roundtrip():
    rep = verify_roundtrip(from_markdown("# Отчёт\n\n| A | B |\n|---|---|\n| {X} | 1 |\n"))
    assert rep["ok"], rep["issues"]


def test_html_roundtrip():
    rep = verify_roundtrip(from_html("<table><tr><th>H</th></tr><tr><td>{P}</td></tr></table>"))
    assert rep["ok"], rep["issues"]


def test_word_roundtrip():
    docx = pytest.importorskip("docx")
    from mxlbuilder.convert.word import from_docx_rich
    import tempfile, os
    d = docx.Document()
    d.add_heading("Акт", 1)
    p = d.add_paragraph(); p.add_run("Исполнитель: ").bold = True; p.add_run("{Исполнитель}")
    t = d.add_table(rows=2, cols=3); t.style = "Table Grid"
    for c, h in enumerate(["№", "Работа", "Сумма"]):
        t.cell(0, c).text = h
    t.cell(1, 1).text = "{Работа}"
    fd, path = tempfile.mkstemp(suffix=".docx"); os.close(fd)
    try:
        d.save(path)
        rep = verify_roundtrip(from_docx_rich(path))
        assert rep["ok"], rep["issues"]
    finally:
        os.unlink(path)


def test_write_binary_does_not_mutate():
    b = Builder(columns=2)
    b.row([b.cell("x", style=None), b.cell(parameter="P")])
    doc = b.build()
    before = [(r.index, c, cell.f) for r in doc.rows for c, cell in r.cells]
    from mxlbuilder.binary_mxl import write_binary
    write_binary(doc)
    after = [(r.index, c, cell.f) for r in doc.rows for c, cell in r.cells]
    assert before == after