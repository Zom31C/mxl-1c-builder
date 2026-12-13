"""Tests for mxlbuilder: codecs, builder, converters, parameters.

Real-configuration fixtures live in tests/fixtures (collected from
D:\\Projects\\1c-conf-db-extractor). XML round-trip is byte-exact on the corpus.
"""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from mxlbuilder import read_document, write_document
from mxlbuilder.xml_mxl import read_xml, write_xml
from mxlbuilder.binary_mxl import read_binary, write_binary
from mxlbuilder.builder import Builder
from mxlbuilder.convert import from_markdown, from_html, from_xlsx
from mxlbuilder import parameters as P

FIX = Path(__file__).parent / "fixtures"


# ---- XML codec ----------------------------------------------------------

@pytest.mark.requires_fixtures
@pytest.mark.parametrize("name", sorted(p.name for p in (FIX / "xml").glob("*.xml")))
def test_xml_roundtrip_byte_identical(name):
    src = (FIX / "xml" / name).read_bytes()
    assert write_xml(read_xml(src)) == src


@pytest.mark.requires_fixtures
def test_xml_payment_order_parameters():
    doc = read_xml(FIX / "xml" / "payment_order.xml")
    params = doc.parameters()
    assert "СуммаПрописью" in params
    assert "ИННПлательщика" in params
    assert len(doc.named_items) >= 2


# ---- binary codec -------------------------------------------------------

@pytest.mark.requires_fixtures
def test_binary_read_structure():
    doc = read_binary(FIX / "binary" / "sample2.mxl")
    assert doc.height == 37
    assert len(doc.merges) == 88
    assert len(doc.named_items) == 79
    assert len(doc.column_sets) == 5


@pytest.mark.requires_fixtures
def test_binary_xml_cross_consistency():
    b = read_binary(FIX / "binary" / "sample2.mxl")
    x = read_xml(FIX / "xml" / "fss4_section2_2.xml")
    assert b.height == x.height
    assert len(b.merges) == len(x.merges)
    assert len(b.named_items) == len(x.named_items)
    # cell text matches at a known cell
    bx = {(r.index, c): cell.text() for r in b.rows for c, cell in r.cells}
    xx = {(r.index, c): cell.text() for r in x.rows for c, cell in r.cells}
    common = set(bx) & set(xx)
    assert common
    mism = [k for k in common if bx[k].replace("\r\n", "\n") != xx[k].replace("\r\n", "\n")]
    assert len(mism) / len(common) < 0.02


@pytest.mark.requires_fixtures
def test_binary_write_roundtrip():
    doc = read_binary(FIX / "binary" / "sample2.mxl")
    data = write_binary(doc)
    assert data[:6] == b"MOXCEL"
    back = read_binary(data)
    assert back.height == doc.height
    assert len(back.merges) == len(doc.merges)


@pytest.mark.requires_fixtures
def test_binary_parameter_cell():
    b = read_binary(FIX / "binary" / "sample2.mxl")
    # build a parameter cell and round-trip it
    doc = read_xml(FIX / "xml" / "payment_order.xml")
    data = write_binary(doc)
    back = read_binary(data)
    assert set(back.parameters()) >= {"СуммаПрописью", "ИННПлательщика"}


# ---- builder / DSL ------------------------------------------------------

def test_builder_dsl():
    spec = {
        "columns": 3,
        "fonts": {"t": {"face": "Arial", "size": 12, "bold": True}},
        "styles": {"h": {"font": "t", "hAlign": "Center", "border": "Solid"}},
        "rows": [
            {"height": 30, "cells": [{"text": "Заголовок", "style": "h", "merge": 2}]},
            {"cells": [{"parameter": "Сумма"}]},
        ],
        "areas": {"Шапка": {"rows": [0, 0]}},
    }
    doc = Builder.from_dict(spec).build()
    assert doc.height == 2
    assert doc.parameters() == ["Сумма"]
    assert doc.named("Шапка") is not None
    assert len(doc.merges) == 1
    assert doc.merges[0].w == 2


def test_builder_save_both_formats(tmp_path):
    b = Builder(columns=2)
    b.row([b.cell("Привет"), b.cell(parameter="Мир")])
    b.area("Область", rows=(0, 0))
    b.save(tmp_path / "t.mxl")
    b.save(tmp_path / "t.xml")
    assert (tmp_path / "t.mxl").read_bytes()[:6] == b"MOXCEL"
    x = read_xml(tmp_path / "t.xml")
    assert x.parameters() == ["Мир"]


# ---- converters ---------------------------------------------------------

def test_markdown_table():
    md = "# Title\n\n| A | B |\n|---|---|\n| {X} | 1 |\n| y | 2 |\n"
    doc = from_markdown(md)
    assert "X" in doc.parameters()
    assert doc.height >= 4
    assert doc.named("Таблица") is not None


def test_html_table():
    html = "<table><tr><th>H1</th><th>H2</th></tr><tr><td>{P}</td><td>2</td></tr></table>"
    doc = from_html(html)
    assert "P" in doc.parameters()
    assert doc.height == 2


def test_xlsx(tmp_path):
    openpyxl = pytest.importorskip("openpyxl")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "Header"
    ws["A1"].font = openpyxl.styles.Font(bold=True)
    ws.merge_cells("A1:B1")
    ws["A2"] = "{Param}"
    ws.column_dimensions["A"].width = 25
    p = tmp_path / "t.xlsx"
    wb.save(p)
    doc = from_xlsx(p)
    assert "Param" in doc.parameters()
    assert len(doc.merges) == 1
    assert doc.column_sets[0].columns.get(0) is not None


# ---- parameters ---------------------------------------------------------

def test_auto_parameterize():
    b = Builder(columns=2)
    b.row([b.cell("{Целый}"), b.cell("Сумма: [Сумма] руб.")])
    doc = b.build()
    # raw text cells (not yet parameterized) -> auto
    found = P.auto_parameterize(doc)
    assert "Целый" in found
    assert "Сумма" in found


def test_set_parameter_and_area():
    b = Builder(columns=3)
    b.row([b.cell("a"), b.cell("b"), b.cell("c")])
    doc = b.build()
    P.set_parameter(doc, 0, 1, "НовыйПараметр")
    P.add_area(doc, "МояОбласть", rows=(0, 0))
    assert "НовыйПараметр" in doc.parameters()
    assert doc.named("МояОбласть") is not None
    assert doc.row(0).cell(1).parameter == "НовыйПараметр"


def test_preview_substitution():
    b = Builder(columns=2)
    b.row([b.cell(parameter="Имя"), b.cell("Привет, [Имя]!")])
    doc = b.build()
    grid = P.preview(doc, {"Имя": "Мир"})
    assert grid[0][0] == "Мир"
    assert grid[0][1] == "Привет, Мир!"


def test_template_parameters_by_area():
    spec = {
        "columns": 2,
        "rows": [{"cells": [{"parameter": "A"}]}, {"cells": [{"parameter": "B"}]}],
        "areas": {"Строка": {"rows": [0, 0]}, "Подвал": {"rows": [1, 1]}},
    }
    doc = Builder.from_dict(spec).build()
    tp = P.template_parameters(doc)
    assert tp["Строка"] == ["A"]
    assert tp["Подвал"] == ["B"]


# ---- read_document dispatch ---------------------------------------------

@pytest.mark.requires_fixtures
def test_read_document_dispatch():
    x = read_document(FIX / "xml" / "payment_order.xml")
    b = read_document(FIX / "binary" / "sample2.mxl")
    assert x.height > 0 and b.height > 0