"""Tests for cc-1c-skills DSL compatibility, page/Nx widths, HTML preview, validation."""
from __future__ import annotations

import pytest

from mxlbuilder.dsl_cc import from_cc_dsl, to_cc_dsl, compute_widths, parse_range, layout_id
from mxlbuilder.preview import render_html, _tfl_to_html
from mxlbuilder.builder import Builder
from mxlbuilder import write_document, read_document


CC_SPEC = {
    "columns": 10, "defaultWidth": 30,
    "columnWidths": {"1": 15, "2-8": 40, "9-10": 50},
    "fonts": {"header": {"face": "Arial", "size": 14, "bold": True}},
    "styles": {"header": {"font": "header", "horizontalAlignment": "Center"},
               "bordered": {"border": "Solid"}},
    "areas": [
        {"name": "Заголовок", "rows": [{"height": 20, "cells": [
            {"col": 1, "span": 10, "style": "header", "param": "ТекстЗаголовка"}]}]},
        {"name": "Строка", "rows": [{"rowStyle": "bordered", "cells": [
            {"col": 1, "param": "НомерСтроки"},
            {"col": 2, "span": 6, "param": "Товар", "detail": "Номенклатура"},
            {"col": 9, "param": "Количество"}]}]},
    ],
}


def test_parse_range():
    assert parse_range("1") == [1]
    assert parse_range("3-5") == [3, 4, 5]
    assert parse_range("5,7,9") == [5, 7, 9]


def test_cc_dsl_import():
    doc = from_cc_dsl(CC_SPEC)
    assert doc.height == 2
    assert doc.column_sets[0].size == 10
    assert "ТекстЗаголовка" in doc.parameters()
    assert "Товар" in doc.parameters()
    assert doc.named("Заголовок") is not None
    assert doc.named("Строка") is not None
    # span 10 -> merge w=9
    assert any(m.r == 0 and m.c == 0 and m.w == 9 for m in doc.merges)
    # detail parameter
    c = doc.row(1).cell(1)
    assert c.detail_parameter == "Номенклатура"


def test_cc_dsl_short_positional():
    spec = {"columns": 3, "areas": [{"rows": [
        ["Вид", "Остаток", ">"],
        ["{Вид}", "{Нач}", "{Кон}"],
    ]}]}
    doc = from_cc_dsl(spec)
    assert "Вид" in doc.parameters()
    assert any(m.r == 0 and m.c == 1 and m.w == 1 for m in doc.merges)


def test_cc_dsl_value_type():
    spec = {"columns": 2, "areas": [{"rows": [{"cells": [
        {"col": 1, "valueType": "Number(15,3)", "value": 12.5},
        {"col": 2, "valueType": "String(10)"},
    ]}]}]}
    doc = from_cc_dsl(spec)
    c = doc.row(0).cell(0)
    f = doc.format(c.f)
    assert f.props.get("containsValue") == "true"
    assert "xs:decimal" in f.props.get("valueType", "")
    assert c.value == ("xs:decimal", "12.5")


def test_page_nx_widths():
    w, dw = compute_widths(10, {"1": "1x", "2-8": "3x", "9-10": "2x"}, page="A4-landscape")
    assert sum(w.values()) == 780
    w2, dw2 = compute_widths(4, {"0": "1x", "1": "3x", "2": "2x", "3": "2x"}, page="A4-portrait", base=0)
    assert abs(sum(w2.values()) - 540) <= 4


def test_column_sets_dsl():
    spec = {"columns": 6, "columnSets": {"t": {"columns": 6, "columnWidths": {"1": 20, "2-6": 60}}},
            "areas": [{"name": "Таблица", "columnSet": "t", "rows": [["a", "b"]]}]}
    doc = from_cc_dsl(spec)
    assert len(doc.column_sets) == 2
    assert doc.named("Таблица").area.columns_id is not None


def test_cc_dsl_roundtrip(tmp_path):
    doc = from_cc_dsl(CC_SPEC)
    write_document(doc, tmp_path / "cc.xml")
    back = read_document(tmp_path / "cc.xml")
    assert back.parameters() == doc.parameters()
    exported = to_cc_dsl(back)
    assert "areas" in exported and "styles" in exported


def test_own_dsl_page():
    spec = {"columns": 4, "page": "A4-portrait",
            "columnWidths": {"0": "1x", "1": "3x", "2": "2x", "3": "2x"},
            "rows": [{"cells": [{"text": "x"}]}]}
    doc = Builder.from_dict(spec).build()
    widths = [int(doc.format(doc.column_sets[0].columns[c]).props["width"]) for c in range(4)]
    assert abs(sum(widths) - 540) <= 4


def test_tfl_to_html():
    assert _tfl_to_html("<b>bold</> normal") == "<b>bold</b> normal"
    assert "<i>" in _tfl_to_html("<i>it</>")
    assert "font-size:12pt" in _tfl_to_html("<fontsize 12>x</>")


def test_html_preview():
    doc = from_cc_dsl(CC_SPEC)
    html = render_html(doc, {"ТекстЗаголовка": "Накладная"})
    assert "<table>" in html
    assert "Накладная" in html
    assert "Товар" in html  # parameter shown as placeholder


def test_layout_id_deterministic():
    assert layout_id("таблица") == layout_id("таблица")
    import re
    assert re.match(r"^[0-9a-f-]{36}$", layout_id("таблица"))