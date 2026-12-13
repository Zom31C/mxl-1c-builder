"""Lossless binary round-trip on real configuration fixtures.

These fixtures cover the advanced properties now encoded in the binary codec:
format strings (numfmt), input fields (valueType/controlType via Pattern/controls
tables), detailsUse, hyperLink, autoMarkIncomplete, autoIndent, hidden, pic*, etc.
"""
from __future__ import annotations

from pathlib import Path

import pytest

from mxlbuilder import read_document
from mxlbuilder.verify_xlsx import verify_roundtrip

FIX = Path(__file__).parent / "fixtures" / "xml"

# fixtures that round-trip through the binary codec with zero discrepancies
LOSSLESS = ["payment_order", "invoice1137", "fss4_section2_2", "cell_note", "entities"]


@pytest.mark.requires_fixtures
@pytest.mark.parametrize("name", LOSSLESS)
def test_binary_lossless(name):
    p = FIX / (name + ".xml")
    if not p.exists():
        pytest.skip(f"fixture {name} absent")
    rep = verify_roundtrip(read_document(p))
    assert rep["ok"], rep["issues"][:5]


def test_input_field_value_type_roundtrip():
    """Number/String input fields survive the Pattern-table encoding."""
    from mxlbuilder.dsl_cc import from_cc_dsl
    spec = {"columns": 3, "areas": [{"rows": [{"cells": [
        {"col": 1, "valueType": "Number(15,2)", "value": 12.5},
        {"col": 2, "valueType": "String(10)"},
        {"col": 3, "valueType": "Boolean", "controlType": "checkbox"},
    ]}]}]}
    rep = verify_roundtrip(from_cc_dsl(spec))
    assert rep["ok"], rep["issues"][:5]


def test_format_string_roundtrip():
    from mxlbuilder.builder import Builder
    b = Builder(columns=2)
    b.style("num", format={"ru": "ЧЦ=15; ЧДЦ=2"})
    b.style("date", format={"ru": "ДФ=dd.MM.yyyy"})
    b.row([b.cell(parameter="Сумма", style="num"), b.cell(parameter="Дата", style="date")])
    rep = verify_roundtrip(b.build())
    assert rep["ok"], rep["issues"][:5]