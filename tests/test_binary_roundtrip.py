"""Definitive lossless test: every real binary fixture must round-trip through
the binary codec (binary -> model -> binary) with zero resolved-format discrepancies.

This covers the advanced properties: format strings, input fields (valueType /
controlType), detailsUse, hyperLink, hidden, pic*, unbound merges (r=-1 / c=-1),
web-palette colors, system/report style colors, custom config-style color GUIDs,
and drawings (preserved via the raw binary tail).
"""
from __future__ import annotations

from pathlib import Path

import pytest

from mxlbuilder.binary_mxl import read_binary
from mxlbuilder.verify_xlsx import verify_roundtrip

FIX = Path(__file__).parent / "fixtures" / "binary"
FIXTURES = sorted(p.stem for p in FIX.glob("*.mxl"))


@pytest.mark.requires_fixtures
@pytest.mark.parametrize("name", FIXTURES)
def test_binary_roundtrip_lossless(name):
    p = FIX / (name + ".mxl")
    rep = verify_roundtrip(read_binary(p.read_bytes()))
    assert rep["ok"], rep["issues"][:5]


@pytest.mark.requires_fixtures
def test_all_fixtures_present():
    # guard against the fixture directory being empty (parametrize would no-op)
    assert len(FIXTURES) >= 10
