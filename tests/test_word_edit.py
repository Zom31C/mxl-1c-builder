"""Tests for rich Word conversion, multi-variant merge, and lossless editing."""
from __future__ import annotations

from pathlib import Path

import pytest

docx = pytest.importorskip("docx")
from docx.shared import Pt

from mxlbuilder.convert.word import from_docx_rich, runs_to_tfl, word_structure
from mxlbuilder.convert.merge import merge_words, merge_documents
from mxlbuilder.edit import edit_mxl, edit_word
from mxlbuilder import read_document, write_document
from mxlbuilder import parameters as P


def _make_act(path):
    d = docx.Document()
    d.add_heading("Акт", level=1)
    p = d.add_paragraph()
    p.add_run("Исполнитель: ").bold = True
    p.add_run("{Исполнитель}")
    r = p.add_run(" и [Заказчик]")
    r.italic = True
    t = d.add_table(rows=2, cols=3)
    t.style = "Table Grid"
    for c, h in enumerate(["№", "Работа", "Сумма"]):
        t.cell(0, c).text = h
    t.cell(1, 0).text = "1"
    t.cell(1, 1).text = "{Работа}"
    t.cell(1, 2).text = "{Сумма}"
    d.add_paragraph("Итого: [Итого]")
    d.save(path)


def test_runs_to_tfl_markup():
    runs = [{"text": "bold", "bold": True}, {"text": "normal"},
            {"text": "it", "italic": True, "size": 12, "color": "#FF0000"}]
    tfl = runs_to_tfl(runs)
    assert "<b>bold</>" in tfl
    assert "<i>it</>" in tfl
    assert "<fontsize 12>" in tfl
    assert "<color #FF0000>" in tfl


def test_rich_word_conversion(tmp_path):
    p = tmp_path / "act.docx"
    _make_act(p)
    doc = from_docx_rich(p)
    assert doc.height >= 5
    assert "Работа" in doc.parameters() and "Сумма" in doc.parameters()
    # inline {Исполнитель} -> [Исполнитель] template, [Заказчик] template
    alltext = " ".join(c.text() for r in doc.rows for _, c in r.cells)
    assert "[Исполнитель]" in alltext
    assert "[Заказчик]" in alltext
    # rich text preserved
    tfls = [next(iter(c.tfl.values())) for r in doc.rows for _, c in r.cells if c.tfl]
    assert any("<b>" in t for t in tfls)
    assert any("<i>" in t for t in tfls)
    # heading auto-area
    assert any("Акт" in n.name for n in doc.named_items)


def test_word_plain_text(tmp_path):
    p = tmp_path / "plain.docx"
    d = docx.Document()
    d.add_paragraph("Первый абзац простого текста.")
    d.add_paragraph("Второй абзац.")
    d.save(p)
    doc = from_docx_rich(p)
    texts = [c.text() for r in doc.rows for _, c in r.cells]
    assert "Первый абзац простого текста." in texts
    assert "Второй абзац." in texts


def _make_variant(path, title, ncols):
    d = docx.Document()
    d.add_heading(title, level=1)
    t = d.add_table(rows=2, cols=ncols)
    t.style = "Table Grid"
    for c in range(ncols):
        t.cell(0, c).text = f"Кол{c}"
        t.cell(1, c).text = "{П%d}" % c
    d.save(path)


def test_merge_variants(tmp_path):
    paths = []
    for n in (4, 5, 6):
        p = tmp_path / f"v{n}.docx"
        _make_variant(p, f"Вариант {n}", n)
        paths.append(p)
    doc = merge_words(paths, names=["В4", "В5", "В6"])
    # main + 3 variant column sets
    assert len(doc.column_sets) == 4
    sizes = sorted(cs.size for cs in doc.column_sets[1:])
    assert sizes == [4, 5, 6]
    # rows bound to different column sets
    cids = {r.columns_id for r in doc.rows if r.columns_id}
    assert len(cids) == 3
    # per-variant areas
    assert any(n.name.startswith("В4_") for n in doc.named_items)
    assert any(n.name.startswith("В6_") for n in doc.named_items)
    # round-trips through XML
    write_document(doc, tmp_path / "m.xml")
    back = read_document(tmp_path / "m.xml")
    assert len(back.column_sets) == 4


def test_mxl_edit_lossless(tmp_path):
    p = tmp_path / "act.docx"
    _make_act(p)
    doc = from_docx_rich(p)
    xp = tmp_path / "act.xml"
    write_document(doc, xp)
    before_areas = {n.name for n in doc.named_items}
    r = edit_mxl(xp, [
        {"op": "set_parameter", "row": 1, "col": 2, "name": "ДопПараметр"},
        {"op": "add_area", "name": "Новая", "rows": [2, 3]},
        {"op": "set_cell_font", "row": 0, "col": 0, "size": 18, "bold": True},
    ], output=tmp_path / "edited.xml")
    assert "ДопПараметр" in r["parameters"]
    assert "Новая" in r["areas"]
    ed = read_document(tmp_path / "edited.xml")
    assert before_areas <= {n.name for n in ed.named_items}  # old areas preserved
    f = ed.format(ed.row(0).cell(0).f)
    assert ed.fonts[int(f.props["font"])].height == 18


def test_word_edit(tmp_path):
    p = tmp_path / "act.docx"
    _make_act(p)
    r = edit_word(p, [
        {"op": "replace_text", "find": "Исполнитель", "replace": "Подрядчик"},
        {"op": "set_cell_text", "table": 0, "row": 1, "col": 1, "text": "Новая работа"},
    ], output=tmp_path / "fixed.docx")
    d = docx.Document(str(tmp_path / "fixed.docx"))
    assert any("Подрядчик" in para.text for para in d.paragraphs)
    assert d.tables[0].cell(1, 1).text == "Новая работа"


def test_preview_strips_markup(tmp_path):
    p = tmp_path / "act.docx"
    _make_act(p)
    doc = from_docx_rich(p)
    grid = P.preview(doc, {"Исполнитель": "ООО Тест", "Заказчик": "Клиент",
                           "Работа": "Услуга", "Сумма": "100", "Итого": "100"})
    flat = " ".join(" ".join(row) for row in grid)
    assert "<b>" not in flat and "</>" not in flat
    assert "ООО Тест" in flat


def test_word_structure(tmp_path):
    p = tmp_path / "act.docx"
    _make_act(p)
    st = word_structure(p)
    types = [b["type"] for b in st["blocks"]]
    assert "paragraph" in types and "table" in types