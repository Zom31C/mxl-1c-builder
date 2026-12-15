"""Regression cases found when editing and converting real 1C layouts."""
import json
from pathlib import Path

import pytest

from mxlbuilder import Cell, Document, Merge, Row, read_document, write_document
from mxlbuilder import parameters as P
from mxlbuilder.binary_mxl import read_binary, write_binary
from mxlbuilder.builder import Builder, document_to_dict
from mxlbuilder.convert import from_xlsx, from_markdown, from_html
from mxlbuilder.convert.merge import merge_documents
from mxlbuilder.convert.word import from_docx_rich
from mxlbuilder.dsl_cc import from_cc_dsl
from mxlbuilder.edit import edit_mxl, edit_word
from mxlbuilder.preview import render_html
from mxlbuilder.validation import validate


FIX = Path(__file__).parent / "fixtures" / "binary"


@pytest.mark.parametrize("name", ["torg12", "cell_note", "cells_control", "sample0", "c_1"])
def test_original_binary_records(name):
    path = FIX / f"{name}.mxl"
    if not path.is_file():
        pytest.skip(f"local fixture {name} is unavailable")
    doc = read_binary(path)
    data = write_binary(doc)
    assert read_binary(data).binary_root == doc.binary_root
    if name == "torg12":
        # Multi-line payload must stay a single atom even after writing.
        assert data.split(b"#base64:", 1)[1].split(b"}", 1)[0] == (
            path.read_bytes().split(b"#base64:", 1)[1].split(b"}", 1)[0])


def test_fill_type_from_platform_file():
    path = FIX / "cells_control.mxl"
    if not path.is_file():
        pytest.skip("local fixture cells_control is unavailable")
    d = read_binary(path)
    params = [c for r in d.rows for _, c in r.cells if c.parameter]
    templates = [c for r in d.rows for _, c in r.cells if "[" in c.text()]
    assert params and all(d.format(c.f).fill_type == "Parameter" for c in params)
    assert templates and all(d.format(c.f).fill_type == "Template" for c in templates)
    assert any(c.picture_parameter == "Удалить" for r in d.rows for _, c in r.cells)


def test_edit_persists_areas_formats_and_merges(tmp_path):
    b = Builder(columns=4)
    b.style("s", border="Solid", backColor="#DDDDDD", format={"ru": "ЧЦ=10"})
    b.row([b.cell("лево", style="s", merge=1), b.cell("право", style="s")])
    b.row([b.cell("для объединения")])
    b.area("Старая", rows=(0, 0))
    p = tmp_path / "layout.mxl"
    b.save(p)
    edit_mxl(p, [
        {"op": "rename_area", "old": "Старая", "new": "Шапка"},
        {"op": "add_area", "name": "Строка", "rows": [1, 1]},
        {"op": "add_merge", "r": 1, "c": 0, "w": 3},
        {"op": "set_format", "row": 0, "col": 2,
         "props": {"backColor": "#AA2211", "format": {"ru": "ЧЦ=12"}}},
        {"op": "set_parameter", "row": 0, "col": 2, "name": "Итого"},
    ])
    doc = read_document(p)
    assert {n.name for n in doc.named_items} == {"Шапка", "Строка"}
    assert doc.merges == [Merge(0, 0, w=1), Merge(1, 0, w=3)]
    left, right = (doc.format(doc.row(0).cell(i).f) for i in (0, 2))
    assert left.get("backColor") == "#DDDDDD" and left.get("format") == {"ru": "ЧЦ=10"}
    assert right.get("backColor") == "#AA2211" and right.get("format") == {"ru": "ЧЦ=12"}
    assert right.fill_type == "Parameter" and "leftBorder" in right.props
    edit_mxl(p, [{"op": "remove_area", "name": "Строка"}])
    assert read_document(p).named("Строка") is None


def test_unbound_merge_and_validation():
    b = Builder(columns=3)
    b.merge(-1, 0, w=1)
    b.row([b.cell("A")])
    doc = read_binary(write_binary(b.build()))
    assert doc.merges == [Merge(-1, 0, w=1)]
    assert validate(doc)["valid"]
    doc.merges.extend([Merge(0, 1, w=1), Merge(0, 2, w=1)])
    doc.row(0).cell(0).f = -2
    errors = " ".join(validate(doc)["errors"])
    assert "overlaps" in errors and "width" in errors and "format -2" in errors


def test_palette_isolation_and_rich_text():
    b = Builder(columns=4)
    b.style("s", backColor="#FFDDCC", border="Solid")
    b.row([b.cell("A", style="s"), b.cell("{Имя} руб.", style="s"),
           b.cell("{Имя}", style="s"), b.cell(tfl="<b>[Имя]</>", style="s")])
    doc = b.build()
    assert P.auto_parameterize(doc) == ["Имя"]
    row = doc.row(0)
    assert [doc.format(c.f).fill_type for _, c in row.cells] == [None, "Template", "Parameter", "Template"]
    assert all(doc.format(c.f).get("backColor") == "#FFDDCC" for _, c in row.cells)
    assert P.rename_parameter(doc, "Имя", "Цена") == 3
    assert P.preview(doc, {"Цена": 12}) == [["A", "12 руб.", "12", "12"]]
    P.set_parameter(doc, 0, 3, "Другой")
    assert row.cell(3).tfl is None


def test_sparse_edit_does_not_change_whole_compressed_range(tmp_path):
    b = Builder(columns=1)
    b.row([b.cell("end")], index=10)
    path = tmp_path / "blank.mxl"
    b.save(path)
    edit_mxl(path, [{"op": "set_text", "row": 4, "col": 2, "text": "insert"},
                    {"op": "set_row_height", "row": 12, "height": 60}])
    d = read_document(path)
    assert d.row(4).index == 4 and d.row(4).cell(2).text() == "insert"
    assert not d.row(3).cells and not d.row(5).cells
    assert d.column_sets[0].size == 3 and d.height == 13
    assert d.format(d.row(12).f).height == 60


def test_json_dsl_sparse_roundtrip():
    b = Builder(columns=2)
    cid = b.add_column_set(5, {"3": 120})
    b.style("h", hidden=False, border="Solid")
    b.row([b.cell(tfl="<b>код [Код]</>", col=3, style="h", detail_parameter="Расшифровка")],
          index=2, columns_id=cid)
    b.area("Данные", rows=(2, 2), columns_id=cid)
    doc = Builder.from_dict(json.loads(json.dumps(document_to_dict(b.build())))).build()
    assert doc.row(2).columns_id == doc.named("Данные").area.columns_id == cid
    assert doc.format(doc.column_sets[1].columns[3]).width == 120
    c = doc.row(2).cell(3)
    assert c.tfl == {"ru": "<b>код [Код]</>"} and c.detail_parameter == "Расшифровка"
    assert doc.format(c.f).get("hidden") == "false"


def test_xlsx_merge_does_not_shift_its_neighbors(tmp_path):
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "A"
    ws.merge_cells("A1:B2")
    ws["C1"] = "{Цена}"
    ws["C1"].font = openpyxl.styles.Font(color="FF1177")
    ws["C2"] = 0
    p = tmp_path / "price.xlsx"
    wb.save(p)
    doc = from_xlsx(p)
    assert doc.merges == [Merge(0, 0, h=1, w=1)]
    cell = doc.row(0).cell(2)
    assert cell.parameter == "Цена" and doc.row(1).cell(2).text() == "0"
    assert doc.format(cell.f).get("textColor") == "#FF1177"
    assert doc.format(cell.f).fill_type == "Parameter"
    assert from_xlsx(p, max_col=1).merges == [Merge(0, 0, h=1)]


def test_docx_split_runs_and_vertical_merge(tmp_path):
    import docx
    doc = docx.Document()
    p = doc.add_paragraph("Покупатель {Кли")
    p.add_run("ент}").bold = True
    t = doc.add_table(rows=2, cols=3)
    t.cell(0, 0).merge(t.cell(1, 1)).text = "{Цена}"
    t.cell(1, 2).text = "справа"
    path = tmp_path / "act.docx"
    doc.save(path)
    layout = from_docx_rich(path)
    assert layout.merges == [Merge(1, 0, h=1, w=1)]
    assert layout.row(2).cell(2).text() == "справа"
    assert P.preview(layout, {"Клиент": "Иван"})[0][0] == "Покупатель Иван"
    edit_word(path, [{"op": "replace_text", "find": "{Клиент}", "replace": "Иван"}])
    assert docx.Document(path).paragraphs[0].text == "Покупатель Иван"


def test_html_and_cc_span_both_axes():
    html = '<table><tr><td rowspan="2" colspan="2">A</td><td>B</td></tr><tr><td>C</td></tr></table>'
    spec = {"columns": 3, "areas": [{"rows": [
        [{"text": "A", "rowspan": 2, "span": 2}, "B"], ["C"]]}]}
    for doc in (from_html(html), from_cc_dsl(spec)):
        assert doc.merges == [Merge(0, 0, h=1, w=1)]
        assert doc.row(1).cell(2).text() == "C"
        assert doc.column_sets[0].size == 3


def test_literals_and_safe_html():
    doc = from_markdown("Текст [Имя] {Имя}", parameters=False)
    assert P.preview(doc, {"Имя": "Иван"}) == [["Текст [Имя] {Имя}"]]
    assert not P.parameter_map(doc)
    b = Builder(columns=1)
    b.font("x", face='Arial"><img src=test>')
    b.style("s", font="x", backColor="url(example)")
    b.row([b.cell(tfl="<b>[Имя]</>", style="s")])
    result = render_html(b.build(), {"Имя": "<i>текст</>"})
    assert "<img" not in result and "url(" not in result
    assert "<b>&lt;i&gt;текст&lt;/&gt;</b>" in result


def test_merge_variants_never_silently_truncates():
    with pytest.raises(ValueError):
        merge_documents([Document(), Document()], names=["А"])


def test_preview_does_not_allocate_hidden_rows():
    doc = Document(height=10**8, rows=[Row(0, cells=[(0, Cell(tl={"ru": "первая"}))])])
    assert P.preview(doc, {}, max_rows=2) == [["первая"], [""]]


def test_styled_empty_row_range():
    doc = Document(height=5)
    fmt = doc.derive_format(0, height=58)
    doc.rows = [Row(1, index_to=3, f=fmt, empty=True)]
    back = read_binary(write_binary(doc))
    assert [back.format(back.row(i).f).height for i in range(1, 4)] == [58] * 3
    assert not back.row(0).f and not back.row(4).f


def test_delete_row_with_shift(tmp_path):
    b = Builder(columns=2)
    b.row([b.cell("title")])
    b.row([b.cell("remove", merge=1)])
    b.row([b.cell(parameter="Price", merge=1)])
    b.area("Only", rows=(1, 1))
    b.area("All", rows=(0, 2))
    b.area("Footer", rows=(2, 2))
    p = tmp_path / "layout.mxl"
    b.save(p)
    edit_mxl(p, [{"op": "delete_row", "row": 1, "shift": True}])
    doc = read_document(p)
    assert doc.template_mode and doc.row(1).cell(0).parameter == "Price"
    assert doc.height == 2 and doc.named("Only") is None
    assert doc.named("All").area.end_row == doc.named("Footer").area.begin_row == 1
    assert doc.merges == [Merge(1, 0, w=1)]


def test_repair_legacy_fill_types():
    b = Builder(columns=2)
    b.style("wrong", fillType="Parameter")
    b.row([b.cell("№ [Код]", style="wrong"), b.cell(parameter="Цена")])
    doc = b.build()
    doc.row(0).cell(1).f = doc.derive_format(0, fillType="Template")
    assert len(validate(doc)["warnings"]) == 2
    P.auto_parameterize(doc)
    assert not validate(doc)["warnings"]
    assert doc.parameters(include_templates=True) == ["Код", "Цена"]
    assert doc.parameters() == ["Цена"]


def test_atomic_write_preserves_previous_file(tmp_path, monkeypatch):
    dest = tmp_path / "layout.xml"
    dest.write_bytes(b"old")

    def fail(*args):
        raise PermissionError("locked")

    monkeypatch.setattr(Path, "replace", fail)
    with pytest.raises(PermissionError):
        write_document(Document(), dest)
    assert dest.read_bytes() == b"old"
    assert list(tmp_path.iterdir()) == [dest]
