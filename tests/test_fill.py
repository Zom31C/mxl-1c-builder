"""Real print-form scenarios shared by the Python, CLI and MCP interfaces."""
import json
from pathlib import Path

import pytest

from mxlbuilder import check_data, fill_document, read_document, write_document
from mxlbuilder.builder import Builder
from mxlbuilder.cli import main
from mxlbuilder.model import Merge
from mxlbuilder.parameters import preview
from mxlbuilder.validation import validate


EXAMPLES = Path(__file__).parents[1] / "examples"


def _layout():
    b = Builder(columns=3)
    b.style("price", border="Solid", backColor="#DDFFFF")
    b.row([b.cell("Счёт [Номер]", merge=2)])
    b.row([b.cell(parameter="Товар", merge=1), b.cell(parameter="Цена", style="price")])
    b.row([b.cell(tfl="<b>[Товар]</> [Валюта]")])
    b.row([b.cell(parameter="Итого", merge=2)])
    b.area("Строка", rows=(1, 2))
    b.area("Подвал", rows=(3, 3))
    b.area("Всё", rows=(0, 3))
    b.area("Суммы", columns=(2, 2))
    return b.build()


VALUES = {"Номер": 12, "Валюта": "₽", "Итого": "10,00"}
REPEAT = {"Строка": [{"Товар": "А", "Цена": 0}, {"Товар": "Б", "Цена": 10, "Валюта": "руб."}]}


@pytest.mark.parametrize("ext", [".mxl", ".xml"])
def test_repeat_and_save(tmp_path, ext):
    path = tmp_path / ("base" + ext)
    write_document(_layout(), path)
    src = read_document(path)
    report = check_data(src, VALUES, REPEAT)
    assert report == {"valid": True, "missing": [], "unused": [], "rows": 6}
    doc = fill_document(src, VALUES, REPEAT)
    assert src.height == 4 and src.row(1).cell(0).parameter == "Товар"
    assert src.named("Подвал").area.begin_row == 3
    target = tmp_path / ("filled" + ext)
    write_document(doc, target)
    back = read_document(target)
    assert not back.template_mode and not back.parameters()
    assert validate(back)["valid"]
    assert back.height == 6 and back.named("Подвал").area.begin_row == 5
    assert back.named("Строка").area.end_row == 4
    assert back.named("Всё").area.end_row == 5
    assert back.named("Суммы").area.begin_row == -1
    assert [(m.r, m.w) for m in back.merges] == [(0, 2), (1, 1), (3, 1), (5, 2)]
    assert [r[0] for r in preview(back, {})] == ["Счёт 12", "А", "А ₽", "Б", "Б руб.", "10,00"]
    assert back.row(1).cell(2).text() == "0"
    assert back.row(4).cell(0).tfl["ru"] == "<b>Б</> руб."
    assert back.format(back.row(3).cell(2).f).get("backColor") == "#DDFFFF"


def test_empty_and_multiple_areas():
    out = fill_document(_layout(), {"Номер": None}, {
        "Строка": [], "Подвал": [{"Итого": "а"}, {"Итого": "б"}]})
    assert out.height == 3
    assert out.named("Строка") is None
    assert out.named("Подвал").area.begin_row == 1
    assert out.named("Подвал").area.end_row == 2
    assert [r[0] for r in preview(out, {})] == ["Счёт ", "а", "б"]
    assert [m.r for m in out.merges] == [0, 1, 2]


def test_data_report_and_incomplete_records():
    repeat = {"Строка": [{"Товар": "А", "Цена": 20}, {"Товар": "Б", "Ценна": 20}]}
    report = check_data(_layout(), VALUES, repeat)
    assert not report["valid"]
    assert report["missing"] == [{"area": "Строка", "index": 1, "parameter": "Цена"}]
    assert report["unused"] == [{"area": "Строка", "index": 1, "parameter": "Ценна"}]
    with pytest.raises(ValueError, match="Цена"):
        fill_document(_layout(), VALUES, repeat)


@pytest.mark.parametrize("repeat", [
    {"Несуществующая": []}, {"Суммы": []}, {"Строка": [1]},
    {"Всё": [], "Подвал": []}, {"Строка": {"Товар": "А"}},
])
def test_bad_repeat_spec(repeat):
    with pytest.raises(ValueError):
        check_data(_layout(), VALUES, repeat)


def test_merge_across_boundary_rejected():
    doc = _layout()
    doc.merges.append(Merge(2, 1, h=1))
    with pytest.raises(ValueError, match="crosses"):
        fill_document(doc, VALUES, REPEAT)


def test_cli_invoice(tmp_path):
    base = str(tmp_path / "layout.mxl")
    result = str(tmp_path / "filled.mxl")
    data = str(EXAMPLES / "invoice-data.json")
    assert main(["build", str(EXAMPLES / "invoice.json"), base]) == 0
    assert main(["validate", base]) == 0
    assert main(["check-data", base, "--data", data]) == 0
    assert main(["fill", base, result, "--data", data]) == 0
    assert main(["fill", base, base, "--data", data]) == 2
    before = Path(result).read_bytes()
    assert main(["fill", base, result, "--data", "{}"]) == 1
    assert Path(result).read_bytes() == before
    html = tmp_path / "result.html"
    assert main(["preview", result, "--html", str(html)]) == 0
    assert "Бумага А4" in html.read_text("utf8")
    ops = json.dumps([{"op": "rename_parameter", "old": "Товар", "new": "Материал"}])
    assert main(["edit", base, str(tmp_path / "new.xml"), "--ops", ops]) == 0
    assert "Материал" in read_document(tmp_path / "new.xml").parameters()


def test_mcp_fill_and_preview(tmp_path):
    from mxlbuilder.server import mxl_fill, mxl_check_data, mxl_preview, mxl_inspect
    p, dest = str(tmp_path / "layout.mxl"), str(tmp_path / "filled.mxl")
    write_document(_layout(), p)
    assert mxl_check_data(p, VALUES, REPEAT)["valid"]
    assert mxl_fill(p, dest, VALUES, REPEAT)["rows"] == 6
    report = mxl_preview(dest, max_rows=2)
    assert len(report["grid"]) == 2 and report["total_rows"] == 6
    assert "Валюта" in mxl_inspect(p)["area_parameters"]["Строка"]
