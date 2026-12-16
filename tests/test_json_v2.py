"""MXL JSON v2 contract and CLI, without proprietary fixtures."""
import json
import sqlite3

import pytest

from mxlbuilder import (Cell, Font, Group, HeaderFooter, Note, Picture, compare_documents,
                        document_from_dict, export_document, read_bytes, read_confdb,
                        read_document, write_document)
from mxlbuilder.binary_mxl import write_binary
from mxlbuilder.builder import Builder
from mxlbuilder.cli import main
from mxlbuilder.json_v2 import export_path, validate_json
from mxlbuilder.v8serial import Atom
from mxlbuilder.xml_mxl import write_xml


def layout():
    b = Builder(columns=3)
    b.style("literal", fillType="Text")
    b.row([b.cell("№ [Номер]"), b.cell(parameter="Сумма"), b.cell("[Текст]", style="literal")])
    b.area("Шапка", rows=(0, 0))
    b.area("Цены", columns=(1, 1))
    return b.build()


def test_v2_analysis_and_build():
    doc = layout()
    for mode in ("full", "compact", "semantic"):
        spec = export_document(doc, mode)
        validate_json(spec)
        assert spec["analysis"]["parameters"] == ["Номер", "Сумма"]
        assert spec["analysis"]["parameterMap"]["Сумма"] == [
            {"row": 0, "col": 1, "areas": ["Цены", "Шапка"], "kind": "parameter"}]
        if mode == "semantic":
            assert "styles" not in spec
            with pytest.raises(ValueError, match="semantic"):
                document_from_dict(spec)
        else:
            assert export_document(document_from_dict(spec), mode) == spec
    assert export_document(doc, "compact")["parameters"] == ["Номер", "Сумма"]


def test_full_localized_model_and_external_resources():
    doc = layout()
    cell = doc.rows[0].cell(0)
    cell.tl["en"] = "Invoice [Number]"
    cell.picture_parameter = "Лого"
    cell.note = Note(text={"ru": "Уточнить"})
    doc.rows[0].set_cell(2, Cell(value=("xs:decimal", "12345678901234567890.000")))
    doc.headers["leftHeader"] = HeaderFooter(tl={"ru": "Заголовок"})
    doc.pictures = [Picture(index=0, data=b"image"), Picture(index=1, data=b"image")]
    doc.vg, doc.hg = [Group(0, 0, o=False)], [Group(1, 2)]
    doc.vertical_page_breaks = [-17]
    blobs = {}
    spec = export_document(doc, resources=blobs)
    assert len(blobs) == 1
    assert spec["analysis"]["parameterMap"]["Лого"][0]["kind"] == "picture"
    assert "Number" in spec["analysis"]["parameters"]
    assert spec["rows"][0]["cells"][2]["value"]["value"].endswith(".000")
    assert write_xml(document_from_dict(json.loads(json.dumps(spec)), resources=blobs)) == write_xml(doc)
    with pytest.raises(ValueError, match="missing MXL resource"):
        document_from_dict(spec)
    with pytest.raises(ValueError, match="invalid MXL resource"):
        document_from_dict(spec, resources={next(iter(blobs)): b"corrupt"})
    assert {"notes", "groups", "headers", "pictures", "localizations"} <= set(
        export_document(doc, "compact")["diagnostics"]["omitted"])


def test_binary_service_blocks_and_wrap():
    doc = layout()
    doc.column_sets[0].format_index = 1
    doc = read_bytes(write_binary(doc))
    assert doc.column_sets[0].size == 3 and doc.column_sets[0].format_index
    doc._raw_drawings = [0, 0, 1, [0, 2, 0, [1, 0], 1, 0], -1, 0, 1, -3, 0]
    doc._raw_after_colors = [1, [4, 3, [0], "", -1, -1, 0,
                                 [[Atom("#base64:YWJj\r\r\nZGVm")]], 0], 0]
    doc.binary_root[7] = [16, 1, [1, 1, ["ru", "Тест"]]]
    doc.rows[0].cell(0).binary_note = [
        [1, 1, ["ru", "Примечание"]], 1, [[16, 1], 6, 1, 1, 21, -21, 0, 0, 200, 80, 0, 1]]
    doc = read_bytes(write_binary(doc))
    assert doc.rows[0].cell(0).note.text == {"ru": "Примечание"}
    assert doc.vg == [Group(b=0, e=2, o=False)]
    assert doc.headers["leftHeader"].tl == {"ru": "Тест"}
    assert doc.pictures[0].data == b"abcdef"
    assert doc.vertical_page_breaks == [-3]
    spec = json.loads(json.dumps(export_document(doc)))
    assert len(spec["resources"]) == 1
    assert write_binary(document_from_dict(spec)) == write_binary(doc)


def test_source_independent_structure():
    doc = layout()
    doc.rows[0].cell(0).tl = {"ru": "A\n[Номер]", "en": "B [Number]"}
    doc.rows[0].set_cell(2, Cell(value=("xs:dateTime", "0001-01-01T00:00:00")))
    binary = read_bytes(write_binary(doc))
    assert binary.rows[0].cell(0).tl == doc.rows[0].cell(0).tl
    assert binary.rows[0].cell(2).value == doc.rows[0].cell(2).value
    binary.rows[0].cell(0).tl["ru"] = "A\r\n[Номер]"
    assert compare_documents(doc, binary)["sameStructure"]


def test_diff_hash_and_validation():
    a, b = layout(), layout()
    b.fonts.append(Font(bold=True))
    assert compare_documents(a, b)["sameStructure"]
    assert "fonts" in compare_documents(a, b)["sections"]
    b.rows[0].cell(1).parameter = "Цена"
    change = compare_documents(a, b)
    assert not change["sameStructure"]
    assert change["parameters"] == ["Сумма", "Цена"]
    assert change["cells"][0]["col"] == 1
    spec = export_document(a)
    spec["rows"][0]["cells"][0]["col"] = -1
    with pytest.raises(ValueError, match="col"):
        validate_json(spec)
    spec["schemaVersion"] = 3
    with pytest.raises(ValueError, match="schemaVersion"):
        document_from_dict(spec)


def test_batch_and_cli(tmp_path):
    src, dest = tmp_path / "input", tmp_path / "output"
    src.mkdir()
    write_document(layout(), src / "a.mxl")
    (src / "broken.mxl").write_bytes(b"MOXCEL")
    (src / "Template.xml").write_text("<DataCompositionSchema/>")
    report = export_path(src, dest)
    assert report["exported"] == report["skipped"] == len(report["errors"]) == 1
    spec = str(dest / "a.mxl.json")
    assert main(["validate-json", spec]) == 0
    out = str(tmp_path / "back.mxl")
    assert main(["build", spec, out]) == 0
    assert main(["diff", str(src / "a.mxl"), out]) == 0
    assert read_document(out).parameters(include_templates=True) == ["Номер", "Сумма"]


def test_from_confdb(tmp_path):
    db = tmp_path / "данные #1.db"
    doc = layout()
    doc.pictures.append(Picture(data=b"image"))
    raw = write_xml(doc)
    resources = {}
    spec = export_document(read_bytes(raw), resources=resources)
    c = sqlite3.connect(db)
    c.executescript("""
        CREATE TABLE meta_object(id, path);
        INSERT INTO meta_object VALUES (1,'CommonTemplate/Счёт');
        CREATE TABLE mxl_documents(id, object_id, sha256, document_json, original, error);
        CREATE TABLE mxl_resources(document_id, sha256, data);
    """)
    c.execute("INSERT INTO mxl_documents VALUES (2,1,?,?,?,NULL)",
              (spec["metadata"]["sourceSha256"], json.dumps(spec), raw))
    c.executemany("INSERT INTO mxl_resources VALUES (2,?,?)", resources.items())
    c.commit()
    c.close()
    path = "CommonTemplate/Счёт"
    assert read_confdb(db, path, original=True) == raw
    assert write_xml(read_confdb(db, path)) == raw
    out = tmp_path / "snapshot.json"
    assert main(["from-db", str(db), path, str(out)]) == 0
    assert write_xml(document_from_dict(json.loads(out.read_bytes()))) == raw
    assert main(["from-db", str(db), path, str(db)]) == 2
