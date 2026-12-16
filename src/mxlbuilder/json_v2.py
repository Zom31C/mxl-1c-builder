"""Import, compare and batch export MXL JSON v2."""
from __future__ import annotations

import base64
import json
import sqlite3
from contextlib import closing
from pathlib import Path

from . import model as M
from .json_export import (VERSION, BINARY_BLOCKS, MODES, _key, export_document,
                          properties, sha256, wrapped)
from .v8serial import Atom


def check_spec(spec):
    if not isinstance(spec, dict) or spec.get("schemaVersion") != VERSION:
        raise ValueError(f"expected MXL JSON schemaVersion {VERSION}")
    if spec.get("mode") not in MODES:
        raise ValueError("invalid MXL JSON mode")


def validate_json(spec):
    """Validate an exported document against the published schema."""
    from jsonschema import Draft202012Validator
    schema = json.loads(Path(__file__).with_name("mxl-v2.schema.json").read_text(encoding="utf-8"))
    error = next(Draft202012Validator(schema).iter_errors(spec), None)
    if error:
        raise ValueError(f"{error.json_path}: {error.message[:300]}")


_LIST = {
    "column_sets": M.ColumnSet, "drawings": M.Drawing, "vg": M.Group, "hg": M.Group,
    "merges": M.Merge, "vertical_unmerges": M.VerticalUnmerge,
    "horizontal_unmerges": M.HorizontalUnmerge, "named_items": M.NamedItem,
    "lines": M.Line, "fonts": M.Font, "formats": M.Format, "pictures": M.Picture,
}
_OBJECT = {"print_area": M.Area, "repeat_rows": M.Area, "area": M.Area,
           "binary_default_format": M.Format, "note": M.Note}


def _tuples(value):
    return tuple(map(_tuples, value)) if isinstance(value, list) else value


class Decoder:
    def __init__(self, resources, external):
        self.blobs = {}
        for key, info in resources.items():
            if "base64" in info:
                raw = base64.b64decode(info["base64"], validate=True)
            elif external is not None and key in external:
                raw = external[key]
            else:
                raise ValueError(f"missing MXL resource {key}")
            if sha256(raw) != key or len(raw) != info["size"]:
                raise ValueError(f"invalid MXL resource {key}")
            self.blobs[key] = raw

    def binary(self, value):
        if isinstance(value, list):
            return [self.binary(v) for v in value]
        if isinstance(value, dict):
            if set(value) == {"$atom"}:
                return Atom(value["$atom"])
            if "$base64" in value:
                body = base64.b64encode(self.blobs[value["$base64"]]).decode("ascii")
                if "wrap" in value:
                    width, separator, trailing = value["wrap"]
                    if (not isinstance(width, int) or width <= 0 or len(separator) > 8 or
                            not separator.isspace() or trailing.strip()):
                        raise ValueError("invalid MXL resource wrapping")
                    body = wrapped(body, width, separator, trailing)
                return Atom("#base64:" + body)
            raise ValueError("invalid MXL atom")
        return value

    def record(self, cls, obj):
        kwargs = {}
        for name, key in properties(cls):
            if key not in obj:
                continue
            value = obj[key]
            if cls is M.Document and name in _LIST:
                value = [self.record(_LIST[name], v) for v in value]
            elif name == "languages":
                if cls is M.Document:
                    value = self.record(M.LanguageSettings, value)
                else:
                    value = [self.record(M.LangInfo, v) for v in value]
            elif name in _OBJECT:
                value = self.record(_OBJECT[name], value)
            elif name == "headers":
                value = {slot: self.record(M.HeaderFooter, v) for slot, v in value.items()}
            elif name == "columns":
                value = {int(k): v for k, v in value.items()}
            elif cls is M.Cell and name in ("value", "default"):
                value = (value["type"], value["value"])
            elif name in ("control", "typed"):
                value = tuple(self.binary(value))
            elif name in ("binary_raw", "binary_note", "binary_control"):
                value = self.binary(value)
            elif cls is M.Picture and name == "data":
                value = self.blobs[value["$resource"]]
            kwargs[name] = value
        if cls is M.Row:
            kwargs["cells"] = [(v["col"], self.record(M.Cell, v)) for v in obj["cells"]]
        return cls(**kwargs)

    def full(self, spec):
        doc = self.record(M.Document, spec)
        doc.rows = [self.record(M.Row, r) for r in spec["rows"]]
        blocks = spec.get("binary")
        if blocks is not None:
            doc.binary_root = self.binary(blocks["header"])
            if len(doc.binary_root) != 15:
                raise ValueError("invalid binary MXL header")
            for name in BINARY_BLOCKS:
                if _key(name) in blocks:
                    value = self.binary(blocks[_key(name)])
                    if name == "merge_signature":
                        value = _tuples(value)
                    setattr(doc, "_" + name, value)
        return doc


def document_from_dict(spec, *, resources=None):
    """Rebuild from the full model or the compact authoring DSL. Ignore derived indexes."""
    from .builder import Builder
    if not isinstance(spec, dict):
        raise ValueError("expected an MXL JSON object")
    if "schemaVersion" not in spec and "mode" not in spec:
        return Builder.from_dict(spec).build()
    check_spec(spec)
    if spec["mode"] == "semantic":
        raise ValueError("semantic JSON is for analysis only. Export full or compact to build")
    validate_json(spec)
    if spec["mode"] == "compact":
        return Builder.from_dict(spec).build()
    try:
        doc = Decoder(spec["resources"], resources).full(spec)
    except (TypeError, KeyError, AttributeError, IndexError) as exc:
        raise ValueError(f"invalid full MXL JSON: {exc}") from exc
    meta = spec["metadata"]
    doc._source_format = meta["sourceFormat"]
    if "sourceSha256" in meta:
        doc._source_sha256 = meta["sourceSha256"]
    return doc


def compare_documents(before, after):
    """Identify changed addresses without expanding sparse grids or emitting BLOBs."""
    left, right = (export_document(d, resources={}) for d in (before, after))

    def cells(doc):
        return {(r["index"], c["col"]): c for r in doc["rows"] for c in r["cells"]}

    a, b = cells(left), cells(right)
    changes = []
    for row, col in sorted(a.keys() | b.keys()):
        old, new = a.get((row, col)), b.get((row, col))
        if old != new:
            fields = sorted(k for k in (old or {}).keys() | (new or {}).keys()
                            if (old or {}).get(k) != (new or {}).get(k))
            changes.append({"row": row, "col": col, "fields": fields,
                            "change": "added" if old is None else "removed" if new is None else "modified"})

    def changed(x, y):
        return sorted(k for k in x.keys() | y.keys() if x.get(k) != y.get(k))

    def area_map(doc):
        return {n["name"]: n for n in doc["namedItems"]}

    return {"sameStructure": left["metadata"]["structureSha256"] == right["metadata"]["structureSha256"],
            "areas": changed(area_map(left), area_map(right)),
            "parameters": changed(left["analysis"]["parameterMap"], right["analysis"]["parameterMap"]),
            "cells": changes,
            "sections": [k for k in changed(left, right) if k not in ("metadata", "diagnostics", "analysis")]}


def read_confdb(database, path, *, original=False):
    """Read by meta_object.path, in one snapshot even during a live confdb update."""
    uri = Path(database).resolve().as_uri() + "?mode=ro"
    try:
        with closing(sqlite3.connect(uri, uri=True)) as conn:
            conn.execute("BEGIN")
            field = "d.original" if original else "d.document_json"
            row = conn.execute(
                f"SELECT d.id,d.error,d.sha256,{field} FROM mxl_documents d "
                "JOIN meta_object o ON o.id=d.object_id WHERE o.path=?", (path,)).fetchone()
            if not row:
                raise ValueError(f"MXL template not found: {path}")
            did, error, digest, data = row
            if original:
                if sha256(data) != digest:
                    raise ValueError("MXL source checksum mismatch")
                return data
            if error:
                raise ValueError(f"MXL extraction failed: {error}")
            blobs = dict(conn.execute(
                "SELECT sha256,data FROM mxl_resources WHERE document_id=? AND sha256 IS NOT NULL", (did,)))
    except sqlite3.Error as exc:
        raise ValueError(f"cannot read confdb MXL tables: {exc}") from exc
    return document_from_dict(json.loads(data), resources=blobs)


def export_path(source, output, mode="full"):
    """Mirror an input tree. One failing layout does not cancel the batch."""
    from . import atomic_write, read_document
    source, output = Path(source), Path(output)
    batch = source.is_dir()
    paths = (sorted(p for p in source.rglob("*") if p.is_file() and
                    (p.suffix.lower() == ".mxl" or p.name.lower() == "template.xml"))
             if batch else [source])
    report = {"exported": 0, "skipped": 0, "errors": []}
    for path in paths:
        dest = output / (str(path.relative_to(source)) + ".json") if batch else output
        try:
            if path.resolve() == dest.resolve():
                raise ValueError("input and output must be different")
            obj = export_document(read_document(path), mode)
            dest.parent.mkdir(parents=True, exist_ok=True)
            atomic_write(dest, json.dumps(obj, ensure_ascii=False, allow_nan=False,
                                          separators=(",", ":")).encode("utf-8"))
            report["exported"] += 1
        except Exception as exc:
            if batch and str(exc).startswith("not a spreadsheet document:"):
                report["skipped"] += 1
            else:
                report["errors"].append({"path": str(path), "error": str(exc)})
    return report
