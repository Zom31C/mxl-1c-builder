"""Command-line interface for mxlbuilder."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from lxml.etree import XMLSyntaxError

from . import read_document, write_document, check_data, fill_document
from .json_export import MODES
from .json_v2 import compare_documents, document_from_dict, export_path, validate_json
from .convert import convert
from . import parameters as P


def _json(source):
    """Accept an inline object/array or UTF-8 JSON file, including Windows BOM."""
    if source.lstrip().startswith(("{", "[")):
        return json.loads(source)
    return json.loads(Path(source).read_text(encoding="utf-8-sig"))


def main(argv=None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(prog="mxlbuilder", description="Build 1C MXL layouts")
    sub = ap.add_subparsers(dest="cmd", required=True)

    c = sub.add_parser("convert", help="convert xlsx/md/docx/html -> mxl/xml")
    c.add_argument("source")
    c.add_argument("output")
    c.add_argument("--sheet", default=None)
    c.add_argument("--no-parameters", action="store_true")
    c.add_argument("--area", default=None)

    i = sub.add_parser("inspect", help="inspect a .mxl/.xml layout")
    i.add_argument("path")

    x = sub.add_parser("export", help="export MXL/Template.xml or a directory to JSON v2")
    x.add_argument("source")
    x.add_argument("output")
    x.add_argument("--mode", choices=MODES, default="full")
    j = sub.add_parser("validate-json", help="validate an export against the MXL v2 schema")
    j.add_argument("spec")
    d = sub.add_parser("diff", help="compare two spreadsheet layouts")
    d.add_argument("before")
    d.add_argument("after")
    db = sub.add_parser("from-db", help="read a layout by meta_object.path from 1confdb-knw")
    db.add_argument("database")
    db.add_argument("path")
    db.add_argument("output")
    db.add_argument("--original", action="store_true", help="restore source bytes exactly")
    db.add_argument("--mode", choices=MODES, default="full", help="projection for .json output")

    b = sub.add_parser("build", help="build from a JSON DSL spec")
    b.add_argument("spec", help="JSON file or inline JSON")
    b.add_argument("output")

    v = sub.add_parser("validate", help="validate a layout")
    v.add_argument("path")

    p = sub.add_parser("preview", help="text preview with parameters substituted")
    p.add_argument("path")
    p.add_argument("--values", default=None, help="JSON map of parameter values")
    p.add_argument("--html", help="write the visual preview to an HTML file")
    p.add_argument("--max-rows", type=int, help="limit the text preview")

    for command in ("check-data", "fill"):
        f = sub.add_parser(command, help="check or fill a layout using JSON values and repeat records")
        f.add_argument("path")
        if command == "fill":
            f.add_argument("output")
        f.add_argument("--data", required=True, help="JSON file or object with values and repeat")

    e = sub.add_parser("edit", help="apply a JSON array of layout edits")
    e.add_argument("path")
    e.add_argument("output")
    e.add_argument("--ops", required=True, help="JSON file or array of operations")

    a = sub.add_parser("add-parameters", help="add parameters/areas to a layout")
    a.add_argument("path")
    a.add_argument("--output", default=None)
    a.add_argument("--auto", action="store_true")
    a.add_argument("--spec", default=None, help="JSON {parameters:[...], areas:{...}}")

    sub.add_parser("serve", help="run the MCP stdio server")

    args = ap.parse_args(argv)
    try:
        return _run(args)
    except (ValueError, KeyError, OSError, XMLSyntaxError) as exc:
        print(f"mxlbuilder: {exc}", file=sys.stderr)
        return 2


def _run(args) -> int:
    if args.cmd == "convert":
        doc = convert(args.source, args.output, sheet=args.sheet,
                      parameters=not args.no_parameters, area_name=args.area)
        print(json.dumps({"output": args.output, "rows": doc.height,
                          "parameters": doc.parameters(include_templates=True),
                          "areas": [n.name for n in doc.named_items]}, ensure_ascii=False, indent=2))
    elif args.cmd == "inspect":
        from .server import mxl_inspect
        print(json.dumps(mxl_inspect(args.path), ensure_ascii=False, indent=2))
    elif args.cmd == "from-db":
        from . import atomic_write, export_document, read_confdb
        out = Path(args.output)
        if out.resolve() == Path(args.database).resolve():
            raise ValueError("output must not overwrite the database")
        result = read_confdb(args.database, args.path, original=args.original)
        if args.original:
            atomic_write(out, result)
        elif out.suffix.lower() == ".json":
            atomic_write(out, json.dumps(export_document(result, args.mode), ensure_ascii=False).encode("utf-8"))
        elif out.suffix.lower() in (".mxl", ".xml"):
            write_document(result, out)
        else:
            raise ValueError("expected .mxl, .xml or .json output")
        print(json.dumps({"output": str(out)}, ensure_ascii=False))
    elif args.cmd == "export":
        report = export_path(args.source, args.output, args.mode)
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return int(bool(report["errors"]))
    elif args.cmd == "validate-json":
        validate_json(_json(args.spec))
        print(json.dumps({"valid": True}))
    elif args.cmd == "diff":
        print(json.dumps(compare_documents(read_document(args.before), read_document(args.after)),
                         ensure_ascii=False, indent=2))
    elif args.cmd == "build":
        spec = _json(args.spec)
        doc = document_from_dict(spec)
        write_document(doc, args.output)
        print(json.dumps({"output": args.output, "rows": doc.height,
                          "parameters": doc.parameters(include_templates=True)}, ensure_ascii=False, indent=2))
    elif args.cmd == "validate":
        from .validation import validate
        report = validate(read_document(args.path))
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0 if report["valid"] else 1
    elif args.cmd == "edit":
        from .edit import edit_mxl
        ops = _json(args.ops)
        if not isinstance(ops, list):
            raise ValueError("--ops must be a JSON array")
        print(json.dumps(edit_mxl(args.path, ops, args.output), ensure_ascii=False, indent=2))
    elif args.cmd in ("check-data", "fill"):
        from .fill import check_output
        data = _json(args.data)
        if not isinstance(data, dict) or data.keys() - {"values", "repeat"}:
            raise ValueError("--data expects a JSON object with values and/or repeat")
        doc = read_document(args.path)
        report = check_data(doc, **data)
        if args.cmd == "fill" and report["valid"]:
            check_output(args.path, args.output)
            write_document(fill_document(doc, **data), args.output)
            report["output"] = args.output
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0 if report["valid"] else 1
    elif args.cmd == "preview":
        doc = read_document(args.path)
        values = _json(args.values) if args.values else {}
        if args.html:
            from .preview import save_preview
            save_preview(doc, args.html, values, title=Path(args.path).stem)
            return 0
        grid = P.preview(doc, values, args.max_rows)
        for row in grid:
            print(" | ".join(row))
    elif args.cmd == "add-parameters":
        doc = read_document(args.path)
        spec = _json(args.spec) if args.spec else {}
        for p in spec.get("parameters", []):
            P.set_parameter(doc, int(p["row"]), int(p["col"]), p["name"], p.get("detail"))
        for name, ar in spec.get("areas", {}).items():
            if "rows" in ar:
                P.add_area(doc, name, rows=tuple(ar["rows"]))
            elif "rect" in ar:
                P.add_area(doc, name, rect=tuple(ar["rect"]))
            elif "columns" in ar:
                P.add_area(doc, name, columns=tuple(ar["columns"]))
        if args.auto:
            P.auto_parameterize(doc)
        write_document(doc, args.output or args.path)
        print(json.dumps({"parameters": doc.parameters(include_templates=True),
                          "areas": [n.name for n in doc.named_items]}, ensure_ascii=False, indent=2))
    elif args.cmd == "serve":
        from .server import main as serve
        serve()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
