"""Command-line interface for mxlbuilder."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import read_document, write_document
from .builder import Builder
from .convert import convert
from . import parameters as P


def main(argv=None) -> int:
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

    b = sub.add_parser("build", help="build from a JSON DSL spec")
    b.add_argument("spec", help="JSON file or inline JSON")
    b.add_argument("output")

    v = sub.add_parser("validate", help="validate a layout")
    v.add_argument("path")

    p = sub.add_parser("preview", help="text preview with parameters substituted")
    p.add_argument("path")
    p.add_argument("--values", default=None, help="JSON map of parameter values")

    a = sub.add_parser("add-parameters", help="add parameters/areas to a layout")
    a.add_argument("path")
    a.add_argument("--output", default=None)
    a.add_argument("--auto", action="store_true")
    a.add_argument("--spec", default=None, help="JSON {parameters:[...], areas:{...}}")

    sub.add_parser("serve", help="run the MCP stdio server")

    args = ap.parse_args(argv)

    if args.cmd == "convert":
        doc = convert(args.source, args.output, sheet=args.sheet,
                      parameters=not args.no_parameters, area_name=args.area)
        print(json.dumps({"output": args.output, "rows": doc.height,
                          "parameters": doc.parameters(),
                          "areas": [n.name for n in doc.named_items]}, ensure_ascii=False, indent=2))
    elif args.cmd == "inspect":
        from .server import mxl_inspect
        print(json.dumps(mxl_inspect(args.path), ensure_ascii=False, indent=2))
    elif args.cmd == "build":
        spec = json.loads(Path(args.spec).read_text(encoding="utf-8")) if Path(args.spec).exists() else json.loads(args.spec)
        doc = Builder.from_dict(spec).build()
        write_document(doc, args.output)
        print(json.dumps({"output": args.output, "rows": doc.height,
                          "parameters": doc.parameters()}, ensure_ascii=False, indent=2))
    elif args.cmd == "validate":
        from .server import mxl_validate
        print(json.dumps(mxl_validate(args.path), ensure_ascii=False, indent=2))
    elif args.cmd == "preview":
        doc = read_document(args.path)
        values = json.loads(args.values) if args.values else {}
        grid = P.preview(doc, values)
        for row in grid:
            print(" | ".join(row))
    elif args.cmd == "add-parameters":
        doc = read_document(args.path)
        spec = json.loads(args.spec) if args.spec else {}
        for p in spec.get("parameters", []):
            P.set_parameter(doc, int(p["row"]), int(p["col"]), p["name"], p.get("detail"))
        for name, ar in spec.get("areas", {}).items():
            if "rows" in ar:
                P.add_area(doc, name, rows=tuple(ar["rows"]))
            elif "rect" in ar:
                P.add_area(doc, name, rect=tuple(ar["rect"]))
        if args.auto:
            P.auto_parameterize(doc)
        write_document(doc, args.output or args.path)
        print(json.dumps({"parameters": doc.parameters(),
                          "areas": [n.name for n in doc.named_items]}, ensure_ascii=False, indent=2))
    elif args.cmd == "serve":
        from .server import main as serve
        serve()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())