"""Quickstart: build a layout with the Builder, save both serializations, inspect.

Run from the project root after `pip install -e .`:

    python examples/quickstart.py
"""
from __future__ import annotations

import json
from pathlib import Path

from mxlbuilder.builder import Builder
from mxlbuilder import read_document, write_document
from mxlbuilder import parameters as P

HERE = Path(__file__).parent
OUT = HERE / "_out"
OUT.mkdir(exist_ok=True)

# 1) Builder API
b = Builder(columns=3)
b.font("title", face="Arial", size=14, bold=True)
b.style("header", font="title", hAlign="Center", border="Solid", backColor="#E0E0E0")
b.style("cell", border="Solid")
b.row([b.cell("Накладная № [Номер]", style="header", merge=2)], height=40)
b.row([b.cell("Товар", style="header"), b.cell("Кол-во", style="header"), b.cell("Сумма", style="header")])
b.row([b.cell(parameter="Товар", style="cell"), b.cell(parameter="Количество", style="cell"), b.cell(parameter="Сумма", style="cell")])
b.area("Заголовок", rows=(0, 0))
b.area("ШапкаТаблицы", rows=(1, 1))
b.area("Строка", rows=(2, 2))
b.save(OUT / "quickstart.mxl")
b.save(OUT / "quickstart.xml")

# 2) JSON DSL
spec = json.loads((HERE / "spec.json").read_text(encoding="utf-8"))
doc = Builder.from_dict(spec).build()
write_document(doc, OUT / "from_spec.mxl")

# 3) read back + parameter map + preview
doc = read_document(OUT / "quickstart.mxl")
print("parameters:", doc.parameters())
print("areas:", [n.name for n in doc.named_items])
print("template_parameters:", P.template_parameters(doc))
grid = P.preview(doc, {"Номер": "42", "Товар": "Стол", "Количество": "2", "Сумма": "1500"})
for row in grid[:3]:
    print(row)

print("OK — wrote", OUT)
