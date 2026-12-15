"""Check actual parameter substitution with the local 1C platform (Windows)."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
from tempfile import TemporaryDirectory

from mxlbuilder import fill_document, read_document, write_document
from mxlbuilder.builder import Builder


ROOT = Path(__file__).resolve().parents[1]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--ib", type=Path, default=ROOT / "testib", help="existing test infobase")
    args = parser.parse_args()
    import win32com.client

    com = win32com.client.Dispatch("V83.COMConnector")
    conn = com.Connect(f'File="{args.ib.resolve()}";')
    examples = ROOT / "examples"
    spec = json.loads((examples / "invoice.json").read_text(encoding="utf-8"))
    data = json.loads((examples / "invoice-data.json").read_text(encoding="utf-8"))
    with TemporaryDirectory() as temp:
        path = Path(temp) / "layout.mxl"
        Builder.from_dict(spec).save(path)
        doc = conn.NewObject("ТабличныйДокумент")
        doc.Прочитать(str(path))
        result = conn.NewObject("ТабличныйДокумент")
        for area, values in [("Шапка", {"Номер": "123", "Дата": "23.12", "Покупатель": "Тест"}),
                             ("Строка", {"Товар": "Апельсин", "КоличествоТовара": "12", "Сумма": "50"}),
                             ("Итого", {"Итого": "50"})]:
            block = doc.ПолучитьОбласть(area)
            params = block.Параметры
            assert params.Количество() == len(values), area
            for key, value in values.items():
                setattr(params, key, value)
            result.Вывести(block)
        for ref, expected in {"R1C1": "Счёт № 123 от 23.12", "R2C1": "Покупатель — Тест",
                              "R4C1": "Апельсин", "R4C2": "12", "R4C3": "50", "R5C3": "50"}.items():
            actual = result.Область(ref).Текст
            assert actual == expected, (ref, actual, expected)
        filled = Path(temp) / "filled.mxl"
        write_document(fill_document(read_document(path), **data), filled)
        result.Прочитать(str(filled))
        assert result.ВысотаТаблицы == 6
        assert result.ПолучитьОбласть("Строка").ВысотаТаблицы == 2
        assert result.Область("R5C1").Текст == "Папка для документов"
        assert result.Область("R6C3").Текст == "4 500,00"
        print("OK: 1C substituted all parameters and opened the filled document.")


if __name__ == "__main__":
    main()
