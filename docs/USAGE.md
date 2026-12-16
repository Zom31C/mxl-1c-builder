# Использование

## CLI

```bash
mxlbuilder convert report.xlsx layout.mxl --area Таблица   # Excel → MXL
mxlbuilder convert form.md layout.xml                      # Markdown → Template.xml
mxlbuilder convert doc.docx layout.mxl                     # Word → MXL
mxlbuilder convert page.html layout.xml                    # HTML → XML
mxlbuilder inspect layout.mxl                              # структура: области, параметры, форматы
mxlbuilder validate layout.mxl                             # проверка ссылок палитр/областей/объединений
mxlbuilder preview layout.mxl --values '{"Сумма":"150"}'   # текстовый рендер с подстановкой
mxlbuilder build spec.json layout.mxl                      # сборка из JSON DSL
mxlbuilder add-parameters layout.mxl --auto --output out.mxl
mxlbuilder serve                                           # MCP stdio-сервер
```

Расширение выхода задаёт сериализацию: `.mxl` — бинарный MOXCEL8, `.xml` — `Template.xml`.

## Python API

```python
from mxlbuilder.builder import Builder
from mxlbuilder import read_document, write_document
from mxlbuilder.convert import from_xlsx, from_markdown, from_docx, from_html
from mxlbuilder import parameters as P

# --- Builder ---
b = Builder(columns=5)
b.font("title", face="Arial", size=14, bold=True)
b.style("header", font="title", hAlign="Center", border="Solid", backColor="#E0E0E0")
b.style("cell", border="Solid", wrap=True)
b.row([b.cell("Накладная № [Номер]", style="header", merge=4)], height=40)
b.row([b.cell(parameter="Товар"), b.cell(parameter="Сумма")])
b.area("Шапка", rows=(0, 0))
b.area("Строка", rows=(1, 1))
b.save("layout.mxl")            # или layout.xml

# --- конвертеры ---
doc = from_xlsx("price.xlsx")
write_document(doc, "price.xml")

# --- чтение и параметризация ---
doc = read_document("layout.mxl")        # .mxl или .xml (автоопределение)
P.set_parameter(doc, row=1, col=2, name="Цена")
P.add_area(doc, "Итого", rows=(2, 2))
print(P.template_parameters(doc))        # {'Шапка': [...], 'Строка': [...]}
grid = P.preview(doc, {"Сумма": "150"})  # подстановка параметров
```

### Чтение/запись обеих сериализаций

```python
from mxlbuilder.xml_mxl import read_xml, write_xml
from mxlbuilder.binary_mxl import read_binary, write_binary

doc = read_xml("Template.xml")           # побайтовая точность выгрузки
write_xml(doc, "out.xml")
data = write_binary(doc)                 # bytes MOXCEL8
doc2 = read_binary(data)
```

## JSON DSL (Builder)

Декларативное описание макета (ключи **0-based**):

```json
{
  "columns": 5,
  "defaultFont": {"face": "Arial", "size": 10},
  "fonts": {"title": {"face": "Arial", "size": 14, "bold": true}},
  "styles": {
    "header": {"font": "title", "hAlign": "Center", "border": "Solid", "backColor": "#E0E0E0"},
    "cell": {"border": "Solid", "wrap": true}
  },
  "columnWidths": {"0": 40, "1": 160, "2-4": 80},
  "rows": [
    {"height": 40, "cells": [{"text": "Накладная № [Номер]", "style": "header", "merge": 4}]},
    {"cells": [{"text": "Товар", "style": "header"}, {"text": "Сумма", "style": "header"}]},
    {"cells": [{"parameter": "Товар"}, {"parameter": "Сумма"}]}
  ],
  "areas": {"Заголовок": {"rows": [0, 0]}, "Строка": {"rows": [2, 2]}},
  "print": {"orientation": "Portrait", "paper": 9}
}
```

```python
doc = Builder.from_dict(spec).build()
```

Поддерживаются `page`-пресеты (`"A4-landscape"` / `"A4-portrait"`) и пропорциональные
ширины `"Nx"` — сумма ширин подгоняется под формат страницы. Несколько раскладок колонок —
через `columnSets` (multi-variant).

## Совместимость с DSL cc-1c-skills

Импорт/экспорт area-centric **1-based** DSL экосистемы `cc-1c-skills` (`/mxl-compile`):

```python
from mxlbuilder.dsl_cc import from_cc_dsl, to_cc_dsl
doc = from_cc_dsl(spec)        # области → строки → ячейки, param/span/rowspan/detail/template,
                               # columnSets, valueType "Number(15,3)", namedAreas, printSettings
spec2 = to_cc_dsl(doc)
```

Единицы ширины в обоих DSL — единицы MXL (1/8 символа); отличие только в базе ключей
(cc-1c-skills 1-based, собственный DSL 0-based).

## Параметры и области

- `{Имя}` в тексте ячейки → **ячейка-параметр** (`fillType=Parameter`).
- `[Имя]` в тексте → **шаблон** (`fillType=Template`, подстановка 1С).
- `P.auto_parameterize(doc)` — авто-обнаружение параметров/шаблонов.
- `P.add_area(doc, name, rows=(a, b))` / `columns=` / `rectangle=` — именованные области.
- `P.template_parameters(doc)` — карта «область → параметры» (готовая wiring-карта для кода 1С).
- `P.preview(doc, values)` — подстановка значений для проверки.

## Rich-text в ячейке (tfl)

Inline-форматирование в одной ячейке MXL (имитация Word):
`<b>жирный</>`, `<i>курсив</>`, `<u>подчёркнутый</>`, `<font Arial>`, `<fontsize 12>`,
`<color #FF0000>`, `<bgcolor #FFFF00>`. Шаблоны `[Имя]` внутри такого текста подставляются 1С.

## Lossless-правка

Точечные операции над существующим MXL/XML (остальное сохраняется):
`set_text`, `set_tfl`, `set_template`, `set_parameter`, `set_format`, `set_cell_font`,
`set_row_height`, `add_area`, `remove_area`, `rename_area`, `add_merge`, `set_column_width`,
`delete_row`, `clear_cell`, `rename_parameter`. Доступны через CLI `edit --ops файл.json`,
MCP `mxl_edit` и модуль `mxlbuilder.edit`. Для удаления строки и переноса следующих строк,
областей и объединений используйте `{"op":"delete_row","row":3,"shift":true}`.

## Заполнение из JSON

В `values` передайте общие значения. В `repeat` передайте список записей по имени области типа
`Rows`. Каждая запись создаёт копию области и переопределяет общие значения внутри неё.
Пустой список удаляет область. Даты, суммы и итог передавайте в нужном для печати виде.

```bash
mxlbuilder check-data invoice.mxl --data examples/invoice-data.json
mxlbuilder fill invoice.mxl invoice-filled.mxl --data examples/invoice-data.json
```

Значения подставляются текстом. При пропущенных параметрах файл не записывается.
Сдвиг строк ограничен для макетов с рисунками, примечаниями, сворачиваемыми группами строк
или объединениями через границу повторяемой области. Подстановка без сдвига доступна
и в таких макетах. См. [пример макета](../examples/invoice.json) и [данные](../examples/invoice-data.json).

## Word: инспекция и правка корректности

- `word_inspect` — структура Word: абзацы (стиль/текст/выравнивание/runs с форматированием),
  таблицы (ячейки/span/заливка/ширины).
- `word_edit` — правка корректности: `replace_text`, `set_paragraph_text`, `set_cell_text`,
  `add_paragraph`, `delete_paragraph`, `set_run_format`, `delete_table_row`.
- `mxl_from_word` — Word → MXL с сохранением форматирования (plain text + таблицы,
  inline-параметры/шаблоны, авто-области по заголовкам).
- `mxl_merge_words` — несколько Word-вариантов (4/5/6 колонок, разные шапки) → один MXL
  с раздельными раскладками колонок и областями с префиксом.

## MXL JSON v2 и SQLite

```bash
mxlbuilder export layout.mxl layout.json
mxlbuilder export layouts output --mode semantic
mxlbuilder export Template.xml editable.json --mode compact
mxlbuilder validate-json layout.json
mxlbuilder build layout.json restored.mxl
mxlbuilder diff layout.mxl restored.mxl
mxlbuilder from-db base.db "CommonTemplate/Счёт" layout.json
mxlbuilder from-db base.db "CommonTemplate/Счёт" layout.mxl --original
```

- `full` сохраняет модель документа, языки, типы значений, служебные блоки, группы,
  колонтитулы и ресурсы. Отдельные картинки доступны по SHA-256. В автономном файле
  есть base64, в базе байты берутся из `mxl_resources`. Поле `diagnostics.opaque`
  перечисляет блоки, для которых полностью поддерживается только перенос исходной записи.
- `compact` предназначен для правки через Builder. В ячейке остаётся один язык.
  Поле `diagnostics.omitted` перечисляет обнаруженные ограничения проекции.
- `semantic` оставляет текст, типизированные значения, параметры, объединения и области
  для поиска и анализа. Сборка такого документа отклоняется.

По умолчанию CLI и `mxl_to_json` выбирают `full`. Команда `export` для каталога обходит
вложенные `.mxl` и `Template.xml`, повторяет структуру папок и сообщает об ошибках по файлам.
Схема лежит в `src/mxlbuilder/mxl-v2.schema.json`. Координаты отсчитываются от нуля.
Поле `analysis.parameterMap` хранит все вхождения параметров в ячейках, включая
подстановки, расшифровки и параметры картинок. `analysis.areaParameters` группирует имена
по областям. После правок экспорт пересчитывает эти данные. Числа в типизированных
значениях хранятся строками, чтобы сохранить точность.

`metadata.sourceSha256` идентифицирует входной файл. `structureSha256` вычисляется по
содержимому и геометрии смысловой проекции без шрифтов и цветов. Это способ подобрать
кандидатов для сравнения. Проверяйте изменения с помощью `diff`.

`from-db` принимает внутренний путь `meta_object.path` в 1confdb-knw (схема 17).
Параметр `--original` возвращает исходные байты, включая исходный формат XML или MXL.
Без него команда восстанавливает модель по JSON и ресурсам и записывает файл по расширению.
Сохраняйте исходный формат для сложных макетов. Бинарные служебные записи и оформление
платформы могут потеряться при смене формата. Для воспроизведения исходного файла байт
в байт используйте только `--original`.

```python
from mxlbuilder import export_document, read_confdb, document_from_dict
doc = read_confdb("base.db", "CommonTemplate/Счёт")
spec = export_document(doc, "full")
restored = document_from_dict(spec)
```
