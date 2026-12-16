# mxl-1c-builder (`mxlbuilder`)

Построение макетов **MXL** (табличный документ 1С:Предприятие 8) из **Excel, Markdown, Word, HTML**
с параметрами и именованными областями. Доступен LLM через **MCP stdio-сервер**, а также как
Python-библиотека и CLI.

Реализован на Python. Формат проанализирован на реальных конфигурациях
(БП РФ, ЗУП РФ, SmallBusinessKz — ~19 000 макетов) и **подтверждён самой платформой 1С**
(чтение сгенерированных `.mxl` через COM `V83.COMConnector`).

- **Лицензия:** [MIT](LICENSE)
- **Установка:** [docs/INSTALL.md](docs/INSTALL.md)
- **Использование (CLI / Python API / DSL):** [docs/USAGE.md](docs/USAGE.md)
- **MCP-сервер для LLM (27 инструментов)** — [docs/MCP.md](docs/MCP.md)

---

## MXL JSON v2

[Экспорт, сравнение и чтение из базы 1confdb-knw](docs/USAGE.md#mxl-json-v2-и-sqlite) доступны из Python, CLI и MCP.

## Возможности

- **Чтение/запись обеих сериализаций MXL**: бинарный `.mxl` (MOXCEL8) и XML `Template.xml`
  (выгрузка конфигурации). XML-кодек **побайтово воспроизводит** платформенную выгрузку;
  при повторной записи 19 бинарных макетов совпали разобранные записи, и 1С открыла все копии.
- **Конвертеры**: Excel (openpyxl), Markdown, Word (python-docx), HTML (lxml) → MXL.
  Word — с сохранением inline-форматирования (rich-text `tfl`: bold/italic/underline/font/size/color).
- **Параметры и области**: `{Имя}` → ячейка-параметр, `[Имя]` → шаблон; авто-параметризация,
  именованные области (`Rows`/`Columns`/`Rectangle`), карта «область → параметры», preview с подстановкой.
- **Builder + JSON DSL**: декларативное описание макета (колонки, шрифты, стили, строки,
  объединения, области, печать) — удобно для LLM. Совместимость с DSL `cc-1c-skills`.
- **Несколько Word-вариантов → один MXL**: у каждого варианта своя раскладка колонок
  (`columnSets`) и области с префиксом; в 1С выводятся выборочно.
- **Lossless-правка** существующих MXL/XML точечными операциями.
- **Заполнение из JSON** поддерживает общие параметры, проверку данных и повторение именованных областей строк.
- **MCP stdio-сервер** предоставляет 27 инструментов для сборки, правки, заполнения и проверки макетов.

## Быстрый старт

```bash
pip install -e .                 # из каталога проекта (Python ≥ 3.10)
mxlbuilder convert report.xlsx layout.mxl --area Таблица
mxlbuilder inspect layout.mxl
mxlbuilder serve                 # MCP stdio-сервер для LLM
```

```python
from mxlbuilder.builder import Builder

b = Builder(columns=5)
b.font("title", face="Arial", size=14, bold=True)
b.style("header", font="title", hAlign="Center", border="Solid")
b.row([b.cell("Накладная № [Номер]", style="header", merge=4)], height=40)
b.row([b.cell(parameter="Товар"), b.cell(parameter="Сумма")])
b.area("Шапка", rows=(0, 0))
b.area("Строка", rows=(1, 1))
b.save("layout.mxl")             # или layout.xml (Template.xml)
```

Подробный порядок установки (включая настройку MCP-клиента и опциональную верификацию
платформой 1С) — в [docs/INSTALL.md](docs/INSTALL.md).

Для заполнения счёта с двумя позициями используйте [макет](examples/invoice.json) и [данные](examples/invoice-data.json).

```bash
mxlbuilder build examples/invoice.json invoice.mxl
mxlbuilder check-data invoice.mxl --data examples/invoice-data.json
mxlbuilder fill invoice.mxl invoice-filled.mxl --data examples/invoice-data.json
mxlbuilder preview invoice-filled.mxl --html invoice-filled.html
```

Для старого бинарного макета, в котором 1С не распознаёт параметры, пересоберите файл из источника.
Команда `mxlbuilder add-parameters old.mxl --auto --output repaired.mxl` даёт копию с обновлённой
авторазметкой. Результаты проверок и ограничения описаны в [отчёте ревью](REVIEW.md).

## Чем MXL отличается от xlsx / docx / html

В 1С макет MXL существует в **двух сериализациях одного документа**:

| | XML `Template.xml` | Бинарный `.mxl` (MOXCEL8) |
|---|---|---|
| Где встречается | выгрузка конфигурации (`Ext/Template.xml`) | файл `ТабличныйДокумент.Записать()` |
| Структура | XML, ns `http://v8.1c.ru/8.2/data/spreadsheet` | `MOXCEL\0` + версия + BOM + скобочная нотация значений 1С |
| Кодировка | UTF-8 BOM, CRLF, табы | UTF-8 BOM, текст `{8,1,12,{...},...}` |

**Похоже на xlsx/ODS**: сетка ячеек, палитры стилей (шрифты/форматы/линии по индексу),
объединения, именованные области, параметры печати.

**Отличия**: параметры и области — first-class сущности печатных форм
(`fillType=Parameter`/`Template`, области `Заголовок`/`ШапкаТаблицы`/`Строка`/`Итого`/`Подписи`,
выводимые `Макет.ПолучитьОбласть("Строка")` в цикле); **нет формул** (значения подставляет 1С);
локализованный текст по языкам; ячейки-поля ввода (`containsValue`/`valueType`/`controlType`);
рисунки поверх сетки. В бинарном `.mxl` имя параметра кодируется локализованным текстом
с **пустым кодом языка**.

## Архитектура

```
src/mxlbuilder/
  model.py        модель документа (Document/Row/Cell/Format/Font/Line/Merge/NamedItem/…)
  v8serial.py     токенизатор/парсер/сериализатор скобочной нотации 1С
  xml_mxl.py      чтение/запись Template.xml (побайтовая точность)
  binary_mxl.py   чтение/запись .mxl MOXCEL8 (подтверждено платформой)
  builder.py      Builder + JSON DSL
  dsl_cc.py       совместимость с DSL cc-1c-skills
  convert/        xlsx / markdown / docx / html / word (rich-text) / merge (варианты)
  parameters.py   параметры, области, preview
  fill.py         проверка данных, подстановка и повторение областей Rows
  validation.py   общая проверка структуры макета
  edit.py         lossless-правка
  preview.py      HTML-превью
  verify_xlsx.py  round-trip и платформенная верификация
  server.py       MCP stdio (27 инструментов)
  cli.py          CLI
tests/            pytest (синтетический набор; корпусные тесты — при наличии фикстур)
docs/             установка, использование, MCP
examples/         примеры DSL и quickstart
```

## Валидация

- **XML round-trip**: побайтовая идентичность на корпусе реальных конфигураций.
- **Binary round-trip** (`mxl_verify_roundtrip`, `tests/`): модель → `.mxl` → чтение →
  сравнение разрешённых форматов (шрифты/границы/цвета), текста, параметров, объединений,
  ширин. **0 расхождений**; не требует установленной 1С.
- **Платформенный конвертер MXL→XLSX** (`mxl_verify_platform`): макет загружается в реальную
  1С (COM `Прочитать`), экспортируется `Записать(XLSX)`, читается openpyxl и сверяется с моделью.
  Доказывает, что платформа принимает и корректно рендерит макет (нужна установленная 1С).

### Ограничения бинарного кодека

Кодируются: ядро оформления; цвета всех видов (`#RRGGBB`, web-палитра 140 цветов,
системные/отчётные стили, пользовательские стили конфигурации по GUID); `fillType`,
`textPlacement`, `protection`, `hidden`, `bySelectedColumns`, `markNegatives`, `indent`,
`autoIndent`, `detailsUse`, `hyperLink`, `autoMarkIncomplete`; строки формата `format`;
поля ввода `containsValue`/`valueType`/`controlType`; картинка в ячейке `pic*`;
непривязанные объединения (`r=-1`/`c=-1`); параметры, шаблоны `tfl`, области, раскладки колонок.

Оставшиеся ограничения (XML-путь `Template.xml` сохраняет их на 100% побайтово):
- **рисунки поверх сетки** (`drawing`) и **примечания** (`note`) сохраняются как исходные записи
  при повторной записи бинарника. Создание этих объектов в бинарном файле из XML или Builder ограничено.
- **пользовательские стили цвета по имени** (`style:ИмяКонфигурации`): XML хранит имя,
  бинарник — GUID стиля из метаданных конфигурации; для XML→binary нужна карта имя→GUID.

Для макетов с рисунками/примечаниями или именованными стилями конфигурации рекомендуется `Template.xml`.

## Лицензия

[MIT](LICENSE). Референс-спеки формата: `cc-1c-skills` (MIT), `azubar/SpreadSheet`.
