# MCP stdio-сервер (для LLM)

## Запуск

```bash
python -m mxlbuilder.server
# или:
mxlbuilder-server
# или через CLI:
mxlbuilder serve
```

Конфигурация MCP-клиента:

```json
{
  "mcpServers": {
    "mxlbuilder": {
      "command": "python",
      "args": ["-m", "mxlbuilder.server"]
    }
  }
}
```

Если Python не в `PATH`, укажите полный путь к интерпретатору (например, из виртуального
окружения) в `command`. Настройка клиентов — [INSTALL.md](INSTALL.md), шаг 6.

## Инструменты (22)

### Конвертация источников в MXL
| Инструмент | Назначение |
|---|---|
| `mxl_from_word` | **Word → MXL с сохранением форматирования** (rich-text `tfl`: bold/italic/underline/font/size/color inline; plain text + таблицы; границы/заливка/объединения); `{Имя}`→параметр, inline `[Имя]`→шаблон; заголовки→области |
| `mxl_merge_words` | **несколько Word-вариантов → один MXL**: у каждого своя раскладка колонок (4/5/6) и области с префиксом; выводятся выборочно |
| `mxl_from_excel` | Excel (`.xlsx`) → `.mxl`/`.xml` |
| `mxl_from_markdown` | Markdown → `.mxl`/`.xml` |
| `mxl_from_html` | HTML → `.mxl`/`.xml` |
| `mxl_from_docx` | Word (`.docx`) → `.mxl`/`.xml` (базовая конвертация) |

### Сборка и DSL
| Инструмент | Назначение |
|---|---|
| `mxl_build` | сборка из JSON DSL (0-based ключи + `page`/`Nx`/`columnSets`) |
| `mxl_to_json` / `mxl_from_json` | экспорт v2 (full, compact, semantic) и сборка full или compact |
| `mxl_from_db` | чтение макета по пути объекта в 1confdb-knw |
| `mxl_diff` | сравнение двух макетов |
| `mxl_export` | экспорт файла или каталога в JSON |
| `mxl_from_cc_dsl` / `mxl_to_cc_dsl` | **совместимость с DSL cc-1c-skills** (`/mxl-compile`): импорт/экспорт area-centric 1-based DSL, `columnSets`, `valueType`, `page`+`Nx` |

### Инспекция и правка
| Инструмент | Назначение |
|---|---|
| `mxl_inspect` | структура: области, параметры, форматы, размеры + **карта параметр→ячейки→область** |
| `mxl_edit` | Точечная правка MXL/XML. Включает `rename_parameter` с полями `old`, `new` и `delete_row` с опцией `shift`. |
| `mxl_check_data` | Проверяет общие значения и записи по именованным областям, возвращает пропущенные и лишние поля. |
| `mxl_fill` | Создаёт отдельный статический MXL/XML с общими значениями `values` и повторяемыми областями `repeat`. |
| `mxl_add_parameters` | добавить параметры/области, авто-параметризация |
| `mxl_convert` | `.mxl` ↔ `Template.xml` |
| `word_inspect` | структура Word: абзацы (стиль/текст/выравнивание/runs), таблицы (ячейки/span/заливка/ширины) |
| `word_edit` | **правка корректности Word**: replace_text/set_paragraph_text/set_cell_text/add_paragraph/delete_paragraph/set_run_format/delete_table_row |

### Превью и верификация
| Инструмент | Назначение |
|---|---|
| `mxl_preview_html` | **визуальный HTML-превью** макета (шрифты/границы/цвета/объединения/rich-text), подстановка параметров |
| `mxl_preview` | текстовый рендер с подстановкой параметров (разметка убирается) |
| `mxl_validate` | проверка ссылок палитр, областей, объединений |
| `mxl_verify_roundtrip` | binary round-trip сверка (текст/форматы/объединения/ширины), **без 1С** |
| `mxl_verify_platform` | сверка платформенным конвертером MXL→XLSX (**нужна установленная 1С** + COM) |

## Типовые маршруты

**Отредактировать существующий MXL:**
`mxl_inspect` → `mxl_edit` (точечные lossless-операции) → `mxl_validate`.

**Создать MXL из Word с сохранением форматирования:**
`word_inspect` → при необходимости `word_edit` (исправить корректность) →
`mxl_from_word` → `mxl_edit` (доделить области `ШапкаТаблицы`/`Строка`/`Итого`, уточнить
параметры) → `mxl_preview_html` / `mxl_validate`.

**Несколько Word-вариантов (4/5/6 колонок, разные шапки) в один MXL:**
`mxl_merge_words` (у каждого варианта своя раскладка `columnSet` + области с префиксом,
строки привязаны через `columnsID`) → `mxl_edit` → в 1С выводятся только области нужного варианта.

**Сборка с нуля через DSL:**
`mxl_build` (или `mxl_from_cc_dsl`) → `mxl_inspect` → `mxl_preview_html` → `mxl_verify_roundtrip`.

**Проверка платформой:**
`mxl_verify_roundtrip` (без 1С) → при установленной 1С `mxl_verify_platform` (MXL→XLSX сверка).
