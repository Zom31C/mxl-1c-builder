# Порядок установки

## 1. Требования

- **Python ≥ 3.10** и `pip`.
- Зависимости (ставятся автоматически): `lxml`, `openpyxl`, `python-docx`, `mcp`.
- **Опционально** — для верификации макетов самой платформой (`mxl_verify_platform`):
  установленная **1С:Предприятие 8.3** и зарегистрированный COM-коннектор `V83.COMConnector`
  (Windows). Без 1С работают все конвертеры, Builder, MCP и binary round-trip.

Проверка Python:

```bash
python --version    # >= 3.10
pip --version
```

## 2. Получение исходников

```bash
git clone https://github.com/Zom31C/mxl-1c-builder.git
cd mxl-1c-builder
```

## 3. Виртуальное окружение (рекомендуется)

```bash
python -m venv .venv
# Windows:
.venv\Scripts\activate
# Linux/macOS:
source .venv/bin/activate
```

## 4. Установка пакета

Из каталога проекта:

```bash
pip install -e .            # editable-режим (для разработки)
# или обычная установка:
pip install .
```

Для разработки с тестами:

```bash
pip install -e ".[dev]"     # добавляет pytest
```

После установки доступны команды `mxlbuilder` (CLI) и `mxlbuilder-server` (MCP).

## 5. Проверка установки

```bash
mxlbuilder --help
python -c "import mxlbuilder; print(mxlbuilder.__version__)"
mxlbuilder convert examples/sample.md layout.mxl
mxlbuilder inspect layout.mxl
```

## 6. Настройка MCP-клиента (для LLM)

Сервер запускается по stdio: `python -m mxlbuilder.server` (или `mxlbuilder-server`).

Пример конфигурации (`mcp-config.example.json`):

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

- **Claude Desktop**: добавьте блок `mcpServers` в `claude_desktop_config.json`
  (Settings → Developer → Edit Config). Если Python не в `PATH`, укажите полный путь
  к интерпретатору виртуального окружения в `command`.
- **OpenCode / другие MCP-клиенты**: добавьте сервер с командой `python -m mxlbuilder.server`.

Проверка: запустите `mxlbuilder serve` — сервер ожидает MCP-сообщения по stdio
(в интерактивном терминале он «молчит», это нормально). Список инструментов — [docs/MCP.md](MCP.md).

## 7. Тесты

```bash
python -m pytest tests/ -q
```

Синтетический набор (Builder, DSL, конвертеры, Word, параметры, binary round-trip строенных
макетов) проходит **без фикстур**. Корпусные тесты на реальных конфигурациях пропускаются
автоматически, если фикстуры не предоставлены (см. `tests/fixtures/README.md`).

## 8. Опционально: верификация платформой 1С (Windows)

1. Установите 1С:Предприятие 8.3 (например, `C:\Program Files\1cv8\8.3.xx\bin`).
2. Зарегистрируйте COM-коннектор (от имени пользователя):
   ```bat
   regsvr32 /n /i:user "C:\Program Files\1cv8\8.3.xx\bin\comcntr.dll"
   ```
3. Создайте файловую информационную базу (пустую) для тестов, например `D:\testib`.
4. Установите `pywin32`: `pip install pywin32`.
5. Используйте MCP-инструмент `mxl_verify_platform` или скрипт верификации, передав путь
   к базе в строке подключения `File="D:\testib";`.

> Примечание: платформенный экспорт MXL→XLSX сам по себе lossy (округляет дробные шрифты,
> не представляет несколько раскладок колонок одной сеткой, трансформирует часть объединений).
> Поэтому шрифты/объединения/multi-columnSet сверяются **binary round-trip-ом**, а не XLSX.
