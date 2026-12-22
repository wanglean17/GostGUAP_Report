# Changelog

Все заметные изменения проекта **GostGUAP Report** документируются в этом файле.

## [1.3.0] - 2026-12-23

### Добавлено
- **Автоопределение языка кода при импорте `.docx`** (`core/docx_importer.py`): функция `detect_code_language(caption, code)` определяет язык для fenced-блоков листингов по расширению файла в подписи (`.cs`, `.py`, `.cpp`, `.c`, `.js`, `.ts`, `.java`, `.sql`, `.html`, `.css`, `.json`, `.ps1`, `.sh` и др.), по явному упоминанию языка или по лёгкой эвристике кода.
- **Headless CLI** (`core/cli_runner.py`, `cli.py`, без `PySide6`): подкоманды `build`, `lint`, `bib-check`, `import-docx` и `--version` с поддержкой UTF-8, `--json`, `--strict` и кодами возврата `0 / 1 / 2`.
- **Проверка обновлений через GitHub Releases API** (`core/updater.py` на stdlib): меню **«Справка» → «Проверить обновления...»** (фоновый `QThread`, без автоматических запросов при старте) и **«О программе»**.
- **GitHub Actions CI/CD**: `.github/workflows/ci.yml` (автотесты `pytest` и smoke-проверка headless CLI) и `.github/workflows/release.yml` (quality gate `pytest`, сборка Windows-приложения через `build_exe.ps1`, `--smoke-test` и публикация релизного ZIP по тегу `v*.*.*`).
- **Перевёрстка и ГОСТ-аудит `.docx`** (этап 3/4): `core/docx_importer.py` и `ui/docx_import_dialog.py`.
- **Библиография ГОСТ Р 7.0.100-2018** (этап 2/4): `core/bibliography.py` и `ui/bibliography_dialog.py` с проверкой ссылок `[N]` и переупорядочиванием по порядку первого упоминания (п. 8.1 правил ГУАП).
- **Академический линтер, типографика и настройки ГОСТ 12/14 пт** (этап 1/4): `core/linter.py`, выбор кегля основного текста (12 / 14 пт) и выравнивания подписей таблиц (справа / слева).

### Изменено
- `APP_VERSION` повышен до `"1.3.0"`; заголовок `User-Agent` в `core/ai_client.py` теперь формируется динамически из `APP_VERSION`.
- Обновлена документация `README.md` с примерами использования CLI и описанием возможностей `v1.3.0`.

## [1.2.0]

### Добавлено
- Экстрактор PDF-методичек и конвертер `PDF → DOCX` (`core/pdf_extractor.py`, `ui/pdf_extractor_dialog.py`).
- Срезы строк кода (`file.py:15-64`), soft-wrap длинных строк, обновление исходников с диска.
- Построитель графиков по ГОСТ (`matplotlib`, 300 DPI, `core/chart_builder.py`, `ui/chart_dialog.py`).
- Офлайн-движок блок-схем ГОСТ 19.701-90 (`core/gost_flowchart.py`, `ui/flowchart_dialog.py`) и опциональный рендерер `mermaid`.
- Опциональный BYOK AI-клиент (`core/ai_client.py`) с хранением ключей через Windows DPAPI.
