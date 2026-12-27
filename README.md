# GostGUAP Report v3.0.0

Desktop-приложение для Windows 11 (Python 3.11+, PySide6), предназначенное для автоматической генерации учебных отчётов, выпускных квалификационных работ ГУАП (10 видов `.docx`), фирменных презентаций ГУАП (`.pptx`) и пакетов для защиты строго по ГОСТ 7.32-2017, ГОСТ 2.105-2019, ГОСТ Р 7.0.100-2018 и правилам оформления ГУАП (с поддержкой пользовательских титульных листов других вузов).

Приложение остаётся **100% автономным по умолчанию**: работает без интернета, без API-ключей и без установленного MS Office / LibreOffice. Внешние движки (MS Word COM, LibreOffice, Mermaid, API нейросетей, загрузка библиографии по URL/DOI, проверка обновлений) — строго опциональные расширения с мягким fallback.

## Возможности

- **Новое в v3.0.0 — Фирменные презентации ГУАП (`.pptx`), подготовка к защите, другие вузы и серия работ**:
  - **Генератор фирменных презентаций ГУАП (`.pptx`) в 2 режимах («По отчёту» / «С нуля»)** (`core/pptx_builder.py`, `core/pptx_extractor.py`, `core/pptx_markdown.py`, `ui/presentation_dialog.py`):
    - Официальный широкоформатный шаблон ГУАП 16:9 (`assets/templates/pptx/guap_16_9.pptx`), логотипы всех 12 подразделений (`assets/templates/pptx/logos/`), 9 типов слайдов (`title`, `section`, `goal_tasks`, `text_1col`, `text_2col`, `figure`, `table`, `metrics`, `closing`), скругление изображений, поддержка RU/EN и шрифтов Arial/Roboto.
    - Новый тип работы **`presentation`** с Markdown-редактором слайдов (разделитель `---`, макеты, колонки, заметки докладчика) и двухрежимной генерацией промтов («По готовому отчёту» / «С нуля»).
    - Автоматическое извлечение структуры презентации из открытого `.gostrep` / Markdown, редактирование в Мастере презентации и включение `.pptx` в пакет ВКР и ZIP для сдачи.
  - **Подготовка к защите (`N1`)** (`core/defense_prep.py`): генерация текста выступления докладчика с расчётом хронометража по слайдам и списка вероятных вопросов комиссии с опорой на отчёт/презентацию (вкладка «Подготовка к защите» в Мастере презентации).
  - **Поддержка других вузов — кастомный `.docx`-титульник в JSON-профиле (`N10`)** (`core/profiles.py`, `core/title_generator.py`, `ui/profile_editor_dialog.py`, `ui/title_dialog.py`):
    - Подключение собственного `.docx`-шаблона титульного листа к пользовательскому профилю (копирование в `data/profiles/templates/`, защита `validate_zip_archive`), генерация готового образца с тегами, инспекция плейсхолдеров и run-aware подстановка `{{title}}`, `{{student}}`, `{{group}}`, `{{teacher}}`, `{{year}}`, `{{course}}`, `{{work_type}}`, `{{work_number}}`, `{{institute}}`, `{{department}}`, `{{student_genitive}}`, `{{teacher_position}}`, `{{city}}`, `{{university}}` в абзацах, таблицах и колонтитулах.
  - **Пакетная заготовка семестра (`N14`)** (`core/semester_batch.py`, `ui/semester_batch_dialog.py`): создание серии проектов `.gostrep` по списку тем (одна тема на строку) с автонумерацией, безопасными именами файлов, каркасом ГОСТ, защитой от перезаписи и быстрым открытием (меню «Файл → Создать серию работ на семестр...» и `Ctrl+K`).
  - **Новые команды CLI**: `cli.py build-pptx` (сборка `.pptx` из `.gostrep`, `.md`, `.json` или `--demo`) и `cli.py --list-institutes` (таблица всех 12 подразделений ГУАП).
- **Новое в v2.2.0 — Умный редактор, локальный ИИ, нормоконтроль и диаграммы**:
  - **Нормоконтроль чужого `.docx` + CLI `audit`** (`core/normcontrol.py`, `ui/normcontrol_dialog.py`, `cli.py audit`): проверка полей, шрифтов/кегля/интервалов/отступов, структуры, подписей/ссылок, библиографии и брендбука ГУАП со скорингом ГОСТ, экспортом HTML и офлайн PDF-чеклиста (`PyMuPDF`) и переходом на перевёрстку.
  - **Офлайн-генератор UML и ER-диаграмм (300 DPI)** (`core/diagram_builder.py`, `ui/diagram_dialog.py`): генерация диаграмм классов из Python AST (наследование, композиция, ассоциация) и ER-диаграмм из SQL `CREATE TABLE` (`PK`/`FK`/`1..*`) с живым превью и авто-вставкой в слот.
  - **Снимки версий (Snapshots) и Diff внутри `.gostrep`** (`core/snapshots.py`, `ui/snapshots_dialog.py`): именованные снимки в `snapshots/`, цветной Unified / Side-by-Side Diff и безопасный откат с авто-бэкапом (полная обратная совместимость со старыми `.gostrep`).
  - **Упаковщик ZIP для сдачи преподавателю** (`core/submission_packer.py`, `ui/submission_dialog.py`): автоименование `Фамилия_Группа_Работа.zip`, сборка `.docx`, `.pdf`, сопутствующих бланков и очищенных исходников `src/` с учётом `.gitignore` и исключением секретов/мусора.
  - **Живое превью A4, редакторы формул/таблиц, импорт `.ipynb`, орфография и `Ctrl+K`** (`core/live_preview.py`, `core/ipynb_importer.py`, `core/spellcheck.py`, `core/doc_stats.py`, `ui/formula_dialog.py`, `ui/table_editor_dialog.py`, `ui/command_palette.py`): сплит-превью, Zen-mode (`F11`), сноски `[^1]` (`core/footnotes.py`), составные рисунки ГОСТ (`а, б, в, г`), мастер замеров (Excel/CSV → таблица + график) и инлайн-ИИ с поддержкой локальных Ollama / LM Studio и Diff-окном (`core/inline_ai.py`, `ui/ai_diff_dialog.py`).
- **Новое в v2.1.0 — Рабочий процесс, надёжность и дистрибутив Windows**:
  - **Светлая и тёмная темы оформления** (`ui/theme.py`, переключение на лету) + фирменная векторная иконка приложения и файлов `.gostrep`.
  - **Открытие `.gostrep` напрямую из Windows**: двойной клик по файлу (при установке через `Setup.exe`), аргумент командной строки (`GostGUAP_Report.exe "путь\к\проекту.gostrep"`), Drag&Drop на главное окно, автосохранение с восстановлением черновика и список «Недавние проекты» (`core/session_store.py`).
  - **Усиление безопасности и надёжности** (`core/security.py`): защита от path traversal и ZIP-бомб в `.gostrep`, SSRF-защита для опциональных сетевых запросов, безопасный парсинг XML и автоматический fallback PDF-предпросмотра с MS Word COM на LibreOffice.
  - **Перекрёстные ссылки** (`core/cross_refs.py`): автоматическая синхронизация и проверка ссылок в тексте (`рисунок N`, `таблица N`, `листинг N`, `формула (N)`, приложения).
  - **Автозаполнение библиографии по URL и DOI** (`core/bibliography.py`, опционально по клику) + **синхронизация исходников и генератор дерева проекта** (`core/project_sync.py`, `ui/tree_dialog.py`).
  - **Конвейер промтов 2.0 с пошаговым handoff** (`core/prompt_pipeline.py`), **Стартовый шаблон проекта** (`core/project_starter.py`) и встроенная **офлайн-шпаргалка ГОСТ 7.32** (`core/gost_cheatsheet.py`, `ui/cheatsheet_dialog.py`).
  - **Windows-инсталлятор (Inno Setup)** без прав администратора (`%LOCALAPPDATA%\Programs\GostGUAP Report`), ассоциация `.gostrep` в `HKCU` и файл контрольных сумм `SHA256SUMS.txt`.
- **JSON-профили оформления и официальные стили ГУАП**:
  - 3 встроенных профиля в `assets/profiles/`: `guap_lab_12` (лабораторные 12 пт), `guap_gost_14` (официальный ГОСТ 14 пт), `guap_humanities_14` (гуманитарные / экономика 14 пт).
  - Пользовательские профили в `data/profiles/`, локальные переопределения проекта (`profile_overrides`) и визуальный **Редактор профилей** (`ui/profile_editor_dialog.py`) с клонированием, импортом и экспортом `.json`.
  - Полная система официальных стилей Word ГУАП (`Основной текст`, `Заголовок раздела`, `Заголовок подраздела`, `Заголовок пункта`, `Заголовок приложения`, `Структурный элемент (содержание / без содержания)`, `Примечание`, `Подрисуночный текст`, `Название объекта, таблицы`, списки и стили `toc 1–3`).
- **10 типов работ, сопутствующие бланки и «Пакет ВКР»**:
  - Учебные работы: `lab` (лабораторная), `practice_work` (практическая), `coursework` (курсовая работа / проект), `internship` (отчёт по практике), `control_work` (контрольная работа), `essay` (реферат).
  - Выпускные квалификационные работы (4 вида): `vkr_bachelor` (бакалаврская работа), `vkr_master` (магистерская диссертация), `vkr_spec_work` (дипломная работа специалиста), `vkr_spec_project` (дипломный проект специалиста).
  - Официальные шаблоны титульных листов (`assets/templates/`, `assets/templates/vkr/`), календарный план практики, сопутствующие бланки (лист задания — вшитый в отчёт или отдельным файлом `_Задание.docx`, отзыв профильной организации, отзыв руководителя ВКР, рецензия на ВКР), автоматические склонения ФИО, автоименование файлов и пакетный экспорт всего комплекта документов в папку.
  - Отдельное окно **«Отдельный титульный лист»** и сохранение пресетов студента, преподавателей и дисциплин в `data/presets.json`.
- **Расширенная академическая разметка ГОСТ 7.32-2017**:
  - Заголовки 3-го уровня (`#### 1.1.1 Пункт`) с настраиваемой нумерацией объектов (`continuous`, `by_lab`, `by_section`).
  - Одиночные и нумерованные групповые примечания (`Примечание — ...`, `Примечания` + `1 ...`), привязка источников и примечаний к таблицам (`Источник: ...`), пояснительный `Подрисуночный текст: ...` над подписью рисунка.
  - Спецразделы `РЕФЕРАТ` (с автостатистикой `[АВТОСТАТИСТИКА РЕФЕРАТА]` через поле `NUMPAGES` и строкой ключевых слов), `ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ` и `ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ` (безрамочные 2-колоночные таблицы с ГОСТ-сортировкой А–Я / A–Z).
  - `ПРИЛОЖЕНИЕ` (`А, Б, В...` с пропуском запрещённых букв по ГОСТ 7.32, скрытым полем `TC` для 1 строки в `СОДЕРЖАНИЕ` и локальной нумерацией `Таблица А.1`, `Рисунок А.1`, `Листинг А.1`) + опциональный автоматический вынос длинных листингов кода в приложения.
- **PDF-методичка: экстрактор и конвертер `PDF → DOCX`**:
  - Офлайн-извлечение текста, таблиц и изображений из PDF-методичек в чистый Markdown с быстрой отправкой требований во вкладку «5. Промт для ИИ».
  - Прямая конвертация PDF в редактируемый `.docx` (`pdf2docx`).
- **Слоты вложений, графики, блок-схемы и редактор скриншотов**:
  - **Скриншоты**: прикрепление одного или нескольких изображений к слоту (миниатюры, вставка `Ctrl+V`, изменение порядка, автоматические `(часть 1)`, `(часть 2)`), склейка групп рисунков, автомасштабирование в `16.5 × 13.5 см`.
  - **Встроенный редактор скриншотов**: обрезка (Crop), серая рамка 0.5 pt (`#808080`), красный прямоугольник и стрелка (`#D92D20`), стек отмены (`Ctrl+Z`).
  - **Исходный код**: подсветка синтаксиса Pygments (Courier New 10 пт, 1.0, рамка `1×1`), **срезы строк** (`file.py:15-64`), **soft-wrap** длинных строк, обновление исходников с диска и автосинхронизация с проектом.
  - **Построитель графиков (`matplotlib`, 300 DPI)**: линейные, столбчатые и точечные графики по ГОСТ с предпросмотром и вставкой в слот рисунка.
  - **Блок-схемы ГОСТ 19.701-90 и диаграммы**: автономный офлайн-движок (`gost-flow` DSL + автоматическая генерация из Python AST), плюс опциональный рендеринг `mermaid` с локальным SHA-256 кэшем.
  - **Таблицы**: Markdown-таблицы, импорт из `.xlsx`, `.csv`, публичной ссылки Google Таблиц и буфера обмена.
- **Формулы LaTeX**:
  - Простые инлайн-формулы (`$O(1)$`, `$O(\log n)$`, `$N \le 800$`) → чистый Unicode Times New Roman.
  - Сложные и блочные формулы (`\frac`, `\sum`, `\sqrt`, степени/индексы, `$$...$$`) → нативный Word OMML с центрированием и нумерацией по правому краю.
- **Сборка DOCX, постобработка и предпросмотр PDF**:
  - Самодостаточный ZIP-контейнер проектов `.gostrep` (обратная совместимость с JSON v1 и ZIP v2 без `profile_id`).
  - Опциональная постобработка через MS Word COM с **PID-watchdog** (обновление `TOC` / `NUMPAGES`, разбиение длинных таблиц с «Продолжение таблицы N») и предпросмотр страниц PDF (MS Word / LibreOffice + PyMuPDF).
- **Академический линтер, библиография и round-trip импорт `.docx`**:
  - Линтер (1-е лицо, тавтологии, типографика) и идемпотентный безопасный автофикс типографики.
  - Библиография ГОСТ Р 7.0.100-2018 (18 категорий, загрузка метаданных по URL/DOI, проверка `[N]` и переупорядочивание по первому упоминанию).
  - **Round-trip перевёрстка и ГОСТ-аудит `.docx`**: распознавание официальных стилей ГУАП, заголовков H1–H3, примечаний, источников таблиц, подрисуночного текста, Реферата, безрамочных таблиц терминов/сокращений, приложений с буквенными подписями (`Таблица А.1`, `Рисунок А.1`, `Листинг А.1`) и автоопределение 25+ языков кода.
- **Двухрежимная вкладка 5 («Промт для ИИ / Генерация»)**:
  - Режим конструктора системного промта и пошагового конвейера (handoff, синхронизирован с текущим профилем и типом работы, включая структуру ВКР) и опциональный режим прямой BYOK-генерации через OpenAI-совместимые API и нативный Google Gemini API.
  - Защищённое локальное хранение API-ключа через **Windows DPAPI** в `%LOCALAPPDATA%\GostGUAP_Report\ai_config.json` (ключ никогда не попадает в `.gostrep` и логи).
- **Расширенный Headless CLI (`cli.py`) и проверка обновлений**:
  - Полностью автономный CLI без `PySide6` с поддержкой профилей (`--profile`), всех 10 типов работ (`--doc-type`), пакетного экспорта комплектов (`--export-bundle`), информационных списков (`--list-profiles`, `--list-doc-types`), линтера, библиографии и перевёрстки `.docx`.
  - Меню **«Справка» → «Проверить обновления...»** (запрос к GitHub Releases API строго по клику пользователя, с fallback на веб-редирект при HTTP 403/429).

## Структура проекта

```text
GostGUAP_Report/
├── main.py                      # Точка входа GUI-приложения (+ --smoke-test и открытие .gostrep)
├── cli.py                       # Точка входа headless CLI (без PySide6)
├── run_gostguap.bat             # Быстрый запуск из .venv (Windows)
├── build_exe.ps1                # Сборка .exe, portable ZIP, Setup.exe (Inno Setup) и SHA256SUMS.txt
├── CHANGELOG.md                 # История изменений
├── requirements.txt             # Зависимости Python
├── installer/
│   └── GostGUAP_Report.iss      # Скрипт инсталлятора Windows (Inno Setup 6, per-user, ассоциация .gostrep)
├── .github/workflows/           # CI (pytest + CLI smoke) и Release (ZIP + Setup.exe + SHA256SUMS.txt)
├── assets/
│   ├── title_template.docx      # Базовый бланк титульного листа (лабораторная / практическая)
│   ├── icons/                   # Фирменные иконки app_icon.{svg,ico}, gostrep_file.{svg,ico} и SVG для тем
│   ├── profiles/                # Встроенные JSON-профили (guap_lab_12, guap_gost_14, guap_humanities_14)
│   └── templates/               # Шаблоны титульников, бланков (vkr/) и презентаций ГУАП (pptx/ + logos/)
├── core/
│   ├── version.py               # Единая константа версии (APP_VERSION = "3.0.0")
│   ├── models.py                # Модели данных (TitleData, ReportDocument, ProjectDraft, ReportOptions, BlockType)
│   ├── paths.py                 # Разрешение путей (Python и PyInstaller _MEIPASS)
│   ├── security.py              # Защита от path traversal, ZIP-бомб, SSRF и небезопасного XML
│   ├── session_store.py         # Автосохранение, восстановление, «Недавние проекты» и настройки UI
│   ├── profiles.py              # Менеджер и валидатор JSON-профилей оформления (StyleProfile, ProfileManager)
│   ├── doc_types.py             # Реестр 10 типов работ, метаданные, склонения ФИО и генератор имён файлов
│   ├── blank_generator.py       # Генерация сопутствующих бланков (задания, отзывы, рецензия ВКР)
│   ├── presets.py               # Хранение пресетов (data/presets.json)
│   ├── project_io.py            # Сохранение/загрузка проектов .gostrep (ZIP v2 + legacy JSON v1)
│   ├── title_generator.py       # Заполнение титульных листов для всех 10 типов работ
│   ├── parser.py                # Парсер Markdown (H1–H3, примечания, Реферат, термины, приложения, срезы)
│   ├── cross_refs.py            # Поиск, валидация и перенумерация перекрёстных ссылок
│   ├── project_sync.py          # Синхронизация исходников и генерация дерева проекта
│   ├── project_starter.py       # Генератор стартовых шаблонов отчёта
│   ├── prompt_pipeline.py       # Пошаговый конвейер промтов 2.0 (handoff, подмена разделов)
│   ├── gost_cheatsheet.py       # Офлайн-справочник правил ГОСТ 7.32-2017 / ГУАП
│   ├── pdf_extractor.py         # Извлечение текста/таблиц из PDF-методичек и конвертер PDF -> DOCX
│   ├── tables_import.py         # Импорт .xlsx / .csv / Google Sheets / буфер обмена
│   ├── chart_builder.py         # Построитель графиков по ГОСТ (matplotlib, 300 DPI)
│   ├── gost_flowchart.py        # Офлайн-движок блок-схем ГОСТ 19.701-90 + Python AST -> DSL
│   ├── mermaid_renderer.py      # Опциональный рендерер Mermaid с локальным кэшем
│   ├── formula_omml.py          # Конвертер LaTeX -> Unicode / Word OMML
│   ├── code_highlighter.py      # Подсветка синтаксиса кода (Pygments) + soft-wrap
│   ├── validator.py             # Pre-flight проверка отчёта с учётом профиля, типа работы и ссылок
│   ├── docx_builder.py          # Сборщик .docx со стилями ГУАП и пакетный экспорт ВКР (export_vkr_bundle)
│   ├── office_backend.py        # Опциональная постобработка MS Word COM (PID-watchdog) + fallback LibreOffice
│   ├── pdf_preview.py           # Рендеринг миниатюр и страниц PDF (PyMuPDF)
│   ├── linter.py                # Академический линтер и безопасный автофикс типографики
│   ├── bibliography.py          # Конструктор, автозаполнение URL/DOI и валидатор ГОСТ Р 7.0.100-2018
│   ├── docx_importer.py         # Round-trip импортер .docx (стили ГУАП) и ГОСТ-аудитор
│   ├── cli_runner.py            # Headless CLI runner (build / lint / bib-check / import-docx / audit / build-pptx)
│   ├── normcontrol.py           # Нормоконтроль чужого .docx + экспорт HTML/PDF чеклиста
│   ├── diagram_builder.py       # Офлайн-генератор UML (Python AST) и ER (SQL) диаграмм 300 DPI
│   ├── snapshots.py             # Снимки версий (Snapshots) и Diff внутри .gostrep
│   ├── submission_packer.py     # Сборка ZIP-архива для сдачи преподавателю (без секретов/мусора)
│   ├── pptx_builder.py          # Сборщик фирменных презентаций ГУАП (.pptx, 12 подразделений, 9 макетов)
│   ├── pptx_extractor.py        # Автоизвлечение структуры презентации из отчёта (.gostrep / .md)
│   ├── pptx_markdown.py         # Парсер и сериализатор Markdown-слайдов (тип работы presentation)
│   ├── defense_prep.py          # Подготовка к защите: речь докладчика, хронометраж и вопросы комиссии
│   ├── semester_batch.py        # Пакетная заготовка серии проектов .gostrep на семестр (N14)
│   ├── updater.py               # Проверка обновлений через GitHub Releases API (stdlib + fallback)
│   ├── prompt_builder.py        # Конструктор системного промта (синхронизирован с профилем и типом работы)
│   └── ai_client.py             # Опциональный BYOK AI-клиент + Windows DPAPI хранилище ключей
├── ui/
│   ├── theme.py                 # Тёмная и светлая темы Fusion + QSS
│   ├── title_widget.py          # Форма титульного листа, выбора типа работы, профиля, метаданных и пресетов
│   ├── title_dialog.py          # Отдельное окно титульного листа
│   ├── profile_editor_dialog.py # Визуальный редактор JSON-профилей оформления
│   ├── assets_panel.py          # Карточки вложений (рисунки, код, таблицы, графики, блок-схемы)
│   ├── screenshot_editor.py     # Встроенный редактор скриншотов (Crop, рамка 0.5 pt, аннотации)
│   ├── chart_dialog.py          # Диалог построения графиков (matplotlib)
│   ├── flowchart_dialog.py      # Диалог создания блок-схем ГОСТ 19.701-90 (DSL + Python AST)
│   ├── bibliography_dialog.py   # Конструктор библиографии ГОСТ Р 7.0.100-2018 (+ URL/DOI)
│   ├── docx_import_dialog.py    # Диалог перевёрстки и ГОСТ-аудита .docx
│   ├── pdf_extractor_dialog.py  # Диалог «PDF-методичка» (экстрактор Markdown и PDF -> DOCX)
│   ├── pdf_preview_widget.py    # Панель миниатюр и просмотрщик страниц PDF
│   ├── ai_settings_dialog.py    # Диалог настройки API нейросети (BYOK + проверка подключения)
│   ├── prompt_tab.py            # Двухрежимная вкладка конвейера промтов и генерации черновика через API
│   ├── cheatsheet_dialog.py     # Окно офлайн-шпаргалки ГОСТ 7.32
│   ├── tree_dialog.py           # Диалог генерации дерева проекта
│   ├── presentation_dialog.py   # Мастер презентации ГУАП (.pptx) и подготовки к защите
│   ├── semester_batch_dialog.py # Диалог пакетной заготовки серии работ на семестр
│   └── main_window.py           # Главное окно приложения
├── tests/                       # Автотесты pytest
└── data/                        # Пользовательские профили, пресеты, скриншоты, кэш (создаётся автоматически)
```

## Установка и быстрый запуск (Windows)

### Вариант 1: Готовый установщик или Portable-архив (GitHub Releases)

На странице [Releases](https://github.com/wanglean17/GostGUAP_Report/releases) доступны:
- **`GostGUAP_Report-v3.0.0-win64-Setup.exe`** — стандартный установщик Windows (Inno Setup), не требующий прав администратора: устанавливает приложение в `%LOCALAPPDATA%\Programs\GostGUAP Report`, создаёт ярлык в меню «Пуск» (и опционально на рабочем столе) и регистрирует ассоциацию файлов `.gostrep` в ветке текущего пользователя (`HKCU`). При обновлении или удалении пользовательская папка `data\` сохраняется.
- **`GostGUAP_Report-v3.0.0-win64.zip`** — портативная версия без установки (распакуйте в любую папку с правами записи и запустите `GostGUAP_Report.exe`).
- **`SHA256SUMS.txt`** — контрольные суммы SHA-256 для проверки целостности загруженных файлов.

### Вариант 2: Запуск из исходников

Запустите двойным кликом или из терминала:

```bat
run_gostguap.bat
```

Если виртуальное окружение `.venv` ещё не создано, скрипт автоматически создаст его и установит зависимости из `requirements.txt`, после чего запустит приложение.

### Ручной запуск из PowerShell

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe main.py
```

Открыть готовый проект `.gostrep` сразу при запуске:

```powershell
.\GostGUAP_Report.exe "C:\Путь к проекту\Мой отчёт.gostrep"
```

## Сборка автономного Windows-приложения (.exe и Setup.exe)

Выполните в PowerShell из корня проекта:

```powershell
powershell -ExecutionPolicy Bypass -File .\build_exe.ps1
```

Скрипт при необходимости установит `PyInstaller` в `.venv`, соберёт оптимизированную автономную папку, упакует портативный `.zip`, при наличии локально установленного **Inno Setup 6 (`ISCC.exe`)** соберёт `Setup.exe` (иначе аккуратно пропустит шаг установщика) и сформирует `SHA256SUMS.txt`:

```text
dist\GostGUAP_Report\GostGUAP_Report.exe
dist\GostGUAP_Report-v3.0.0-win64.zip
dist\GostGUAP_Report-v3.0.0-win64-Setup.exe   (при наличии Inno Setup / в GitHub Actions)
dist\SHA256SUMS.txt
```

Пользовательские профили (`data\profiles\`), пресеты, вставленные/отредактированные скриншоты и импортированные таблицы в собранной версии сохраняются в папку `data\` рядом с `GostGUAP_Report.exe`, а настройки API и зашифрованный ключ — в `%LOCALAPPDATA%\GostGUAP_Report\ai_config.json`. Все шаблоны, иконки и встроенные профили из `assets\` упакованы внутрь сборки.

## Безопасность и Windows SmartScreen

При первом запуске `GostGUAP_Report-v3.0.0-win64-Setup.exe` или `GostGUAP_Report.exe` Windows может показать синее окно **Windows Defender SmartScreen («Windows защитила ваш компьютер» / «Неизвестный издатель»)**.

### Почему появляется предупреждение
- GostGUAP Report — независимый некоммерческий open-source проект и на текущем этапе распространяется **без платного коммерческого EV-сертификата подписи кода**.
- Для новых неподписанных `.exe` SmartScreen показывает предупреждение по умолчанию, пока файл не накопит достаточную репутацию среди пользователей Windows. Это **не означает**, что файл содержит вредоносный код.

### Как убедиться в подлинности и безопасности файла
1. **Сверьте контрольную сумму SHA-256** с файлом `SHA256SUMS.txt` из соответствующего релиза GitHub:
   ```powershell
   Get-FileHash .\GostGUAP_Report-v3.0.0-win64-Setup.exe -Algorithm SHA256
   Get-FileHash .\GostGUAP_Report-v3.0.0-win64.zip -Algorithm SHA256
   ```
   Сравните полученный хэш (без учёта регистра) со строкой в `SHA256SUMS.txt`.
2. **Прозрачная сборка из исходного кода**: официальные релизные артефакты собираются автоматически в облаке из открытого кода через [GitHub Actions Release workflow](https://github.com/wanglean17/GostGUAP_Report/actions/workflows/release.yml) (файл `.github/workflows/release.yml`). Вы также можете собрать `.exe` самостоятельно на своём ПК командой `.\build_exe.ps1`.
3. **Независимая проверка на VirusTotal**: загрузите скачанный файл или проверьте его SHA-256 хэш на [virustotal.com](https://www.virustotal.com/).
4. **Запуск после проверки**: в окне SmartScreen нажмите **«Подробнее» (More info)** → **«Выполнить в любом случае» (Run anyway)**.

### Снижение ложных срабатываний и планы по подписи кода
- Если Microsoft Defender или SmartScreen выдал ложное срабатывание, файл можно отправить на ручную проверку в [Microsoft Security Intelligence (Submit a file for malware analysis)](https://www.microsoft.com/en-us/wdsi/filesubmission) — выберите категорию **Software developer** / **Home user** и укажите, что это ложное срабатывание (False Positive).
- В дорожной карте проекта запланировано подключение бесплатной open-source подписи кода через [SignPath Foundation](https://signpath.org/) для полностью автоматического подписания релизов из GitHub Actions.

## Headless CLI (`cli.py`)

Приложение можно запускать без графического интерфейса (для пакетной обработки и CI):

```powershell
# Версия и справочные списки профилей / типов работ / подразделений ГУАП
.\.venv\Scripts\python.exe cli.py --version
.\.venv\Scripts\python.exe cli.py --list-profiles
.\.venv\Scripts\python.exe cli.py --list-doc-types
.\.venv\Scripts\python.exe cli.py --list-institutes

# Сборка .docx из .md или .gostrep с выбором профиля и типа работы
.\.venv\Scripts\python.exe cli.py build report.md -o out\report.docx --profile guap_gost_14 --doc-type coursework --strict
.\.venv\Scripts\python.exe cli.py build project.gostrep -o out\report.docx --profile path\to\custom_profile.json

# Пакетный экспорт комплекта ВКР (ПЗ + Задание + Отзыв руководителя + Рецензия) в папку
.\.venv\Scripts\python.exe cli.py build vkr.md --title-json title.json --profile guap_gost_14 --doc-type vkr_master --export-bundle dist_vkr\

# Академический линтер, валидатор и безопасный автофикс типографики
.\.venv\Scripts\python.exe cli.py lint report.md --fix --json --strict

# Проверка и переупорядочивание библиографии ГОСТ Р 7.0.100-2018
.\.venv\Scripts\python.exe cli.py bib-check report.md --reorder -o report_sorted.md

# Перевёрстка и ГОСТ-аудит произвольного .docx с указанием целевого профиля
.\.venv\Scripts\python.exe cli.py import-docx old.docx --profile guap_gost_14 --out-md extracted.md --audit-out audit.md --rebuild-docx clean.docx

# Нормоконтроль чужого .docx с экспортом HTML и PDF чеклиста (офлайн)
.\.venv\Scripts\python.exe cli.py audit report.docx --profile guap_gost_14 --html checklist.html --pdf checklist.pdf --json --strict

# Сборка фирменной презентации ГУАП (.pptx) из .gostrep, .md, .json или встроенного демо
.\.venv\Scripts\python.exe cli.py build-pptx --demo -o out\demo_guap.pptx --institute i04 --lang ru
.\.venv\Scripts\python.exe cli.py build-pptx project.gostrep -o out\defense.pptx --slides 12 --institute i04
```

Коды возврата: `0` — успех, `1` — ошибки валидации в режиме `--strict`, `2` — ошибки аргументов или ввода-вывода.

## Запуск автотестов

```powershell
$env:QT_QPA_PLATFORM="offscreen"
.\.venv\Scripts\python.exe -m pytest -q
```
