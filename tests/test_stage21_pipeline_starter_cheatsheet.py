"""Автотесты этапа 2.1-3: Пайплайн промтов 2.0 (U5), Мастер старта (U6) и Шпаргалка ГОСТ (N12)."""

from __future__ import annotations

import ast
import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PySide6.QtWidgets import QApplication

from core.ai_client import AIGenerationResult
from core.gost_cheatsheet import (
    get_cheatsheet_entries,
    list_cheatsheet_categories,
    search_cheatsheet,
)
from core.linter import lint_markdown_report
from core.models import BlockType, ReportOptions
from core.parser import parse_markdown
from core.project_starter import (
    ProjectStarterParams,
    build_project_starter_prompt,
    merge_starter_into_markdown,
    parse_project_starter_response,
)
from core.prompt_builder import PromptParams, build_prompt
from core.prompt_pipeline import (
    PipelineParams,
    build_pipeline_step_prompt,
    collect_pipeline_issues,
    extract_chapters_from_plan,
    extract_handoff_summary,
    replace_section_in_markdown,
)
from core.validator import IssueLevel, validate_report
from ui.main_window import MainWindow


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if not isinstance(app, QApplication):
        app = QApplication([])
    return app


def _make_window(tmp_path: Path) -> MainWindow:
    return MainWindow(
        presets_path=tmp_path / "presets.json",
        recent_projects_path=tmp_path / "recent.json",
        ui_settings_path=tmp_path / "ui_settings.json",
        autosave_path=tmp_path / "autosave" / "draft.gostrep",
        enable_autosave_recovery_prompt=False,
    )


# ---------------------------------------------------------------------------
# 0. Инвариант архитектуры (нет PySide6 в core/) и синхронизация prompt_builder
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    "rel_path",
    [
        "core/prompt_builder.py",
        "core/prompt_pipeline.py",
        "core/project_starter.py",
        "core/gost_cheatsheet.py",
    ],
)
def test_new_core_modules_have_no_pyside6_imports(rel_path: str) -> None:
    root = Path(__file__).resolve().parent.parent
    source = (root / rel_path).read_text(encoding="utf-8")
    tree = ast.parse(source, filename=rel_path)
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                assert not alias.name.startswith("PySide6"), f"PySide6 in {rel_path}"
        elif isinstance(node, ast.ImportFrom):
            mod = node.module or ""
            assert not mod.startswith("PySide6"), f"PySide6 in {rel_path}"


@pytest.mark.parametrize(
    ("doc_type", "prompt_mode", "submode"),
    [
        ("lab", "express", "chapter"),
        ("essay", "express", "chapter"),
        ("coursework", "project", "chapter"),
        ("vkr_bachelor", "project", "ide_agent"),
    ],
)
def test_prompt_builder_synced_with_v21_xrefs_and_guap_brand(
    doc_type: str, prompt_mode: str, submode: str
) -> None:
    text = build_prompt(
        PromptParams(
            doc_type=doc_type,
            prompt_mode=prompt_mode,
            project_submode=submode,
            discipline="Программная инженерия",
            topic="Разработка модуля отчётности",
        )
    )
    assert "{#id}" in text
    assert "[рис:id]" in text
    assert "[табл:id]" in text
    assert "[лист:id]" in text
    assert "[форм:id]" in text
    assert "[прил:id]" in text
    assert "[разд:id]" in text
    assert "Университет ГУАП" in text
    assert "в ГУАПе" in text


# ---------------------------------------------------------------------------
# 1. U5: Поэтапный пайплайн промтов (4 шага) и авто-сводка Handoff
# ---------------------------------------------------------------------------


_SAMPLE_REPORT_FOR_HANDOFF = """\
## ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ

| Термин | Определение |
|---|---|
| Индекс | структура данных для ускорения поиска |
| Парсер | модуль синтаксического разбора |

## 1 Анализ предметной области {#sec_analysis}

В таблице [табл:tbl_analog] приведено сравнение аналогов, а на рисунке [рис:fig_arch] показана схема.

Таблица 1 – Сравнение аналогов {#tbl_analog}
| Система | Лицензия |
|---|---|
| Аналог А | MIT |

[ВСТАВИТЬ СКРИНШОТ — Рисунок 1]
*Что должно быть на скриншоте:* схема архитектуры
Рисунок 1 – Архитектура решения {#fig_arch}

## 2 Проектирование модуля {#sec_design}

В листинге [лист:lst_core] приведён обработчик, а расчёт выполняется по формуле ([форм:eq_score]).

Листинг 1 – Базовый обработчик {#lst_core}
```python
def run(x: int) -> int:
    return x + 1
```

$$ S = x + 1 $$ {#eq_score}

Итогом проектирования является модульная архитектура с разделением бизнес-логики и интерфейса.
"""


def test_u5_extract_handoff_summary_and_char_limit() -> None:
    summary = extract_handoff_summary(_SAMPLE_REPORT_FOR_HANDOFF, max_chars=2400)
    assert not summary.is_empty
    assert any("Анализ предметной области" in h for h in summary.headings)
    assert any("Проектирование модуля" in h for h in summary.headings)

    anchor_ids = {aid for _p, aid, _l in summary.anchors}
    assert {"sec_analysis", "tbl_analog", "fig_arch", "sec_design", "lst_core", "eq_score"} <= anchor_ids
    assert any("Индекс" in t for t in summary.terms)
    assert any("Парсер" in t for t in summary.terms)
    assert summary.figures
    assert summary.tables
    assert summary.listings
    assert summary.formulas
    assert "модульная архитектура" in summary.last_chapter_digest

    compact = summary.to_prompt_text(max_chars=380)
    assert len(compact) <= 380

    empty_summary = extract_handoff_summary("")
    assert empty_summary.is_empty
    assert "нет написанных разделов" in empty_summary.to_prompt_text()


def test_u5_all_four_pipeline_steps_and_real_issues() -> None:
    base_params = PipelineParams(
        prompt_params=PromptParams(
            doc_type="coursework",
            discipline="Базы данных",
            topic="Система учёта заявок",
            requirements="Использовать PostgreSQL и индексы B-Tree.",
        ),
        profile_name="ГУАП ГОСТ 14 пт",
        step1_answers="1. Стек: Python + PostgreSQL.\n2. Замеры на 50 000 строк.",
        approved_plan="## 1 Анализ {#sec_1}\n## 2 Проектирование {#sec_2}\n## 3 Тестирование {#sec_3}",
        target_chapter="Глава 3: Тестирование",
    )

    p1 = build_pipeline_step_prompt(1, base_params)
    assert "Шаг 1 из 4" in p1
    assert "НЕ пиши сейчас текст отчёта" in p1
    assert "5–8" in p1
    assert "ГУАП ГОСТ 14 пт" in p1

    p2 = build_pipeline_step_prompt(2, base_params)
    assert "Шаг 2 из 4" in p2
    assert "НЕ пиши полный текст" in p2
    assert "Python + PostgreSQL" in p2
    assert "{#id}" in p2

    p3 = build_pipeline_step_prompt(3, base_params, markdown_text=_SAMPLE_REPORT_FOR_HANDOFF)
    assert "Шаг 3 из 4" in p3
    assert "Глава 3: Тестирование" in p3
    assert "УТВЕРЖДЁННЫЙ ПЛАН" in p3
    assert "АВТО-СВОДКА HANDOFF" in p3
    assert "[табл:tbl_analog]" in p3
    assert "модульная архитектура" in p3

    flawed_md = (
        "## 1 Вводная часть\n\n"
        "Мы разработали модуль в Университете ГУАП и проверили его в ГУАПе. "
        "На рисунке [рис:missing_fig] показан результат.\n"
    )
    issues = collect_pipeline_issues(flawed_md, doc_type="coursework")
    assert issues.total_count >= 3
    assert any(i.rule_id == "guap_brand" for i in issues.lint_issues)
    assert any(i.rule_id == "first_person" for i in issues.lint_issues)
    assert any("missing_fig" in v.message for v in issues.validation_issues)

    p4 = build_pipeline_step_prompt(4, base_params, markdown_text=flawed_md)
    assert "Шаг 4 из 4" in p4
    assert "missing_fig" in p4
    assert "guap_brand" in p4
    assert "first_person" in p4


def test_u5_extract_chapters_and_replace_section() -> None:
    plan = (
        "## ВВЕДЕНИЕ {#intro}\n"
        "## 1 Анализ предметной области {#ch1}\n"
        "## 2 Проектирование {#ch2}\n"
        "- Рисунок 1 – Схема\n"
    )
    chapters = extract_chapters_from_plan(plan)
    assert chapters == ["ВВЕДЕНИЕ", "1 Анализ предметной области", "2 Проектирование"]

    doc_md = "## 1 Анализ\n\nСтарый текст.\n\n## 2 Реализация\n\nКод.\n"
    updated, replaced = replace_section_in_markdown(
        doc_md, "## 1 Анализ\n\nОбновлённый текст анализа."
    )
    assert replaced is True
    assert "Обновлённый текст анализа." in updated
    assert "Старый текст." not in updated
    assert "## 2 Реализация" in updated

    appended, was_rep = replace_section_in_markdown(doc_md, "## 3 Тестирование\n\nНовые тесты.")
    assert was_rep is False
    assert "## 3 Тестирование" in appended
    assert "## 2 Реализация" in appended


# ---------------------------------------------------------------------------
# 2. U6: Мастер старта проекта (промт, парсер, перенос в проект)
# ---------------------------------------------------------------------------


def test_u6_starter_prompt_parser_and_intro_merge() -> None:
    prompt = build_project_starter_prompt(
        ProjectStarterParams(
            doc_type="vkr_bachelor",
            discipline="Программная инженерия",
            stack_and_skills="Python, PySide6, SQLite",
            difficulty_level="advanced",
            wishes="Автономная работа без интернета",
        )
    )
    assert "5–7" in prompt
    assert "Продвинутый" in prompt
    assert "Python, PySide6, SQLite" in prompt
    assert "Объект исследования" in prompt
    assert "Предмет исследования" in prompt

    ai_reply = """\
## Предлагаемые темы (5–7 вариантов)
1. **Автоматизированная система вёрстки отчётов по ГОСТ** — трудоёмкость: ~60 ч; стек: Python, PySide6
2. **Анализатор качества библиографических ссылок** — трудоёмкость: ~45 ч; стек: Python, lxml

## Рекомендуемая формулировка для титульного листа и введения
- **Тема:** Автоматизированная система вёрстки учебных отчётов по ГОСТ
- **Цель:** Разработка автономного настольного приложения для генерации отчётов в формате DOCX строго по ГОСТ 7.32-2017.
- **Объект исследования:** Процесс подготовки и нормоконтроля учебной технической документации в вузе.
- **Предмет исследования:** Методы и программные средства автоматизированного преобразования Markdown в стилизованный документ DOCX.
- **Задачи:**
  1. Проанализировать требования ГОСТ 7.32-2017 и существующие аналоги;
  2. Спроектировать архитектуру парсера, валидатора и сборщика DOCX;
  3. Реализовать графический интерфейс и автономный CLI;
  4. Провести тестирование и оценку сокращения трудоёмкости.

## Пошаговый план разработки
1. Прототип парсера и сборщика
2. Интеграция интерфейса и автотестов
"""
    parsed = parse_project_starter_response(ai_reply)
    assert parsed.has_core_fields
    assert parsed.topic == "Автоматизированная система вёрстки учебных отчётов по ГОСТ"
    assert "автономного настольного приложения" in parsed.goal
    assert "нормоконтроля" in parsed.research_object
    assert "преобразования Markdown" in parsed.research_subject
    assert len(parsed.tasks) == 4
    assert len(parsed.suggested_topics) == 2
    assert parsed.suggested_topics[0].effort == "~60 ч"
    assert len(parsed.dev_plan) == 2

    # Альтернативный Markdown-вариант (заголовки ### и маркированный список задач)
    alt_reply = """\
### Тема работы
Система мониторинга энергопотребления

### Цель исследования
Снижение пиковой нагрузки на лабораторные стенды.

### Объект
Инфраструктура лабораторных стендов.

### Предмет
Алгоритмы прогнозирования потребления энергии.

### Задачи исследования
- Собрать датасет телеметрии
- Обучить модель прогнозирования
- Проверить точность прогноза
"""
    alt = parse_project_starter_response(alt_reply)
    assert alt.topic == "Система мониторинга энергопотребления"
    assert "Снижение пиковой нагрузки" in alt.goal
    assert "лабораторных стендов" in alt.research_object
    assert "прогнозирования" in alt.research_subject
    assert len(alt.tasks) == 3

    merged = merge_starter_into_markdown(
        "## ВВЕДЕНИЕ\n\nОбоснуйте актуальность темы, сформулируйте цель и задачи курсовой работы.\n\n## 1 Анализ\n\nТекст.\n",
        parsed,
    )
    assert "Объектом исследования является" in merged
    assert "Предметом исследования являются" in merged
    assert "Целью работы является" in merged
    assert "1. Проанализировать требования ГОСТ 7.32-2017" in merged
    assert "## 1 Анализ" in merged


def test_u6_project_starter_numbered_and_composite_headings() -> None:
    """Регрессия QA v2.1.0: нумерованные (### 1. ...) и составные (Объект и предмет / Цель и задачи) заголовки."""
    reply = """\
### 1. Варианты тем
1. **Система учёта лабораторного оборудования** — трудоёмкость: ~40 ч; стек: Python, PySide6, PostgreSQL.
2. **АРМ лаборанта с генерацией актов** — трудоёмкость: ~30 ч; стек: Python, SQLite.

### 2. Рекомендуемая тема
**Разработка информационной системы учёта лабораторного оборудования**

### 3. Цель и задачи работы
- **Цель:** повышение точности учёта лабораторного оборудования за счёт автоматизации.
- **Задачи:**
  1. Провести анализ предметной области.
  2. Спроектировать схему базы данных.
  3. Реализовать графический интерфейс и тестирование.

### 4. Объект и предмет исследования
- **Объект исследования:** процесс инвентаризации лабораторного оборудования.
- **Предмет исследования:** методы и программные средства автоматизации учёта.

### 5. План разработки (по этапам)
- **Этап 1:** Проектирование архитектуры и БД.
- **Этап 2:** Реализация модулей и тестирование.
"""
    res = parse_project_starter_response(reply)
    assert res.topic == "Разработка информационной системы учёта лабораторного оборудования"
    assert res.goal == "повышение точности учёта лабораторного оборудования за счёт автоматизации."
    assert res.research_object == "процесс инвентаризации лабораторного оборудования."
    assert res.research_subject == "методы и программные средства автоматизации учёта."
    assert len(res.tasks) == 3
    assert len(res.suggested_topics) == 2
    assert len(res.dev_plan) == 2


# ---------------------------------------------------------------------------
# 3. N12: Офлайн-шпаргалка ГОСТ ГУАП и валидация ВСЕХ примеров
# ---------------------------------------------------------------------------


def test_n12_cheatsheet_search_and_categories() -> None:
    cats = list_cheatsheet_categories()
    entries = get_cheatsheet_entries()
    assert len(cats) >= 10
    assert len(entries) >= 11

    # Регистронезависимый поиск
    res_xref = search_cheatsheet("КРОСС-ССЫЛКИ")
    assert any(e.id == "cross_references" for e in res_xref)

    res_flow = search_cheatsheet("gost-flow")
    assert any(e.id == "gost_flowchart" for e in res_flow)

    res_brand = search_cheatsheet("ГУАП", category="Стиль и брендбук ГУАП")
    assert len(res_brand) == 1
    assert res_brand[0].id == "style_guap_brandbook"

    # Пустой запрос возвращает всё
    assert len(search_cheatsheet("")) == len(entries)


def test_n12_every_cheatsheet_example_passes_parser_validator_and_linter(
    tmp_path: Path,
) -> None:
    dummy_img = tmp_path / "ui.png"
    dummy_img.write_bytes(b"\x89PNG\r\n\x1a\n")
    dummy_py = tmp_path / "config.py"
    dummy_py.write_text("\n".join(f"PARAM_{i} = {i}" for i in range(1, 35)), encoding="utf-8")

    for entry in get_cheatsheet_entries():
        pr = parse_markdown(entry.example_md)
        assert pr.warnings == [], f"Parser warnings in {entry.id}: {pr.warnings}"
        assert pr.document.blocks, f"No parsed blocks in {entry.id}"

        assets: dict[str, list[str]] = {}
        for slot in pr.document.slots:
            if slot.kind == BlockType.FIGURE:
                assets[slot.slot_id] = [str(dummy_img)]
            else:
                assets[slot.slot_id] = [str(dummy_py)]

        opts = ReportOptions(include_references=bool(pr.document.references))
        issues = validate_report(
            pr.document,
            assets=assets,
            options=opts,
            raw_markdown=entry.example_md,
        )
        errors = [i for i in issues if i.level == IssueLevel.ERROR]
        warnings = [i for i in issues if i.level == IssueLevel.WARNING]
        assert errors == [], f"Validator errors in {entry.id}: {errors}"
        assert warnings == [], f"Validator warnings in {entry.id}: {warnings}"

        # В примерах не должно быть ошибок 1-го лица, тавтологий, raw_latex или брендбука ГУАП
        non_nbsp_lints = [
            i for i in lint_markdown_report(entry.example_md) if i.rule_id != "nbsp"
        ]
        assert non_nbsp_lints == [], f"Linter issues in {entry.id}: {non_nbsp_lints}"


# ---------------------------------------------------------------------------
# 4. Offscreen UI-тесты: PromptTab (U5/U6), CheatsheetDialog (N12), 1024x700, dark/light
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("theme_name", ["dark", "light"])
def test_ui_prompt_tab_u5_u6_layout_1024x700_and_themes(
    qapp: QApplication, tmp_path: Path, theme_name: str
) -> None:
    win = _make_window(tmp_path)
    try:
        win.set_ui_theme(theme_name, persist=False)
        win.resize(1024, 700)
        win.show()
        win.markdown_edit.setPlainText(_SAMPLE_REPORT_FOR_HANDOFF)
        win.tabs.setCurrentIndex(4)
        qapp.processEvents()

        pt = win.prompt_tab

        # 1. Режим U5 (Пошаговый мастер — все 4 шага)
        pt.set_workspace_mode("pipeline")
        for step in (1, 2, 3, 4):
            pt.set_pipeline_step(step)
            qapp.processEvents()
            assert f"Шаг {step} из 4" in pt.current_prompt()
            vp_w = pt.left_scroll.viewport().width()
            assert pt.left_panel.width() <= vp_w
            assert pt.left_scroll.horizontalScrollBar().maximum() == 0

        # Шаг 3: Handoff автоматически подтянулся из вкладки 2
        pt.set_pipeline_step(3)
        qapp.processEvents()
        assert "[табл:tbl_analog]" in pt.pipeline_handoff_preview.toPlainText()
        assert "[табл:tbl_analog]" in pt.current_prompt()

        # Ручной перенос главы (замена совпадающего раздела)
        pt.pipeline_insert_mode_combo.setCurrentIndex(
            pt.pipeline_insert_mode_combo.findData("replace")
        )
        pt.pipeline_manual_chapter_edit.setPlainText(
            "## 2 Проектирование модуля {#sec_design}\n\nНовая версия главы проектирования."
        )
        assert pt.apply_manual_pipeline_chapter() is True
        assert "Новая версия главы проектирования." in win.markdown_edit.toPlainText()

        # 2. Режим U6 (Мастер старта проекта) + перенос на вкладку 1 (ВКР) и вкладку 2
        win.set_doc_type("vkr_bachelor")
        win.tabs.setCurrentIndex(4)
        pt.set_workspace_mode("starter")
        pt.discipline_edit.setText("Программная инженерия")
        pt.starter_stack_edit.setText("Python, PySide6")
        qapp.processEvents()

        vp_w = pt.left_scroll.viewport().width()
        assert pt.left_panel.width() <= vp_w
        assert pt.left_scroll.horizontalScrollBar().maximum() == 0
        assert "Python, PySide6" in pt.current_prompt()

        # Симулируем получение ответа через BYOK (без сети)
        pt._last_generation_context = ("starter", 0)
        pt._on_generation_ok(
            AIGenerationResult(
                markdown=(
                    "- **Тема:** Разработка генератора отчётов по ГОСТ\n"
                    "- **Цель:** Автоматизация вёрстки отчётов в DOCX.\n"
                    "- **Объект исследования:** Учебная документация ГУАП.\n"
                    "- **Предмет исследования:** Алгоритмы форматирования DOCX.\n"
                    "- **Задачи:**\n"
                    "  1. Провести анализ стандарта ГОСТ 7.32-2017;\n"
                    "  2. Реализовать парсер и сборщик документа.\n"
                ),
                model="mock-model",
            )
        )
        assert pt.starter_apply_btn.isEnabled()
        assert pt.apply_starter_to_project() is True

        title = win.title_form.get_title_data()
        meta = win.title_form.get_extra_meta()
        assert title.course_name == "Программная инженерия"
        assert title.work_title == "Разработка генератора отчётов по ГОСТ"
        assert "Автоматизация вёрстки отчётов" in str(meta["vkr_goal"])
        assert "Провести анализ стандарта" in str(meta["vkr_tasks"])
        assert "учебная документация ГУАП" in win.markdown_edit.toPlainText()
        assert "алгоритмы форматирования DOCX" in win.markdown_edit.toPlainText()

        # 3. Возврат в стандартный режим — отсутствие горизонтального скролла при 1024x700
        pt.set_workspace_mode("standard")
        qapp.processEvents()
        assert pt.left_panel.width() <= pt.left_scroll.viewport().width()
        assert pt.left_scroll.horizontalScrollBar().maximum() == 0
    finally:
        win.close()


@pytest.mark.parametrize("theme_name", ["dark", "light"])
def test_ui_gost_cheatsheet_dialog_search_copy_insert(
    qapp: QApplication, tmp_path: Path, theme_name: str
) -> None:
    win = _make_window(tmp_path)
    try:
        win.set_ui_theme(theme_name, persist=False)
        win.resize(1024, 700)
        win.markdown_edit.setPlainText("## 1 Начало\n\nБазовый текст.")

        dlg = win.open_gost_cheatsheet_dialog()
        qapp.processEvents()
        assert dlg.isVisible()
        assert dlg.entries_list.count() == len(get_cheatsheet_entries())

        # Мгновенный поиск
        dlg.search_edit.setText("gost-flow")
        qapp.processEvents()
        assert dlg.entries_list.count() >= 1
        assert dlg.current_entry() is not None
        assert dlg.current_entry().id == "gost_flowchart"

        # Копирование примера
        copied = dlg.copy_current_example()
        assert "```gost-flow" in copied
        clipboard = QApplication.clipboard()
        if clipboard is not None:
            assert clipboard.text() == copied

        # Вставка примера в редактор вкладки 2
        dlg.insert_current_example()
        qapp.processEvents()
        assert win.tabs.currentIndex() == 1
        assert "```gost-flow" in win.markdown_edit.toPlainText()

        # Переключение темы обновляет открытое окно шпаргалки без ошибок
        other = "light" if theme_name == "dark" else "dark"
        win.set_ui_theme(other, persist=False)
        qapp.processEvents()
    finally:
        if win._cheatsheet_dialog is not None:
            win._cheatsheet_dialog.close()
        win.close()
