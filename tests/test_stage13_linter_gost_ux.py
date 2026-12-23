"""Тесты Этапа 1/4 v1.3.0: линтер, ГОСТ-опции, dirty-state, автосохранение и фикс пресета AI."""

from __future__ import annotations

import ast
import json
import os
from pathlib import Path
import zipfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from PySide6.QtWidgets import QApplication

from core.ai_client import AIConfig, AIConfigStore, get_provider_preset
from core.docx_builder import build_report_document
from core.linter import NBSP, apply_safe_typography_fixes, lint_markdown_report
from core.models import ProjectDraft, ReportOptions
from core.parser import parse_markdown
from core.project_io import load_project
from core.version import APP_VERSION
from ui.ai_settings_dialog import AISettingsDialog
from ui.main_window import MainWindow


@pytest.fixture(scope="module")
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def test_app_version_unchanged():
    assert APP_VERSION == "2.0.0"


def test_linter_has_no_pyside6_import():
    src = Path("core/linter.py").read_text(encoding="utf-8")
    tree = ast.parse(src)
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                assert not alias.name.startswith("PySide6")
        elif isinstance(node, ast.ImportFrom):
            assert not (node.module or "").startswith("PySide6")


def test_linter_detects_all_rules_with_source_lines():
    md = "\n".join(
        [
            "## 1 Введение",
            "",
            'В работе я реализовал алгоритм "быстрой" сортировки . См. рисунок 1 и ГОСТ 7.32.',
            "Высота шрифта 12 пт, ширина 1.25 см, год 2026 г. Автор И. О. Иванов.",
            "Эта оптимизация улучшила скорость обработки. Повторная оптимизация снизила задержку.",
            "В этом примере  два пробела.",
        ]
    )
    issues = lint_markdown_report(md)
    rules = {i.rule_id for i in issues}
    assert {"nbsp", "typography", "first_person", "tautology"}.issubset(rules)

    fp_issues = [i for i in issues if i.rule_id == "first_person"]
    assert fp_issues
    assert fp_issues[0].source_line == 3
    assert fp_issues[0].auto_fixable is False

    typo_line3 = [i for i in issues if i.rule_id == "typography" and i.source_line == 3]
    assert typo_line3
    assert typo_line3[0].auto_fixable is True

    nbsp_line4 = [i for i in issues if i.rule_id == "nbsp" and i.source_line == 4]
    assert nbsp_line4
    assert nbsp_line4[0].auto_fixable is True

    taut_issues = [i for i in issues if i.rule_id == "tautology"]
    assert taut_issues
    assert taut_issues[0].source_line == 5
    assert taut_issues[0].auto_fixable is False

    typo_line6 = [i for i in issues if i.rule_id == "typography" and i.source_line == 6]
    assert typo_line6


def test_linter_skips_protected_zones():
    md = "\n".join(
        [
            "## Титульный лист",
            'Я написал "тест"  для рисунок 1.',
            "",
            "## 1 Основная часть",
            "",
            "```python",
            'msg = "я получил 12 пт  , тест"',
            "```",
            "",
            "```gost-flow",
            "start: я начал",
            'proc: x = "тест"  ',
            "end: конец",
            "```",
            "",
            "```mermaid",
            'A["я  в рисунок 1"] --> B',
            "```",
            "",
            "$$",
            'x = 12 пт  , "a"',
            "$$",
            "",
            "Смотри `я  \"код\" рисунок 1`, формулу $x = 12 пт  $, ссылку https://example.com/a%20b и [сайт](https://example.com/c).",
            "[ВСТАВИТЬ СКРИНШОТ — Рисунок 1 – я \"тест\"  12 пт]",
            "",
            "### Короткая памятка",
            'Я сделал "памятку"  для рисунок 1.',
        ]
    )
    issues = lint_markdown_report(md)
    # Строка 24 имеет только безопасный текст вокруг защищённых вставок ("Смотри ", "формулу ", "ссылку ", " и ")
    for issue in issues:
        assert issue.source_line not in {2, 7, 11, 12, 17, 21, 25, 28}

    fixed, stats = apply_safe_typography_fixes(md)
    assert 'msg = "я получил 12 пт  , тест"' in fixed
    assert 'proc: x = "тест"  ' in fixed
    assert 'A["я  в рисунок 1"] --> B' in fixed
    assert 'x = 12 пт  , "a"' in fixed
    assert '`я  "код" рисунок 1`' in fixed
    assert "$x = 12 пт  $" in fixed
    assert "https://example.com/a%20b" in fixed
    assert "[сайт](https://example.com/c)" in fixed
    assert '[ВСТАВИТЬ СКРИНШОТ — Рисунок 1 – я "тест"  12 пт]' in fixed
    assert 'Я написал "тест"  для рисунок 1.' in fixed
    assert 'Я сделал "памятку"  для рисунок 1.' in fixed
    assert isinstance(stats["total"], int)


def test_apply_safe_typography_fixes_is_idempotent_and_preserves_style():
    md = (
        "## 1 Цель\n\n"
        'В работе я реализовал "метод" , см. рисунок 1 и ГОСТ Р 7.0.100.\n'
        "Размер 12 пт, отступ 1.25 см, год 2026 г. и  пробелы.\n"
        "И. О. Петров описал тест. Оптимизация помогла, оптимизация ускорила.\n"
    )
    fixed1, stats1 = apply_safe_typography_fixes(md)
    assert stats1["total"] > 0
    assert stats1["nbsp"] > 0
    assert stats1["quotes"] == 1
    assert stats1["spaces"] >= 2

    assert f"рисунок{NBSP}1" in fixed1
    assert f"ГОСТ{NBSP}Р{NBSP}7.0.100" in fixed1
    assert f"12{NBSP}пт" in fixed1
    assert f"1.25{NBSP}см" in fixed1
    assert f"2026{NBSP}г." in fixed1
    assert f"И.{NBSP}О.{NBSP}Петров" in fixed1
    assert "«метод»," in fixed1
    assert "  " not in fixed1
    # 1-е лицо и тавтология НЕ изменены
    assert "я реализовал" in fixed1
    assert "Оптимизация помогла, оптимизация ускорила." in fixed1

    fixed2, stats2 = apply_safe_typography_fixes(fixed1)
    assert fixed2 == fixed1
    assert stats2 == {"nbsp": 0, "quotes": 0, "spaces": 0, "total": 0}


def test_report_options_defaults_and_legacy_gostrep_compat(tmp_path: Path):
    opts = ReportOptions()
    assert opts.table_caption_align == "right"
    assert opts.body_font_size == 12

    parsed_bad = ReportOptions.from_dict(
        {"table_caption_align": "center", "body_font_size": 99}
    )
    assert parsed_bad.table_caption_align == "right"
    assert parsed_bad.body_font_size == 12

    legacy_path = tmp_path / "legacy_v1.gostrep"
    legacy_payload = {
        "version": 1,
        "title": {"work_title": "Старая работа"},
        "options": {"include_toc": False},
        "markdown": "## 1 Цель\n\nТекст.",
        "assets": {},
    }
    legacy_path.write_text(json.dumps(legacy_payload, ensure_ascii=False), encoding="utf-8")
    loaded = load_project(legacy_path)
    assert loaded.options.table_caption_align == "right"
    assert loaded.options.body_font_size == 12


@pytest.mark.parametrize("align_mode,expected_align", [
    ("right", WD_ALIGN_PARAGRAPH.RIGHT),
    ("left", WD_ALIGN_PARAGRAPH.LEFT),
])
def test_docx_table_caption_align(align_mode: str, expected_align):
    md = (
        "## 1 Результаты\n\n"
        "Таблица 1 – Сравнение\n\n"
        "| Параметр | Значение |\n"
        "|---|---|\n"
        "| Время | 10 |\n"
    )
    parsed = parse_markdown(md, work_num="1")
    parsed.document.options = ReportOptions(
        include_title_page=False,
        table_caption_align=align_mode,
    )
    doc = build_report_document(parsed.document)
    cap_p = next(p for p in doc.paragraphs if p.text.startswith("Таблица 1"))
    assert cap_p.paragraph_format.alignment == expected_align
    assert cap_p.paragraph_format.first_line_indent == 0
    assert cap_p.paragraph_format.left_indent == 0


def test_docx_body_font_size_14_and_suppress_hyphens():
    md = (
        "## 1 Очень длинный заголовок раздела\n\n"
        "### 1.1 Подраздел\n\n"
        "Основной абзац текста.\n\n"
        "Таблица 1 – Пример\n\n"
        "| Код | Значение |\n"
        "|---|---|\n"
        "| A | 1 |\n\n"
        "Листинг 1 – Код\n\n"
        "```python\n"
        "print('hello')\n"
        "```\n\n"
        "## Выводы\n\n"
        "Работа выполнена.\n"
    )
    parsed = parse_markdown(md, work_num="1")
    parsed.document.options = ReportOptions(
        include_title_page=False,
        include_toc=True,
        include_references=True,
        body_font_size=14,
    )
    doc = build_report_document(parsed.document)

    body_p = next(p for p in doc.paragraphs if "Основной абзац текста." in p.text)
    assert body_p.runs[0].font.size.pt == 14

    cap_p = next(p for p in doc.paragraphs if p.text.startswith("Таблица 1"))
    assert cap_p.runs[0].font.size.pt == 14

    # Ячейка таблицы — 14 пт
    data_table = doc.tables[0]
    assert data_table.cell(0, 0).paragraphs[0].runs[0].font.size.pt == 14

    # Код в листинге остаётся Courier New 10 пт
    listing_table = doc.tables[1]
    code_runs = [r for r in listing_table.cell(0, 0).paragraphs[0].runs if r.text.strip()]
    assert code_runs
    assert code_runs[0].font.name == "Courier New"
    assert code_runs[0].font.size.pt == 10

    # Колонтитул PAGE — 14 пт
    footer_p = doc.sections[0].footer.paragraphs[0]
    assert footer_p.runs[0].font.size.pt == 14

    # Heading 1/2 — 14 пт
    assert doc.styles["Heading 1"].font.size.pt == 14
    assert doc.styles["Heading 2"].font.size.pt == 14

    # <w:suppressAutoHyphens/> присутствует на всех заголовках и спецразделах
    heading_texts = [
        "СОДЕРЖАНИЕ",
        "1\tОчень длинный заголовок раздела",
        "1.1\tПодраздел",
        "Выводы",
        "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
    ]
    for htext in heading_texts:
        hp = next(p for p in doc.paragraphs if p.text == htext)
        ppr = hp._p.find(qn("w:pPr"))
        assert ppr is not None
        assert ppr.find(qn("w:suppressAutoHyphens")) is not None, f"Нет suppressAutoHyphens у {htext}"


def test_ai_settings_dialog_switches_preset_to_custom_on_url_edit(qapp, tmp_path: Path):
    store = AIConfigStore(tmp_path / "ai_config.json")
    preset = get_provider_preset("openai")
    store.save(
        AIConfig(
            provider_preset="openai",
            base_url=preset.base_url,
            model="gpt-4o-mini",
            api_key="sk-test-secret",
        )
    )
    dlg = AISettingsDialog(store=store)
    try:
        assert dlg.provider_combo.currentData() == "openai"
        new_url = "https://my-proxy.example.com/v1"
        dlg.base_url_edit.setText(new_url)
        assert dlg.provider_combo.currentData() == "custom"
        assert dlg.base_url_edit.text() == new_url
        assert dlg.model_edit.text() == "gpt-4o-mini"
        assert dlg.api_key_edit.text() == "sk-test-secret"
    finally:
        dlg.close()


def test_main_window_dirty_autosave_and_undoable_autofix(qapp, tmp_path: Path):
    autosave_file = tmp_path / "autosave_recovery.gostrep"
    project_file = tmp_path / "saved.gostrep"
    ai_store = AIConfigStore(tmp_path / "ai_config.json")
    ai_store.save(
        AIConfig(
            provider_preset="custom",
            base_url="https://example.com/v1",
            model="demo",
            api_key="SUPER_SECRET_KEY_12345",
        )
    )
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        pasted_images_dir=tmp_path / "images",
        ai_config_store=ai_store,
        autosave_path=autosave_file,
        enable_autosave_recovery_prompt=False,
    )
    try:
        assert win.is_dirty() is False
        assert not win.windowTitle().startswith("* ")

        original_md = '## 1 Цель\n\nТекст "кавычки"  , рисунок 1.'
        win.markdown_edit.setPlainText(original_md)
        assert win.is_dirty() is True
        assert win.windowTitle().startswith("* ")

        # Автосохранение создаёт валидный .gostrep без API-ключей
        assert win.run_autosave() is True
        assert autosave_file.is_file()
        with zipfile.ZipFile(autosave_file, "r") as zf:
            content = zf.read("project.json").decode("utf-8")
        assert "SUPER_SECRET_KEY_12345" not in content

        # Автофикс типографики работает и отменяется одним undo
        stats = win.apply_typography_autofix()
        assert stats["total"] > 0
        assert "«кавычки»," in win.markdown_edit.toPlainText()
        win.markdown_edit.document().undo()
        assert win.markdown_edit.toPlainText() == original_md

        # Сохранение проекта сбрасывает dirty и убирает '*'
        win.save_project_to(project_file)
        assert win.is_dirty() is False
        assert not win.windowTitle().startswith("* ")

        # При штатном закрытии чистого окна резервная копия удаляется
        win.close()
        assert not autosave_file.exists()
    finally:
        win.set_dirty(False)
        win.close()


def test_linter_preserves_space_before_file_extensions():
    """Пробел перед расширением файла (.exe, .assets, .ress, .docx, .venv) не должен удаляться."""
    src = (
        "## 1 Файлы\n\n"
        "Нужен файл с расширением .exe и контейнеры .assets и .ress , а также .docx и .venv .\n"
    )
    issues = lint_markdown_report(src)
    fixed, _ = apply_safe_typography_fixes(src)
    assert "расширением .exe" in fixed
    assert "контейнеры .assets" in fixed
    assert "и .ress," in fixed
    assert "также .docx" in fixed
    assert "и .venv." in fixed
    assert "расширением.exe" not in fixed
    assert "контейнеры.assets" not in fixed
    assert ".ress ," not in fixed
    assert ".venv ." not in fixed
    assert any(i.rule_id == "typography" and "(2)" in i.message for i in issues)
