"""Автотесты этапа 2.2-1: A4, N3, N2, N8, N13."""

from __future__ import annotations

import ast
import base64
import io
import json
from pathlib import Path

import pytest
from PIL import Image
from PySide6.QtCore import Qt
from PySide6.QtGui import QTextCursor
from PySide6.QtWidgets import QApplication, QDialog

from core.doc_stats import compute_doc_stats
from core.ipynb_importer import IpynbImportOptions, import_ipynb_data, import_ipynb_file
from core.live_preview import render_preview_html
from core.models import ReportOptions
from core.session_store import load_ui_settings
from core.spellcheck import (
    add_to_user_dict,
    check_line,
    check_text,
    load_user_dict,
    remove_from_user_dict,
)
from core.table_markdown import (
    MarkdownTableModel,
    find_table_at_line,
    serialize_markdown_table,
)
from core.validator import IssueLevel
from ui.command_palette import CommandPaletteDialog, PaletteCommand
from ui.formula_dialog import FormulaDialog, render_formula_png_bytes
from ui.main_window import MainWindow
from ui.spell_highlighter import SpellSyntaxHighlighter
from ui.table_editor_dialog import TableEditorDialog
from ui.theme import apply_dark_theme, apply_light_theme


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


# ---------------------------------------------------------------------------
# Инвариант: headless-модули core/ строго без импортов PySide6 и QtWebEngine
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    "module_name",
    [
        "live_preview.py",
        "ipynb_importer.py",
        "doc_stats.py",
        "spellcheck.py",
        "table_markdown.py",
    ],
)
def test_new_core_modules_have_no_pyside6_or_webengine(module_name: str) -> None:
    path = Path(__file__).resolve().parent.parent / "core" / module_name
    tree = ast.parse(path.read_text(encoding="utf-8"))
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                assert not alias.name.startswith("PySide6")
                assert "WebEngine" not in alias.name
        elif isinstance(node, ast.ImportFrom) and node.module:
            assert not node.module.startswith("PySide6")
            assert "WebEngine" not in node.module


def test_ui_modules_do_not_use_qtwebengine() -> None:
    ui_dir = Path(__file__).resolve().parent.parent / "ui"
    for name in (
        "spell_highlighter.py",
        "formula_dialog.py",
        "table_editor_dialog.py",
        "command_palette.py",
        "main_window.py",
    ):
        txt = (ui_dir / name).read_text(encoding="utf-8")
        assert "QtWebEngine" not in txt
        assert "QWebEngineView" not in txt


# ---------------------------------------------------------------------------
# A4: Живое офлайн-превью (HTML для QTextBrowser)
# ---------------------------------------------------------------------------


def test_live_preview_renders_sections_formulas_xrefs_tables_slots(tmp_path: Path) -> None:
    img_path = tmp_path / "shot.png"
    Image.new("RGB", (60, 40), (30, 120, 200)).save(img_path, format="PNG")

    md = (
        "# ВВЕДЕНИЕ\n\n"
        "Текст с формулой $O(n)$ и ссылками на [табл:tbl_res], [рис:missing_fig].\n\n"
        "## 1 Теоретическая часть {#sec_theory}\n\n"
        "Таблица 1 – Метрики {#tbl_res}\n\n"
        "| Метод | Точность |\n"
        "| --- | --- |\n"
        "| A | 0.95 |\n\n"
        "Листинг 1 – Код\n"
        "```python\n"
        "def solve(x):\n"
        "    return x + 1\n"
        "```\n\n"
        "$$\n"
        "\\frac{a+b}{2}\n"
        "$$ {#eq_avg}\n\n"
        "[ВСТАВИТЬ СКРИНШОТ: Рисунок 1 – График]\n\n"
        "Примечание – Тестовое примечание.\n"
    )
    html_dark = render_preview_html(
        md,
        options=ReportOptions(),
        assets={"fig_1": [str(img_path)]},
        theme="dark",
    )
    html_light = render_preview_html(md, options=ReportOptions(), theme="light")

    assert "ВВЕДЕНИЕ" in html_dark
    assert "O(n)" in html_dark
    assert "Courier New" in html_dark
    # Разрешённая ссылка на таблицу и битая ссылка на отсутствующий рисунок
    assert ">1<" in html_dark or ">1</span>" in html_dark
    assert "[рис:missing_fig]" in html_dark
    assert "⚠" in html_dark
    assert "Примечание –" in html_dark
    # Палитры отличаются
    assert "#1A1F28" in html_dark
    assert "#FFFFFF" in html_light
    assert "shot.png" in html_dark or "[Пустой слот]" in html_dark


# ---------------------------------------------------------------------------
# N2: Импорт Jupyter Notebook (.ipynb)
# ---------------------------------------------------------------------------


def _make_png_b64() -> str:
    buf = io.BytesIO()
    Image.new("RGB", (32, 24), (200, 50, 80)).save(buf, format="PNG")
    return base64.b64encode(buf.getvalue()).decode("ascii")


def test_ipynb_importer_extracts_md_code_table_and_image(tmp_path: Path) -> None:
    nb = {
        "nbformat": 4,
        "nbformat_minor": 5,
        "metadata": {"kernelspec": {"language": "python"}},
        "cells": [
            {"cell_type": "markdown", "source": ["# Анализ данных\n", "Описание эксперимента."]},
            {
                "cell_type": "code",
                "source": ["import math\n", "print(math.sqrt(9))"],
                "outputs": [
                    {"output_type": "stream", "name": "stdout", "text": ["3.0\n"]},
                    {
                        "output_type": "display_data",
                        "data": {"image/png": _make_png_b64()},
                    },
                    {
                        "output_type": "execute_result",
                        "data": {
                            "text/html": [
                                "<table><thead><tr><th>Имя</th><th>Балл</th></tr></thead>"
                                "<tbody><tr><td>Алиса</td><td>95</td></tr></tbody></table>"
                            ]
                        },
                    },
                ],
            },
        ],
    }
    nb_path = tmp_path / "lab.ipynb"
    nb_path.write_text(json.dumps(nb, ensure_ascii=False), encoding="utf-8")

    res = import_ipynb_file(nb_path, images_dir=tmp_path / "images")
    assert res.code_cells_count == 1
    assert res.markdown_cells_count == 1
    assert res.tables_count == 1
    assert res.images_count == 1
    assert "## Анализ данных" in res.markdown
    assert "Листинг – Фрагмент кода 1" in res.markdown
    assert "```python" in res.markdown
    assert "3.0" in res.markdown
    assert "| Имя | Балл |" in res.markdown
    assert "| Алиса | 95 |" in res.markdown
    assert "[ВСТАВИТЬ СКРИНШОТ: Рисунок из ячейки 2]" in res.markdown

    saved_path = Path(next(iter(res.image_paths.values())))
    assert saved_path.is_file()

    # Проверка nbformat v3 и отключения опций
    nb_v3 = {
        "nbformat": 3,
        "worksheets": [{"cells": [{"cell_type": "heading", "level": 1, "source": "Заголовок"}]}],
    }
    res_v3 = import_ipynb_data(
        nb_v3,
        options=IpynbImportOptions(include_text_outputs=False, include_images=False),
        images_dir=tmp_path / "images",
    )
    assert "## Заголовок" in res_v3.markdown


def test_ipynb_importer_rejects_bad_json(tmp_path: Path) -> None:
    bad = tmp_path / "broken.ipynb"
    bad.write_text("{not-json", encoding="utf-8")
    with pytest.raises(ValueError):
        import_ipynb_file(bad)


# ---------------------------------------------------------------------------
# N8: Счётчик объёма и офлайн-проверка орфографии
# ---------------------------------------------------------------------------


def test_doc_stats_counts_text_code_and_font_size() -> None:
    prose = ("Академический текст отчёта по ГОСТ. " * 120).strip()
    code = "\n".join(f"x_{i} = {i} * 2" for i in range(40))
    md = f"# ВВЕДЕНИЕ\n\n{prose}\n\n```python\n{code}\n```\n\n[ВСТАВИТЬ СКРИНШОТ: Рис 1]\n"

    s12 = compute_doc_stats(md, body_font_size=12)
    s14 = compute_doc_stats(md, body_font_size=14)
    assert s12.estimated_pages >= 2
    assert s14.estimated_pages >= s12.estimated_pages
    assert s12.text_pct + s12.code_pct == 100
    assert s12.code_pct > 0
    assert s12.figure_slots == 1
    assert "стр. А4" in s12.format_summary()


def test_spellcheck_detects_typos_repeats_and_skips_protected_zones(tmp_path: Path) -> None:
    md = (
        "В данной работе проверена програмирование и агоритм в в тексте, а также жызнь.\n"
        "Исключение: брошюра и жюри должны быть корректны.\n"
        "Не трогать: `агоритм`, $агоритм$, {#агоритм}, [рис:агоритм], https://example.com/агоритм, test_агоритм.py.\n"
        "```python\n"
        "algorythm = 'teh'\n"
        "```\n"
    )
    issues = check_text(md, user_dict=set())
    words = {i.word.lower() for i in issues}
    assert "програмирование" in words
    assert "агоритм" in words
    assert "в" not in words  # однобуквенные повторы не шумим
    assert "жызнь" in words
    assert "брошюра" not in words
    assert "жюри" not in words
    assert "algorythm" not in words
    assert "teh" not in words

    # Повтор многобуквенного слова
    rep = check_line("Система система работает штатно.")
    assert any(i.kind == "repeat" for i in rep)

    # Пользовательский словарь
    dict_path = tmp_path / "user_dict.json"
    add_to_user_dict("агоритм", dict_path)
    assert "агоритм" in load_user_dict(dict_path)
    after = check_line("Тест агоритм.", user_dict=load_user_dict(dict_path))
    assert not any(i.word.lower() == "агоритм" for i in after)
    remove_from_user_dict("агоритм", dict_path)
    assert "агоритм" not in load_user_dict(dict_path)


# ---------------------------------------------------------------------------
# N3: Headless парсинг/сериализация Markdown-таблицы и диалоги формул/таблиц
# ---------------------------------------------------------------------------


def test_table_markdown_roundtrip_and_cursor_detection() -> None:
    doc = (
        "Вводный текст.\n\n"
        "Таблица 1 – Сравнение {#tbl_cmp}\n\n"
        "| Параметр | Значение |\n"
        "| --- | --- |\n"
        "| Время | 12 мс |\n\n"
        "Источник: эксперимент автора.\n\n"
        "Следующий абзац.\n"
    )
    model = find_table_at_line(doc, 4)
    assert model is not None
    assert model.caption == "Сравнение"
    assert model.anchor_id == "tbl_cmp"
    assert model.source == "эксперимент автора."
    assert model.headers == ["Параметр", "Значение"]
    assert model.rows == [["Время", "12 мс"]]
    assert find_table_at_line(doc, 0) is None

    rebuilt = serialize_markdown_table(
        MarkdownTableModel(
            headers=["A", "B"],
            rows=[["1", "x|y"]],
            caption="Новая",
            anchor_id="tbl_new",
            source="ГОСТ",
        )
    )
    assert "Таблица – Новая {#tbl_new}" in rebuilt
    assert "| 1 | x\\|y |" in rebuilt
    assert "Источник: ГОСТ" in rebuilt


def test_formula_dialog_preview_and_error_handling(qapp: QApplication) -> None:
    png = render_formula_png_bytes(r"\frac{a+b}{2}")
    assert png.startswith(b"\x89PNG")

    dlg = FormulaDialog(r"\frac{1}{n}")
    try:
        assert "Ожида" not in dlg.status_badge.text()
        assert r"\frac{1}{n}" in dlg.build_markdown()
        dlg.anchor_edit.setText("eq_test")
        assert "{#eq_test}" in dlg.build_markdown()

        dlg.inline_radio.setChecked(True)
        assert dlg.build_markdown() == r"$\frac{1}{n}$"

        # Синтаксическая ошибка не должна падать
        dlg.latex_edit.setPlainText(r"\frac{broken")
        dlg._render_preview()
        assert dlg.status_badge.property("badge") == "warning"
    finally:
        dlg.close()


def test_table_editor_dialog_operations(qapp: QApplication) -> None:
    initial = MarkdownTableModel(
        headers=["Параметр", "Значение"],
        rows=[["Скорость", "10"]],
        caption="Тест",
        anchor_id="tbl_1",
        source="автор",
    )
    dlg = TableEditorDialog(initial_table=initial)
    try:
        dlg._on_add_row()
        dlg._on_add_col()
        md = dlg.build_markdown()
        assert "Таблица – Тест {#tbl_1}" in md
        assert "Источник: автор" in md
        assert "Столбец 3" in md
        assert dlg.table.rowCount() == 2
        assert dlg.table.columnCount() == 3
    finally:
        dlg.close()


def test_command_palette_filtering(qapp: QApplication) -> None:
    called: list[str] = []
    cmds = [
        PaletteCommand("a", "Переключить тему", lambda: called.append("a"), category="Вид"),
        PaletteCommand("b", "Вставить формулу", lambda: called.append("b"), shortcut="Ctrl+M", category="Вставка"),
    ]
    dlg = CommandPaletteDialog(cmds)
    try:
        assert dlg.command_list.count() == 2
        dlg.search_edit.setText("формул")
        assert dlg.command_list.count() == 1
        item = dlg.command_list.item(0)
        dlg._on_item_activated(item)
        assert dlg.selected_command() is not None
        assert dlg.selected_command().id == "b"
    finally:
        dlg.close()


# ---------------------------------------------------------------------------
# Интеграция в MainWindow (обе темы, 1024×700, A4, N2, N8, N13)
# ---------------------------------------------------------------------------


def test_main_window_stage22_integration_both_themes_1024x700(
    qapp: QApplication, tmp_path: Path
) -> None:
    settings_path = tmp_path / "ui_settings.json"
    user_dict_path = tmp_path / "user_dict.json"
    images_dir = tmp_path / "imported_images"

    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        autosave_path=tmp_path / "autosave" / "draft.gostrep",
        recent_projects_path=tmp_path / "recent.json",
        ui_settings_path=settings_path,
        user_dict_path=user_dict_path,
        imported_images_dir=images_dir,
    )
    try:
        for theme_fn, name in ((apply_dark_theme, "dark"), (apply_light_theme, "light")):
            theme_fn(qapp)
            win.set_ui_theme(name)
            win.tabs.setCurrentIndex(1)
            win.resize(1024, 700)
            qapp.processEvents()
            assert win.md_toolbar_widget.sizeHint().width() <= 1024
            assert win.width() <= 1024

        # A4: живое превью и сохранение в ui_settings.json
        win.markdown_edit.setPlainText("# ВВЕДЕНИЕ\n\nТекст с агоритм и $O(1)$.\n")
        win.set_live_preview_enabled(True)
        qapp.processEvents()
        assert win.md_right_tabs.currentIndex() == 1
        assert "ВВЕДЕНИЕ" in win.live_preview_browser.toPlainText()
        assert load_ui_settings(settings_path)["live_preview_enabled"] is True

        # N8: счётчик объёма и орфография не конфликтуют с ExtraSelections
        win.refresh_doc_stats()
        assert "стр. А4" in win.doc_stats_label.text()
        assert isinstance(win._spell_highlighter, SpellSyntaxHighlighter)
        assert win.jump_to_markdown_line(1, level=IssueLevel.WARNING) is True
        assert len(win.markdown_edit.extraSelections()) == 1
        assert win._spell_highlighter.is_enabled() is True
        win.set_spellcheck_enabled(False)
        assert load_ui_settings(settings_path)["spellcheck_enabled"] is False
        win.set_spellcheck_enabled(True)
        assert load_ui_settings(settings_path)["spellcheck_enabled"] is True

        # N13: Zen-mode скрывает панели и восстанавливает их
        assert win.set_zen_mode(True) is True
        assert win.top_bar.isHidden() is True
        assert win.md_toolbar_widget.isHidden() is True
        assert win.tabs.tabBar().isHidden() is True
        assert win.statusBar().isHidden() is True
        assert win.zen_exit_bar.isHidden() is False
        win.exit_zen_mode_if_active()
        assert win.top_bar.isHidden() is False
        assert win.md_toolbar_widget.isHidden() is False
        assert win.tabs.tabBar().isHidden() is False
        assert win.statusBar().isHidden() is False
        assert win.zen_exit_bar.isHidden() is True

        # N13: Zen-mode при выключенном превью скрывает правую панель и затем восстанавливает
        win.set_live_preview_enabled(False)
        win.set_zen_mode(True)
        assert win.md_right_tabs.isHidden() is True
        win.set_zen_mode(False)
        assert win.md_right_tabs.isHidden() is False

        # N13: палитра команд содержит ключевые действия
        ids = {c.id for c in win._build_palette_commands()}
        for expected in (
            "toggle_preview",
            "toggle_zen",
            "toggle_spell",
            "insert_formula",
            "insert_table",
            "import_ipynb",
            "import_docx",
            "pdf_extractor",
            "tree_dialog",
            "sync_project",
            "cheatsheet",
            "autofix",
            "build_docx",
            "save",
        ):
            assert expected in ids

        # N2: импорт .ipynb с автоматической привязкой PNG в слот
        nb = {
            "nbformat": 4,
            "metadata": {"kernelspec": {"language": "python"}},
            "cells": [
                {"cell_type": "markdown", "source": ["# Результаты\n", "Краткое описание."]},
                {
                    "cell_type": "code",
                    "source": ["print(42)"],
                    "outputs": [
                        {"output_type": "display_data", "data": {"image/png": _make_png_b64()}},
                    ],
                },
            ],
        }
        nb_file = tmp_path / "demo.ipynb"
        nb_file.write_text(json.dumps(nb, ensure_ascii=False), encoding="utf-8")
        assert win.import_ipynb_from_path(nb_file, replace_existing=True) is True
        assets = win.assets_panel.get_assets()
        assert any(bool(paths) for paths in assets.values())
    finally:
        win.close()
        apply_dark_theme(qapp)


def test_figure_slot_does_not_corrupt_word_after_risunok():
    """Регрессия QA-1 v2.2.0: 'Рисунок из ячейки 2' не должен парситься как номер 'и'."""
    from core.parser import parse_markdown

    md = (
        "[ВСТАВИТЬ СКРИНШОТ: Рисунок из ячейки 2]\n\n"
        "[ВСТАВИТЬ СКРИНШОТ: Рисунок алгоритма сортировки]\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок 5 – Архитектура]\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок А.1 – Схема приложения]\n"
    )
    doc = parse_markdown(md).document
    assert len(doc.slots) == 4
    assert doc.slots[0].label == "Рисунок 1 – Рисунок из ячейки 2"
    assert doc.slots[1].label == "Рисунок 2 – Рисунок алгоритма сортировки"
    assert doc.slots[2].label == "Рисунок 5 – Архитектура"
    assert doc.slots[3].label == "Рисунок А.1 – Схема приложения"

