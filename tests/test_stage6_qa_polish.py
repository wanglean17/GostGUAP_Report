"""Регрессионные автотесты полировочного патча v2.0.3 (QA polish)."""

from __future__ import annotations

import ast
import os
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from core.linter import apply_safe_typography_fixes, lint_markdown_report
from core.models import ReportOptions
from core.office_backend import _cleanup_stale_word_temp_files
from core.parser import parse_markdown
from core.paths import get_asset_path
from core.prompt_builder import PromptParams, build_prompt, extract_report_context_for_abstract
from core.validator import IssueLevel, validate_report
from core.version import APP_VERSION


def test_app_version_203() -> None:
    assert APP_VERSION == "2.0.3"


def test_parser_has_no_utf8_bom_and_parses_cleanly() -> None:
    parser_path = Path("core/parser.py")
    raw = parser_path.read_bytes()
    assert not raw.startswith(b"\xef\xbb\xbf"), "core/parser.py не должен содержать UTF-8 BOM"
    text = raw.decode("utf-8")
    ast.parse(text)


def test_linter_ignores_gost_bibliography_spacing_and_tautology() -> None:
    md = (
        "## 1 Введение\n"
        "Текст с ошибкой , библиографическая запись и библиографическое описание.\n\n"
        "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n"
        "1. ГОСТ Р 7.0.100-2018. Библиографическая запись. Библиографическое описание. — М. : Стандартинформ, 2018. — 124 с.\n"
        "2. Иванов И. И. Алгоритмы. — СПб. : Питер, 2023. — 300 с.\n\n"
        "## ПРИЛОЖЕНИЕ А\n"
        "Снова основной текст , здесь проверка активна.\n"
    )
    issues = lint_markdown_report(md)

    # В разделе библиографии (строки 4 и 5) не должно быть warning про пробел перед ':' и tautology
    bib_issues = [i for i in issues if i.source_line in (4, 5)]
    assert not any(i.rule_id == "typography" for i in bib_issues), bib_issues
    assert not any(i.rule_id == "tautology" for i in bib_issues), bib_issues

    # В основном тексте (строка 2) и приложении (строка 9) правила должны работать как раньше
    assert any(i.source_line == 2 and i.rule_id == "typography" for i in issues)
    assert any(i.source_line == 2 and i.rule_id == "tautology" for i in issues)
    assert any(i.source_line == 9 and i.rule_id == "typography" for i in issues)

    # Автофикс не должен ломать `М. :` и `СПб. :` внутри списка источников, но должен чинить ` ,` вне него
    fixed, _stats = apply_safe_typography_fixes(md)
    assert "М. : Стандартинформ" in fixed
    assert "СПб. : Питер" in fixed
    assert "ошибкой," in fixed
    assert "текст," in fixed


def test_linter_also_ignores_bibliographic_list_heading() -> None:
    md = (
        "## БИБЛИОГРАФИЧЕСКИЙ СПИСОК\n"
        "1. Библиографическая запись. Библиографическое описание. — М. : Наука, 2020. — 50 с.\n"
    )
    issues = lint_markdown_report(md)
    assert not any(i.rule_id in ("typography", "tautology") for i in issues)


def test_validator_warns_when_references_disabled_but_present() -> None:
    md_with_refs = (
        "## 1 Введение\n"
        "Согласно работе [1], подход эффективен.\n\n"
        "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n"
        "1. Иванов И. И. Пример. — СПб. : Питер, 2024. — 100 с.\n"
    )
    doc = parse_markdown(md_with_refs).document
    issues = validate_report(doc, options=ReportOptions(include_references=False))
    assert any(
        i.level == IssueLevel.WARNING and "выключена" in i.message
        for i in issues
    )

    md_only_cite = "## 1 Введение\nСогласно работе [1], подход эффективен.\n"
    doc2 = parse_markdown(md_only_cite).document
    issues2 = validate_report(doc2, options=ReportOptions(include_references=False))
    assert any(
        i.level == IssueLevel.WARNING and "выключена" in i.message
        for i in issues2
    )

    # При include_references=True обратного предупреждения быть не должно
    issues_on = validate_report(doc, options=ReportOptions(include_references=True))
    assert not any("выключена" in i.message for i in issues_on)


def test_prompt_builder_abstract_context_word_boundary_and_appendix_letter() -> None:
    intro_text = (
        "Актуальность исследования обусловлена необходимостью автоматизации "
        "подготовки академических отчётов по государственным стандартам качества "
        "и единообразного оформления документации."
    )
    md = (
        f"## ВВЕДЕНИЕ\n{intro_text}\n\n"
        "## ЗАКЛЮЧЕНИЕ\n"
        "Получены практические результаты разработки программного комплекса для генерации отчётов.\n\n"
        "## ПРИЛОЖЕНИЕ А: Исходный код модуля\n"
        "Текст приложения.\n\n"
        "## ПРИЛОЖЕНИЕ Б\n"
        "Ещё текст.\n"
    )
    ctx = extract_report_context_for_abstract(md, max_snippet_chars=65)
    assert "- ПРИЛОЖЕНИЕ А: Исходный код модуля" in ctx
    assert "- ПРИЛОЖЕНИЕ Б" in ctx
    # Не должно быть обрезки без многоточия и обрыва слова посередине
    intro_line = next(line for line in ctx.splitlines() if line.startswith("Фрагмент «Введения»:"))
    assert intro_line.endswith("…")
    clipped = intro_line.split(": ", 1)[1][:-1]
    assert intro_text.startswith(clipped)
    assert intro_text[len(clipped) : len(clipped) + 1] in (" ", ".", ",", "")


def test_prompt_builder_unifies_listing_dash_terms_and_refs_casing() -> None:
    chapter_prompt = build_prompt(
        PromptParams(
            doc_type="coursework",
            prompt_mode="project",
            project_submode="chapter",
            target_section="1 Анализ",
            caption_dash="—",
        )
    )
    assert "Листинг K" not in chapter_prompt
    assert "Листинг 1 — Название" in chapter_prompt
    assert "Подрисуночный текст: 1 — ..." in chapter_prompt
    assert "Термин — определение" in chapter_prompt
    assert "## Список использованных источников" in chapter_prompt

    lab_prompt = build_prompt(PromptParams(doc_type="lab", caption_dash="—"))
    assert "Листинг K" not in lab_prompt
    assert "Подрисуночный текст: 1 — пояснение" in lab_prompt


def test_office_backend_cleanup_stale_word_temp_files(tmp_path: Path) -> None:
    stale = tmp_path / ".gostguap_word_abc123.docx"
    stale.write_bytes(b"temp")
    foreign = tmp_path / "my_report.docx"
    foreign.write_bytes(b"keep")
    other_hidden = tmp_path / ".other_temp.docx"
    other_hidden.write_bytes(b"keep2")

    removed = _cleanup_stale_word_temp_files(tmp_path)
    assert removed == 1
    assert not stale.exists()
    assert foreign.exists()
    assert other_hidden.exists()


def test_theme_svg_icons_exist_via_core_paths() -> None:
    for icon_name in ("chevron_down.svg", "chevron_up.svg", "check.svg"):
        icon_path = get_asset_path("icons", icon_name)
        assert icon_path.is_file(), f"Missing icon: {icon_path}"

    from ui.theme import build_dark_stylesheet

    qss = build_dark_stylesheet()
    assert "QComboBox::down-arrow" in qss
    assert "QSpinBox::up-arrow" in qss
    assert "QSpinBox::down-arrow" in qss
    assert "chevron_down.svg" in qss
    assert "chevron_up.svg" in qss
    assert "check.svg" in qss


def test_ui_single_thumbnail_and_no_clipping_offscreen(tmp_path: Path) -> None:
    from PySide6.QtGui import QImage
    from PySide6.QtWidgets import QApplication

    from core.models import BlockType, DocBlock
    from ui.assets_panel import AssetsPanel, FigureSlotCard
    from ui.main_window import MainWindow
    from ui.profile_editor_dialog import ProfileEditorDialog
    from ui.theme import apply_dark_theme

    app = QApplication.instance() or QApplication([])
    apply_dark_theme(app)

    # 1. Ровно 1 миниатюра на файл в FigureSlotCard (item.icon().isNull())
    img_path = tmp_path / "sample.png"
    img = QImage(160, 90, QImage.Format.Format_RGB32)
    img.fill(0x336699)
    assert img.save(str(img_path), "PNG")

    blk = DocBlock(BlockType.FIGURE, text="Схема", slot_id="fig_1", number="1")
    card = FigureSlotCard(0, blk, pasted_images_dir=tmp_path)
    card.set_files([str(img_path)])
    assert card.list_widget.count() == 1
    assert card.list_widget.item(0).icon().isNull()

    # 2. MainWindow: doc_type_combo вмещает «ВКР: Дипломный проект (специалист)»
    win = MainWindow()
    try:
        win.resize(1024, 700)
        win.show()
        app.processEvents()
        idx = win.doc_type_combo.findData("vkr_spec_project")
        assert idx >= 0
        win.doc_type_combo.setCurrentIndex(idx)
        app.processEvents()
        # Жёсткий cap 210 снят, ширина достаточна под названия ВКР и не перекрывает бейдж
        assert 280 <= win.doc_type_combo.width() <= 350
        # В offscreen используется широкий fallback-шрифт; на реальной платформе проверяем 1024×700
        if app.platformName() != "offscreen":
            assert win.doc_type_combo.geometry().right() < win.validation_badge.geometry().left()
        else:
            win.resize(1160, 700)
            app.processEvents()
            assert win.doc_type_combo.geometry().right() < win.validation_badge.geometry().left()
    finally:
        win.close()

    # 3. AssetsPanel: без горизонтального скролла при 1024x700
    panel = AssetsPanel()
    try:
        panel.resize(1000, 560)
        panel.show()
        app.processEvents()
        assert panel.scroll_area.horizontalScrollBar().maximum() == 0
    finally:
        panel.close()

    # 4. ProfileEditorDialog: без горизонтального скролла в списке профилей
    dlg = ProfileEditorDialog()
    try:
        dlg.resize(940, 675)
        dlg.show()
        app.processEvents()
        assert dlg.profiles_list.horizontalScrollBar().maximum() == 0
    finally:
        dlg.close()
