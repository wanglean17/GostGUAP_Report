"""Тесты Этапа 2A/6 (v2.0.0): разметка крупных работ ГОСТ 7.32 / ГУАП."""

from __future__ import annotations

import ast
from pathlib import Path

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from PIL import Image

from core.docx_builder import build_report_document
from core.linter import lint_markdown_report
from core.models import BlockType, ReportOptions
from core.parser import gost_sort_key, parse_markdown
from core.validator import IssueLevel, validate_report


def _make_png(path: Path, color: tuple[int, int, int] = (40, 120, 200)) -> Path:
    img = Image.new("RGB", (320, 180), color)
    img.save(path, format="PNG")
    return path


def _style_by_name(doc, name: str):
    for st in doc.styles:
        if st.name == name:
            return st
    return None


def _outline_lvl(el) -> str | None:
    ppr = el.find(qn("w:pPr"))
    if ppr is None:
        return None
    ol = ppr.find(qn("w:outlineLvl"))
    return ol.get(qn("w:val")) if ol is not None else None


# --------------------------------------------------------------------------
# 0. Полиш Этапа 1: встроенный стиль Body Text (без коллизии «Основной текст1»)
# --------------------------------------------------------------------------


def test_body_style_uses_builtin_body_text_without_mutating_normal() -> None:
    md = "## 1 Раздел\nОбычный абзац.\n"
    report = parse_markdown(md).document
    report.options = ReportOptions(use_guap_styles=True, body_font_size=14)
    doc = build_report_document(report)

    body_st = next((s for s in doc.styles if s.style_id == "BodyText"), None)
    assert body_st is not None
    assert body_st.name == "Body Text"
    assert body_st.element.get(qn("w:customStyle")) is None
    assert _style_by_name(doc, "Основной текст") is None

    body_p = next(p for p in doc.paragraphs if p.text == "Обычный абзац.")
    assert body_p.style.style_id == "BodyText"
    # Normal не должен быть переписан на 14 пт (чтобы титульный лист не менялся)
    normal_sz = doc.styles["Normal"].font.size
    assert normal_sz is None or normal_sz.pt != 14


def test_custom_body_style_name_creates_custom_style() -> None:
    md = "## 1 Раздел\nАбзац с кастомным стилем.\n"
    report = parse_markdown(md).document
    opts = ReportOptions(use_guap_styles=True)
    opts.style_names["body"] = "Мой Основной Стиль"
    report.options = opts
    doc = build_report_document(report)

    st = _style_by_name(doc, "Мой Основной Стиль")
    assert st is not None
    body_p = next(p for p in doc.paragraphs if p.text == "Абзац с кастомным стилем.")
    assert body_p.style.name == "Мой Основной Стиль"


# --------------------------------------------------------------------------
# 1. Трёхуровневые заголовки (H3), пункты без заголовка, TOC 1–3
# --------------------------------------------------------------------------


def test_three_level_headings_hybrid_and_toc_1_3() -> None:
    md = (
        "## 2 Проектирование\n"
        "### 2.1 Архитектура\n"
        "#### Описание модулей\n"
        "Текст первого пункта.\n\n"
        "### 2.1.2 Явный пункт\n"
        "Текст второго пункта.\n\n"
        "#### 2.1.3 Ещё один пункт\n"
        "Текст третьего пункта.\n"
    )
    parsed = parse_markdown(md)
    blocks = parsed.document.blocks
    h3s = [b for b in blocks if b.block_type == BlockType.ITEM_HEADING]
    assert [(b.number, b.text, b.level) for b in h3s] == [
        ("2.1.1", "Описание модулей", 3),
        ("2.1.2", "Явный пункт", 3),
        ("2.1.3", "Ещё один пункт", 3),
    ]
    h2s = [b for b in blocks if b.block_type == BlockType.SUBSECTION]
    assert [(b.number, b.text) for b in h2s] == [("2.1", "Архитектура")]

    parsed.document.options = ReportOptions(include_toc=True, use_guap_styles=True, body_font_size=14)
    doc = build_report_document(parsed.document)

    p_h3 = next(p for p in doc.paragraphs if p.text == "2.1.1\tОписание модулей")
    assert p_h3.style.name == "Заголовок пункта"
    assert _outline_lvl(p_h3.style.element) == "2"
    assert p_h3._p.find(f"{qn('w:pPr')}/{qn('w:suppressAutoHyphens')}") is not None
    assert p_h3.paragraph_format.keep_with_next is True
    assert p_h3.runs[0].font.bold is True
    assert p_h3.runs[0].font.size.pt == 14

    instrs = [t.text.strip() for t in doc.element.body.iter(qn("w:instrText")) if t.text]
    assert any(t == 'TOC \\o "1-3" \\h \\z \\u' for t in instrs)

    toc2 = _style_by_name(doc, "toc 2")
    toc3 = _style_by_name(doc, "toc 3")
    assert toc2 is not None and toc3 is not None
    assert int(toc2.element.find(f"{qn('w:pPr')}/{qn('w:ind')}").get(qn("w:left"))) == 238
    assert int(toc3.element.find(f"{qn('w:pPr')}/{qn('w:ind')}").get(qn("w:left"))) == 482
    tabs3 = toc3.element.findall(f"{qn('w:pPr')}/{qn('w:tabs')}/{qn('w:tab')}")
    assert len(tabs3) == 2
    assert tabs3[0].get(qn("w:val")) == "left" and tabs3[0].get(qn("w:leader")) == "none"
    assert tabs3[1].get(qn("w:val")) == "right" and tabs3[1].get(qn("w:leader")) == "dot"


def test_numbered_paragraphs_without_heading_preserved() -> None:
    md = (
        "## 3 Оформление рисунков\n"
        "### 3.1 Подраздел\n"
        "3.1.1 Текст пункта без заголовка.\n\n"
        "3.1.1.1 Текст подпункта без заголовка.\n"
    )
    blocks = parse_markdown(md).document.blocks
    paras = [b for b in blocks if b.block_type == BlockType.PARAGRAPH]
    assert [p.text for p in paras] == [
        "3.1.1 Текст пункта без заголовка.",
        "3.1.1.1 Текст подпункта без заголовка.",
    ]
    assert not [b for b in blocks if b.block_type == BlockType.LIST_ITEM]


# --------------------------------------------------------------------------
# 2. Примечания, подтабличные источники и подрисуночный текст
# --------------------------------------------------------------------------


def test_notes_table_source_and_figure_note(tmp_path: Path) -> None:
    img = _make_png(tmp_path / "fig.png")
    md = (
        "## 1 Результаты\n"
        "Данные приведены в таблице 1 и на рисунке 1.\n\n"
        "Таблица 1 — Сводные параметры\n"
        "| Параметр | Значение |\n"
        "|---|---|\n"
        "| Скорость | 10 м/с |\n"
        "Источник: экспериментальные измерения.\n"
        "*Примечание: погрешность не превышает 2%.*\n\n"
        "Примечание — Одиночное примечание.\n\n"
        "> Примечание: Вариант с цитатой.\n\n"
        "Примечания\n"
        "1. Первое примечание группы.\n"
        "2 Второе примечание группы.\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок 1]\n"
        "*Что должно быть на скриншоте:* общий вид стенда\n"
        "Подрисуночный текст: 1 — блок питания; 2 — плата управления.\n"
        "Рисунок 1 — Стенд\n"
    )
    parsed = parse_markdown(md)
    report = parsed.document
    report.options = ReportOptions(use_guap_styles=True, caption_dash="—", em_dash_mode="em_dash")
    doc = build_report_document(report, assets={"figure_1": [str(img)]})

    texts = [p.text for p in doc.paragraphs]
    src_idx = next(i for i, t in enumerate(texts) if t.startswith("Источник:"))
    assert texts[src_idx] == "Источник: экспериментальные измерения."
    assert texts[src_idx + 1] == "Примечание — погрешность не превышает 2%."
    assert doc.paragraphs[src_idx].style.name == "Примечание"
    # После таблицы (и до «Источник:») не должно быть пустого абзаца между XML-таблицей и источником
    body_children = list(doc.element.body)
    tbl_positions = [i for i, el in enumerate(body_children) if el.tag == qn("w:tbl")]
    tbl_pos = tbl_positions[-1]
    src_p_el = doc.paragraphs[src_idx]._p
    assert body_children[tbl_pos + 1] is src_p_el

    assert "Примечание — Одиночное примечание." in texts
    assert "Примечание — Вариант с цитатой." in texts

    grp_idx = texts.index("Примечания")
    assert texts[grp_idx + 1] == "1 Первое примечание группы."
    assert texts[grp_idx + 2] == "2 Второе примечание группы."
    assert doc.paragraphs[grp_idx].style.name == "Примечание"
    assert doc.paragraphs[grp_idx + 1].style.name == "Примечание"

    fig_note_idx = next(i for i, t in enumerate(texts) if t.startswith("1 — блок питания"))
    fig_cap_idx = next(i for i, t in enumerate(texts) if t == "Рисунок 1 — Стенд")
    assert fig_note_idx == fig_cap_idx - 1
    assert doc.paragraphs[fig_note_idx].style.name == "Подрисуночный текст"
    assert doc.paragraphs[fig_note_idx].paragraph_format.keep_with_next is True


# --------------------------------------------------------------------------
# 3. Структурные элементы: РЕФЕРАТ, ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ, ПЕРЕЧЕНЬ СОКРАЩЕНИЙ, ВВЕДЕНИЕ
# --------------------------------------------------------------------------


def test_abstract_stats_numpages_and_keywords(tmp_path: Path) -> None:
    img = _make_png(tmp_path / "f1.png")
    md = (
        "# РЕФЕРАТ\n\n"
        "[АВТОСТАТИСТИКА РЕФЕРАТА]\n\n"
        "Ключевые слова: алгоритм, сортировка, бинарный поиск.\n\n"
        "Цель работы — исследование эффективности.\n\n"
        "# ВВЕДЕНИЕ\n"
        "Вводный текст.\n\n"
        "## 1 Основная часть\n"
        "См. таблицу 1 и рисунок 1.\n\n"
        "Таблица 1 — Тест\n"
        "| A | B |\n"
        "|---|---|\n"
        "| 1 | 2 |\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок 1]\n"
        "Рисунок 1 — График\n\n"
        "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n"
        "1. Иванов И. И. Книга. — М., 2024. — 100 с.\n"
    )
    report = parse_markdown(md).document
    report.options = ReportOptions(use_guap_styles=True, include_toc=True, include_references=True)
    doc = build_report_document(report, assets={"figure_1": [str(img)]})

    ref_h = next(p for p in doc.paragraphs if p.text == "РЕФЕРАТ")
    assert ref_h.style.name == "Структурный элемент (без содержания)"
    assert ref_h.paragraph_format.page_break_before is True

    intro_h = next(p for p in doc.paragraphs if p.text == "ВВЕДЕНИЕ")
    assert intro_h.style.name == "Структурный элемент (содержание)"
    assert intro_h.paragraph_format.page_break_before is True

    # Поле NUMPAGES и счётчики (1 рис., 1 табл., 1 источн., без 0 прил.)
    instrs = [t.text.strip() for t in doc.element.body.iter(qn("w:instrText")) if t.text]
    assert "NUMPAGES" in instrs
    stats_p = next(p for p in doc.paragraphs if p.text.startswith("Отчёт "))
    assert "1\u00A0рис." in stats_p.text
    assert "1\u00A0табл." in stats_p.text
    assert "1\u00A0источн." in stats_p.text
    assert "прил." not in stats_p.text

    # Ключевые слова: капс, через запятую, без точки
    kw_p = next(p for p in doc.paragraphs if "АЛГОРИТМ, СОРТИРОВКА, БИНАРНЫЙ ПОИСК" in p.text)
    assert kw_p.text == "АЛГОРИТМ, СОРТИРОВКА, БИНАРНЫЙ ПОИСК"


def test_abstract_auto_stats_inserted_without_explicit_marker() -> None:
    md = (
        "# РЕФЕРАТ\n"
        "Текст реферата без маркера статистики.\n\n"
        "## 1 Раздел\n"
        "Текст.\n"
    )
    report = parse_markdown(md).document
    report.options = ReportOptions(use_guap_styles=True)
    doc = build_report_document(report)

    instrs = [t.text.strip() for t in doc.element.body.iter(qn("w:instrText")) if t.text]
    assert "NUMPAGES" in instrs
    stats_p = next(p for p in doc.paragraphs if p.text.startswith("Отчёт "))
    assert "рис." not in stats_p.text and "табл." not in stats_p.text


def test_terms_and_abbreviations_sorting_borderless_and_validator() -> None:
    md = (
        "# ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ\n"
        "Шина — линия передачи данных\n"
        "API — программный интерфейс\n"
        "АЦП — аналого-цифровой преобразователь\n\n"
        "# ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ\n"
        "| Обозначение | Расшифровка |\n"
        "|---|---|\n"
        "| USB | универсальная последовательная шина |\n"
        "| БД | база данных |\n\n"
        "## 1 Раздел\n"
        "Текст.\n"
    )
    parsed = parse_markdown(md)
    report = parsed.document
    report.options = ReportOptions(use_guap_styles=True, include_title_page=False)
    term_tables = [b for b in report.blocks if b.block_type == BlockType.TERM_TABLE]
    assert len(term_tables) == 2
    # Сортировка: кириллица А–Я -> латиница A–Z
    assert [r[0] for r in term_tables[0].rows] == ["АЦП", "Шина", "API"]
    assert [r[0] for r in term_tables[1].rows] == ["БД", "USB"]
    assert gost_sort_key("Якорь") < gost_sort_key("Alpha")

    # Валидатор: предупреждение п. 3.14 при < 3 сокращений
    issues = validate_report(report, options=report.options)
    abbr_warns = [i for i in issues if "3.14" in i.message]
    assert len(abbr_warns) == 1
    assert abbr_warns[0].level == IssueLevel.WARNING

    doc = build_report_document(report)
    assert any(p.text == "ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ" for p in doc.paragraphs)
    assert any(p.text == "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ" for p in doc.paragraphs)
    assert len(doc.tables) == 2
    for tbl in doc.tables:
        borders = tbl._tbl.tblPr.find(qn("w:tblBorders"))
        assert borders is not None
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            assert borders.find(qn(f"w:{side}")).get(qn("w:val")) == "none"


# --------------------------------------------------------------------------
# 4. Валидатор битых ссылок и детектор утечек сырого LaTeX
# --------------------------------------------------------------------------


def test_validator_broken_refs_positive_and_negative(tmp_path: Path) -> None:
    img = _make_png(tmp_path / "f1.png")
    md = (
        "## 1 Эксперимент\n"
        "В 2026 году в лабораторной работе № 4 варианта (3) использован источник [1].\n"
        "По рисунку 1 и таблице 1 всё верно.\n"
        "Однако ссылка на рисунок 9 и формулу (1.3) неверна.\n\n"
        "Таблица 1 — Данные\n"
        "| X | Y |\n"
        "|---|---|\n"
        "| 1 | 2 |\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок 1]\n"
        "Рисунок 1 — График\n\n"
        "$$ z = x + y \\qquad (4.1) $$\n"
    )
    report = parse_markdown(md).document
    issues = validate_report(report, assets={"figure_1": [str(img)]}, options=report.options)
    broken = [i for i in issues if "Битая ссылка" in i.message]
    msgs = "\n".join(i.message for i in broken)
    assert "рисунок 9" in msgs
    assert "формула (1.3)" in msgs
    assert "2026" not in msgs
    assert "(3)" not in msgs
    assert "рисунок 1" not in msgs
    assert "таблицу 1" not in msgs
    assert all(i.level == IssueLevel.WARNING and i.source_line is not None for i in broken)


def test_linter_raw_latex_leak_detection() -> None:
    md = (
        "## 1 Расчёт $x$\n"
        "Корректная формула $O(n)$ не должна вызывать ошибку.\n"
        "Утечки: 10^{-10}, x^{2}, \\frac{1}{2}, \\alpha и \\le.\n"
        "Путь Windows C:\\Users\\test\\new.txt не должен срабатывать.\n"
        "```python\n"
        "s = r'\\alpha 10^{-10}'\n"
        "```\n"
        "Рисунок 1 — Зависимость $y$\n"
    )
    issues = lint_markdown_report(md)
    latex_issues = [i for i in issues if i.rule_id == "raw_latex"]
    lines = {i.source_line for i in latex_issues}
    assert 1 in lines  # $x$ в заголовке
    assert 2 not in lines  # валидная $O(n)$ в абзаце
    assert 3 in lines  # 10^{-10}, x^{2}, \frac, \alpha, \le
    assert 4 not in lines  # Windows путь
    assert 6 not in lines  # внутри блока кода
    assert 8 in lines  # $y$ в подписи рисунка


# --------------------------------------------------------------------------
# 5. Инвариант headless core/ и UI-сниппеты
# --------------------------------------------------------------------------


def test_core_modules_have_no_pyside6_imports() -> None:
    core_dir = Path("core")
    for py_file in sorted(core_dir.glob("*.py")):
        tree = ast.parse(py_file.read_text(encoding="utf-8-sig"), filename=str(py_file))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    assert not alias.name.startswith("PySide6"), f"{py_file}: {alias.name}"
            elif isinstance(node, ast.ImportFrom):
                mod = node.module or ""
                assert not mod.startswith("PySide6"), f"{py_file}: {mod}"


def test_ui_insert_gost_snippet_offscreen() -> None:
    from PySide6.QtWidgets import QApplication
    from ui.main_window import MainWindow

    app = QApplication.instance() or QApplication([])
    win = MainWindow()
    try:
        win.markdown_edit.setPlainText("## 1 Начало\nТекст.")
        assert win.insert_gost_snippet("note_single") is True
        assert "Примечание — Текст примечания." in win.markdown_edit.toPlainText()
        assert win.insert_gost_snippet("abstract") is True
        assert "[АВТОСТАТИСТИКА РЕФЕРАТА]" in win.markdown_edit.toPlainText()
        assert win.insert_gost_snippet("unknown_key") is False
    finally:
        win.close()
        app.processEvents()
