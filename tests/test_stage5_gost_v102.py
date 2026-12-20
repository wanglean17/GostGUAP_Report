"""Автотесты для обновления v1.0.2: многосоставные рисунки и гибкие настройки ГОСТ ГУАП."""

from __future__ import annotations

import json
import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt
from PIL import Image
from PySide6.QtWidgets import QApplication

from core.docx_builder import build_report_document
from core.models import ProjectDraft, ReportOptions, TitleData
from core.parser import parse_markdown
from core.project_io import load_project, save_project
from core.prompt_builder import PromptParams, build_prompt
from core.title_generator import OFFICIAL_HEADER_LINES, build_title_document, export_title_only
from core.validator import IssueLevel, validate_report
from ui.main_window import MainWindow


M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def _make_png(path: Path, size: tuple[int, int] = (200, 120), color=(40, 120, 200)) -> str:
    img = Image.new("RGB", size, color)
    img.save(path, "PNG")
    return str(path)


# --------------------------------------------------------------------------
# 1. Многосоставные рисунки и валидатор
# --------------------------------------------------------------------------


def test_multipart_figure_keeps_same_number_and_validator_matches(tmp_path: Path) -> None:
    md = (
        "## 1 Результаты\n\n"
        "На рисунке 1 показан первый интерфейс.\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок 1 – Главный экран]\n\n"
        "На рисунке 2 показан итоговый график.\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок 2 – График]\n"
    )
    img1 = _make_png(tmp_path / "p1.png")
    img2 = _make_png(tmp_path / "p2.png")
    img3 = _make_png(tmp_path / "p3.png")
    assets = {"figure_1": [img1, img2], "figure_2": [img3]}

    parsed = parse_markdown(md, work_num="3")
    issues = validate_report(parsed.document, assets=assets)
    assert not [i for i in issues if i.level == IssueLevel.ERROR]
    assert not [i for i in issues if i.level == IssueLevel.WARNING]

    doc = build_report_document(parsed.document, assets=assets)
    captions = [p.text for p in doc.paragraphs if p.text.startswith("Рисунок ")]
    assert captions == [
        "Рисунок 1 – Главный экран (часть 1)",
        "Рисунок 1 – Главный экран (часть 2)",
        "Рисунок 2 – График",
    ]


# --------------------------------------------------------------------------
# 2. Титульный лист: без кавычек, пробел в № 3, режимы short и official
# --------------------------------------------------------------------------


def test_title_page_no_auto_quotes_space_after_no_and_header_modes(tmp_path: Path) -> None:
    title = TitleData(
        department="41",
        teacher_position="Доцент",
        teacher_name="И. И. Иванов",
        work_type="ЛАБОРАТОРНОЙ",
        work_number="3",
        work_title="Исследование структур данных",
        course_label="по дисциплине:",
        course_name="Алгоритмы и структуры данных",
        student_group="4517",
        student_name="Е. В. Авдошин",
        year="2026",
    )

    # Short mode (standalone, 0 page breaks)
    short_path = tmp_path / "title_short.docx"
    export_title_only(title, short_path, header_mode="short")
    short_doc = Document(str(short_path))
    assert short_doc.paragraphs[0].text == "ГУАП"
    assert short_doc.tables[1].rows[0].cells[0].paragraphs[0].text == "ОТЧЕТ О ЛАБОРАТОРНОЙ РАБОТЕ № 3"
    assert short_doc.tables[1].rows[1].cells[0].paragraphs[0].text == "Исследование структур данных"
    assert (
        short_doc.tables[1].rows[2].cells[0].paragraphs[0].text
        == "по дисциплине: Алгоритмы и структуры данных"
    )
    assert "«" not in short_doc.tables[1].rows[2].cells[0].paragraphs[0].text
    assert sum(1 for br in short_doc.element.findall(".//" + qn("w:br")) if br.get(qn("w:type")) == "page") == 0

    # Official mode (3 lines of Ministry/SUAI header)
    official_doc = build_title_document(title, include_page_break=True, header_mode="official")
    top_texts = [p.text for p in official_doc.paragraphs[:3]]
    assert top_texts == list(OFFICIAL_HEADER_LINES)
    expected_sizes = [Pt(12), Pt(12), Pt(10)]
    for p, expected_size in zip(official_doc.paragraphs[:3], expected_sizes):
        assert p.alignment == WD_ALIGN_PARAGRAPH.CENTER
        assert p.runs
        assert all(r.font.size == expected_size for r in p.runs)
        assert all(r.font.name == "Times New Roman" for r in p.runs)
    assert any("КАФЕДРА № 41" == p.text for p in official_doc.paragraphs)
    assert any("Санкт-Петербург 2026" in p.text for p in official_doc.paragraphs)
    assert sum(1 for br in official_doc.element.findall(".//" + qn("w:br")) if br.get(qn("w:type")) == "page") == 1


# --------------------------------------------------------------------------
# 3. Режимы нумерации: continuous vs by_lab
# --------------------------------------------------------------------------


def test_numbering_modes_continuous_and_by_lab() -> None:
    md = (
        "## 1 Расчёты\n\n"
        "В таблице 1 приведены данные.\n\n"
        "Таблица 3.1 – Замеры\n\n"
        "| X | Y |\n|---|---|\n| 1 | 2 |\n\n"
        "В листинге 1 показан код.\n\n"
        "Листинг 3.1 – Алгоритм\n\n"
        "```python\nx = 1\n```\n\n"
        "$$ y = \\frac{a}{b} \\qquad (3.1) $$\n"
    )

    # continuous
    parsed_c = parse_markdown(md, work_num="3")
    parsed_c.document.title.work_number = "3"
    parsed_c.document.options = ReportOptions(numbering_mode="continuous")
    doc_c = build_report_document(parsed_c.document)
    assert any(p.text == "Таблица 1 – Замеры" for p in doc_c.paragraphs)
    assert any(p.text == "Листинг 1 – Алгоритм" for p in doc_c.paragraphs)
    assert any(
        p._p.find(f"{{{M_NS}}}oMath") is not None and p.text.endswith("\t(1)")
        for p in doc_c.paragraphs
    )

    # by_lab
    parsed_l = parse_markdown(md, work_num="3")
    parsed_l.document.title.work_number = "3"
    parsed_l.document.options = ReportOptions(numbering_mode="by_lab")
    doc_l = build_report_document(parsed_l.document)
    assert any(p.text == "Таблица 3.1 – Замеры" for p in doc_l.paragraphs)
    assert any(p.text == "Листинг 3.1 – Алгоритм" for p in doc_l.paragraphs)
    assert any(
        p._p.find(f"{{{M_NS}}}oMath") is not None and p.text.endswith("\t(3.1)")
        for p in doc_l.paragraphs
    )


# --------------------------------------------------------------------------
# 4. Маркеры списков (3 варианта) и обработка длинного тире (3 варианта)
# --------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("style", "expected_marker"),
    [
        ("hyphen", "-"),
        ("en_dash", "–"),
        ("dot", "•"),
    ],
)
def test_bullet_styles(style: str, expected_marker: str) -> None:
    md = "## 1 Списки\n\n- Первый\n    - Вложенный\n"
    parsed = parse_markdown(md)
    parsed.document.options = ReportOptions(bullet_style=style)
    doc = build_report_document(parsed.document)
    assert any(p.text == f"{expected_marker}\tПервый" for p in doc.paragraphs)
    assert any(p.text == f"{expected_marker}\tВложенный" for p in doc.paragraphs)


@pytest.mark.parametrize(
    ("mode", "expected_char"),
    [
        ("en_dash", "–"),
        ("hyphen", "-"),
        ("keep", "—"),
    ],
)
def test_em_dash_modes_and_code_preservation(mode: str, expected_char: str) -> None:
    md = (
        "## 1 Раздел — заголовок\n\n"
        "Текст — вне кода, а `inline — code` не трогаем.\n\n"
        "Листинг 1 – Код — пример\n\n"
        "```python\ns = 'строка — в коде'\n```\n"
    )
    parsed = parse_markdown(md)
    parsed.document.options = ReportOptions(em_dash_mode=mode)
    doc = build_report_document(parsed.document)

    assert any(p.text == f"1\tРаздел {expected_char} заголовок" for p in doc.paragraphs)
    body = next(p for p in doc.paragraphs if p.text.startswith("Текст"))
    assert f"Текст {expected_char} вне кода" in body.text
    assert "inline — code" in body.text
    assert any(p.text == f"Листинг 1 – Код {expected_char} пример" for p in doc.paragraphs)

    cap = next(p for p in doc.paragraphs if p.text.startswith("Листинг 1"))
    code_text = "".join(cap._p.getnext().itertext())
    assert "строка — в коде" in code_text


# --------------------------------------------------------------------------
# 5. Разрывы страниц, ЗАКЛЮЧЕНИЕ и перенос длинных таблиц
# --------------------------------------------------------------------------


def test_section_page_breaks_and_conclusion_strict_title() -> None:
    md = (
        "## 1 Первый раздел\n\nТекст первого раздела.\n\n"
        "## 2 Второй раздел\n\nТекст второго раздела.\n\n"
        "## Выводы\n\nИтоговый текст.\n"
    )
    parsed = parse_markdown(md)
    parsed.document.options = ReportOptions(
        section_page_breaks=True,
        conclusion_title="ЗАКЛЮЧЕНИЕ",
    )
    doc = build_report_document(parsed.document)

    s1 = next(p for p in doc.paragraphs if p.text == "1\tПервый раздел")
    s2 = next(p for p in doc.paragraphs if p.text == "2\tВторой раздел")
    concl = next(p for p in doc.paragraphs if p.text == "ЗАКЛЮЧЕНИЕ")

    # Первый раздел после титульника начинается со 2-й страницы через page_break_before,
    # без дополнительного w:br[@w:type="page"] на титульнике (пустая страница не плодится)
    assert s1.paragraph_format.page_break_before is True
    city = next(p for p in doc.paragraphs if "Санкт-Петербург" in p.text)
    assert not any(
        br.get(qn("w:type")) == "page"
        for br in city._p.findall(".//" + qn("w:br"))
    )
    # Второй раздел начинается с новой страницы
    assert s2.paragraph_format.page_break_before is True
    # Заключение: КАПСОМ, по центру, с новой страницы
    assert concl.paragraph_format.page_break_before is True
    assert concl.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert concl.runs[0].bold is True


def test_table_continuation_headers_and_column_numbering() -> None:
    long_rows = "\n".join(f"| R{i} | V{i} | D{i} |" for i in range(1, 8))  # 7 строк данных (> 5)
    short_rows = "\n".join(f"| S{i} | W{i} |" for i in range(1, 4))  # 3 строки данных (<= 5)
    md = (
        "## 1 Таблицы\n\n"
        "Таблица 1 – Длинная\n\n"
        "| Кол A | Кол B | Кол C |\n|---|---|---|\n"
        f"{long_rows}\n\n"
        "Таблица 2 – Короткая\n\n"
        "| X | Y |\n|---|---|\n"
        f"{short_rows}\n"
    )

    parsed = parse_markdown(md)
    parsed.document.options = ReportOptions(table_continuation=True)
    doc = build_report_document(parsed.document)

    # Таблица 1 (длинная): шапка + строка номеров столбцов (1, 2, 3), обе с w:tblHeader
    cap1 = next(p for p in doc.paragraphs if p.text.startswith("Таблица 1"))
    t1_el = cap1._p.getnext()
    t1 = next(t for t in doc.tables if t._tbl is t1_el)
    assert len(t1.rows) == 1 + 1 + 7  # шапка + номера колонок + 7 строк данных
    assert [c.text for c in t1.rows[1].cells] == ["1", "2", "3"]
    assert t1.rows[0]._tr.find(qn("w:trPr")).find(qn("w:tblHeader")) is not None
    assert t1.rows[1]._tr.find(qn("w:trPr")).find(qn("w:tblHeader")) is not None
    assert t1.rows[2]._tr.find(qn("w:trPr")).find(qn("w:tblHeader")) is None
    for row in t1.rows:
        assert row._tr.find(qn("w:trPr")).find(qn("w:cantSplit")) is not None

    # Таблица 2 (короткая): строка номеров НЕ добавляется, но w:tblHeader на шапке есть
    cap2 = next(p for p in doc.paragraphs if p.text.startswith("Таблица 2"))
    t2_el = cap2._p.getnext()
    t2 = next(t for t in doc.tables if t._tbl is t2_el)
    assert len(t2.rows) == 1 + 3
    assert t2.rows[0]._tr.find(qn("w:trPr")).find(qn("w:tblHeader")) is not None


# --------------------------------------------------------------------------
# 6. Обратная совместимость старого .gostrep
# --------------------------------------------------------------------------


def test_backward_compatibility_old_gostrep_without_new_options(tmp_path: Path) -> None:
    old_payload = {
        "version": 1,
        "title": {
            "department": "41",
            "work_type": "ЛАБОРАТОРНОЙ",
            "work_number": "2",
            "work_title": "Старый проект",
        },
        "options": {
            "include_toc": True,
            "include_references": False,
            "include_title_page": True,
            "syntax_highlight": True,
        },
        "markdown": "## 1 Раздел\n\nТекст.\n",
        "assets": {},
    }
    p = tmp_path / "legacy.gostrep"
    p.write_text(json.dumps(old_payload, ensure_ascii=False), encoding="utf-8")

    loaded = load_project(p)
    assert loaded.options.include_toc is True
    assert loaded.options.title_header_mode == "short"
    assert loaded.options.numbering_mode == "continuous"
    assert loaded.options.bullet_style == "hyphen"
    assert loaded.options.em_dash_mode == "en_dash"
    assert loaded.options.conclusion_title == "Выводы"
    assert loaded.options.section_page_breaks is False
    assert loaded.options.table_continuation is False

    # Round-trip с новыми значениями
    loaded.options.title_header_mode = "official"
    loaded.options.numbering_mode = "by_lab"
    loaded.options.bullet_style = "dot"
    loaded.options.em_dash_mode = "keep"
    loaded.options.conclusion_title = "ЗАКЛЮЧЕНИЕ"
    loaded.options.section_page_breaks = True
    loaded.options.table_continuation = True

    p2 = save_project(loaded, tmp_path / "v102.gostrep")
    reloaded = load_project(p2)
    assert reloaded.options == loaded.options


# --------------------------------------------------------------------------
# 7. Синхронизация конструктора промтов в UI
# --------------------------------------------------------------------------


def test_prompt_tab_auto_syncs_options_from_tab1(qapp: QApplication, tmp_path: Path) -> None:
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
    )
    try:
        # По умолчанию: continuous + Выводы
        initial = win.prompt_tab.current_prompt()
        assert "Таблица 1" in initial
        assert "Листинг 1" in initial
        assert "## Выводы" in initial

        # Переключаем на вкладке 1 на by_lab и ЗАКЛЮЧЕНИЕ
        win.title_form.work_number_edit.setText("5")
        win.prompt_tab.work_number_edit.setText("5")
        idx_by_lab = win.numbering_mode_combo.findData("by_lab")
        win.numbering_mode_combo.setCurrentIndex(idx_by_lab)
        idx_concl = win.conclusion_title_combo.findData("ЗАКЛЮЧЕНИЕ")
        win.conclusion_title_combo.setCurrentIndex(idx_concl)

        updated = win.prompt_tab.current_prompt()
        assert "Таблица 5.1" in updated
        assert "Листинг 5.1" in updated
        assert "(5.1)" in updated
        assert "## ЗАКЛЮЧЕНИЕ" in updated
    finally:
        win.close()


# --------------------------------------------------------------------------
# 8. Автосинхронизация ссылок (continuous <-> by_lab) без порчи кода
# --------------------------------------------------------------------------


def test_auto_sync_references_by_lab_to_continuous_preserves_code() -> None:
    md = (
        "## 1 Эксперимент\n\n"
        "Сводка приведена в таблице 5.1, табл. 5.2, в таблицах 5.3 и 5.4, а также таблицы 5.1–5.4. "
        "Код показан в листинге 5.1, в листингах 5.3 и 5.4 и листинги 5.1–5.2. "
        "Оценка (5.2) следует из (5.1), а инлайн-код `таблица 5.1 и листинг 5.1 и (5.2)` не меняется.\n\n"
        "- В пункте списка упоминается таблица 5.2, листинг 5.2 и формула (5.2).\n\n"
        "Таблица 5.1 – Первая\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\n"
        "Таблица 5.2 – Вторая\n\n| A | B |\n|---|---|\n| 3 | 4 |\n\n"
        "Таблица 5.3 – Третья\n\n| A | B |\n|---|---|\n| 5 | 6 |\n\n"
        "Таблица 5.4 – Четвёртая\n\n| A | B |\n|---|---|\n| 7 | 8 |\n\n"
        "Листинг 5.1 – Код 1\n\n```python\n# таблица 5.1, листинг 5.1, (5.2)\nx = 1\n```\n\n"
        "Листинг 5.2 – Код 2\n\n```python\ny = 2\n```\n\n"
        "Листинг 5.3 – Код 3\n\n```python\nz = 3\n```\n\n"
        "Листинг 5.4 – Код 4\n\n```python\nw = 4\n```\n\n"
        "$$ a = b + c \\qquad (5.1) $$\n\n"
        "$$ y = \\frac{a}{b} \\qquad (5.2) $$\n"
    )
    parsed = parse_markdown(md, work_num="5")
    parsed.document.title.work_number = "5"
    parsed.document.options = ReportOptions(numbering_mode="continuous")

    doc = build_report_document(parsed.document)
    body = next(p.text for p in doc.paragraphs if p.text.startswith("Сводка приведена"))
    assert "в таблице 1" in body
    assert "табл. 2" in body
    assert "в таблицах 3 и 4" in body
    assert "таблицы 1–4" in body
    assert "в листинге 1" in body
    assert "в листингах 3 и 4" in body
    assert "листинги 1–2" in body
    assert "Оценка (2) следует из (1)" in body
    # Инлайн-код не затронут
    assert "таблица 5.1 и листинг 5.1 и (5.2)" in body

    list_para = next(p.text for p in doc.paragraphs if "В пункте списка" in p.text)
    assert "таблица 2, листинг 2 и формула (2)" in list_para

    # Код внутри листинга не затронут
    cap = next(p for p in doc.paragraphs if p.text == "Листинг 1 – Код 1")
    code_text = "".join(cap._p.getnext().itertext())
    assert "# таблица 5.1, листинг 5.1, (5.2)" in code_text


def test_auto_sync_references_continuous_to_by_lab_context_and_code() -> None:
    md = (
        "## 1 Обратный перевод\n\n"
        "В таблице 1 и в таблицах 1 и 2 сведены данные, а в листинге 1 и листингах 1–2 дан код. "
        "По формуле (1) и соотношению (2) получаем ответ. "
        "Вариант (2) без контекста и функция f(2) не трогаются, как и `таблица 1 и (2)`.\n\n"
        "Зависимость задаётся в виде (2):\n\n"
        "Таблица 1 – Первая\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\n"
        "Таблица 2 – Вторая\n\n| A | B |\n|---|---|\n| 3 | 4 |\n\n"
        "Листинг 1 – Код 1\n\n```python\n# таблица 1, (2)\na = 1\n```\n\n"
        "Листинг 2 – Код 2\n\n```python\nb = 2\n```\n\n"
        "$$ x = 1 \\qquad (1) $$\n\n"
        "$$ y = \\frac{x}{2} \\qquad (2) $$\n"
    )
    parsed = parse_markdown(md, work_num="5")
    parsed.document.title.work_number = "5"
    parsed.document.options = ReportOptions(numbering_mode="by_lab")

    doc = build_report_document(parsed.document)
    body = next(p.text for p in doc.paragraphs if p.text.startswith("В таблице "))
    assert "В таблице 5.1 и в таблицах 5.1 и 5.2" in body
    assert "в листинге 5.1 и листингах 5.1–5.2" in body
    assert "По формуле (5.1) и соотношению (5.2)" in body
    assert "Вариант (2) без контекста" in body
    assert "f(2)" in body
    assert "таблица 1 и (2)" in body

    end_para = next(p.text for p in doc.paragraphs if p.text.startswith("Зависимость задаётся"))
    assert end_para == "Зависимость задаётся в виде (5.2):"

    cap = next(p for p in doc.paragraphs if p.text == "Листинг 5.1 – Код 1")
    code_text = "".join(cap._p.getnext().itertext())
    assert "# таблица 1, (2)" in code_text


# --------------------------------------------------------------------------
# 9. Валидатор: переключение numbering_mode и парные/диапазонные ссылки
# --------------------------------------------------------------------------


def test_validator_no_false_warnings_on_numbering_switch_and_paired_refs(tmp_path: Path) -> None:
    md = (
        "## 1 Реализация\n\n"
        "Основные параметры приведены в таблицах 5.1–5.2.\n\n"
        "Таблица 5.1 – Первая\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\n"
        "Таблица 5.2 – Вторая\n\n| A | B |\n|---|---|\n| 3 | 4 |\n\n"
        "Алгоритм показан в листингах 5.3 и 5.4.\n\n"
        "Листинг 5.3 – Первый модуль\n\n```python\nx = 1\n```\n\n"
        "Листинг 5.4 – Второй модуль\n\n```python\ny = 2\n```\n\n"
        "Скриншоты показаны на рисунках 1 и 2.\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок 1 – Окно 1]\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок 2 – Окно 2]\n"
    )
    img1 = _make_png(tmp_path / "f1.png")
    img2 = _make_png(tmp_path / "f2.png")
    assets = {"figure_1": [img1], "figure_2": [img2]}

    parsed = parse_markdown(md, work_num="5")
    parsed.document.title.work_number = "5"

    # В режиме continuous (автосинхронизация 5.x -> 1..2) ложных WARNING быть не должно
    issues_c = validate_report(
        parsed.document,
        assets=assets,
        options=ReportOptions(numbering_mode="continuous"),
    )
    assert not issues_c

    # И в режиме by_lab ложных WARNING быть не должно
    issues_l = validate_report(
        parsed.document,
        assets=assets,
        options=ReportOptions(numbering_mode="by_lab"),
    )
    assert not issues_l

    # Если второй листинг реально не упомянут, предупреждение должно остаться
    md_missing_second = (
        "## 1 Реализация\n\n"
        "Показано только в листинге 5.1.\n\n"
        "Листинг 5.1 – Первый\n\n```python\nx = 1\n```\n\n"
        "Листинг 5.2 – Неупомянутый\n\n```python\ny = 2\n```\n"
    )
    parsed_miss = parse_markdown(md_missing_second, work_num="5")
    parsed_miss.document.title.work_number = "5"
    warns_miss = [
        i.message
        for i in validate_report(
            parsed_miss.document,
            options=ReportOptions(numbering_mode="continuous"),
        )
        if i.level == IssueLevel.WARNING
    ]
    assert not any("Листинг 1" in w for w in warns_miss)
    assert any("Листинг 2" in w for w in warns_miss)


# --------------------------------------------------------------------------
# 10. Вкладка 2: согласование статуса парсера и замечаний валидатора ГОСТ
# --------------------------------------------------------------------------


def test_tab2_parser_warnings_reflects_validator_issues(
    qapp: QApplication, tmp_path: Path
) -> None:
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
    )
    try:
        # 1) Синтаксических ошибок парсера нет, но есть замечания валидатора (неупомянутая таблица)
        md_val_only = (
            "## 1 Раздел\n\n"
            "Текст без ссылки.\n\n"
            "Таблица 1 – Данные\n\n| A | B |\n|---|---|\n| 1 | 2 |\n"
        )
        win.markdown_edit.setPlainText(md_val_only)
        win.parse_current_markdown()

        items = [
            win.parser_warnings_list.item(i).text()
            for i in range(win.parser_warnings_list.count())
        ]
        assert len(items) == 1
        assert items[0] == "Ошибок парсера нет. Замечаний валидатора ГОСТ: 1 (см. вкладку 4)."

        # 2) Есть и предупреждение парсера, и замечания валидатора
        md_both = (
            "## 1 Раздел\n\n"
            "[ВСТАВИТЬ НЕИЗВЕСТНОЕ]\n\n"
            "Таблица 1 – Данные\n\n| A | B |\n|---|---|\n| 1 | 2 |\n"
        )
        win.markdown_edit.setPlainText(md_both)
        win.parse_current_markdown()

        items_both = [
            win.parser_warnings_list.item(i).text()
            for i in range(win.parser_warnings_list.count())
        ]
        assert any(t.startswith("⚠ ") for t in items_both)
        assert any(
            t == f"Замечаний валидатора ГОСТ: {len(win._last_issues)} (см. вкладку 4)."
            for t in items_both
        )

        # 3) Нет ни ошибок парсера, ни замечаний валидатора
        md_clean = (
            "## 1 Раздел\n\n"
            "В таблице 1 показаны данные.\n\n"
            "Таблица 1 – Данные\n\n| A | B |\n|---|---|\n| 1 | 2 |\n"
        )
        win.markdown_edit.setPlainText(md_clean)
        win.parse_current_markdown()

        items_clean = [
            win.parser_warnings_list.item(i).text()
            for i in range(win.parser_warnings_list.count())
        ]
        assert items_clean == ["Предупреждений парсера нет."]
    finally:
        win.close()
