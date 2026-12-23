"""Тесты официальных стилей Word ГУАП, режима by_section и многофайловых рисунков."""

from __future__ import annotations

from pathlib import Path

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from PIL import Image

from core.docx_builder import build_report_document
from core.models import ReportOptions
from core.parser import parse_markdown
from core.profiles import DEFAULT_STYLE_NAMES, ProfileManager
from core.prompt_builder import PromptParams, build_prompt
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


def _outline_lvl(style) -> str | None:
    ppr = style.element.find(qn("w:pPr"))
    if ppr is None:
        return None
    ol = ppr.find(qn("w:outlineLvl"))
    return ol.get(qn("w:val")) if ol is not None else None


def test_guap_named_styles_and_ooxml_flags(tmp_path: Path) -> None:
    mgr = ProfileManager(user_dir=tmp_path / "profiles")
    md = (
        "## ВВЕДЕНИЕ\n"
        "Текст введения — проверка тире.\n\n"
        "## 1 Архитектура\n"
        "Основной абзац текста.\n\n"
        "### 1.1 Модули\n"
        "- Пункт маркированного списка\n\n"
        "1. Первый нумерованный пункт\n\n"
        "## ЗАКЛЮЧЕНИЕ\n"
        "Итог работы.\n"
    )
    parsed = parse_markdown(md)
    report = parsed.document
    report.options = mgr.resolve_options(
        "guap_gost_14",
        base_options=ReportOptions(include_toc=True, include_references=True),
    )
    doc = build_report_document(report)

    # Поля и размер страницы
    sec = doc.sections[0]
    assert abs(sec.top_margin.cm - 2.0) < 0.05
    assert abs(sec.bottom_margin.cm - 2.0) < 0.05
    assert abs(sec.left_margin.cm - 3.0) < 0.05
    assert abs(sec.right_margin.cm - 1.5) < 0.05

    # Все официальные стили присутствуют (для роли body при дефолтном имени используется встроенный Body Text)
    for role, name in DEFAULT_STYLE_NAMES.items():
        if role == "body" and name == "Основной текст":
            st = next((s for s in doc.styles if s.style_id == "BodyText"), None)
            assert st is not None, "Отсутствует встроенный стиль Word BodyText (роль body)"
            assert st.name == "Body Text"
            assert st.element.get(qn("w:customStyle")) is None
        else:
            st = _style_by_name(doc, name)
            assert st is not None, f"Отсутствует стиль Word {name!r} (роль {role})"

    # Проверка w:outlineLvl
    assert _outline_lvl(_style_by_name(doc, "Структурный элемент (содержание)")) == "0"
    assert _outline_lvl(_style_by_name(doc, "Структурный элемент (без содержания)")) is None
    assert _outline_lvl(_style_by_name(doc, "Заголовок раздела")) == "0"
    assert _outline_lvl(_style_by_name(doc, "Заголовок подраздела")) == "1"
    assert _outline_lvl(_style_by_name(doc, "Заголовок пункта")) == "2"
    assert _outline_lvl(_style_by_name(doc, "Заголовок приложения")) == "0"

    # Проверка w:suppressAutoHyphens, w:keepNext, w:pageBreakBefore, w:caps
    h_sec = _style_by_name(doc, "Заголовок раздела")
    assert h_sec.element.find(f"{qn('w:pPr')}/{qn('w:suppressAutoHyphens')}") is not None
    assert h_sec.paragraph_format.keep_with_next is True
    assert h_sec.paragraph_format.page_break_before is True

    h_item = _style_by_name(doc, "Заголовок пункта")
    assert h_item.font.bold is True
    assert h_item.element.find(f"{qn('w:pPr')}/{qn('w:suppressAutoHyphens')}") is not None

    struct_no_toc = _style_by_name(doc, "Структурный элемент (без содержания)")
    assert struct_no_toc.element.find(f"{qn('w:rPr')}/{qn('w:caps')}") is not None

    # Поле TOC и updateFields
    instrs = [t.text.strip() for t in doc.element.body.iter(qn("w:instrText")) if t.text]
    assert any(t == 'TOC \\o "1-3" \\h \\z \\u' for t in instrs)
    assert doc.settings.element.find(qn("w:updateFields")).get(qn("w:val")) == "true"

    # Проверка применения стилей на абзацах документа
    toc_p = next(p for p in doc.paragraphs if p.text == "СОДЕРЖАНИЕ")
    assert toc_p.style.name == "Структурный элемент (без содержания)"
    h1_p = next(p for p in doc.paragraphs if p.text.startswith("1\tАрхитектура"))
    assert h1_p.style.name == "Заголовок раздела"
    h2_p = next(p for p in doc.paragraphs if p.text.startswith("1.1\tМодули"))
    assert h2_p.style.name == "Заголовок подраздела"
    body_p = next(p for p in doc.paragraphs if p.text == "Основной абзац текста.")
    assert body_p.style.style_id == "BodyText"
    assert body_p.style.name == "Body Text"
    assert _style_by_name(doc, "Основной текст") is None

    # Профиль guap_gost_14: 14 пт, длинное тире «—», ЗАКЛЮЧЕНИЕ
    assert body_p.runs[0].font.size.pt == 14
    assert any("—" in p.text for p in doc.paragraphs if "проверка тире" in p.text)
    assert any(p.text == "ЗАКЛЮЧЕНИЕ" for p in doc.paragraphs)


def test_humanities_profile_references_title_and_custom_margins(tmp_path: Path) -> None:
    mgr = ProfileManager(user_dir=tmp_path / "profiles")
    md = "## 1 Обзор\nТекст.\n"
    report = parse_markdown(md).document
    report.options = mgr.resolve_options(
        "guap_humanities_14",
        overrides={"margin_left_cm": 2.5},
        base_options=ReportOptions(include_references=True),
    )
    doc = build_report_document(report)
    assert abs(doc.sections[0].left_margin.cm - 2.5) < 0.05
    assert any(p.text == "БИБЛИОГРАФИЧЕСКИЙ СПИСОК" for p in doc.paragraphs)


def test_numbering_mode_by_section_with_refs_and_validator(tmp_path: Path) -> None:
    img1 = _make_png(tmp_path / "f1.png", (100, 50, 50))
    img2 = _make_png(tmp_path / "f2.png", (50, 100, 50))
    img3 = _make_png(tmp_path / "f3.png", (50, 50, 100))

    md = (
        "## ВВЕДЕНИЕ\n"
        "Во введении показан рисунок 1.\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок 1]\n"
        "Рисунок 1 – Схема во введении\n\n"
        "## 1 Первый раздел\n"
        "Смотрим таблицу 1, рисунок 2, листинг 1 и формулу (1).\n\n"
        "Таблица 1 – Первая таблица\n"
        "| A | B |\n"
        "|---|---|\n"
        "| 1 | 2 |\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок 2]\n"
        "Рисунок 2 – Первый рисунок раздела 1\n\n"
        "Листинг 1 – Код раздела 1\n"
        "```python\n"
        "x = 1\n"
        "```\n\n"
        "$$ y = x + 1 \\qquad (1) $$\n\n"
        "## 2 Второй раздел\n"
        "Смотрим таблицу 2, рисунок 3 и листинг 2.\n\n"
        "Таблица 2 – Таблица раздела 2\n"
        "| C | D |\n"
        "|---|---|\n"
        "| 3 | 4 |\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок 3]\n"
        "Рисунок 3 – Рисунок раздела 2\n\n"
        "Листинг 2 – Код раздела 2\n"
        "```python\n"
        "y = 2\n"
        "```\n\n"
        "## ЗАКЛЮЧЕНИЕ\n"
        "Готово.\n"
    )
    parsed = parse_markdown(md)
    report = parsed.document
    report.options = ReportOptions(
        numbering_mode="by_section",
        table_caption_align="left",
        caption_dash="—",
    )
    assets = {
        "figure_1": [str(img1)],
        "figure_2": [str(img2)],
        "figure_3": [str(img3)],
    }

    # Валидатор не должен давать ошибок, если все слоты заполнены
    issues = validate_report(report, assets=assets, options=report.options)
    assert not [i for i in issues if i.level == IssueLevel.ERROR]

    # Проверяем формат номеров при пустом слоте в разделе 2
    issues_missing = validate_report(
        report,
        assets={"figure_1": [str(img1)], "figure_2": [str(img2)]},
        options=report.options,
    )
    assert any("2.1" in i.message for i in issues_missing if i.slot_id == "figure_3")

    doc = build_report_document(report, assets=assets)
    texts = [p.text for p in doc.paragraphs]

    # Fallback до первого H1
    assert any(t == "Рисунок 1 — Схема во введении" for t in texts)
    # Раздел 1
    assert any(t == "Таблица 1.1 — Первая таблица" for t in texts)
    assert any(t == "Рисунок 1.1 — Первый рисунок раздела 1" for t in texts)
    assert any(t == "Листинг 1.1 — Код раздела 1" for t in texts)
    # Раздел 2 — счётчики сброшены
    assert any(t == "Таблица 2.1 — Таблица раздела 2" for t in texts)
    assert any(t == "Рисунок 2.1 — Рисунок раздела 2" for t in texts)
    assert any(t == "Листинг 2.1 — Код раздела 2" for t in texts)
    # Формула в разделе 1 -> (1.1)
    assert "(1.1)" in doc.element.xml
    # Пересчёт текстовых ссылок
    assert any("таблицу 1.1" in t and "рисунок 1.1" in t and "листинг 1.1" in t and "(1.1)" in t for t in texts)
    assert any("таблицу 2.1" in t and "рисунок 2.1" in t and "листинг 2.1" in t for t in texts)

    # Промт для ИИ тоже синхронизируется с by_section
    prompt = build_prompt(PromptParams(numbering_mode="by_section", caption_dash="—"))
    assert "Таблица 1.1 — Название" in prompt
    assert "Рисунок S.N" in prompt
    assert "(1.1)" in prompt


def test_multifile_figure_slot_keeps_number_without_shifting_in_by_section(tmp_path: Path) -> None:
    p1 = _make_png(tmp_path / "p1.png", (200, 60, 60))
    p2 = _make_png(tmp_path / "p2.png", (60, 200, 60))
    p3 = _make_png(tmp_path / "p3.png", (60, 60, 200))

    md = (
        "## 1 Эксперимент\n"
        "На рисунке 1 показан интерфейс, на рисунке 2 показан результат.\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок 1]\n"
        "Рисунок 1 – Окно программы\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок 2]\n"
        "Рисунок 2 – Итог расчёта\n"
    )
    report = parse_markdown(md).document
    report.options = ReportOptions(numbering_mode="by_section")
    assets = {
        "figure_1": [str(p1), str(p2)],
        "figure_2": [str(p3)],
    }
    doc = build_report_document(report, assets=assets)
    caps = [p.text for p in doc.paragraphs if p.text.startswith("Рисунок ")]
    assert caps == [
        "Рисунок 1.1 – Окно программы (часть 1)",
        "Рисунок 1.1 – Окно программы (часть 2)",
        "Рисунок 1.2 – Итог расчёта",
    ]
    ref_p = next(p.text for p in doc.paragraphs if "показан интерфейс" in p.text)
    assert "рисунке 1.1" in ref_p
    assert "рисунке 1.2" in ref_p


def test_conclusion_title_vyvody_not_forced_uppercase() -> None:
    md = "## 1 Тест\nТекст.\n\n## Выводы\nИтог.\n"
    report = parse_markdown(md).document
    report.options = ReportOptions(use_guap_styles=True, conclusion_title="Выводы")
    doc = build_report_document(report)
    concl = next(p for p in doc.paragraphs if p.text == "Выводы")
    caps = concl.runs[0]._r.find(f"{qn('w:rPr')}/{qn('w:caps')}")
    assert caps is not None and caps.get(qn("w:val")) == "0"
    assert concl.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
