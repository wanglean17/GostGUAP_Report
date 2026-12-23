"""Тесты Этапа 2B/6 (v2.0.0): полиш 2A и подсистема автоматизированных приложений."""

from __future__ import annotations

import ast
import os
from pathlib import Path
from typing import Any

import pytest
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from PIL import Image

from core.docx_builder import build_report_document
from core.models import (
    APPENDIX_CYRILLIC_ALPHABET,
    APPENDIX_FORBIDDEN_LABELS,
    APPENDIX_LATIN_ALPHABET,
    BlockType,
    ReportOptions,
    appendix_label,
    appendix_label_rank,
    expand_appendix_label_range,
)
from core.parser import parse_markdown
from core.validator import IssueLevel, validate_report


def _make_png(path: Path, size: tuple[int, int] = (120, 80), color: tuple[int, int, int] = (30, 90, 180)) -> Path:
    im = Image.new("RGB", size, color)
    im.save(path, format="PNG")
    return path


def _style_by_name(doc, name: str):
    low = name.strip().lower()
    for st in doc.styles:
        if (st.name or "").strip().lower() == low:
            return st
    raise AssertionError(f"Style not found: {name}")


def _outline_lvl(obj) -> str | None:
    el = obj.element if hasattr(obj, "element") else obj._p
    ppr = el.find(qn("w:pPr"))
    if ppr is None:
        return None
    ol = ppr.find(qn("w:outlineLvl"))
    return ol.get(qn("w:val")) if ol is not None else None


def _all_instr_text(paragraph) -> str:
    return "".join(el.text or "" for el in paragraph._p.findall(".//" + qn("w:instrText")))


# --------------------------------------------------------------------------
# 0. Полиш по итогам ручной проверки Этапа 2A/6
# --------------------------------------------------------------------------


def test_abstract_before_toc_and_counts_all_document_objects():
    md = (
        "# РЕФЕРАТ\n\n"
        "[АВТОСТАТИСТИКА РЕФЕРАТА]\n\n"
        "Ключевые слова: ТЕСТ, ПРИЛОЖЕНИЕ, ОТЧЁТ\n\n"
        "Краткое описание работы.\n\n"
        "## 1 Основная часть\n\n"
        "См. таблицу 1 и приложение А.\n\n"
        "Таблица 1 – Основные показатели\n"
        "| Показатель | Значение |\n"
        "|---|---|\n"
        "| Время | 10 мс |\n\n"
        "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n\n"
        "1. ГОСТ 7.32-2017.\n\n"
        "## ПРИЛОЖЕНИЕ: Дополнительные таблицы\n\n"
        "В таблице А.1 показаны детали.\n\n"
        "Таблица А.1 – Детали\n"
        "| Параметр | Значение |\n"
        "|---|---|\n"
        "| Точность | 0.99 |\n"
    )
    parsed = parse_markdown(md)
    parsed.document.options = ReportOptions(
        include_toc=True,
        include_references=True,
        include_title_page=True,
        use_guap_styles=True,
    )
    doc = build_report_document(parsed.document)
    texts = [p.text for p in doc.paragraphs]

    idx_abs = texts.index("РЕФЕРАТ")
    idx_toc = texts.index("СОДЕРЖАНИЕ")
    idx_main = next(i for i, t in enumerate(texts) if t.startswith("1\tОсновная часть"))
    idx_refs = texts.index("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    idx_app = texts.index("ПРИЛОЖЕНИЕ А")

    assert idx_abs < idx_toc < idx_main < idx_refs < idx_app

    # Статистика в реферате считает объекты всего документа (включая таблицы приложений и само приложение)
    stats_p = next(p for p in doc.paragraphs if p.text.startswith("Отчёт "))
    assert "2\u00A0табл." in stats_p.text
    assert "1\u00A0источн." in stats_p.text
    assert "1\u00A0прил." in stats_p.text

    # СОДЕРЖАНИЕ начинается с новой страницы после РЕФЕРАТ
    toc_p = doc.paragraphs[idx_toc]
    assert toc_p.paragraph_format.page_break_before is True


def test_term_table_left_alignment_and_toc_tab_stops():
    md = (
        "## ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ\n\n"
        "| Термин | Определение |\n"
        "|---|---|\n"
        "| Кэш | быстрая память |\n"
        "| Стек | структура LIFO |\n\n"
        "## 1 Раздел\n\n"
        "Текст раздела.\n"
    )
    parsed = parse_markdown(md)
    parsed.document.options = ReportOptions(
        include_toc=True,
        include_title_page=False,
        use_guap_styles=True,
    )
    doc = build_report_document(parsed.document)

    assert len(doc.tables) == 1
    for row in doc.tables[0].rows:
        for cell in row.cells:
            assert cell.paragraphs[0].paragraph_format.alignment == WD_ALIGN_PARAGRAPH.LEFT

    for style_name, expected_left_tab in (("toc 1", "360"), ("toc 2", "720"), ("toc 3", "1140")):
        st = _style_by_name(doc, style_name)
        tabs = st.element.find(qn("w:pPr")).findall(qn("w:tabs") + "/" + qn("w:tab"))
        assert len(tabs) == 2, f"{style_name}: ожидаются 2 таб-стопа (left + right dot)"
        assert tabs[0].get(qn("w:val")) == "left"
        assert tabs[0].get(qn("w:leader")) == "none"
        assert tabs[0].get(qn("w:pos")) == expected_left_tab
        assert tabs[1].get(qn("w:val")) == "right"
        assert tabs[1].get(qn("w:leader")) == "dot"
        assert int(tabs[1].get(qn("w:pos"))) == 9354


# --------------------------------------------------------------------------
# 1. Алфавит обозначений и парсинг приложений
# --------------------------------------------------------------------------


def test_appendix_alphabet_strict_gost():
    assert len(APPENDIX_CYRILLIC_ALPHABET) == 25
    assert len(APPENDIX_LATIN_ALPHABET) == 24
    for ch in "ЁЗЙОЧЪЫЬ":
        assert ch not in APPENDIX_CYRILLIC_ALPHABET
        assert ch in APPENDIX_FORBIDDEN_LABELS
    for ch in "IO":
        assert ch not in APPENDIX_LATIN_ALPHABET
        assert ch in APPENDIX_FORBIDDEN_LABELS

    seq_cyr = [appendix_label(i) for i in range(1, 26)]
    assert seq_cyr == list(APPENDIX_CYRILLIC_ALPHABET)
    assert seq_cyr[0] == "А"
    assert seq_cyr[-1] == "Я"

    seq_lat = [appendix_label(i) for i in range(26, 50)]
    assert seq_lat == list(APPENDIX_LATIN_ALPHABET)
    assert seq_lat[0] == "A"
    assert seq_lat[-1] == "Z"

    assert [appendix_label(i) for i in (50, 51, 52)] == ["1", "2", "3"]
    assert appendix_label_rank("А") == 1
    assert appendix_label_rank("Я") == 25
    assert appendix_label_rank("A") == 26
    assert appendix_label_rank("1") == 50
    assert expand_appendix_label_range("А", "Г") == {"А", "Б", "В", "Г"}


def test_parser_recognizes_appendix_variants_and_avoids_false_positives():
    md = (
        "## 1 Введение в тему\n\n"
        "Текст раздела.\n\n"
        "## Приложение к лабораторной работе\n\n"
        "Это обычный раздел, а не приложение ГОСТ.\n\n"
        "# ПРИЛОЖЕНИЕ: Исходные данные\n\n"
        "Данные первого приложения.\n\n"
        "## ПРИЛОЖЕНИЕ Б. Схемы\n\n"
        "Схемы второго приложения.\n\n"
        "## ПРИЛОЖЕНИЕ Ё — Запрещённая буква\n\n"
        "Текст третьего приложения.\n\n"
        "## Приложение Г\n"
        "Заголовок на следующей строке\n\n"
        "Текст четвёртого приложения.\n"
    )
    res = parse_markdown(md)
    apps = [b for b in res.document.blocks if b.block_type == BlockType.APPENDIX]
    assert len(apps) == 4
    assert [(a.number, a.text, a.meta.get("raw_label")) for a in apps] == [
        ("А", "Исходные данные", ""),
        ("Б", "Схемы", "Б"),
        ("В", "Запрещённая буква", "Ё"),
        ("Г", "Заголовок на следующей строке", "Г"),
    ]
    assert apps[2].meta.get("has_forbidden_label") is True

    # «Приложение к лабораторной работе» осталось обычным разделом
    secs = [b for b in res.document.blocks if b.block_type == BlockType.SECTION]
    assert any(s.text == "Приложение к лабораторной работе" for s in secs)


# --------------------------------------------------------------------------
# 2. Вёрстка приложений, локальная нумерация и пересчёт ссылок
# --------------------------------------------------------------------------


def test_appendix_layout_local_numbering_multifile_and_ref_rewrite(tmp_path: Path):
    img1 = _make_png(tmp_path / "f1.png", color=(200, 40, 40))
    img2 = _make_png(tmp_path / "f2.png", color=(40, 200, 40))
    img3 = _make_png(tmp_path / "f3.png", color=(40, 40, 200))

    md = (
        "## 1 Основная часть\n\n"
        "См. таблицу 1, рисунок 1, листинг 1 и формулу (1). "
        "Также детали приведены в приложении Ё: таблица Ё.1, рисунок Ё.1, "
        "листинг Ё.1 и формула (Ё.1), а также в приложении Б (таблица Б.1).\n\n"
        "Таблица 1 – Основная таблица\n"
        "| A | B |\n|---|---|\n| 1 | 2 |\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок 1 – Основной рисунок]\n\n"
        "Листинг 1 – Основной код\n"
        "```python\nprint('main')\n```\n\n"
        "$$a = b + c$$ (1)\n\n"
        "## ПРИЛОЖЕНИЕ Ё. Первый набор материалов\n\n"
        "В таблице Ё.1, на рисунке Ё.1, в листинге Ё.1 и формуле (Ё.1) данные.\n\n"
        "Таблица Ё.1 – Таблица в А\n"
        "| K | V |\n|---|---|\n| x | 1 |\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок Ё.1 – Многофайловый рисунок]\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок Ё.2 – Второй рисунок в А]\n\n"
        "Листинг Ё.1 – Код в А\n"
        "```python\nprint('app A')\n```\n\n"
        "$$y = x^2$$ (Ё.1)\n\n"
        "## ПРИЛОЖЕНИЕ О. Второй набор\n\n"
        "Таблица О.1 – Таблица в Б\n"
        "| M | N |\n|---|---|\n| 3 | 4 |\n\n"
        "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n\n"
        "1. Источник 1.\n"
    )
    parsed = parse_markdown(md)
    parsed.document.options = ReportOptions(
        include_toc=True,
        include_references=True,
        include_title_page=False,
        use_guap_styles=True,
        numbering_mode="continuous",
    )
    fig_slots = [s.slot_id for s in parsed.document.slots if s.kind == "figure"]
    assets = {
        fig_slots[0]: [str(img1)],
        fig_slots[1]: [str(img2), str(img3)],  # многофайловый слот в приложении А
        fig_slots[2]: [str(img1)],
    }

    doc = build_report_document(parsed.document, assets=assets)
    paras = doc.paragraphs
    texts = [p.text for p in paras]

    # Стиль «Заголовок приложения» сохраняет outlineLvl="0"
    assert _outline_lvl(_style_by_name(doc, "Заголовок приложения")) == "0"

    # TOC содержит \f C для включения TC-полей приложений
    toc_field_p = next(p for p in paras if "TOC " in _all_instr_text(p))
    assert r'\f C' in _all_instr_text(toc_field_p)

    # Приложения размещены строго ПОСЛЕ списка источников
    idx_refs = texts.index("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    idx_app_a = texts.index("ПРИЛОЖЕНИЕ А")
    idx_app_b = texts.index("ПРИЛОЖЕНИЕ Б")
    assert idx_refs < idx_app_a < idx_app_b

    # Два абзаца заголовка приложения: разрыв на первом, НЕТ разрыва на втором, outlineLvl=9 на обоих
    p_a_lbl = paras[idx_app_a]
    p_a_ttl = paras[idx_app_a + 1]
    assert p_a_ttl.text == "Первый набор материалов"
    assert p_a_lbl.paragraph_format.page_break_before is True
    assert p_a_ttl.paragraph_format.page_break_before is False
    assert p_a_lbl.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert p_a_ttl.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert _outline_lvl(p_a_lbl) == "9"
    assert _outline_lvl(p_a_ttl) == "9"
    assert 'TC "ПРИЛОЖЕНИЕ А. Первый набор материалов" \\f C \\l 1' in _all_instr_text(p_a_lbl)
    assert paras[idx_app_b].paragraph_format.page_break_before is True

    # Локальная нумерация внутри приложений + многофайловый слот без сдвига
    assert "Таблица 1 – Основная таблица" in texts
    assert "Рисунок 1 – Основной рисунок" in texts
    assert "Листинг 1 – Основной код" in texts
    assert "Таблица А.1 – Таблица в А" in texts
    assert "Рисунок А.1 – Многофайловый рисунок (часть 1)" in texts
    assert "Рисунок А.1 – Многофайловый рисунок (часть 2)" in texts
    assert "Рисунок А.2 – Второй рисунок в А" in texts
    assert "Листинг А.1 – Код в А" in texts
    assert "Таблица Б.1 – Таблица в Б" in texts
    assert any("(А.1)" in t for t in texts)

    # Ссылки в тексте пересчитаны (Ё -> А, Ё.1 -> А.1)
    intro_p = next(t for t in texts if "Также детали приведены" in t)
    assert "в приложении А:" in intro_p
    assert "таблица А.1" in intro_p
    assert "рисунок А.1" in intro_p
    assert "листинг А.1" in intro_p
    assert "формула (А.1)" in intro_p
    assert "Ё" not in intro_p


# --------------------------------------------------------------------------
# 3. Автовынос длинных листингов кода в общее приложение
# --------------------------------------------------------------------------


def test_auto_move_long_code_to_appendix_after_manual_appendices(tmp_path: Path):
    long_code = "\n".join(f"x_{i} = {i}" for i in range(1, 31))  # 30 строк > 15
    short_code = "\n".join(f"y_{i} = {i}" for i in range(1, 6))  # 5 строк <= 15
    ext_file = tmp_path / "big_module.py"
    ext_file.write_text("\n".join(f"z_{i} = {i}" for i in range(1, 25)) + "\n", encoding="utf-8")

    md = (
        "# РЕФЕРАТ\n\n"
        "[АВТОСТАТИСТИКА РЕФЕРАТА]\n\n"
        "## 1 Реализация\n\n"
        "Короткий фрагмент в листинге 1, длинный встроенный — в листинге 2, "
        "внешний файл — в листинге 3, срез — в листинге 4. "
        "Дополнительные данные в приложении А.\n\n"
        "Листинг 1 – Короткий пример\n"
        f"```python\n{short_code}\n```\n\n"
        "Листинг 2 – Длинный алгоритм\n"
        f"```python\n{long_code}\n```\n\n"
        "Листинг 3 – Большой модуль\n"
        "[ВСТАВИТЬ ТЕКСТ ФАЙЛА big_module.py]\n\n"
        "Листинг 4 – Короткий срез\n"
        "[ВСТАВИТЬ ТЕКСТ ФАЙЛА big_module.py:1-5]\n\n"
        "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n\n"
        "1. Документация Python.\n\n"
        "## ПРИЛОЖЕНИЕ: Схема данных\n\n"
        "Описание схемы.\n"
    )
    parsed = parse_markdown(md)
    parsed.document.options = ReportOptions(
        include_toc=True,
        include_references=True,
        include_title_page=False,
        auto_move_long_code_to_appendix=True,
        code_appendix_line_threshold=15,
    )
    assets = {s.slot_id: [str(ext_file)] for s in parsed.document.slots if s.kind == "listing"}
    doc = build_report_document(parsed.document, assets=assets)
    texts = [p.text for p in doc.paragraphs]

    # В РЕФЕРАТ учтены оба приложения (ручное А + автосозданное Б)
    stats_p = next(p for p in doc.paragraphs if p.text.startswith("Отчёт "))
    assert "2\u00A0прил." in stats_p.text

    # Ручное приложение получило букву А, автовынесенные листинги — общее приложение Б после А
    idx_a = texts.index("ПРИЛОЖЕНИЕ А")
    idx_b = texts.index("ПРИЛОЖЕНИЕ Б")
    assert idx_a < idx_b
    assert texts[idx_a + 1] == "Схема данных"
    assert texts[idx_b + 1] == "Листинги исходного кода"

    # В основной части остались короткий листинг 1 и короткий срез (стал листингом 2),
    # а вместо длинных листингов вставлены аккуратные абзацы-ссылки
    idx_refs = texts.index("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    main_texts = texts[:idx_refs]
    assert any(t == "Листинг 1 – Короткий пример" for t in main_texts)
    assert any(t == "Листинг 2 – Короткий срез" for t in main_texts)
    assert not any("Длинный алгоритм" in t and t.startswith("Листинг ") for t in main_texts)
    assert any(
        "Полный текст листинга «Длинный алгоритм» приведён в приложении Б (листинг Б.1)." == t
        for t in main_texts
    )
    assert any(
        "Полный текст листинга «Большой модуль» приведён в приложении Б (листинг Б.2)." == t
        for t in main_texts
    )

    # Ссылки в тексте пересчитаны
    ref_p = next(t for t in main_texts if t.startswith("Короткий фрагмент"))
    assert "листинге 1" in ref_p
    assert "листинге Б.1" in ref_p
    assert "листинге Б.2" in ref_p
    assert "листинге 2" in ref_p

    # В приложении Б листинги получили локальную нумерацию Б.1 и Б.2
    app_b_texts = texts[idx_b:]
    assert "Листинг Б.1 – Длинный алгоритм" in app_b_texts
    assert "Листинг Б.2 – Большой модуль" in app_b_texts


def test_auto_move_disabled_keeps_long_code_in_main_body():
    long_code = "\n".join(f"v_{i} = {i}" for i in range(1, 25))
    md = (
        "## 1 Код\n\n"
        "В листинге 1 код.\n\n"
        "Листинг 1 – Большой пример\n"
        f"```python\n{long_code}\n```\n"
    )
    parsed = parse_markdown(md)
    parsed.document.options = ReportOptions(
        include_title_page=False,
        auto_move_long_code_to_appendix=False,
        code_appendix_line_threshold=10,
    )
    doc = build_report_document(parsed.document)
    texts = [p.text for p in doc.paragraphs]
    assert "ПРИЛОЖЕНИЕ А" not in texts
    assert "Листинг 1 – Большой пример" in texts


# --------------------------------------------------------------------------
# 4. Валидация приложений (п. 7.1, порядок, запрещённые буквы, битые ссылки)
# --------------------------------------------------------------------------


def test_validator_checks_appendix_rules():
    md = (
        "## 1 Анализ\n\n"
        "Сначала упомянуто приложение Б, потом приложение В. "
        "Также упоминается несуществующее приложение Д, рисунок А.9 и листинг Б.5. "
        "Упомянем приложение к лабораторной работе (не ссылка на приложение ГОСТ).\n\n"
        "## ПРИЛОЖЕНИЕ Ё. Первый\n\n"
        "Таблица Ё.1 – Данные\n"
        "| A | B |\n|---|---|\n| 1 | 2 |\n\n"
        "## ПРИЛОЖЕНИЕ Б. Второй\n\n"
        "Текст Б.\n\n"
        "## ПРИЛОЖЕНИЕ В. Третий\n\n"
        "Текст В.\n\n"
        "## ПРИЛОЖЕНИЕ Г. Без ссылки\n\n"
        "Текст Г.\n"
    )
    parsed = parse_markdown(md)
    issues = validate_report(parsed.document)
    warns = [i for i in issues if i.level == IssueLevel.WARNING]
    msgs = [i.message for i in warns]

    # 1) Запрещённая буква Ё
    assert any("Недопустимое обозначение приложения «Ё»" in m for m in msgs)
    # 2) Отсутствует ссылка на приложение А и Г (Ё было переименовано в А, но ссылки на А/Ё нет)
    assert any("на приложение А отсутствует ссылка" in m for m in msgs)
    assert any("на приложение Г отсутствует ссылка" in m for m in msgs)
    # 3) Битые ссылки на приложение Д, рисунок А.9, листинг Б.5
    assert any("«приложение Д»" in m for m in msgs)
    assert any("«рисунок А.9»" in m for m in msgs)
    assert any("«листинг Б.5»" in m for m in msgs)

    # Проверка false-positive на «приложение ГОСТ» и «приложение к работе»
    assert not any("приложение Г" in m and "Битая" in m for m in msgs)
    assert not any("ГОСТ" in m for m in msgs)

    # Проверка нарушения порядка ссылок (Б раньше А)
    md_order = (
        "## 1 Текст\n\n"
        "Сначала см. приложение Б, затем см. приложение А.\n\n"
        "## ПРИЛОЖЕНИЕ: Первое\n\nТекст.\n\n"
        "## ПРИЛОЖЕНИЕ: Второе\n\nТекст.\n"
    )
    parsed_order = parse_markdown(md_order)
    order_issues = validate_report(parsed_order.document)
    assert any("Нарушен порядок ссылок на приложения" in i.message for i in order_issues)

    # Диапазон А–В закрывает ссылки на А, Б, В без предупреждений
    md_range = (
        "## 1 Текст\n\n"
        "Подробности приведены в приложениях А–В.\n\n"
        "## ПРИЛОЖЕНИЕ: Первое\n\nТекст.\n\n"
        "## ПРИЛОЖЕНИЕ: Второе\n\nТекст.\n\n"
        "## ПРИЛОЖЕНИЕ: Третье\n\nТекст.\n"
    )
    parsed_range = parse_markdown(md_range)
    range_issues = validate_report(parsed_range.document)
    assert not any("приложени" in i.message.lower() for i in range_issues)


# --------------------------------------------------------------------------
# 5. Инварианты архитектуры и offscreen-тест UI
# --------------------------------------------------------------------------


def test_core_and_cli_have_no_pyside6_imports():
    root = Path(__file__).resolve().parent.parent
    targets = list((root / "core").glob("*.py")) + [root / "cli.py"]
    for path in targets:
        tree = ast.parse(path.read_text(encoding="utf-8-sig"), filename=str(path))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    assert not alias.name.startswith("PySide6"), f"PySide6 in {path}"
            elif isinstance(node, ast.ImportFrom) and node.module:
                assert not node.module.startswith("PySide6"), f"PySide6 in {path}"


def test_ui_stage2b_polish_and_auto_move_controls(tmp_path: Path):
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication

    from ui.main_window import MainWindow
    from ui.theme import DARK_STYLESHEET

    assert "QToolButton::menu-indicator" in DARK_STYLESHEET
    assert "padding: 6px 28px 6px 12px;" in DARK_STYLESHEET

    _app = QApplication.instance() or QApplication([])
    win = MainWindow(presets_path=tmp_path / "presets.json", autosave_path=tmp_path / "autosave.gostrep")
    try:
        # Пункт «Приложение» есть в меню «Вставить ГОСТ-блок»
        menu_texts = [a.text() for a in win.insert_gost_btn.menu().actions()]
        assert "Приложение" in menu_texts

        # Вставка шаблона приложения
        win.markdown_edit.clear()
        assert win.insert_gost_snippet("appendix") is True
        assert "## ПРИЛОЖЕНИЕ: Название приложения" in win.markdown_edit.toPlainText()

        # В дереве структуры видны «Автостатистика реферата» и «Приложение А»
        sample_md = (
            "# РЕФЕРАТ\n\n"
            "[АВТОСТАТИСТИКА РЕФЕРАТА]\n\n"
            "Ключевые слова: КОД, ТЕСТ\n\n"
            "## ПРИЛОЖЕНИЕ: Пример кода\n\n"
            "Текст приложения.\n"
        )
        win.markdown_edit.setPlainText(sample_md)
        win.parse_current_markdown()
        root_labels = [win.structure_tree.topLevelItem(i).text(0) for i in range(win.structure_tree.topLevelItemCount())]
        assert "Приложение А" in root_labels
        child_labels = []
        for i in range(win.structure_tree.topLevelItemCount()):
            top = win.structure_tree.topLevelItem(i)
            for j in range(top.childCount()):
                child_labels.append(top.child(j).text(0))
        assert "Автостатистика реферата" in child_labels
        assert "Ключевые слова" in child_labels

        # Чекбокс и спинбокс автовыноса длинных листингов
        opts_w = win.options_widget
        assert opts_w.auto_move_code_check.isChecked() is False
        assert opts_w.code_appendix_threshold_spin.isEnabled() is False
        opts_w.auto_move_code_check.setChecked(True)
        assert opts_w.code_appendix_threshold_spin.isEnabled() is True
        opts_w.code_appendix_threshold_spin.setValue(45)
        opts = opts_w.get_options()
        assert opts.auto_move_long_code_to_appendix is True
        assert opts.code_appendix_line_threshold == 45
        assert "auto_move_long_code_to_appendix" in opts.profile_overrides
        assert "code_appendix_line_threshold" in opts.profile_overrides
    finally:
        win.close()


# --------------------------------------------------------------------------
# 6. Регрессия ручной проверки в MS Word: OOXML полей TC/TOC/NUMPAGES и COM
# --------------------------------------------------------------------------


def _extract_field_events(paragraph) -> list[tuple[str, Any]]:
    """Разобрать последовательность элементов полей в абзаце (в порядке runs)."""
    xml_space = "{http://www.w3.org/XML/1998/namespace}space"
    events: list[tuple[str, Any]] = []
    for run_el in paragraph._p.findall(qn("w:r")):
        rpr = run_el.find(qn("w:rPr"))
        has_vanish = rpr is not None and rpr.find(qn("w:vanish")) is not None
        for child in run_el:
            tag = child.tag.rsplit("}", 1)[-1]
            if tag == "fldChar":
                events.append(
                    (
                        "fldChar",
                        {
                            "type": child.get(qn("w:fldCharType")),
                            "dirty": child.get(qn("w:dirty")),
                            "vanish": has_vanish,
                        },
                    )
                )
            elif tag == "instrText":
                events.append(
                    (
                        "instrText",
                        {
                            "text": child.text or "",
                            "space": child.get(xml_space),
                            "vanish": has_vanish,
                        },
                    )
                )
            elif tag == "t":
                events.append(("t", {"text": child.text or "", "vanish": has_vanish}))
    return events


def test_tc_field_ooxml_structure_no_vanish_no_separate_and_toc_auto_move():
    long_code = "\n".join(f"line_{i} = {i}" for i in range(1, 25))
    md = (
        "## 1 Реализация\n\n"
        "Текст раздела.\n\n"
        "Листинг 1 – Алгоритм\n"
        f"```python\n{long_code}\n```\n\n"
        "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n\n"
        "1. Источник 1.\n"
    )
    parsed = parse_markdown(md)
    parsed.document.options = ReportOptions(
        include_toc=True,
        include_references=True,
        include_title_page=False,
        use_guap_styles=True,
        auto_move_long_code_to_appendix=True,
        code_appendix_line_threshold=10,
    )
    doc = build_report_document(parsed.document)

    # 1) Даже без ручных приложений автовынос длинного листинга включает \f C в TOC
    toc_p = next(p for p in doc.paragraphs if "TOC " in _all_instr_text(p))
    toc_events = _extract_field_events(toc_p)
    assert toc_events[0] == ("fldChar", {"type": "begin", "dirty": "true", "vanish": False})
    assert toc_events[1] == (
        "instrText",
        {"text": ' TOC \\o "1-3" \\f C \\h \\z \\u ', "space": "preserve", "vanish": False},
    )
    assert toc_events[2][0] == "fldChar" and toc_events[2][1]["type"] == "separate"
    assert toc_events[-1][0] == "fldChar" and toc_events[-1][1]["type"] == "end"

    # 2) Строгая OOXML-структура поля TC: begin -> instrText -> end, БЕЗ separate,
    #    БЕЗ result-run и БЕЗ w:vanish (иначе MS Word игнорирует TC в TOC)
    app_p = next(p for p in doc.paragraphs if p.text == "ПРИЛОЖЕНИЕ А")
    events = _extract_field_events(app_p)
    assert events[0] == ("t", {"text": "ПРИЛОЖЕНИЕ А", "vanish": False})
    tc_events = events[1:]
    assert len(tc_events) == 3, f"Ожидается ровно begin/instrText/end для TC, получено: {tc_events}"
    assert tc_events[0] == ("fldChar", {"type": "begin", "dirty": None, "vanish": False})
    assert tc_events[1] == (
        "instrText",
        {
            "text": ' TC "ПРИЛОЖЕНИЕ А. Листинги исходного кода" \\f C \\l 1 ',
            "space": "preserve",
            "vanish": False,
        },
    )
    assert tc_events[2] == ("fldChar", {"type": "end", "dirty": None, "vanish": False})
    assert not any(ev[0] == "fldChar" and ev[1]["type"] == "separate" for ev in tc_events)
    assert not any(ev[1]["vanish"] for ev in tc_events)

    # 3) При отсутствии приложений в документе ключ \f C не добавляется
    parsed_no_app = parse_markdown("## 1 Раздел\n\nТекст.\n")
    parsed_no_app.document.options = ReportOptions(
        include_toc=True,
        include_title_page=False,
        use_guap_styles=True,
    )
    doc_no_app = build_report_document(parsed_no_app.document)
    toc_no_app = next(p for p in doc_no_app.paragraphs if "TOC " in _all_instr_text(p))
    assert r"\f C" not in _all_instr_text(toc_no_app)


def test_abstract_numpages_field_ooxml_structure_and_dirty_flag():
    md = (
        "# РЕФЕРАТ\n\n"
        "[АВТОСТАТИСТИКА РЕФЕРАТА]\n\n"
        "## 1 Раздел\n\n"
        "Текст раздела.\n"
    )
    parsed = parse_markdown(md)
    parsed.document.options = ReportOptions(
        include_toc=False,
        include_references=False,
        include_title_page=True,
        use_guap_styles=True,
    )
    doc = build_report_document(parsed.document)
    stats_p = next(p for p in doc.paragraphs if p.text.startswith("Отчёт "))
    events = _extract_field_events(stats_p)

    # Ищем срез поля NUMPAGES: begin(dirty=true) -> instrText(" NUMPAGES ") -> separate -> t("1") -> end
    begin_idx = next(
        i for i, ev in enumerate(events) if ev[0] == "fldChar" and ev[1]["type"] == "begin"
    )
    field_slice = events[begin_idx : begin_idx + 5]
    assert field_slice == [
        ("fldChar", {"type": "begin", "dirty": "true", "vanish": False}),
        ("instrText", {"text": " NUMPAGES ", "space": "preserve", "vanish": False}),
        ("fldChar", {"type": "separate", "dirty": None, "vanish": False}),
        ("t", {"text": "1", "vanish": False}),
        ("fldChar", {"type": "end", "dirty": None, "vanish": False}),
    ]

    # В settings.xml должен быть включён updateFields=true
    upd = doc.settings.element.find(qn("w:updateFields"))
    assert upd is not None
    assert upd.get(qn("w:val")) == "true"


def test_office_backend_repaginate_and_fields_update_sequence(tmp_path: Path):
    from core.office_backend import _update_all_fields_and_toc, postprocess_with_word

    class _RecordingFields:
        def __init__(self, log: list[str], label: str) -> None:
            self._log = log
            self._label = label

        def Update(self) -> None:
            self._log.append(self._label)

    class _RecordingTOC:
        def __init__(self, log: list[str]) -> None:
            self._log = log

        def Update(self) -> None:
            self._log.append("TOC.Update")

    class _Collection:
        def __init__(self, items: list[Any]) -> None:
            self._items = items

        @property
        def Count(self) -> int:
            return len(self._items)

        def __call__(self, idx: int) -> Any:
            return self._items[idx - 1]

    class _Range:
        def __init__(self, log: list[str], label: str) -> None:
            self.Fields = _RecordingFields(log, label)

    class _HF:
        def __init__(self, log: list[str], label: str) -> None:
            self.Exists = True
            self.Range = _Range(log, label)

    class _Section:
        def __init__(self, log: list[str]) -> None:
            self.Headers = _Collection([_HF(log, "Header.Fields.Update")])
            self.Footers = _Collection([_HF(log, "Footer.Fields.Update")])

    class _Doc:
        def __init__(self, *, has_toc: bool) -> None:
            self.log: list[str] = []
            self.Fields = _RecordingFields(self.log, "Fields.Update")
            self.TablesOfContents = _Collection([_RecordingTOC(self.log)] if has_toc else [])
            self.Sections = _Collection([_Section(self.log)])
            self.Tables = _Collection([])

        def Repaginate(self) -> None:
            self.log.append("Repaginate")

        def Save(self) -> None:
            self.log.append("Save")

        def Close(self, SaveChanges: bool = False) -> None:
            self.log.append("Close")

    # 1) Документ с оглавлением: Repaginate ДО Fields.Update, затем TOC.Update,
    #    затем повторно Repaginate + Fields.Update для финального NUMPAGES
    doc_with_toc = _Doc(has_toc=True)
    assert _update_all_fields_and_toc(doc_with_toc) is True
    assert doc_with_toc.log == [
        "Repaginate",
        "Fields.Update",
        "TOC.Update",
        "Repaginate",
        "Fields.Update",
        "Header.Fields.Update",
        "Footer.Fields.Update",
    ]

    # 2) Документ без оглавления: Repaginate всё равно вызывается до Fields.Update
    doc_no_toc = _Doc(has_toc=False)
    assert _update_all_fields_and_toc(doc_no_toc) is False
    assert doc_no_toc.log == [
        "Repaginate",
        "Fields.Update",
        "Header.Fields.Update",
        "Footer.Fields.Update",
    ]

    # 3) Интеграция через postprocess_with_word: даже при tables_split=0 NUMPAGES обновляется после TOC
    docx_file = tmp_path / "sample.docx"
    docx_file.write_bytes(b"docx")
    com_doc = _Doc(has_toc=True)

    class _FakeDocs:
        def Open(self, *args: Any, **kwargs: Any) -> _Doc:
            return com_doc

    class _FakeWord:
        def __init__(self) -> None:
            self.Documents = _FakeDocs()
            self.Visible = True
            self.DisplayAlerts = -1
            self.ScreenUpdating = True

        def Quit(self) -> None:
            pass

    class _FakeCom:
        def CoInitialize(self) -> None:
            pass

        def CoUninitialize(self) -> None:
            pass

    class _FakeWin32:
        def DispatchEx(self, _prog_id: str) -> _FakeWord:
            return _FakeWord()

    res = postprocess_with_word(
        docx_file,
        ReportOptions(include_toc=True, table_continuation=True),
        _com_provider=lambda: (_FakeCom(), _FakeWin32()),
    )
    assert res.toc_updated is True
    assert res.tables_split == 0
    assert com_doc.log == [
        "Repaginate",
        "Fields.Update",
        "TOC.Update",
        "Repaginate",
        "Fields.Update",
        "Header.Fields.Update",
        "Footer.Fields.Update",
        "Save",
        "Close",
    ]
