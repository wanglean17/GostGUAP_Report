"""Тесты этапа 1/4 (v1.2.0): офлайн PDF-экстрактор методичек, PDF -> DOCX и UI."""

from __future__ import annotations

import ast
import io
import os
from pathlib import Path
import time

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from docx import Document
from PIL import Image
import pymupdf as fitz
import pytest
from PySide6.QtWidgets import QApplication

from core.pdf_extractor import (
    _cleanup_converted_docx,
    _cleanup_docx_inline_tabs,
    _format_markdown_table,
    _normalize_table_matrix,
    convert_pdf_to_docx,
    extract_pdf_to_markdown,
    get_pdf_page_count,
    is_pdf2docx_available,
    join_wrapped_lines,
    parse_page_range,
    render_scan_pages_to_png,
    save_markdown_and_images,
)
from ui.main_window import MainWindow
from ui.theme import apply_dark_theme


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication(["pytest-stage9"])
    apply_dark_theme(app)
    return app


def _find_cyrillic_font() -> str | None:
    candidates = [
        Path("C:/Windows/Fonts/arial.ttf"),
        Path("C:/Windows/Fonts/times.ttf"),
        Path("C:/Windows/Fonts/calibri.ttf"),
    ]
    for p in candidates:
        if p.is_file():
            return str(p)
    return None


def _make_png_bytes(width: int, height: int, color: tuple[int, int, int]) -> bytes:
    img = Image.new("RGB", (width, height), color=color)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def _wait_for(app: QApplication, predicate, timeout_sec: float = 15.0) -> None:
    deadline = time.monotonic() + timeout_sec
    while time.monotonic() < deadline:
        app.processEvents()
        if predicate():
            return
        time.sleep(0.02)
    raise TimeoutError("Операция не завершилась за отведённое время.")


# ------------------------------------------------------------------
# 1. Парсер диапазона страниц
# ------------------------------------------------------------------


def test_parse_page_range_valid_and_normalization() -> None:
    assert parse_page_range("", 5) == [0, 1, 2, 3, 4]
    assert parse_page_range("   ", 3) == [0, 1, 2]
    assert parse_page_range("1-3, 14, 20-22", 25) == [0, 1, 2, 13, 19, 20, 21]
    # Обратные диапазоны, дубли и тире
    assert parse_page_range("5-3, 4, 1–2, 2", 6) == [0, 1, 2, 3, 4]


@pytest.mark.parametrize(
    ("spec", "total"),
    [
        ("1", 0),
        ("0", 5),
        ("6", 5),
        ("1-6", 5),
        ("abc", 5),
        ("1,,2", 5),
        ("1-2-3", 5),
        ("2-", 5),
    ],
)
def test_parse_page_range_errors(spec: str, total: int) -> None:
    with pytest.raises(ValueError):
        parse_page_range(spec, total)


# ------------------------------------------------------------------
# 2. Колонтитулы, номера страниц и склейка переносов
# ------------------------------------------------------------------


def test_join_wrapped_lines_hyphens_and_lists() -> None:
    lines = [
        "Разработанный алго-",
        "ритм обрабатывает веб-",
        "приложение по-",
        "прежнему стабильно.",
        "- Первый пункт списка",
        "- Второй пункт списка",
    ]
    joined = join_wrapped_lines(lines)
    assert "алгоритм" in joined
    assert "алго-ритм" not in joined
    assert "веб-приложение" in joined
    assert "по-прежнему" in joined
    assert "\n- Первый пункт списка\n- Второй пункт списка" in joined


def test_extract_markdown_strips_headers_footers_and_joins_hyphens(tmp_path: Path) -> None:
    pdf_path = tmp_path / "manual_hyphens.pdf"
    fontfile = _find_cyrillic_font()
    font_kw = {"fontname": "CyrF", "fontfile": fontfile} if fontfile else {"fontname": "helv"}

    doc = fitz.open()
    page1 = doc.new_page(width=595, height=842)
    # Повторяющийся верхний колонтитул на 2 страницах
    page1.insert_text((72, 30), "ГУАП Методические указания", fontsize=9, **font_kw)
    # Заголовок
    page1.insert_text((72, 120), "1 Лабораторная работа", fontsize=18, **font_kw)
    # Основной абзац с переносом слова и обычным дефисным словом
    page1.insert_text((72, 170), "Необходимо реализовать алго-", fontsize=11, **font_kw)
    page1.insert_text((72, 185), "ритм для веб-", fontsize=11, **font_kw)
    page1.insert_text((72, 200), "приложения на языке Python.", fontsize=11, **font_kw)
    # Нижний колонтитул / номер страницы
    page1.insert_text((285, 818), "- 1 -", fontsize=10, **font_kw)

    page2 = doc.new_page(width=595, height=842)
    page2.insert_text((72, 30), "ГУАП Методические указания", fontsize=9, **font_kw)
    page2.insert_text((72, 120), "Вторая страница методических указаний.", fontsize=11, **font_kw)
    page2.insert_text((285, 818), "- 2 -", fontsize=10, **font_kw)
    doc.save(str(pdf_path))
    doc.close()

    assert get_pdf_page_count(pdf_path) == 2

    res_clean = extract_pdf_to_markdown(pdf_path, strip_headers_footers=True)
    assert "ГУАП Методические указания" not in res_clean.markdown
    assert "- 1 -" not in res_clean.markdown
    assert "- 2 -" not in res_clean.markdown
    assert "## 1 Лабораторная работа" in res_clean.markdown
    assert "алгоритм" in res_clean.markdown
    assert "веб-приложения" in res_clean.markdown

    res_raw = extract_pdf_to_markdown(pdf_path, strip_headers_footers=False)
    assert "ГУАП Методические указания" in res_raw.markdown
    assert "- 1 -" in res_raw.markdown


# ------------------------------------------------------------------
# 3. Извлечение таблицы без дублирования текста в абзацах
# ------------------------------------------------------------------


def test_extract_markdown_table_without_duplication(tmp_path: Path) -> None:
    pdf_path = tmp_path / "manual_table.pdf"
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)

    page.insert_text((72, 100), "Intro paragraph before table.", fontsize=11)

    # Рисуем явную сетку таблицы 3 строки x 2 колонки
    x_cols = [72, 260, 460]
    y_rows = [140, 170, 200, 230]
    shape = page.new_shape()
    for y in y_rows:
        shape.draw_line((x_cols[0], y), (x_cols[-1], y))
    for x in x_cols:
        shape.draw_line((x, y_rows[0]), (x, y_rows[-1]))
    shape.finish(color=(0, 0, 0), width=1)
    shape.commit()

    cells = [
        ["Metric", "Value"],
        ["AlphaCell", "12345"],
        ["BetaCell", "67890"],
    ]
    for r_idx, row in enumerate(cells):
        for c_idx, val in enumerate(row):
            page.insert_text((x_cols[c_idx] + 8, y_rows[r_idx] + 20), val, fontsize=11)

    page.insert_text((72, 280), "Outro paragraph after table.", fontsize=11)
    doc.save(str(pdf_path))
    doc.close()

    res = extract_pdf_to_markdown(pdf_path, extract_tables=True, extract_images=False)
    assert res.tables_count == 1
    assert "| Metric | Value |" in res.markdown
    assert "| --- | --- |" in res.markdown
    assert "| AlphaCell | 12345 |" in res.markdown
    assert "Intro paragraph before table." in res.markdown
    assert "Outro paragraph after table." in res.markdown
    # Текст из ячеек таблицы не должен дублироваться вне таблицы
    assert res.markdown.count("AlphaCell") == 1
    assert res.markdown.count("BetaCell") == 1


# ------------------------------------------------------------------
# 4. Встроенные изображения, дедупликация, скан-страницы и сохранение
# ------------------------------------------------------------------


def test_extract_images_dedup_min_size_and_scan_page_render(tmp_path: Path) -> None:
    pdf_path = tmp_path / "manual_media_scan.pdf"
    big_png = _make_png_bytes(80, 60, (40, 120, 200))
    tiny_png = _make_png_bytes(16, 16, (200, 40, 40))
    scan_png = _make_png_bytes(180, 180, (230, 230, 210))

    doc = fitz.open()
    # Страница 1: текст + картинка + её дубликат + мелкий мусор < 32x32
    p1 = doc.new_page(width=595, height=842)
    p1.insert_text(
        (72, 100),
        "Detailed methodology text with more than thirty non-space characters.",
        fontsize=12,
    )
    p1.insert_image(fitz.Rect(72, 140, 220, 250), stream=big_png)
    p1.insert_image(fitz.Rect(260, 140, 408, 250), stream=big_png)  # дубль
    p1.insert_image(fitz.Rect(72, 280, 88, 296), stream=tiny_png)   # < 32x32

    # Страница 2: скан без текстового слоя
    p2 = doc.new_page(width=595, height=842)
    p2.insert_image(fitz.Rect(60, 80, 520, 740), stream=scan_png)
    doc.save(str(pdf_path))
    doc.close()

    res = extract_pdf_to_markdown(pdf_path, extract_images=True)
    assert res.scan_pages == [2]
    assert any("скан" in w.lower() for w in res.warnings)
    # Стр. 1 дала ровно 1 картинку (дубль и 16x16 отфильтрованы), стр. 2 дала 1 картинку
    page1_imgs = [img for img in res.images if img.page_number == 1]
    assert len(page1_imgs) == 1
    assert (page1_imgs[0].width, page1_imgs[0].height) == (80, 60)
    assert "![Изображение 1 (стр. 1)](images/page_001_img_01.png)" in res.markdown

    # Сохранение Markdown и картинок рядом в <stem>_images/
    md_out = tmp_path / "exported" / "lab_manual.md"
    saved_md, images_dir = save_markdown_and_images(res, md_out)
    assert saved_md.is_file()
    assert images_dir is not None and images_dir.is_dir()
    assert images_dir.name == "lab_manual_images"
    assert (images_dir / "page_001_img_01.png").is_file()
    saved_text = saved_md.read_text(encoding="utf-8")
    assert "(lab_manual_images/page_001_img_01.png)" in saved_text

    # Рендер страницы-скана в PNG (200 DPI)
    scans_dir = tmp_path / "scans"
    rendered = render_scan_pages_to_png(pdf_path, res.scan_pages, scans_dir, dpi=200)
    assert len(rendered) == 1
    assert rendered[0].is_file()
    with Image.open(rendered[0]) as im:
        assert im.width > 1000 and im.height > 1000


# ------------------------------------------------------------------
# 5. Конвертация PDF -> DOCX (pdf2docx + нативный fallback)
# ------------------------------------------------------------------


def test_convert_pdf_to_docx_both_engines(tmp_path: Path) -> None:
    pdf_path = tmp_path / "two_pages.pdf"
    doc = fitz.open()
    p1 = doc.new_page(width=595, height=842)
    p1.insert_text((72, 100), "First page marker UNIQUE_P1", fontsize=12)
    p2 = doc.new_page(width=595, height=842)
    p2.insert_text((72, 100), "Second page marker UNIQUE_P2", fontsize=12)
    doc.save(str(pdf_path))
    doc.close()

    # Основной движок (pdf2docx, если доступен)
    out_primary = tmp_path / "page2_primary.docx"
    progress_calls: list[tuple[int, int, str]] = []
    res_primary = convert_pdf_to_docx(
        pdf_path,
        out_primary,
        pages="2",
        progress_callback=lambda c, t, m: progress_calls.append((c, t, m)),
    )
    assert res_primary.docx_path.is_file()
    assert res_primary.processed_pages == [2]
    assert len(progress_calls) >= 1
    if is_pdf2docx_available():
        assert res_primary.engine == "pdf2docx"
    wdoc = Document(str(out_primary))
    full_text = "\n".join(p.text for p in wdoc.paragraphs)
    assert "UNIQUE_P2" in full_text
    assert "UNIQUE_P1" not in full_text

    # Явная проверка нативного резервного движка PyMuPDF + python-docx
    out_native = tmp_path / "page2_native.docx"
    res_native = convert_pdf_to_docx(
        pdf_path,
        out_native,
        pages="2",
        prefer_native=True,
    )
    assert res_native.engine == "pymupdf_native"
    assert res_native.docx_path.is_file()
    wdoc_native = Document(str(out_native))
    native_text = "\n".join(p.text for p in wdoc_native.paragraphs)
    assert "UNIQUE_P2" in native_text
    assert "UNIQUE_P1" not in native_text


# ------------------------------------------------------------------
# 6. Архитектурное правило: без импортов PySide6 в core/pdf_extractor.py
# ------------------------------------------------------------------


def test_no_pyside6_import_in_core_pdf_extractor() -> None:
    src = Path("core/pdf_extractor.py").read_text(encoding="utf-8")
    tree = ast.parse(src)
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                assert not alias.name.startswith("PySide6")
        elif isinstance(node, ast.ImportFrom) and node.module:
            assert not node.module.startswith("PySide6")


# ------------------------------------------------------------------
# 7. UI-тест: PdfExtractorDialog и интеграция во вкладку 5 MainWindow
# ------------------------------------------------------------------


def test_ui_pdf_extractor_dialog_and_main_window_integration(
    qapp: QApplication, tmp_path: Path
) -> None:
    pdf_path = tmp_path / "ui_manual.pdf"
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((72, 110), "Task 1 Implement sorting benchmark", fontsize=16)
    page.insert_text(
        (72, 160),
        "Measure execution time for N = 100, 500, 1000 and analyze complexity.",
        fontsize=11,
    )
    doc.save(str(pdf_path))
    doc.close()

    presets_path = tmp_path / "presets.json"
    win = MainWindow(presets_path=presets_path)
    try:
        assert hasattr(win, "pdf_extractor_btn")
        assert hasattr(win.prompt_tab, "load_pdf_methodology_btn")

        dlg = win.open_pdf_extractor_dialog()
        assert dlg.set_pdf_path(pdf_path) is True
        assert "1 стр." in dlg.page_count_badge.text()

        # Невалидный диапазон отключает запуск
        dlg.pages_edit.setText("99")
        qapp.processEvents()
        assert dlg.extract_md_btn.isEnabled() is False
        assert dlg.save_docx_btn.isEnabled() is False

        # Возвращаем валидный диапазон
        dlg.pages_edit.setText("1")
        qapp.processEvents()
        assert dlg.extract_md_btn.isEnabled() is True

        # Фоновое извлечение Markdown
        dlg.start_markdown_extraction()
        _wait_for(qapp, lambda: dlg._md_worker is None and dlg._md_result is not None)
        assert "Implement sorting benchmark" in dlg.markdown_preview.toPlainText()
        assert dlg.copy_md_btn.isEnabled() is True
        assert dlg.save_md_btn.isEnabled() is True
        assert dlg.send_to_prompt_btn.isEnabled() is True

        # Отправка во вкладку 5 (поле пустое -> подставляется сразу и открывается вкладка 5)
        dlg.send_to_prompt_btn.click()
        qapp.processEvents()
        assert win.tabs.currentWidget() is win.prompt_tab
        assert "Implement sorting benchmark" in win.prompt_tab.requirements_edit.toPlainText()
        assert "Implement sorting benchmark" in win.prompt_tab.current_prompt()

        # Проверка режима добавления в конец
        win.prompt_tab.set_or_append_requirements("Additional note", append=True)
        assert "Implement sorting benchmark" in win.prompt_tab.requirements_edit.toPlainText()
        assert "Additional note" in win.prompt_tab.requirements_edit.toPlainText()

        # Фоновая конвертация PDF -> DOCX
        out_docx = tmp_path / "ui_out.docx"
        dlg.start_docx_conversion(out_docx)
        _wait_for(qapp, lambda: dlg._docx_worker is None and dlg._docx_result is not None)
        assert out_docx.is_file()
        assert dlg.open_docx_btn.isEnabled() is True

        dlg.close()
    finally:
        win.close()
        qapp.processEvents()


# ------------------------------------------------------------------
# 8. Регрессионные тесты на 5 багов PDF-экстрактора (методичка Word -> PDF)
# ------------------------------------------------------------------


def test_regression_bug1_preserves_top_body_text_strips_repeating_header_and_page_nums(
    tmp_path: Path,
) -> None:
    """Баг 1: текст в верхних 6% страницы сохраняется, а номер страницы и повтор на 3 стр. удаляются."""
    pdf_path = tmp_path / "bug1_headers.pdf"
    fontfile = _find_cyrillic_font()
    font_kw = {"fontname": "CyrF", "fontfile": fontfile} if fontfile else {"fontname": "helv"}

    doc = fitz.open()
    unique_top_lines = [
        "Раздел 1. Введение в компьютерную графику",
        "Раздел 2. Построение трехмерных моделей",
        "Раздел 3. Контрольные вопросы и задания",
    ]
    for i, top_line in enumerate(unique_top_lines, start=1):
        p = doc.new_page(width=595, height=842)
        # Повторяющийся колонтитул в верхних 3% страницы
        p.insert_text((72, 24), f"Кафедра 42 — Методические указания {i}", fontsize=9, **font_kw)
        # Уникальная первая строка тела в верхних ~6% страницы (y ≈ 50 / 842 = 5.9%)
        p.insert_text((72, 52), top_line, fontsize=12, **font_kw)
        p.insert_text((72, 90), f"Основной текст страницы номер {i} с подробным описанием.", fontsize=12, **font_kw)
        # Изолированный номер страницы внизу
        p.insert_text((290, 815), f"{i}", fontsize=10, **font_kw)
    doc.save(str(pdf_path))
    doc.close()

    res_all = extract_pdf_to_markdown(pdf_path, strip_headers_footers=True)
    for top_line in unique_top_lines:
        assert top_line in res_all.markdown
    assert "Кафедра 42 — Методические указания" not in res_all.markdown
    # Изолированные номера страниц не попали отдельными строками
    lines = [ln.strip() for ln in res_all.markdown.splitlines()]
    assert "1" not in lines
    assert "2" not in lines
    assert "3" not in lines

    # При выборе 1 страницы удаляется только изолированный номер страницы,
    # а произвольный текст в верхних 6% сохраняется.
    res_one = extract_pdf_to_markdown(pdf_path, pages="1", strip_headers_footers=True)
    assert unique_top_lines[0] in res_one.markdown
    one_lines = [ln.strip() for ln in res_one.markdown.splitlines()]
    assert "1" not in one_lines


def test_regression_bug2_merges_multiline_paragraph_blocks_hyphens_and_cross_page(
    tmp_path: Path,
) -> None:
    """Баг 2: строки абзаца склеиваются без пустых строк, 3D-моделирования сохраняет дефис, абзац склеивается через границу страницы."""
    pdf_path = tmp_path / "bug2_paragraphs.pdf"
    fontfile = _find_cyrillic_font()
    font_kw = {"fontname": "CyrF", "fontfile": fontfile} if fontfile else {"fontname": "helv"}

    doc = fitz.open()
    p1 = doc.new_page(width=595, height=842)
    # Абзац 1 с красной строкой и переносами (в PyMuPDF может дробиться на отдельные блоки/строки)
    p1.insert_text((107, 100), "В данной лабораторной работе рассматриваются основы 3D-", fontsize=12, **font_kw)
    p1.insert_text((72, 117), "моделирования и построения алго-", fontsize=12, **font_kw)
    p1.insert_text((72, 134), "ритма визуализации объектов.", fontsize=12, **font_kw)

    # Абзац 2 начинается с красной строки и обрывается на конце страницы без точки
    p1.insert_text((107, 154), "Студент должен подготовить отчет, который содержит подробное", fontsize=12, **font_kw)

    p2 = doc.new_page(width=595, height=842)
    # Продолжение абзаца 2 со строчной буквы на следующей странице
    p2.insert_text((72, 60), "описание выполненных экспериментов и итоговые графики.", fontsize=12, **font_kw)
    doc.save(str(pdf_path))
    doc.close()

    res = extract_pdf_to_markdown(pdf_path, strip_headers_footers=True)
    assert "3D-моделирования" in res.markdown
    assert "3D- моделирования" not in res.markdown
    assert "алгоритма" in res.markdown
    assert "алго-ритма" not in res.markdown

    # Первый абзац должен быть единым (без пустой строки между его строками)
    paragraphs = [p.strip() for p in res.markdown.split("\n\n") if p.strip()]
    assert len(paragraphs) == 2
    assert "основы 3D-моделирования и построения алгоритма визуализации объектов." in paragraphs[0]
    # Абзац 2 склеен через границу страниц
    assert "подробное описание выполненных экспериментов и итоговые графики." in paragraphs[1]


def test_regression_bug3_wide_21col_table_colspan_and_shifted_pluses(tmp_path: Path) -> None:
    """Баг 3: таблица 21 столбец (Вариант + 1..20) с colspan и '+' не плодит пустые столбцы и сохраняет позиции '+'."""
    # 1. Прямая проверка пост-обработчика на смоделированной «расползшейся» 41-колоночной матрице с bbox
    header_21 = ["Вариант"] + [str(i) for i in range(1, 21)]
    # Строим 41 колонку: реальные на чётных индексах 0, 2, 4, ..., 40; фантомные узкие на нечётных 1, 3, ..., 39
    real_x = [(40.0, 120.0)] + [(120.0 + (i - 1) * 20.0, 120.0 + i * 20.0) for i in range(1, 21)]
    raw_rows: list[list[str | None]] = []
    raw_bboxes: list[list[tuple[float, float, float, float] | None]] = []

    # Строка 0: шапка (нечётные столбцы пустые)
    r0: list[str | None] = []
    b0: list[tuple[float, float, float, float] | None] = []
    for idx, label in enumerate(header_21):
        x0, x1 = real_x[idx]
        r0.append(label)
        b0.append((x0, 100.0, x1 - 2.0, 120.0))
        if idx < len(header_21) - 1:
            r0.append(None)
            b0.append((x1 - 2.0, 100.0, x1, 120.0))
    raw_rows.append(r0)
    raw_bboxes.append(b0)

    # Строка 1: colspan-подзаголовок
    r1: list[str | None] = ["Раздел А: Базовые задания"] + [None] * (len(r0) - 1)
    b1: list[tuple[float, float, float, float] | None] = [(40.0, 120.0, 520.0, 140.0)] + [None] * (len(r0) - 1)
    raw_rows.append(r1)
    raw_bboxes.append(b1)

    # Строка 2: задание 1 с '+' в вариантах 1, 5, 12, 20; часть '+' сдвинута в соседний фантомный столбец
    r2: list[str | None] = [None] * len(r0)
    b2: list[tuple[float, float, float, float] | None] = [None] * len(r0)
    r2[0] = "Задание 1"
    b2[0] = (40.0, 140.0, 118.0, 160.0)
    # Вариант 1 -> в своём столбце (индекс 2)
    r2[2] = "+"
    b2[2] = (120.0, 140.0, 138.0, 160.0)
    # Вариант 5 -> сдвинут в фантомный столбец справа от 5 (индекс 11), но bbox-центр ближе к столбцу 5
    r2[11] = "+"
    b2[11] = (real_x[5][1] - 3.0, 140.0, real_x[5][1] - 1.0, 160.0)
    # Вариант 12 -> сдвинут в фантомный столбец справа от 12 (индекс 25)
    r2[25] = "+"
    b2[25] = (real_x[12][1] - 3.0, 140.0, real_x[12][1] - 1.0, 160.0)
    # Вариант 20 -> в своём столбце (индекс 40)
    r2[40] = "+"
    b2[40] = (real_x[20][0], 140.0, real_x[20][1], 160.0)
    raw_rows.append(r2)
    raw_bboxes.append(b2)

    norm = _normalize_table_matrix(raw_rows, cell_bboxes=raw_bboxes)
    assert len(norm) == 3
    assert len(norm[0]) == 21
    assert norm[0] == header_21
    assert norm[1][0] == "Раздел А: Базовые задания"
    assert len(norm[1]) == 21
    assert norm[2][0] == "Задание 1"
    plus_variants = [i for i in range(1, 21) if norm[2][i] == "+"]
    assert plus_variants == [1, 5, 12, 20]

    md = _format_markdown_table(raw_rows, cell_bboxes=raw_bboxes)
    md_lines = md.splitlines()
    assert len(md_lines) == 4  # header, sep, colspan row, data row
    for ln in md_lines:
        # 21 колонка => 22 разделителя '|'
        assert ln.count("|") == 22

    # 2. Проверка на реальном PDF с 21-колоночной сеткой и colspan-строкой
    pdf_path = tmp_path / "bug3_table_21.pdf"
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    x_cols = [35.0, 115.0] + [115.0 + i * 22.0 for i in range(1, 21)]
    y_rows = [100.0, 124.0, 148.0, 172.0]
    shape = page.new_shape()
    for y in y_rows:
        shape.draw_line((x_cols[0], y), (x_cols[-1], y))
    # Вертикальные линии для шапки (row 0) и строки данных (row 2), а row 1 — colspan без внутренних вертикалей
    for x in x_cols:
        shape.draw_line((x, y_rows[0]), (x, y_rows[1]))
        shape.draw_line((x, y_rows[2]), (x, y_rows[3]))
    # Внешние границы для colspan-строки (row 1)
    shape.draw_line((x_cols[0], y_rows[1]), (x_cols[0], y_rows[2]))
    shape.draw_line((x_cols[-1], y_rows[1]), (x_cols[-1], y_rows[2]))
    shape.finish(color=(0, 0, 0), width=0.8)
    shape.commit()

    page.insert_text((x_cols[0] + 4, y_rows[0] + 16), "Var", fontsize=9)
    for i in range(1, 21):
        page.insert_text((x_cols[i] + 5, y_rows[0] + 16), str(i), fontsize=8)
    page.insert_text((x_cols[0] + 4, y_rows[1] + 16), "Group 1", fontsize=9)
    page.insert_text((x_cols[0] + 4, y_rows[2] + 16), "Task A", fontsize=9)
    for v in (2, 7, 15, 20):
        page.insert_text((x_cols[v] + 7, y_rows[2] + 16), "+", fontsize=9)

    doc.save(str(pdf_path))
    doc.close()

    res_pdf = extract_pdf_to_markdown(pdf_path, extract_tables=True, extract_images=False)
    assert res_pdf.tables_count == 1
    table_lines = [ln for ln in res_pdf.markdown.splitlines() if ln.startswith("|")]
    assert len(table_lines) == 4
    assert all(ln.count("|") == 22 for ln in table_lines)
    data_cells = [c.strip() for c in table_lines[3].strip("|").split("|")]
    assert len(data_cells) == 21
    assert [i for i in range(1, 21) if data_cells[i] == "+"] == [2, 7, 15, 20]


def test_regression_bug4_normalizes_symbol_pua_bullets() -> None:
    """Баг 4: маркеры Private Use Area (\\uf0b7, \\uf0a7 и др.) и типографские маркеры приводятся к '- '."""
    lines = [
        "\uf0b7 Первый пункт списка",
        "\uf0a7 Второй пункт списка",
        "\uf0d8 Третий пункт списка",
        "\uf0fc Четвертый пункт списка",
        "• Пятый пункт списка",
        "▪ Шестой пункт списка",
        "– Седьмой пункт списка",
    ]
    joined = join_wrapped_lines(lines)
    assert "\uf0b7" not in joined
    assert "\uf0a7" not in joined
    assert "\uf0d8" not in joined
    assert "\uf0fc" not in joined
    assert joined.splitlines() == [
        "- Первый пункт списка",
        "- Второй пункт списка",
        "- Третий пункт списка",
        "- Четвертый пункт списка",
        "- Пятый пункт списка",
        "- Шестой пункт списка",
        "- Седьмой пункт списка",
    ]


def test_regression_bug5_images_with_alpha_and_in_top_margin_preserved(tmp_path: Path) -> None:
    """Баг 5: картинки (включая RGBA с smask и картинки в верхнем поле) не теряются."""
    pdf_path = tmp_path / "bug5_images.pdf"
    # RGBA-картинка (в PDF сохраняется с альфа-маской smask)
    rgba_img = Image.new("RGBA", (120, 80), color=(30, 140, 220, 200))
    rgba_buf = io.BytesIO()
    rgba_img.save(rgba_buf, format="PNG")
    rgba_bytes = rgba_buf.getvalue()

    top_img_bytes = _make_png_bytes(90, 50, (200, 100, 50))

    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    # Картинка в верхних 6% страницы (не должна отбрасываться фильтром колонтитулов)
    page.insert_image(fitz.Rect(72, 10, 162, 55), stream=top_img_bytes)
    page.insert_text(
        (72, 100),
        "Основной текст страницы методички с описанием рисунка Л1.7.",
        fontsize=12,
    )
    # Крупный скриншот с альфа-каналом (smask)
    page.insert_image(fitz.Rect(72, 140, 420, 360), stream=rgba_bytes)
    doc.save(str(pdf_path))
    doc.close()

    res = extract_pdf_to_markdown(
        pdf_path, strip_headers_footers=True, extract_images=True
    )
    assert len(res.images) == 2
    assert "![Изображение 1 (стр. 1)](images/page_001_img_01.png)" in res.markdown
    assert "![Изображение 2 (стр. 1)](images/page_001_img_02.png)" in res.markdown


# ------------------------------------------------------------------
# 9. Регрессионные тесты на 3 точечных дефекта (заголовки, списки/страницы, DOCX tabs)
# ------------------------------------------------------------------


def test_regression_multiline_centered_heading_merged_into_single_h3(tmp_path: Path) -> None:
    """Двухстрочный центрированный заголовок склеивается в один '### ...', а разные разделы не склеиваются."""
    pdf_path = tmp_path / "multiline_heading.pdf"
    fontfile = _find_cyrillic_font()
    font_kw = {"fontname": "CyrF", "fontfile": fontfile} if fontfile else {"fontname": "helv"}

    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    # Центрированный двухстрочный заголовок (14 pt против 12 pt -> уровень 3, разные x0)
    page.insert_text(
        (90, 90),
        "Лабораторная работа №1. Работа с примитивами, полигональное",
        fontsize=14,
        **font_kw,
    )
    page.insert_text(
        (145, 114),
        "моделирование и применение модификаторов",
        fontsize=14,
        **font_kw,
    )
    # Обычный текст (задаёт body_font_size = 12 pt)
    page.insert_text(
        (72, 160),
        "Основной текст методических указаний по компьютерной графике и моделированию в Blender.",
        fontsize=12,
        **font_kw,
    )
    page.insert_text(
        (72, 178),
        "В работе рассматриваются базовые инструменты редактирования полигональных сеток и объектов.",
        fontsize=12,
        **font_kw,
    )
    # Два подряд идущих заголовка с номерами разделов не должны склеиваться
    page.insert_text((72, 220), "1.1 Цель работы", fontsize=14, **font_kw)
    page.insert_text((72, 242), "1.2 Порядок выполнения", fontsize=14, **font_kw)
    doc.save(str(pdf_path))
    doc.close()

    res = extract_pdf_to_markdown(pdf_path, strip_headers_footers=True)
    assert (
        "### Лабораторная работа №1. Работа с примитивами, полигональное "
        "моделирование и применение модификаторов"
    ) in res.markdown
    assert "### моделирование и применение модификаторов" not in res.markdown
    assert "### 1.1 Цель работы" in res.markdown
    assert "### 1.2 Порядок выполнения" in res.markdown


def test_regression_multiline_list_items_with_x0_shift_and_15_spacing(tmp_path: Path) -> None:
    """Многострочные пункты списков ('- ' и '1)') со сдвигом x0 и 1.5-интервалом склеиваются в одну строку."""
    pdf_path = tmp_path / "multiline_lists.pdf"
    fontfile = _find_cyrillic_font()
    font_kw = {"fontname": "CyrF", "fontfile": fontfile} if fontfile else {"fontname": "helv"}

    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    # 1.5-интервал при 12 pt (высота bbox ~13.5 pt, шаг базовых линий 23 pt -> gap ~9.5 pt ≈ 0.7 * avg_h)
    page.insert_text(
        (72, 100),
        "- Создать модель стола с использованием стандартных примитивов и",
        fontsize=12,
        **font_kw,
    )
    # Висячий отступ (x0 сдвинут вправо относительно маркера)
    page.insert_text(
        (96, 123),
        "инструментов редактирования полигональной сетки в режиме Edit Mode.",
        fontsize=12,
        **font_kw,
    )
    # Нумерованный пункт с первой строкой правее второй
    page.insert_text(
        (96, 146),
        "1) Для квадратного и прямоугольного стола: куб (Cube) с равными",
        fontsize=12,
        **font_kw,
    )
    page.insert_text(
        (72, 169),
        "сторонами.",
        fontsize=12,
        **font_kw,
    )
    doc.save(str(pdf_path))
    doc.close()

    res = extract_pdf_to_markdown(pdf_path, strip_headers_footers=True)
    lines = [ln for ln in res.markdown.splitlines() if ln.strip()]
    assert (
        "- Создать модель стола с использованием стандартных примитивов и "
        "инструментов редактирования полигональной сетки в режиме Edit Mode."
    ) in lines
    assert (
        "1) Для квадратного и прямоугольного стола: куб (Cube) с равными сторонами."
    ) in lines
    assert "\n\nинструментов" not in res.markdown
    assert "\n\nсторонами." not in res.markdown


def test_regression_cross_page_merge_with_capital_latin_and_quotes(tmp_path: Path) -> None:
    """Абзац без точки в конце страницы склеивается со следующей страницей, начинающейся с Median / «New Collection»."""
    pdf_path = tmp_path / "cross_page_latin_quotes.pdf"
    fontfile = _find_cyrillic_font()
    font_kw = {"fontname": "CyrF", "fontfile": fontfile} if fontfile else {"fontname": "helv"}

    doc = fitz.open()
    # Страница 1 -> 2: продолжение с заглавной латинской буквы 'Median'
    p1 = doc.new_page(width=595, height=842)
    p1.insert_text(
        (72, 120),
        "Для выравнивания вершин выберите центр преобразования",
        fontsize=12,
        **font_kw,
    )
    p2 = doc.new_page(width=595, height=842)
    p2.insert_text(
        (72, 80),
        "Median Point в верхней панели инструментов сцены.",
        fontsize=12,
        **font_kw,
    )
    # Конец страницы 2 -> 3: продолжение с открывающей кавычки «New Collection»
    p2.insert_text(
        (72, 140),
        "Для создания новой группы объектов нажмите кнопку",
        fontsize=12,
        **font_kw,
    )
    p3 = doc.new_page(width=595, height=842)
    p3.insert_text(
        (72, 80),
        "«New Collection» в окне Outliner.",
        fontsize=12,
        **font_kw,
    )
    # Конец страницы 3 -> 4: «Примечание:» НЕ должно приклеиваться
    p3.insert_text(
        (72, 140),
        "При необходимости сохраните промежуточный результат работы",
        fontsize=12,
        **font_kw,
    )
    p4 = doc.new_page(width=595, height=842)
    p4.insert_text(
        (72, 80),
        "Примечание: горячая клавиша Ctrl+S сохраняет файл проекта.",
        fontsize=12,
        **font_kw,
    )
    doc.save(str(pdf_path))
    doc.close()

    res = extract_pdf_to_markdown(pdf_path, strip_headers_footers=True)
    assert (
        "Для выравнивания вершин выберите центр преобразования "
        "Median Point в верхней панели инструментов сцены."
    ) in res.markdown
    assert (
        "Для создания новой группы объектов нажмите кнопку "
        "«New Collection» в окне Outliner."
    ) in res.markdown
    assert "\n\nПримечание: горячая клавиша Ctrl+S сохраняет файл проекта." in res.markdown


def test_regression_cleanup_docx_inline_tabs_preserves_leading_and_list_tabs(
    tmp_path: Path,
) -> None:
    """Пост-обработка DOCX убирает паразитные <w:tab/> посреди текста, сохраняя ведущие и списочные табы."""
    docx_path = tmp_path / "tabs_cleanup.docx"
    wdoc = Document()

    # 1. Ведущий таб + паразитный таб в середине предложения (с сохранением bold/italic на runs)
    p1 = wdoc.add_paragraph()
    r1_lead = p1.add_run()
    r1_lead.add_tab()
    r1_a = p1.add_run("Нажмите затем")
    r1_a.bold = True
    r1_tab = p1.add_run()
    r1_tab.add_tab()
    r1_b = p1.add_run("клавишу «Z» для переключения вида.")
    r1_b.italic = True

    # 2. Маркер списка + таб (должен сохраниться) + паразитный таб после пробела (без двойного пробела)
    p2 = wdoc.add_paragraph()
    p2.add_run("1)")
    p2.add_run().add_tab()
    p2.add_run("Куб с равными ")
    p2.add_run().add_tab()
    p2.add_run("сторонами.")

    # 3. Таблица — не должна изменяться пост-обработкой
    tbl = wdoc.add_table(rows=1, cols=1)
    cell_p = tbl.cell(0, 0).paragraphs[0]
    cell_p.add_run("Колонка1")
    cell_p.add_run().add_tab()
    cell_p.add_run("Колонка2")

    wdoc.save(str(docx_path))

    changed = _cleanup_docx_inline_tabs(docx_path)
    assert changed is True

    reloaded = Document(str(docx_path))
    assert reloaded.paragraphs[0].text == "\tНажмите затем клавишу «Z» для переключения вида."
    assert reloaded.paragraphs[0].runs[1].bold is True
    assert reloaded.paragraphs[0].runs[3].italic is True
    assert reloaded.paragraphs[1].text == "1)\tКуб с равными сторонами."
    assert "  " not in reloaded.paragraphs[1].text
    # В таблице таб сохранён нетронутым
    assert reloaded.tables[0].cell(0, 0).paragraphs[0].text == "Колонка1\tКолонка2"

    # Повторный запуск ничего не меняет
    assert _cleanup_docx_inline_tabs(docx_path) is False


def test_regression_list_item_mid_sentence_bold_and_icon_gap_no_trailing_spaces(
    tmp_path: Path,
) -> None:
    """Пункт списка с переходом regular+bold -> bold со строчной буквы и строка с иконкой склеиваются без разрывов и хвостовых пробелов."""
    pdf_path = tmp_path / "mid_sentence_bold_list.pdf"
    reg_candidates = [
        (Path("C:/Windows/Fonts/arial.ttf"), Path("C:/Windows/Fonts/arialbd.ttf")),
        (Path("C:/Windows/Fonts/times.ttf"), Path("C:/Windows/Fonts/timesbd.ttf")),
        (Path("C:/Windows/Fonts/calibri.ttf"), Path("C:/Windows/Fonts/calibrib.ttf")),
    ]
    reg_kw: dict[str, str] = {"fontname": "helv"}
    bold_kw: dict[str, str] = {"fontname": "hebo"}
    for reg_p, bold_p in reg_candidates:
        if reg_p.is_file() and bold_p.is_file():
            reg_kw = {"fontname": "CyrReg", "fontfile": str(reg_p)}
            bold_kw = {"fontname": "CyrBold", "fontfile": str(bold_p)}
            break

    tiny_icon = _make_png_bytes(18, 18, (90, 90, 90))

    doc = fitz.open()
    page = doc.new_page(width=595, height=842)

    # Строка 1 пункта списка: regular + bold в конце строки (общая доля bold < 0.7 -> is_bold=False)
    prefix = "- Определить самостоятельно, "
    page.insert_text((72, 100), prefix, fontsize=12, **reg_kw)
    page.insert_text((262, 100), "какой модификатор   ", fontsize=12, **bold_kw)
    # Строка 2: целиком bold со строчной буквы без точки на конце (is_bold=True)
    page.insert_text((90, 120), "наложить на какой примитив  ", fontsize=12, **bold_kw)
    # Строка 3: завершение предложения обычным шрифтом
    page.insert_text((90, 140), "для построения итоговой модели.   ", fontsize=12, **reg_kw)

    # Абзац с мелкой встроенной иконкой на строке и увеличенным вертикальным зазором (~1.2 * avg_h)
    page.insert_text((72, 190), "Включите привязку Snap (значок", fontsize=12, **reg_kw)
    page.insert_image(fitz.Rect(270, 176, 288, 194), stream=tiny_icon)
    page.insert_text(
        (72, 220),
        "магнита на верхней панели инструментов).   ",
        fontsize=12,
        **reg_kw,
    )
    doc.save(str(pdf_path))
    doc.close()

    res = extract_pdf_to_markdown(pdf_path, strip_headers_footers=True)
    assert (
        "- Определить самостоятельно, какой модификатор "
        "наложить на какой примитив для построения итоговой модели."
    ) in res.markdown
    assert "\n\nналожить" not in res.markdown
    assert (
        "Включите привязку Snap (значок магнита на верхней панели инструментов)."
    ) in res.markdown
    # Ни одна строка Markdown не заканчивается хвостовыми пробелами
    for line in res.markdown.splitlines():
        assert line == line.rstrip(), f"Обнаружены хвостовые пробелы в строке: {line!r}"


def test_regression_docx_postprocess_strips_trailing_spaces_preserving_pictures_and_tables(
    tmp_path: Path,
) -> None:
    """Пост-обработка DOCX убирает хвостовые пробелы (' ' и NBSP) в абзацах и таблицах, не ломая runs с картинками."""
    docx_path = tmp_path / "trailing_spaces_and_pics.docx"
    pic_bytes = _make_png_bytes(48, 32, (60, 130, 210))

    wdoc = Document()

    # 1. Абзац с замыкающими пробелами и отдельным пробельным run в конце
    p1 = wdoc.add_paragraph()
    p1.add_run("Обычный ")
    r_bold = p1.add_run("текст. ")
    r_bold.bold = True
    p1.add_run("  \u00a0 ")

    # 2. Абзац с картинкой и хвостовыми пробелами после картинки (пробел перед картинкой должен остаться)
    p2 = wdoc.add_paragraph()
    p2.add_run("Схема узла: ")
    p2.add_run().add_picture(io.BytesIO(pic_bytes))
    p2.add_run(" \u00a0  ")

    # 3. Абзац, заканчивающийся непосредственно картинкой
    p3 = wdoc.add_paragraph()
    p3.add_run("Иконка инструмента ")
    p3.add_run().add_picture(io.BytesIO(pic_bytes))

    # 4. Ячейка таблицы с хвостовыми пробелами в конце абзаца
    tbl = wdoc.add_table(rows=1, cols=2)
    tbl.cell(0, 0).paragraphs[0].add_run("Параметр.  ")
    tbl.cell(0, 1).paragraphs[0].add_run("Значение\u00a0 ")

    wdoc.save(str(docx_path))

    assert _cleanup_converted_docx(docx_path) is True

    reloaded = Document(str(docx_path))
    assert reloaded.paragraphs[0].text == "Обычный текст."
    assert reloaded.paragraphs[0].runs[1].bold is True
    assert reloaded.paragraphs[1].text == "Схема узла: "
    assert reloaded.paragraphs[2].text == "Иконка инструмента "
    assert len(reloaded.inline_shapes) == 2
    assert reloaded.tables[0].cell(0, 0).paragraphs[0].text == "Параметр."
    assert reloaded.tables[0].cell(0, 1).paragraphs[0].text == "Значение"

    # Повторный вызов идемпотентен
    assert _cleanup_converted_docx(docx_path) is False

    # Сквозная проверка через convert_pdf_to_docx()
    pdf_path = tmp_path / "trailing_space_src.pdf"
    pdf_doc = fitz.open()
    pdf_page = pdf_doc.new_page(width=595, height=842)
    pdf_page.insert_text((72, 100), "Paragraph from PDF without trailing spaces.   ", fontsize=12)
    pdf_doc.save(str(pdf_path))
    pdf_doc.close()

    converted_docx = tmp_path / "converted_clean.docx"
    convert_pdf_to_docx(pdf_path, converted_docx)
    conv_doc = Document(str(converted_docx))
    for p in conv_doc.paragraphs:
        assert p.text == p.text.rstrip(" \u00a0")
