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
    page = doc.new_page(width=595, height=842)
    # Верхний колонтитул (y < 7% от 842 ≈ 59)
    page.insert_text((72, 30), "ГУАП Методические указания", fontsize=9, **font_kw)
    # Заголовок
    page.insert_text((72, 120), "1 Лабораторная работа", fontsize=18, **font_kw)
    # Основной абзац с переносом слова и обычным дефисным словом
    page.insert_text((72, 170), "Необходимо реализовать алго-", fontsize=11, **font_kw)
    page.insert_text((72, 185), "ритм для веб-", fontsize=11, **font_kw)
    page.insert_text((72, 200), "приложения на языке Python.", fontsize=11, **font_kw)
    # Нижний колонтитул / номер страницы (y > 93% от 842 ≈ 783)
    page.insert_text((285, 818), "- 1 -", fontsize=10, **font_kw)
    doc.save(str(pdf_path))
    doc.close()

    assert get_pdf_page_count(pdf_path) == 1

    res_clean = extract_pdf_to_markdown(pdf_path, strip_headers_footers=True)
    assert "ГУАП Методические указания" not in res_clean.markdown
    assert "- 1 -" not in res_clean.markdown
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
