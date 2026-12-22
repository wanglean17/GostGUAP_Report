"""Автотесты Этапа 3/4 (v1.3.0): импорт и ГОСТ-аудит готового .docx."""

from __future__ import annotations

import ast
import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from docx import Document as DocxDocument
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image
from PySide6.QtWidgets import QApplication

from core.docx_builder import build_report
from core.docx_importer import (
    DocxImportOptions,
    format_audit_report_markdown,
    format_audit_report_text,
    import_docx_for_gost,
)
from core.models import ReportOptions, TitleData
from core.parser import parse_markdown
from ui.docx_import_dialog import DocxImportDialog
from ui.main_window import MainWindow


def _get_app() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def _make_png(path: Path, size: tuple[int, int] = (120, 80), color: tuple[int, int, int] = (30, 120, 210)) -> Path:
    img = Image.new("RGB", size, color)
    img.save(path, format="PNG")
    return path


def _add_custom_style(doc: DocxDocument, name: str, base: str = "Normal") -> None:
    if name in [s.name for s in doc.styles]:
        return
    st = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    if base in [s.name for s in doc.styles]:
        st.base_style = doc.styles[base]


def _set_paragraph_num_pr(paragraph, num_id: str, ilvl: int = 0) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    existing = ppr.find(qn("w:numPr"))
    if existing is not None:
        ppr.remove(existing)
    num_pr = parse_xml(
        f'<w:numPr {nsdecls("w")}>'
        f'  <w:ilvl w:val="{ilvl}"/>'
        f'  <w:numId w:val="{num_id}"/>'
        f"</w:numPr>"
    )
    ppr.append(num_pr)


def _add_custom_numbering(
    doc: DocxDocument,
    abstract_id: int,
    num_id: int,
    levels: list[tuple[int, str, int]],
) -> None:
    """Добавить определение списка ``(ilvl, numFmt, start)`` в ``numbering.xml``."""
    np_el = doc.part.numbering_part.element
    lvl_xml = "".join(
        f'<w:lvl w:ilvl="{ilvl}">'
        f'  <w:start w:val="{start}"/>'
        f'  <w:numFmt w:val="{num_fmt}"/>'
        f'  <w:lvlText w:val="{"•" if num_fmt == "bullet" else f"%{ilvl + 1}."}"/>'
        f"</w:lvl>"
        for ilvl, num_fmt, start in levels
    )
    ab_el = parse_xml(
        f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{abstract_id}">'
        f"{lvl_xml}"
        f"</w:abstractNum>"
    )
    num_el = parse_xml(
        f'<w:num {nsdecls("w")} w:numId="{num_id}">'
        f'  <w:abstractNumId w:val="{abstract_id}"/>'
        f"</w:num>"
    )
    # В OOXML abstractNum должен идти перед num
    first_num = np_el.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(ab_el)
    else:
        np_el.append(ab_el)
    np_el.append(num_el)


def _append_omml_formula(paragraph) -> None:
    omml = parse_xml(
        f'<m:oMathPara {nsdecls("m", "w")}>'
        f"  <m:oMath>"
        f"    <m:f>"
        f"      <m:num><m:r><m:t>a+b</m:t></m:r></m:num>"
        f"      <m:den><m:r><m:t>c</m:t></m:r></m:den>"
        f"    </m:f>"
        f"  </m:oMath>"
        f"</m:oMathPara>"
    )
    paragraph._p.append(omml)


def _append_textbox(paragraph, text: str = "Текст в надписи") -> None:
    txbx = parse_xml(
        f'<w:r {nsdecls("w", "wp", "a")} '
        f'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        f"  <w:drawing>"
        f"    <wp:anchor>"
        f"      <a:graphic><a:graphicData>"
        f"        <wps:wsp><wps:txbx>"
        f"          <w:txbxContent><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:txbxContent>"
        f"        </wps:txbx></wps:wsp>"
        f"      </a:graphicData></a:graphic>"
        f"    </wp:anchor>"
        f"  </w:drawing>"
        f"</w:r>"
    )
    paragraph._p.append(txbx)


def _append_floating_image(paragraph, img_path: Path) -> None:
    """Добавить плавающее изображение (wp:anchor) в абзац."""
    r_id, _ = paragraph.part.get_or_add_image(str(img_path))
    drawing = parse_xml(
        f'<w:r {nsdecls("w", "wp", "a", "pic", "r")}>'
        f"  <w:drawing>"
        f'    <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        f'               relativeHeight="0" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
        f'      <wp:extent cx="1524000" cy="1016000"/>'
        f"      <a:graphic>"
        f'        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        f"          <pic:pic>"
        f"            <pic:blipFill>"
        f'              <a:blip r:embed="{r_id}"/>'
        f"            </pic:blipFill>"
        f"          </pic:pic>"
        f"        </a:graphicData>"
        f"      </a:graphic>"
        f"    </wp:anchor>"
        f"  </w:drawing>"
        f"</w:r>"
    )
    paragraph._p.append(drawing)


def test_core_docx_importer_has_no_pyside6_import() -> None:
    src_path = Path(__file__).resolve().parent.parent / "core" / "docx_importer.py"
    tree = ast.parse(src_path.read_text(encoding="utf-8"))
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                assert not alias.name.startswith("PySide6")
        elif isinstance(node, ast.ImportFrom):
            mod = node.module or ""
            assert not mod.startswith("PySide6")


def test_geometry_and_paragraph_font_audit(tmp_path: Path) -> None:
    doc = DocxDocument()
    sec = doc.sections[0]
    sec.top_margin = Cm(2.5)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.5)

    doc.add_heading("1. Введение.", level=1)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.first_line_indent = Cm(0)
    r = p.add_run("Этот абзац набран шрифтом Arial 11 пт без красной строки и с неверным интервалом.")
    r.font.name = "Arial"
    r.font.size = Pt(11)
    r.bold = True
    r.font.color.rgb = RGBColor(0xCC, 0x00, 0x00)

    docx_path = tmp_path / "dirty_fonts.docx"
    doc.save(docx_path)

    res = import_docx_for_gost(
        docx_path,
        options=DocxImportOptions(target_options=ReportOptions(body_font_size=14)),
        output_images_dir=tmp_path / "imgs",
    )

    # Поля и колонтитулы
    margin_entries = [e for e in res.audit_entries if e.category == "Поля и колонтитулы"]
    assert any("2.5 см" in e.before and "2 см" in e.before for e in margin_entries)

    # Абзац с Arial 11 пт
    para_entries = [e for e in res.audit_entries if e.category == "Шрифты и абзацы"]
    assert len(para_entries) == 1
    pe = para_entries[0]
    assert pe.location.startswith("Абзац №")
    assert "Arial" in pe.before
    assert "11 пт" in pe.before
    assert "1.15" in pe.before
    assert "без красной строки" in pe.before
    assert "Times New Roman 14 пт" in pe.after
    assert pe.snippet
    assert pe.markdown_line is not None and pe.markdown_line >= 1

    # Заголовок очищен от лишней точки
    assert "## 1 Введение" in res.markdown
    assert any(e.category == "Заголовки" and "точка" in e.before for e in res.audit_entries)


def test_standard_and_guap_styles_recognition(tmp_path: Path) -> None:
    doc = DocxDocument()
    _add_custom_style(doc, "Заголовок раздела")
    _add_custom_style(doc, "Заголовок подраздела")
    _add_custom_style(doc, "Основной текст")
    _add_custom_style(doc, "Список маркированный")
    _add_custom_style(doc, "Структурный элемент (содержание)")
    _add_custom_numbering(doc, abstract_id=900, num_id=900, levels=[(0, "bullet", 1)])
    guap_bullet_style = doc.styles["Список маркированный"].element
    guap_ppr = guap_bullet_style.find(qn("w:pPr"))
    if guap_ppr is None:
        guap_ppr = parse_xml(f'<w:pPr {nsdecls("w")}/>')
        guap_bullet_style.append(guap_ppr)
    guap_ppr.append(
        parse_xml(f'<w:numPr {nsdecls("w")}><w:ilvl w:val="0"/><w:numId w:val="900"/></w:numPr>')
    )

    doc.add_paragraph("1 Постановка задачи", style="Заголовок раздела")
    doc.add_paragraph("1.1 Цель работы", style="Заголовок подраздела")
    doc.add_paragraph("Основной абзац в стиле ГУАП.", style="Основной текст")
    doc.add_paragraph("Первый пункт маркированного списка", style="Список маркированный")
    doc.add_heading("2 Ход работы", level=1)
    doc.add_heading("2.1 Реализация", level=2)
    doc.add_paragraph("Элемент стандартного списка", style="List Bullet")
    doc.add_paragraph("Выводы", style="Структурный элемент (содержание)")
    doc.add_paragraph("Работа выполнена полностью.", style="Основной текст")

    docx_path = tmp_path / "guap_styles.docx"
    doc.save(docx_path)

    res = import_docx_for_gost(docx_path, output_images_dir=tmp_path / "imgs")
    assert "## 1 Постановка задачи" in res.markdown
    assert "### 1.1 Цель работы" in res.markdown
    assert "## 2 Ход работы" in res.markdown
    assert "### 2.1 Реализация" in res.markdown
    assert "- Первый пункт маркированного списка" in res.markdown
    assert "- Элемент стандартного списка" in res.markdown
    assert "## Выводы" in res.markdown
    assert res.stats["headings"] >= 5
    assert res.stats["lists"] == 2


def test_skip_title_page_and_toc(tmp_path: Path) -> None:
    doc = DocxDocument()
    doc.add_paragraph("МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РФ")
    doc.add_paragraph("ГУАП")
    doc.add_paragraph("ОТЧЕТ О ВЫПОЛНЕНИИ ЛАБОРАТОРНОЙ РАБОТЫ")
    p_brk = doc.add_paragraph("Санкт-Петербург 2026")
    p_brk.runs[0].add_break()
    p_brk._p.append(parse_xml(f'<w:r {nsdecls("w")}><w:br w:type="page"/></w:r>'))

    doc.add_paragraph("СОДЕРЖАНИЕ")
    doc.add_paragraph("1 Введение............3")
    doc.add_paragraph("2 Результаты..........5")
    doc.add_heading("1 Введение", level=1)
    doc.add_paragraph("Основной текст отчёта после титульного листа и оглавления.")

    docx_path = tmp_path / "with_title_and_toc.docx"
    doc.save(docx_path)

    res = import_docx_for_gost(
        docx_path,
        options=DocxImportOptions(skip_title_page=True, skip_toc=True),
        output_images_dir=tmp_path / "imgs",
    )
    assert "МИНИСТЕРСТВО НАУКИ" not in res.markdown
    assert "1 Введение............3" not in res.markdown
    assert "## 1 Введение" in res.markdown
    assert "Основной текст отчёта" in res.markdown
    assert any("титульный лист" in e.before.lower() for e in res.audit_entries)
    assert any("оглавление" in e.before.lower() for e in res.audit_entries)

    res_keep = import_docx_for_gost(
        docx_path,
        options=DocxImportOptions(skip_title_page=False, skip_toc=False),
        output_images_dir=tmp_path / "imgs",
    )
    assert "МИНИСТЕРСТВО НАУКИ" in res_keep.markdown


def test_tables_merged_cells_and_code_box(tmp_path: Path) -> None:
    doc = DocxDocument()
    doc.add_paragraph("Таблица 1 – Сравнение алгоритмов")
    tbl = doc.add_table(rows=2, cols=2)
    hdr_run = tbl.cell(0, 0).paragraphs[0].add_run("Алгоритм")
    hdr_run.bold = True
    tbl.cell(0, 1).text = "Сложность"
    tbl.cell(1, 0).text = "QuickSort"
    tbl.cell(1, 1).text = "O(n log n)"

    # Таблица с объединёнными ячейками
    doc.add_paragraph("Таблица 2 – Объединённая структура")
    mtbl = doc.add_table(rows=2, cols=2)
    mtbl.cell(0, 0).merge(mtbl.cell(0, 1))
    mtbl.cell(0, 0).text = "Объединённый заголовок"
    mtbl.cell(1, 0).text = "A"
    mtbl.cell(1, 1).text = "B"

    # Листинг 1×1 с Courier New
    doc.add_paragraph("Листинг 1 – Функция сортировки")
    code_tbl = doc.add_table(rows=1, cols=1)
    cp = code_tbl.cell(0, 0).paragraphs[0]
    cr = cp.add_run("def sort_items(arr):\n    return sorted(arr)")
    cr.font.name = "Courier New"
    cr.font.size = Pt(10)

    docx_path = tmp_path / "tables_and_code.docx"
    doc.save(docx_path)

    res = import_docx_for_gost(docx_path, output_images_dir=tmp_path / "imgs")
    assert "Таблица 1 – Сравнение алгоритмов" in res.markdown
    assert "| Алгоритм | Сложность |" in res.markdown
    assert "Листинг 1 – Функция сортировки" in res.markdown
    assert "```python\ndef sort_items(arr):" in res.markdown
    assert res.stats["tables"] == 2
    assert res.stats["code_blocks"] == 1
    assert any(e.category == "Таблицы" and "жирная шапка" in e.before for e in res.audit_entries)
    assert any(e.category == "Таблицы" and "объединённые ячейки" in e.before for e in res.manual_review_items)


def test_image_extraction_and_floating_warning(tmp_path: Path) -> None:
    img_path = _make_png(tmp_path / "sample.png")
    doc = DocxDocument()
    doc.add_heading("1 Результаты", level=1)
    p_img = doc.add_paragraph()
    p_img.add_run().add_picture(str(img_path), width=Cm(5))
    doc.add_paragraph("Рисунок 1 – График зависимости")

    p_float = doc.add_paragraph()
    _append_floating_image(p_float, img_path)
    doc.add_paragraph("Рисунок 2 – Плавающая схема")

    docx_path = tmp_path / "images.docx"
    doc.save(docx_path)

    out_dir = tmp_path / "extracted"
    res = import_docx_for_gost(docx_path, output_images_dir=out_dir)

    assert res.stats["images"] == 2
    assert "[ВСТАВИТЬ СКРИНШОТ — Рисунок 1]" in res.markdown
    assert "Рисунок 1 – График зависимости" in res.markdown
    assert "figure_1" in res.image_attachments
    assert Path(res.image_attachments["figure_1"][0]).is_file()
    assert Path(res.image_attachments["figure_1"][0]).parent == out_dir
    assert "figure_2" in res.image_attachments
    assert any(
        e.category == "Рисунки" and "плавающий" in e.before.lower()
        for e in res.manual_review_items
    )


def test_omml_formula_and_textbox_manual_review(tmp_path: Path) -> None:
    doc = DocxDocument()
    doc.add_heading("1 Расчёты", level=1)
    p_math = doc.add_paragraph()
    _append_omml_formula(p_math)
    p_box = doc.add_paragraph("Абзац с надписью")
    _append_textbox(p_box, "Важное замечание")

    docx_path = tmp_path / "omml_and_textbox.docx"
    doc.save(docx_path)

    res = import_docx_for_gost(docx_path, output_images_dir=tmp_path / "imgs")
    assert res.stats["formulas"] == 1
    assert "\\frac{a+b}{c}" in res.markdown
    assert any(e.category == "Формулы" and "OMML" in e.before for e in res.manual_review_items)
    assert any("TextBox" in e.before for e in res.manual_review_items)


def test_roundtrip_dirty_docx_to_gost_docx_and_reports(tmp_path: Path) -> None:
    img_path = _make_png(tmp_path / "plot.png")
    src = DocxDocument()
    src.sections[0].left_margin = Cm(1.5)
    src.add_heading("1. Введение.", level=1)
    p = src.add_paragraph()
    r = p.add_run("Тестовый текст для полного прохода перевёрстки по ГОСТ.")
    r.font.name = "Calibri"
    r.font.size = Pt(11)
    p_img = src.add_paragraph()
    p_img.add_run().add_picture(str(img_path), width=Cm(6))
    src.add_paragraph("Рисунок 1 – Иллюстрация")
    src.add_heading("Выводы", level=1)
    src.add_paragraph("Перевёрстка выполнена успешно.")
    src.add_heading("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", level=1)
    src.add_paragraph("1) ГОСТ 7.32-2017. Отчет о научно-исследовательской работе.")

    dirty_path = tmp_path / "dirty_input.docx"
    src.save(dirty_path)

    res = import_docx_for_gost(dirty_path, output_images_dir=tmp_path / "extracted")
    assert "1. ГОСТ 7.32-2017" in res.markdown
    assert any(e.category == "Ссылки" and "скобкой" in e.before for e in res.audit_entries)

    # Проверяем форматирование отчётов аудита
    md_report = format_audit_report_markdown(res)
    txt_report = format_audit_report_text(res)
    assert "# Отчёт ГОСТ-аудита" in md_report
    assert "## Что было изменено по ГОСТ" in md_report
    assert "ОТЧЁТ ГОСТ-АУДИТА" in txt_report

    # Round-trip через parse_markdown -> build_report_docx
    parsed = parse_markdown(res.markdown, work_num="3")
    parsed.document.title = TitleData(work_number="3", work_title="Тест перевёрстки")
    parsed.document.options = ReportOptions(include_references=True, include_title_page=False)

    out_docx = tmp_path / "gost_output.docx"
    build_report(parsed.document, out_docx, assets=res.image_attachments)
    assert out_docx.is_file()

    rebuilt = DocxDocument(str(out_docx))
    sec = rebuilt.sections[0]
    assert abs(sec.top_margin.cm - 2.0) < 0.05
    assert abs(sec.bottom_margin.cm - 2.0) < 0.05
    assert abs(sec.left_margin.cm - 3.0) < 0.05
    assert abs(sec.right_margin.cm - 1.5) < 0.05
    assert abs(sec.page_width.cm - 21.0) < 0.1
    assert abs(sec.page_height.cm - 29.7) < 0.1


def test_dialog_and_main_window_integration_smoke(tmp_path: Path) -> None:
    _get_app()
    img_path = _make_png(tmp_path / "ui_img.png")
    src = DocxDocument()
    src.sections[0].top_margin = Cm(3.0)
    src.add_heading("1 Теория", level=1)
    p = src.add_paragraph()
    r = p.add_run("Абзац с неверным шрифтом.")
    r.font.name = "Arial"
    r.font.size = Pt(10)
    p_img = src.add_paragraph()
    p_img.add_run().add_picture(str(img_path), width=Cm(5))
    src.add_paragraph("Рисунок 1 – Схема")
    src.add_heading("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", level=1)
    src.add_paragraph("1. Источник один.")
    docx_path = tmp_path / "ui_test.docx"
    src.save(docx_path)

    win = MainWindow()
    assert hasattr(win, "action_docx_import")

    res = import_docx_for_gost(docx_path, output_images_dir=tmp_path / "ui_imgs")
    dlg = DocxImportDialog(parent=win)
    dlg.apply_result(res)
    assert dlg.audit_table.rowCount() == len(res.audit_entries)
    assert dlg.load_btn.isEnabled()

    # Фильтр категорий
    dlg.category_combo.setCurrentText("Поля и колонтитулы")
    assert dlg.audit_table.rowCount() >= 1
    assert all(
        dlg.audit_table.item(row, 0).text() == "Поля и колонтитулы"
        for row in range(dlg.audit_table.rowCount())
    )

    # Сохранение отчёта
    md_out = tmp_path / "audit.md"
    txt_out = tmp_path / "audit.txt"
    dlg.save_audit_report_to(md_out)
    dlg.save_audit_report_to(txt_out)
    assert md_out.is_file() and txt_out.is_file()

    # Загрузка в MainWindow без модальных окон
    assert win.apply_docx_import(res, confirm_replace=False) is True
    assert win.is_dirty() is True
    assert win.include_references_check.isChecked() is True
    assert "## 1 Теория" in win.markdown_edit.toPlainText()
    assert "figure_1" in win.assets_panel.get_assets()
    assert win.assets_panel.get_assets()["figure_1"] == res.image_attachments["figure_1"]

    # Двойной клик по строке аудита переводит курсор во вкладку 2
    jumped: list[int] = []
    dlg.jump_to_line_requested.connect(jumped.append)
    dlg.audit_table.cellDoubleClicked.emit(0, 0)
    assert jumped and jumped[0] >= 1

    win.close()


def test_list_paragraph_with_numid_zero_or_none_fmt_is_plain_paragraph(tmp_path: Path) -> None:
    """Стиль List Paragraph с numId='0' или numFmt='none' НЕ должен превращаться в список."""
    doc = DocxDocument()
    _add_custom_numbering(doc, abstract_id=910, num_id=910, levels=[(0, "none", 1)])

    doc.add_heading("1 Теория", level=1)
    p1 = doc.add_paragraph("Обычный абзац со стилем List Paragraph без numPr.", style="List Paragraph")
    p2 = doc.add_paragraph("Обычный абзац со стилем List Paragraph и numId=0.", style="List Paragraph")
    _set_paragraph_num_pr(p2, "0", 0)
    p3 = doc.add_paragraph("Обычный абзац с numFmt=none.", style="List Paragraph")
    _set_paragraph_num_pr(p3, "910", 0)
    # А вот текстовый маркер со скобкой должен распознаться как список
    doc.add_paragraph("•\tРеальный маркер в тексте")
    doc.add_paragraph("1)\tПервый текстовый пункт")

    docx_path = tmp_path / "false_list_paragraph.docx"
    doc.save(docx_path)

    res = import_docx_for_gost(docx_path, output_images_dir=tmp_path / "imgs")
    assert "- Обычный абзац со стилем List Paragraph без numPr." not in res.markdown
    assert "- Обычный абзац со стилем List Paragraph и numId=0." not in res.markdown
    assert "- Обычный абзац с numFmt=none." not in res.markdown
    assert "Обычный абзац со стилем List Paragraph без numPr." in res.markdown
    assert "Обычный абзац со стилем List Paragraph и numId=0." in res.markdown
    assert "Обычный абзац с numFmt=none." in res.markdown
    assert "- Реальный маркер в тексте" in res.markdown
    assert "1. Первый текстовый пункт" in res.markdown
    assert res.stats["lists"] == 2
    assert res.stats["paragraphs"] == 3


def test_autonumbered_headings_priority_over_lists(tmp_path: Path) -> None:
    """Автонумерованные Heading 1/2 и outlineLvl с numPr должны стать ## 1, ## 2, ### 2.1."""
    doc = DocxDocument()
    _add_custom_numbering(
        doc,
        abstract_id=920,
        num_id=920,
        levels=[(0, "decimal", 1), (1, "decimal", 1)],
    )

    h1 = doc.add_paragraph("Введение в тему", style="Heading 1")
    _set_paragraph_num_pr(h1, "920", 0)

    h2 = doc.add_paragraph("Основная часть", style="Heading 1")
    _set_paragraph_num_pr(h2, "920", 0)

    h21 = doc.add_paragraph("Архитектура решения", style="Heading 2")
    _set_paragraph_num_pr(h21, "920", 1)

    h22 = doc.add_paragraph("Тестирование", style="Normal")
    h22._p.get_or_add_pPr().append(parse_xml(f'<w:outlineLvl {nsdecls("w")} w:val="1"/>'))
    _set_paragraph_num_pr(h22, "920", 1)

    concl = doc.add_paragraph("Выводы", style="Heading 1")
    _set_paragraph_num_pr(concl, "920", 0)

    docx_path = tmp_path / "autonum_headings.docx"
    doc.save(docx_path)

    res = import_docx_for_gost(docx_path, output_images_dir=tmp_path / "imgs")
    assert "## 1 Введение в тему" in res.markdown
    assert "## 2 Основная часть" in res.markdown
    assert "### 2.1 Архитектура решения" in res.markdown
    assert "### 2.2 Тестирование" in res.markdown
    assert "## Выводы" in res.markdown
    assert res.stats["lists"] == 0


def test_sequential_ordered_list_with_nested_bullets_roundtrip(tmp_path: Path) -> None:
    """Нумерованный список 1..4 с вложенными ilvl=1 подпунктами под пунктом 2."""
    doc = DocxDocument()
    _add_custom_numbering(
        doc,
        abstract_id=930,
        num_id=930,
        levels=[(0, "decimal", 1), (1, "bullet", 1)],
    )

    doc.add_heading("1 Ход работы", level=1)
    for text, ilvl in (
        ("Первый шаг", 0),
        ("Второй шаг", 0),
        ("Подпункт А", 1),
        ("Подпункт Б", 1),
        ("Третий шаг", 0),
        ("Четвёртый шаг", 0),
    ):
        p = doc.add_paragraph(text, style="List Paragraph")
        _set_paragraph_num_pr(p, "930", ilvl)

    docx_path = tmp_path / "nested_list.docx"
    doc.save(docx_path)

    res = import_docx_for_gost(docx_path, output_images_dir=tmp_path / "imgs")
    expected_block = "\n".join(
        [
            "1. Первый шаг",
            "2. Второй шаг",
            "    - Подпункт А",
            "    - Подпункт Б",
            "3. Третий шаг",
            "4. Четвёртый шаг",
        ]
    )
    assert expected_block in res.markdown

    # Round-trip через parse_markdown -> build_report
    parsed = parse_markdown(res.markdown, work_num="3")
    parsed.document.options = ReportOptions(include_title_page=False)
    out_docx = tmp_path / "nested_list_out.docx"
    build_report(parsed.document, out_docx)

    rebuilt = DocxDocument(str(out_docx))
    texts = [p.text for p in rebuilt.paragraphs if p.text.strip()]
    assert "1)\tПервый шаг" in texts
    assert "2)\tВторой шаг" in texts
    assert "-\tПодпункт А" in texts
    assert "-\tПодпункт Б" in texts
    assert "3)\tТретий шаг" in texts
    assert "4)\tЧетвёртый шаг" in texts


def test_code_box_preserves_w_br_line_breaks(tmp_path: Path) -> None:
    """Листинг 1×1 с мягкими переносами <w:br/> не должен склеиваться в одну строку."""
    doc = DocxDocument()
    doc.add_paragraph("Листинг 1 – Пример кода")
    tbl = doc.add_table(rows=1, cols=1)
    p = tbl.cell(0, 0).paragraphs[0]
    for idx, line in enumerate(("def hello():", "    x = 1", "    return x + 1")):
        if idx > 0:
            p._p.append(parse_xml(f'<w:r {nsdecls("w")}><w:br/></w:r>'))
        r = p.add_run(line)
        r.font.name = "Courier New"
        r.font.size = Pt(10)

    docx_path = tmp_path / "code_br.docx"
    doc.save(docx_path)

    res = import_docx_for_gost(docx_path, output_images_dir=tmp_path / "imgs")
    assert "```python\ndef hello():\n    x = 1\n    return x + 1\n```" in res.markdown
    assert res.stats["code_blocks"] == 1


def _add_custom_numbering_with_lvl_text(
    doc: DocxDocument,
    abstract_id: int,
    num_id: int,
    levels: list[tuple[int, str, int, str]],
) -> None:
    """Добавить определение списка ``(ilvl, numFmt, start, lvlText)`` в ``numbering.xml``."""
    np_el = doc.part.numbering_part.element
    lvl_xml = "".join(
        f'<w:lvl w:ilvl="{ilvl}">'
        f'  <w:start w:val="{start}"/>'
        f'  <w:numFmt w:val="{num_fmt}"/>'
        f'  <w:lvlText w:val="{lvl_text}"/>'
        f"</w:lvl>"
        for ilvl, num_fmt, start, lvl_text in levels
    )
    ab_el = parse_xml(
        f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{abstract_id}">'
        f"{lvl_xml}"
        f"</w:abstractNum>"
    )
    num_el = parse_xml(
        f'<w:num {nsdecls("w")} w:numId="{num_id}">'
        f'  <w:abstractNumId w:val="{abstract_id}"/>'
        f"</w:num>"
    )
    first_num = np_el.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(ab_el)
    else:
        np_el.append(ab_el)
    np_el.append(num_el)


def _set_outline_lvl(paragraph, val: int) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    ppr.append(parse_xml(f'<w:outlineLvl {nsdecls("w")} w:val="{val}"/>'))


def test_garbage_outline_lvl_on_body_and_lists_does_not_create_headings(tmp_path: Path) -> None:
    """Мусорный <w:outlineLvl w:val='2'/> на обычных абзацах и списках не должен создавать ###."""
    doc = DocxDocument()
    _add_custom_numbering_with_lvl_text(doc, 940, 940, [(0, "bullet", 1, "•")])
    _add_custom_numbering_with_lvl_text(doc, 941, 941, [(0, "decimal", 1, "%1)")])
    _add_custom_numbering_with_lvl_text(doc, 942, 942, [(0, "bullet", 1, "•")])
    _add_custom_numbering_with_lvl_text(doc, 943, 943, [(0, "decimal", 3, "%1")])

    h1 = doc.add_paragraph()
    h1.add_run("1\tЦель работы").bold = True
    h2 = doc.add_paragraph()
    h2.add_run("2\tДобавление коллайдеров").bold = True

    p_body = doc.add_paragraph(
        "В игровом движке видимая сетка и физическая оболочка не зависят друг от друга. "
        "За столкновения отвечает отдельный компонент.",
        style="List Paragraph",
    )
    _set_outline_lvl(p_body, 2)

    p_intro = doc.add_paragraph("При выборе типа учитывается баланс точности и нагрузки:", style="List Paragraph")
    _set_outline_lvl(p_intro, 2)

    for btxt in ("Mesh Collider повторяет сетку, но дороже;", "примитивные коллайдеры работают быстрее."):
        bp = doc.add_paragraph(btxt, style="List Paragraph")
        _set_outline_lvl(bp, 2)
        _set_paragraph_num_pr(bp, "940", 0)
        bp.paragraph_format.left_indent = Cm(0)

    # Нумерованный список %1) с вложенным буллит-списком другого numId (left_indent=1.25 см)
    n1 = doc.add_paragraph("Цоколь и фасад: добавлен Mesh Collider.", style="List Paragraph")
    _set_outline_lvl(n1, 2)
    _set_paragraph_num_pr(n1, "941", 0)
    n1.paragraph_format.left_indent = Cm(0)

    n2 = doc.add_paragraph("Колонны ротонды: назначен составной коллайдер:", style="List Paragraph")
    _set_outline_lvl(n2, 2)
    _set_paragraph_num_pr(n2, "941", 0)
    n2.paragraph_format.left_indent = Cm(0)

    for subtxt in ("для ствола - Capsule Collider;", "для базы и капители - Box Collider."):
        sp = doc.add_paragraph(subtxt, style="List Paragraph")
        _set_outline_lvl(sp, 2)
        _set_paragraph_num_pr(sp, "942", 0)
        sp.paragraph_format.left_indent = Cm(1.25)

    n3 = doc.add_paragraph("Крыша ротонды: создан выпуклый цилиндрический коллайдер.", style="List Paragraph")
    _set_outline_lvl(n3, 2)
    _set_paragraph_num_pr(n3, "941", 0)
    n3.paragraph_format.left_indent = Cm(0)

    # Полужирный автонумерованный заголовок раздела 3, на котором тоже висит мусорный outlineLvl=2
    h3_real = doc.add_paragraph(style="List Paragraph")
    h3_real.add_run("Краткое описание процесса запекания света").bold = True
    _set_outline_lvl(h3_real, 2)
    _set_paragraph_num_pr(h3_real, "943", 0)

    docx_path = tmp_path / "garbage_outline.docx"
    doc.save(docx_path)

    res = import_docx_for_gost(docx_path, output_images_dir=tmp_path / "imgs")
    assert "### 2.1" not in res.markdown
    assert "## 1 Цель работы" in res.markdown
    assert "## 2 Добавление коллайдеров" in res.markdown
    assert "## 3 Краткое описание процесса запекания света" in res.markdown
    assert "В игровом движке видимая сетка" in res.markdown
    assert "- Mesh Collider повторяет сетку, но дороже;" in res.markdown
    expected_nested = "\n".join(
        [
            "1. Цоколь и фасад: добавлен Mesh Collider.",
            "2. Колонны ротонды: назначен составной коллайдер:",
            "    - для ствола - Capsule Collider;",
            "    - для базы и капители - Box Collider.",
            "3. Крыша ротонды: создан выпуклый цилиндрический коллайдер.",
        ]
    )
    assert expected_nested in res.markdown
    assert res.stats["headings"] == 3


def test_autonumbered_bold_headings_on_list_paragraph_and_trailing_bullet_sentence(tmp_path: Path) -> None:
    """Полужирные автонумерованные заголовки (%1, %1.%2) на List Paragraph -> ## N / ### N.M, а не 5)."""
    doc = DocxDocument()
    _add_custom_numbering_with_lvl_text(
        doc, 950, 950, [(0, "decimal", 3, "%1"), (1, "decimal", 1, "%1.%2")]
    )
    _add_custom_numbering_with_lvl_text(doc, 951, 951, [(0, "decimal", 5, "%1")])
    _add_custom_numbering_with_lvl_text(doc, 952, 952, [(0, "bullet", 1, "•")])
    _add_custom_numbering_with_lvl_text(doc, 953, 953, [(0, "decimal", 1, "%1)")])

    p_h1 = doc.add_paragraph()
    p_h1.add_run("1\tЦель работы").bold = True
    p_h2 = doc.add_paragraph()
    p_h2.add_run("2\tПодготовка сцены").bold = True

    p_h3 = doc.add_paragraph(style="List Paragraph")
    p_h3.add_run("Запекание света").bold = True
    _set_paragraph_num_pr(p_h3, "950", 0)

    p_h4 = doc.add_paragraph(style="List Paragraph")
    p_h4.add_run("Настройка физических свойств").bold = True
    _set_paragraph_num_pr(p_h4, "950", 0)

    p_h41 = doc.add_paragraph(style="List Paragraph")
    p_h41.add_run("Настройка мяча и материала").bold = True
    _set_paragraph_num_pr(p_h41, "950", 1)

    # Буллит-список на ';' закрытый точкой, за которым идёт обычный абзац с остаточным маркером
    for txt in (
        "Dynamic Friction = 0.8;",
        "Static Friction = 0.5;",
        "Bounciness = 0.9.",
        "Созданный физический материал назначен в компонент Sphere Collider мяча.",
    ):
        bp = doc.add_paragraph(txt, style="List Paragraph")
        _set_paragraph_num_pr(bp, "952", 0)

    p_h42 = doc.add_paragraph(style="List Paragraph")
    p_h42.add_run("Настройка ваз").bold = True
    _set_paragraph_num_pr(p_h42, "950", 1)

    # Второй независимый numId с start=5 для разделов 5, 6, 7 — не должен залипать на 5.
    for title in ("Листинг скрипта", "Логика работы скрипта", "Параметры сборки"):
        hp = doc.add_paragraph(style="List Paragraph")
        hp.add_run(title).bold = True
        _set_paragraph_num_pr(hp, "951", 0)
        doc.add_paragraph(f"Пояснительный абзац для раздела «{title}».")
        # Реальный пункт списка с полужирным термином до двоеточия — не должен становиться заголовком
        lp = doc.add_paragraph(style="List Paragraph")
        lp.add_run("Шаг проверки:").bold = True
        lp.add_run(" убедиться, что нумерация списков не ломает заголовки.")
        _set_paragraph_num_pr(lp, "953", 0)

    docx_path = tmp_path / "autonum_list_para_headings.docx"
    doc.save(docx_path)

    res = import_docx_for_gost(docx_path, output_images_dir=tmp_path / "imgs")
    md = res.markdown
    for expected in (
        "## 1 Цель работы",
        "## 2 Подготовка сцены",
        "## 3 Запекание света",
        "## 4 Настройка физических свойств",
        "### 4.1 Настройка мяча и материала",
        "### 4.2 Настройка ваз",
        "## 5 Листинг скрипта",
        "## 6 Логика работы скрипта",
        "## 7 Параметры сборки",
    ):
        assert expected in md

    assert "5. Листинг скрипта" not in md
    assert "5. Логика работы скрипта" not in md
    assert "5. Параметры сборки" not in md
    assert "- Bounciness = 0.9." in md
    assert "- Созданный физический материал назначен" not in md
    assert "Созданный физический материал назначен в компонент Sphere Collider мяча." in md
    assert "1. Шаг проверки: убедиться, что нумерация списков не ломает заголовки." in md


def test_code_box_multipara_consolas_nbsp_roundtrip(tmp_path: Path) -> None:
    """Таблица 1×1 с несколькими <w:p>, Consolas, пустыми строками и NBSP сохраняет строки при round-trip."""
    doc = DocxDocument()
    doc.add_heading("1 Листинг", level=1)
    doc.add_paragraph("Листинг 1 – Скрипт ThrowBall.cs")
    tbl = doc.add_table(rows=1, cols=1)
    cell = tbl.cell(0, 0)

    raw_lines = [
        "using UnityEngine;",
        "",
        "public class ThrowBall : MonoBehaviour",
        "{",
        "\xa0 \xa0 public float throwForce = 10f;",
        "\xa0 \xa0 private void Throw() {}",
        "}",
    ]
    for i, line in enumerate(raw_lines):
        cp = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
        ppr = cp._p.get_or_add_pPr()
        ppr.append(
            parse_xml(
                f'<w:rPr {nsdecls("w")}><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/></w:rPr>'
            )
        )
        if line:
            r = cp.add_run(line)
            r.font.name = "Consolas"
            r.font.size = Pt(10.5)

    # Вторая таблица 1×1 под подписью «Листинг» даже без моноширинного шрифта
    doc.add_paragraph("Листинг 2 – Фрагмент конфигурации")
    tbl2 = doc.add_table(rows=1, cols=1)
    c2 = tbl2.cell(0, 0)
    c2.paragraphs[0].add_run("key = value")
    c2.add_paragraph().add_run("mode = release")

    docx_path = tmp_path / "code_multipara.docx"
    doc.save(docx_path)

    res = import_docx_for_gost(docx_path, output_images_dir=tmp_path / "imgs")
    assert res.stats["code_blocks"] == 2
    assert "\xa0" not in res.markdown
    expected_code = (
        "```csharp\n"
        "using UnityEngine;\n"
        "\n"
        "public class ThrowBall : MonoBehaviour\n"
        "{\n"
        "    public float throwForce = 10f;\n"
        "    private void Throw() {}\n"
        "}\n"
        "```"
    )
    assert expected_code in res.markdown
    assert "```\nkey = value\nmode = release\n```" in res.markdown

    # Полный round-trip: import -> parse_markdown -> build_report -> проверка переносов в итоговом .docx
    parsed = parse_markdown(res.markdown, work_num="6")
    parsed.document.options = ReportOptions(include_title_page=False)
    out_docx = tmp_path / "code_roundtrip_out.docx"
    build_report(parsed.document, out_docx)

    rebuilt = DocxDocument(str(out_docx))
    assert len(rebuilt.tables) == 2
    rebuilt_code_cell = rebuilt.tables[0].cell(0, 0)
    br_count = len(rebuilt_code_cell._tc.findall(f".//{qn('w:br')}"))
    assert br_count == len(raw_lines) - 1
    assert rebuilt_code_cell.text.splitlines() == [
        "using UnityEngine;",
        "",
        "public class ThrowBall : MonoBehaviour",
        "{",
        "    public float throwForce = 10f;",
        "    private void Throw() {}",
        "}",
    ]
    assert rebuilt.tables[1].cell(0, 0).text.splitlines() == ["key = value", "mode = release"]
