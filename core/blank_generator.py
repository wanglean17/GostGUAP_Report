"""Генератор бланков заданий (курсовая / практика) и отзыва от профильной организации (без PySide6)."""

from __future__ import annotations

from pathlib import Path
import re
from typing import Any, Mapping

from docx import Document
from docx.document import Document as DocxDocument
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.text.paragraph import Paragraph

from core.doc_types import (
    DocExtraMeta,
    decline_fem_adj_gen,
    format_department_heading,
    get_doc_type_spec,
    parse_extra_meta,
    resolve_team_students,
    resolve_vkr_reviewer_enabled,
    strip_outer_quotes,
    suggest_student_cases,
    suggest_student_dative,
)
from core.models import TitleData
from core.paths import get_asset_path
from core.title_generator import _fill_wrapped_topic_table, _format_vkr_head_dept_line, _pin_paragraph_to_bottom_margin

PRACTICE_ASSIGNMENT_TEMPLATE = get_asset_path("templates", "practice_assignment.docx")
PRACTICE_REVIEW_TEMPLATE = get_asset_path("templates", "practice_review.docx")
VKR_SUPERVISOR_REVIEW_TEMPLATE = get_asset_path("templates", "vkr", "vkr_supervisor_review.docx")
VKR_REVIEW_TEMPLATE = get_asset_path("templates", "vkr", "vkr_review.docx")

_FONT_NAME = "Times New Roman"


# ---------------------------------------------------------------------------
# Низкоуровневые помощники оформления
# ---------------------------------------------------------------------------


def _set_run_font(
    run,
    *,
    size_pt: float = 12.0,
    bold: bool = False,
    italic: bool = False,
    underline: bool = False,
) -> None:
    run.font.name = _FONT_NAME
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.underline = underline
    run.font.color.rgb = RGBColor(0, 0, 0)
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), _FONT_NAME)
    sz_cs = rpr.find(qn("w:szCs"))
    if sz_cs is None:
        sz_cs = OxmlElement("w:szCs")
        sz_el = rpr.find(qn("w:sz"))
        if sz_el is not None:
            sz_el.addnext(sz_cs)
        else:
            rpr.append(sz_cs)
    sz_cs.set(qn("w:val"), str(int(round(size_pt * 2))))


def _add_styled_paragraph(
    doc: DocxDocument,
    text: str = "",
    *,
    align=WD_ALIGN_PARAGRAPH.LEFT,
    size_pt: float = 12.0,
    bold: bool = False,
    italic: bool = False,
    space_before_pt: float = 0.0,
    space_after_pt: float = 4.0,
    line_spacing: float = 1.15,
    first_line_cm: float = 0.0,
) -> Paragraph:
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(space_before_pt)
    pf.space_after = Pt(space_after_pt)
    pf.line_spacing = line_spacing
    pf.first_line_indent = Cm(first_line_cm)
    if text:
        run = p.add_run(text)
        _set_run_font(run, size_pt=size_pt, bold=bold, italic=italic)
    return p


def _set_paragraph_text(
    paragraph: Paragraph,
    text: str,
    *,
    size_pt: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
) -> None:
    runs = paragraph.runs
    if not runs:
        run = paragraph.add_run(text)
        _set_run_font(
            run,
            size_pt=size_pt if size_pt is not None else 12.0,
            bold=bool(bold),
            italic=bool(italic),
        )
        return
    runs[0].text = text
    if size_pt is not None or bold is not None or italic is not None:
        _set_run_font(
            runs[0],
            size_pt=size_pt if size_pt is not None else (runs[0].font.size.pt if runs[0].font.size else 12.0),
            bold=bool(runs[0].font.bold) if bold is None else bold,
            italic=bool(runs[0].font.italic) if italic is None else italic,
        )
    for extra in runs[1:]:
        paragraph._p.remove(extra._r)


def _set_table_borders(table, *, color: str = "000000", sz: str = "4", val: str = "single") -> None:
    tbl_pr = table._tbl.tblPr
    existing = tbl_pr.find(qn("w:tblBorders"))
    if existing is not None:
        tbl_pr.remove(existing)
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        if val != "none":
            el.set(qn("w:sz"), sz)
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color)
        borders.append(el)
    tbl_pr.append(borders)


def _set_cell_bottom_border(cell, *, color: str = "000000", sz: str = "4") -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    existing = tc_pr.find(qn("w:tcBorders"))
    if existing is not None:
        tc_pr.remove(existing)
    borders = OxmlElement("w:tcBorders")
    for side in ("top", "left", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "none")
        borders.append(el)
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), "0")
    bottom.set(qn("w:color"), color)
    borders.append(bottom)
    tc_pr.append(borders)


def _set_table_fixed_width_cm(table, width_cm: float) -> None:
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(int(round(width_cm / 2.54 * 1440))))
    tbl_w.set(qn("w:type"), "dxa")

    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), "0")
    tbl_ind.set(qn("w:type"), "dxa")

    tbl_layout = tbl_pr.find(qn("w:tblLayout"))
    if tbl_layout is None:
        tbl_layout = OxmlElement("w:tblLayout")
        tbl_pr.append(tbl_layout)
    tbl_layout.set(qn("w:type"), "fixed")


def _set_col_widths_cm(table, widths_cm: list[float]) -> None:
    tbl_grid = table._tbl.find(qn("w:tblGrid"))
    if tbl_grid is not None:
        for ch in list(tbl_grid):
            tbl_grid.remove(ch)
        for w in widths_cm:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(int(round(w / 2.54 * 1440))))
            tbl_grid.append(gc)
    for row in table.rows:
        for ci, w in enumerate(widths_cm):
            if ci < len(row.cells):
                cell = row.cells[ci]
                tc_pr = cell._tc.get_or_add_tcPr()
                tc_w = tc_pr.find(qn("w:tcW"))
                if tc_w is None:
                    tc_w = OxmlElement("w:tcW")
                    tc_pr.append(tc_w)
                tc_w.set(qn("w:w"), str(int(round(w / 2.54 * 1440))))
                tc_w.set(qn("w:type"), "dxa")


def _set_cell_text(
    cell,
    text: str,
    *,
    align=WD_ALIGN_PARAGRAPH.LEFT,
    size_pt: float = 11.0,
    bold: bool = False,
    italic: bool = False,
    valign=WD_ALIGN_VERTICAL.CENTER,
    space_before_pt: float = 1.0,
    space_after_pt: float = 1.0,
) -> None:
    cell.vertical_alignment = valign
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.left_indent = Cm(0)
    p.paragraph_format.right_indent = Cm(0)
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(space_before_pt)
    p.paragraph_format.space_after = Pt(space_after_pt)
    p.paragraph_format.line_spacing = 1.05
    _set_paragraph_text(p, text, size_pt=size_pt, bold=bold, italic=italic)


def _set_row_cant_split(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:cantSplit")) is None:
        tr_pr.append(OxmlElement("w:cantSplit"))


def _build_signature_table(
    doc: DocxDocument,
    entries: list[tuple[str, str, str, str, str]],
    *,
    widths_cm: list[float] | None = None,
) -> object:
    """Создать безрамочную 5-колоночную таблицу подписей (1 или несколько строк-подписантов).

    Каждый элемент ``entries`` — кортеж:
    ``(left_value, right_name, left_caption, middle_caption, right_caption)``.
    """
    col_widths = widths_cm or [6.2, 0.5, 4.0, 0.5, 5.3]
    tbl = doc.add_table(rows=2 * len(entries), cols=5)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl, val="none")
    _set_table_fixed_width_cm(tbl, sum(col_widths))
    _set_col_widths_cm(tbl, col_widths)

    for idx, (left_value, right_name, left_caption, middle_caption, right_caption) in enumerate(entries):
        val_row = tbl.rows[2 * idx]
        cap_row = tbl.rows[2 * idx + 1]
        _set_row_cant_split(val_row)
        _set_row_cant_split(cap_row)

        top_pad = 4.0 if idx > 0 else 2.0
        _set_cell_text(
            val_row.cells[0],
            left_value,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=11.0,
            valign=WD_ALIGN_VERTICAL.BOTTOM,
            space_before_pt=top_pad,
            space_after_pt=1.0,
        )
        _set_cell_text(
            val_row.cells[2],
            "",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=11.0,
            valign=WD_ALIGN_VERTICAL.BOTTOM,
            space_before_pt=top_pad,
            space_after_pt=1.0,
        )
        _set_cell_text(
            val_row.cells[4],
            right_name,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=11.0,
            valign=WD_ALIGN_VERTICAL.BOTTOM,
            space_before_pt=top_pad,
            space_after_pt=1.0,
        )
        for spacer_col in (1, 3):
            _set_cell_text(
                val_row.cells[spacer_col],
                "",
                size_pt=8.0,
                valign=WD_ALIGN_VERTICAL.BOTTOM,
                space_before_pt=0.0,
                space_after_pt=0.0,
            )
            _set_cell_text(
                cap_row.cells[spacer_col],
                "",
                size_pt=8.0,
                valign=WD_ALIGN_VERTICAL.TOP,
                space_before_pt=0.0,
                space_after_pt=0.0,
            )
        for col_idx in (0, 2, 4):
            _set_cell_bottom_border(val_row.cells[col_idx])
        for cell in val_row.cells:
            for p_cell in cell.paragraphs:
                p_cell.paragraph_format.keep_with_next = True

        _set_cell_text(
            cap_row.cells[0],
            left_caption,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=8.5,
            italic=True,
            valign=WD_ALIGN_VERTICAL.TOP,
            space_before_pt=0.5,
            space_after_pt=2.0,
        )
        _set_cell_text(
            cap_row.cells[2],
            middle_caption,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=8.5,
            italic=True,
            valign=WD_ALIGN_VERTICAL.TOP,
            space_before_pt=0.5,
            space_after_pt=2.0,
        )
        _set_cell_text(
            cap_row.cells[4],
            right_caption,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=8.5,
            italic=True,
            valign=WD_ALIGN_VERTICAL.TOP,
            space_before_pt=0.5,
            space_after_pt=2.0,
        )
    return tbl


def _strip_outline_and_headings(doc: DocxDocument) -> None:
    heading_ids: set[str] = set()
    for style in doc.styles:
        name = (style.name or "").strip().lower()
        ppr = style.element.find(qn("w:pPr"))
        has_ol = ppr is not None and ppr.find(qn("w:outlineLvl")) is not None
        if name.startswith("heading") or name.startswith("заголовок") or has_ol:
            if style.style_id:
                heading_ids.add(style.style_id)
    for p_el in doc.element.body.iter(qn("w:p")):
        ppr = p_el.find(qn("w:pPr"))
        if ppr is None:
            continue
        for ol in list(ppr.findall(qn("w:outlineLvl"))):
            ppr.remove(ol)
        ps = ppr.find(qn("w:pStyle"))
        if ps is not None:
            val = (ps.get(qn("w:val")) or "").strip().lower()
            if val in heading_ids or val.startswith("heading") or val.startswith("заголовок"):
                ppr.remove(ps)


def _add_signature_table(
    doc: DocxDocument,
    role_label: str,
    left_value: str,
    right_name: str,
    left_caption: str = "должность, уч. степень, звание",
    middle_caption: str = "подпись, дата",
    right_caption: str = "инициалы, фамилия",
) -> None:
    _add_styled_paragraph(
        doc,
        role_label,
        size_pt=12.0,
        bold=False,
        space_before_pt=8.0,
        space_after_pt=2.0,
    )
    _build_signature_table(
        doc,
        [(left_value, right_name, left_caption, middle_caption, right_caption)],
    )


def _pin_city_year_paragraph(paragraph: Paragraph, year: str) -> None:
    """Отформатировать и прижать строку «Санкт-Петербург <год>» к нижнему полю листа."""
    pf = paragraph.paragraph_format
    pf.left_indent = Cm(0)
    pf.right_indent = Cm(0)
    pf.first_line_indent = Cm(0)
    _set_paragraph_text(paragraph, f"Санкт-Петербург {year}", size_pt=12.0, bold=False, italic=False)
    _pin_paragraph_to_bottom_margin(paragraph)


def _ensure_sentence_end(text: str) -> str:
    clean = text.strip()
    if not clean:
        return ""
    if clean[-1] in ".!?…":
        return clean
    return clean + "."


_LEADING_WORD_RE = re.compile(r"([A-Za-zА-ЯЁа-яё]+)")


def _lowercase_mid_sentence(text: str) -> str:
    """Привести первую букву к строчной для подстановки в середину предложения.

    Аббревиатуры в ВЕРХНЕМ РЕГИСТРЕ из 2+ букв (``SQL``, ``API``, ``ГУАП``,
    ``CI/CD``) сохраняют исходный регистр.
    """
    clean = text.strip()
    if not clean or not clean[0].isupper():
        return clean
    m = _LEADING_WORD_RE.match(clean)
    if m:
        first_token = m.group(1)
        if len(first_token) >= 2 and first_token.isupper():
            return clean
    return clean[0].lower() + clean[1:]


# ---------------------------------------------------------------------------
# 1. Бланк задания на курсовую работу / проект (программная ГОСТ-генерация)
# ---------------------------------------------------------------------------


def build_coursework_assignment_document(
    title: TitleData,
    extra_meta: Mapping[str, Any] | DocExtraMeta | None = None,
) -> DocxDocument:
    """Сформировать чистый ГОСТ-бланк задания на курсовую работу (проект)."""
    extra = parse_extra_meta(extra_meta)
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(3.0)
    sec.right_margin = Cm(1.5)
    sec.gutter = Cm(0.0)

    # Шапка ГУАП (чистые центрированные абзацы без JUSTIFY и склеек)
    _add_styled_paragraph(
        doc,
        "МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=11.0,
        space_after_pt=0.0,
        line_spacing=1.05,
    )
    _add_styled_paragraph(
        doc,
        "федеральное государственное автономное образовательное учреждение высшего образования",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=10.5,
        space_after_pt=0.0,
        line_spacing=1.05,
    )
    _add_styled_paragraph(
        doc,
        "«САНКТ-ПЕТЕРБУРГСКИЙ ГОСУДАРСТВЕННЫЙ УНИВЕРСИТЕТ",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=10.5,
        space_after_pt=0.0,
        line_spacing=1.05,
    )
    _add_styled_paragraph(
        doc,
        "АЭРОКОСМИЧЕСКОГО ПРИБОРОСТРОЕНИЯ»",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=10.5,
        space_after_pt=10.0,
        line_spacing=1.05,
    )

    dept_line = format_department_heading(title.department, extra)
    _add_styled_paragraph(
        doc,
        dept_line,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=12.0,
        space_after_pt=16.0,
    )

    kind_text = "КУРСОВОЙ ПРОЕКТ" if extra.coursework_kind == "project" else "КУРСОВУЮ РАБОТУ"
    _add_styled_paragraph(
        doc,
        f"ЗАДАНИЕ НА {kind_text}",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=14.0,
        bold=True,
        space_after_pt=12.0,
    )

    students = resolve_team_students(title.student_group, title.student_name, extra)
    if len(students) == 1:
        st = students[0]
        who = f"Обучающийся: {st.name or '________________'}, группа № {st.group or '________'}"
    else:
        joined = "; ".join(
            f"{s.name or '________________'} (гр. {s.group or '____'})" for s in students
        )
        who = f"Обучающиеся: {joined}"
    _add_styled_paragraph(doc, who, size_pt=12.0, space_after_pt=6.0)

    if title.course_name.strip():
        _add_styled_paragraph(
            doc,
            f"Дисциплина: {title.course_name.strip()}",
            size_pt=12.0,
            space_after_pt=6.0,
        )

    _add_styled_paragraph(
        doc,
        f"1. Тема работы: {title.work_title.strip() or '________________________________________'}",
        size_pt=12.0,
        space_before_pt=6.0,
        space_after_pt=6.0,
    )

    issued = extra.issued_date.strip() or "«___» ____________ 20__ г."
    due = extra.due_date.strip() or "«___» ____________ 20__ г."
    _add_styled_paragraph(
        doc,
        f"2. Дата выдачи задания: {issued}",
        size_pt=12.0,
        space_after_pt=4.0,
    )
    _add_styled_paragraph(
        doc,
        f"3. Срок сдачи законченной работы: {due}",
        size_pt=12.0,
        space_after_pt=6.0,
    )

    _add_styled_paragraph(
        doc,
        "4. Исходные данные к работе:",
        size_pt=12.0,
        space_before_pt=4.0,
        space_after_pt=2.0,
    )
    init_text = extra.initial_data.strip() or "_________________________________________________________________________"
    for line in init_text.splitlines():
        _add_styled_paragraph(doc, line, size_pt=12.0, first_line_cm=0.75, space_after_pt=2.0)

    _add_styled_paragraph(
        doc,
        "5. Перечень подлежащих разработке разделов (содержание пояснительной записки):",
        size_pt=12.0,
        space_before_pt=6.0,
        space_after_pt=2.0,
    )
    sections_text = extra.task_sections.strip() or (
        "1) Введение;\n"
        "2) Анализ предметной области и постановка задачи;\n"
        "3) Проектирование и программная реализация;\n"
        "4) Экспериментальные исследования и тестирование;\n"
        "5) Заключение и список использованных источников."
    )
    for line in sections_text.splitlines():
        if line.strip():
            _add_styled_paragraph(doc, line.strip(), size_pt=12.0, first_line_cm=0.75, space_after_pt=2.0)

    _add_signature_table(
        doc,
        "Руководитель:",
        title.teacher_position.strip(),
        title.teacher_name.strip(),
    )

    student_role_heading = (
        "Задание приняли к исполнению:" if len(students) > 1 else "Задание принял к исполнению:"
    )
    _add_styled_paragraph(
        doc,
        student_role_heading,
        size_pt=12.0,
        bold=False,
        space_before_pt=8.0,
        space_after_pt=2.0,
    )
    student_entries = [
        (
            st.group or title.student_group.strip(),
            st.name,
            "группа",
            "подпись, дата",
            "инициалы, фамилия",
        )
        for st in students
    ]
    _build_signature_table(doc, student_entries)

    year = title.year.strip() or "20__"
    city_p = _add_styled_paragraph(
        doc,
        f"Санкт-Петербург {year}",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=12.0,
        space_before_pt=0.0,
        space_after_pt=0.0,
    )
    _pin_city_year_paragraph(city_p, year)
    _strip_outline_and_headings(doc)
    return doc


# ---------------------------------------------------------------------------
# 2. Индивидуальное задание на практику (assets/templates/practice_assignment.docx)
# ---------------------------------------------------------------------------


def _remove_paragraph(paragraph: Paragraph) -> None:
    parent = paragraph._element.getparent()
    if parent is not None:
        parent.remove(paragraph._element)


def _insert_calendar_plan_table(doc: DocxDocument, extra: DocExtraMeta) -> None:
    """Вставить таблицу календарного плана с объединённой шапкой «Срок выполнения»."""
    # Ищем якорь «Срок представления отчета» и вставляем прямо перед ним
    anchor: Paragraph | None = None
    for p in doc.paragraphs:
        if "срок представления" in p.text.lower():
            anchor = p
            break

    heading_p = anchor.insert_paragraph_before("") if anchor is not None else doc.add_paragraph()
    heading_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    heading_p.paragraph_format.space_before = Pt(6)
    heading_p.paragraph_format.space_after = Pt(2)
    heading_p.paragraph_format.keep_with_next = True
    hrun = heading_p.add_run("Календарный план прохождения практики")
    _set_run_font(hrun, size_pt=11.5, bold=True)

    rows_data = list(extra.calendar_plan)
    if not rows_data:
        return

    tbl = doc.add_table(rows=2 + len(rows_data), cols=4)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl)
    _set_table_fixed_width_cm(tbl, 16.5)
    _set_col_widths_cm(tbl, [1.5, 9.0, 3.0, 3.0])

    # Объединённая шапка (как в refs/calibration/fin Итоговый отчёт УП.docx)
    tbl.cell(0, 0).merge(tbl.cell(1, 0))
    tbl.cell(0, 1).merge(tbl.cell(1, 1))
    tbl.cell(0, 2).merge(tbl.cell(0, 3))

    _set_cell_text(tbl.cell(0, 0), "Этап", align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=10.5, bold=True)
    _set_cell_text(tbl.cell(0, 1), "Краткое содержание", align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=10.5, bold=True)
    _set_cell_text(tbl.cell(0, 2), "Срок выполнения", align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=10.5, bold=True)
    _set_cell_text(tbl.cell(1, 2), "по плану", align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=10.0, bold=True)
    _set_cell_text(tbl.cell(1, 3), "фактически", align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=10.0, bold=True)

    # Повтор шапки при переносе
    for hdr_row in (tbl.rows[0], tbl.rows[1]):
        tr_pr = hdr_row._tr.get_or_add_trPr()
        if tr_pr.find(qn("w:tblHeader")) is None:
            tr_pr.append(OxmlElement("w:tblHeader"))

    for ri, item in enumerate(rows_data, start=2):
        _set_cell_text(tbl.cell(ri, 0), item.stage or str(ri - 1), align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=10.0)
        _set_cell_text(tbl.cell(ri, 1), item.content, align=WD_ALIGN_PARAGRAPH.LEFT, size_pt=10.0)
        _set_cell_text(tbl.cell(ri, 2), item.planned_date, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=10.0)
        _set_cell_text(tbl.cell(ri, 3), item.actual_date, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=10.0)

    # Переносим таблицу прямо перед якорем «Срок представления отчета»
    if anchor is not None:
        anchor._element.addprevious(tbl._tbl)
        anchor.paragraph_format.space_before = Pt(6)


def _remove_following_signature_elements(anchor_p: Paragraph) -> None:
    """Удалить старые строки подписей (табуляции/подписи или таблицу) сразу после заголовка роли."""
    el = anchor_p._element.getnext()
    while el is not None:
        if el.tag == qn("w:tbl"):
            el.getparent().remove(el)
            return
        if el.tag == qn("w:p"):
            txt = "".join(el.itertext()).strip().lower()
            next_el = el.getnext()
            if (
                not txt
                or "\t" in "".join(el.itertext())
                or "должность" in txt
                or "подпись" in txt
                or "инициалы, фамилия" in txt
            ):
                el.getparent().remove(el)
                # Если удалили строку мелких подписей — блок закончен
                if "инициалы, фамилия" in txt or "подпись" in txt:
                    return
                el = next_el
                continue
        break


def build_practice_assignment_document(
    title: TitleData,
    extra_meta: Mapping[str, Any] | DocExtraMeta | None = None,
    template_path: Path | str = PRACTICE_ASSIGNMENT_TEMPLATE,
) -> DocxDocument:
    """Заполнить бланк индивидуального задания на практику."""
    tpl_path = Path(template_path)
    if not tpl_path.exists():
        raise FileNotFoundError(f"Practice assignment template not found: {tpl_path}")
    extra = parse_extra_meta(extra_meta)
    doc = Document(str(tpl_path))

    # Нормализация полей страницы A4 по ГОСТ
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(3.0)
    sec.right_margin = Cm(1.5)
    sec.gutter = Cm(0.0)

    practice_kind = extra.practice_kind.strip() or "учебная"
    kind_gen = decline_fem_adj_gen(practice_kind)
    type_str = extra.practice_type.strip()
    type_gen = decline_fem_adj_gen(type_str) if type_str else ""
    kind_full = f"{kind_gen} ({type_gen})" if type_gen else kind_gen

    direction = " ".join(p for p in (extra.direction_code.strip(), extra.direction_name.strip()) if p)
    fio_gen = extra.student_name_gen.strip() or suggest_student_cases(title.student_name.strip())[0] or title.student_name.strip()
    group = title.student_group.strip()
    topic = title.work_title.strip()
    initial_data = extra.initial_data.strip()
    issued = extra.issued_date.strip()
    due = extra.due_date.strip()
    year = title.year.strip() or "20__"

    city_para: Paragraph | None = None

    # Заменяем строки по смысловым якорям (устойчиво к индексам)
    for p in list(doc.paragraphs):
        low = p.text.lower()
        if "индивидуальное задание" in low and p.alignment == WD_ALIGN_PARAGRAPH.CENTER:
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.right_indent = Cm(0)
            p.paragraph_format.first_line_indent = Cm(0)
        elif "на прохождение" in low and "практики обучающегося" in low:
            dir_tail = f" {direction}" if direction else " ________________________"
            _set_paragraph_text(
                p,
                f"на прохождение {kind_full} практики обучающегося направления подготовки/специальности{dir_tail}",
                size_pt=12.0,
            )
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.right_indent = Cm(0)
            p.paragraph_format.first_line_indent = Cm(0)
        elif "фамилия, имя, отчество обучающегося:" in low:
            _set_paragraph_text(
                p,
                f"Фамилия, имя, отчество обучающегося: {fio_gen or '______________________________'}",
                size_pt=12.0,
            )
        elif low.strip().startswith("группа:"):
            _set_paragraph_text(p, f"Группа: {group or '________'}", size_pt=12.0)
        elif "тема индивидуального задания:" in low:
            _set_paragraph_text(
                p,
                f"Тема индивидуального задания: {topic or '________________________________________________'}",
                size_pt=12.0,
            )
        elif "исходные данные:" in low:
            _set_paragraph_text(
                p,
                f"Исходные данные: {initial_data or '____________________________________________________________'}",
                size_pt=12.0,
            )
        elif "срок представления отчета" in low:
            if due:
                _set_paragraph_text(p, f"Срок представления отчета на кафедру: {due}", size_pt=12.0)
        elif "санкт-петербург" in low or "санкт–петербург" in low:
            city_para = p

    # Удаляем пустые строки-линии сразу после заполненных полей (ФИО, тема, исходные данные)
    for anchor_key, is_filled in (
        ("фамилия, имя, отчество обучающегося:", bool(fio_gen)),
        ("тема индивидуального задания:", bool(topic)),
        ("исходные данные:", bool(initial_data)),
    ):
        if not is_filled:
            continue
        paras = list(doc.paragraphs)
        for i, p in enumerate(paras):
            if anchor_key in p.text.lower():
                to_rm: list[Paragraph] = []
                for j in range(i + 1, min(i + 4, len(paras))):
                    if paras[j].text.replace("\t", "").replace("_", "").strip() == "":
                        to_rm.append(paras[j])
                    else:
                        break
                for rp in to_rm:
                    _remove_paragraph(rp)
                break

    # Удаляем пункт про отзыв организации из состава документации, если практика внутренняя
    if not extra.has_external_org:
        for p in list(doc.paragraphs):
            if "отзыв руководителя от профильной организации" in p.text.lower():
                _remove_paragraph(p)

    # Убираем лишние пустые абзацы-отбивки (в т.ч. между блоками подписей) и уплотняем межстрочный интервал,
    # чтобы бланк с календарным планом и СОГЛАСОВАНО компактно помещался на 1 лист
    for p in list(doc.paragraphs):
        if p is city_para:
            continue
        if not p.text.replace("\t", "").strip():
            _remove_paragraph(p)
            continue
        p.paragraph_format.line_spacing = 1.1
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2)

    # Перестраиваем 3 блока подписей на аккуратные безрамочные таблицы с нижними линиями
    # 1) Руководитель практики от вуза
    for p in list(doc.paragraphs):
        if p.text.strip().lower() == "руководитель практики":
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.keep_with_next = True
            _remove_following_signature_elements(p)
            tbl = _build_signature_table(
                doc,
                [
                    (
                        title.teacher_position.strip(),
                        title.teacher_name.strip(),
                        "должность, уч. степень, звание",
                        "подпись, дата",
                        "инициалы, фамилия",
                    )
                ],
            )
            p._element.addnext(tbl._tbl)
            break

    # 2) Блок СОГЛАСОВАНО (внешняя профильная организация)
    agreed_p = next(
        (p for p in doc.paragraphs if p.text.strip().upper() == "СОГЛАСОВАНО"),
        None,
    )
    if agreed_p is not None:
        role_p = None
        nxt = agreed_p._element.getnext()
        if nxt is not None and nxt.tag == qn("w:p"):
            role_p = next((p for p in doc.paragraphs if p._element is nxt), None)
        if extra.has_external_org:
            agreed_p.paragraph_format.space_before = Pt(6)
            agreed_p.paragraph_format.space_after = Pt(0)
            agreed_p.paragraph_format.keep_with_next = True
            anchor_sig = role_p if role_p is not None else agreed_p
            anchor_sig.paragraph_format.space_before = Pt(0)
            anchor_sig.paragraph_format.space_after = Pt(1)
            anchor_sig.paragraph_format.keep_with_next = True
            _remove_following_signature_elements(anchor_sig)
            tbl = _build_signature_table(
                doc,
                [
                    (
                        extra.org_supervisor_position.strip(),
                        extra.org_supervisor_name.strip(),
                        "должность",
                        "подпись, дата",
                        "инициалы, фамилия",
                    )
                ],
            )
            anchor_sig._element.addnext(tbl._tbl)
        else:
            if role_p is not None:
                _remove_following_signature_elements(role_p)
                _remove_paragraph(role_p)
            else:
                _remove_following_signature_elements(agreed_p)
            _remove_paragraph(agreed_p)

    # 3) Задание принял к исполнению / обучающийся (дата = issued_date или пусто, НЕ due_date!)
    for p in list(doc.paragraphs):
        if "задание принял к исполнению" in p.text.strip().lower():
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.keep_with_next = True
        elif p.text.strip().lower() == "обучающийся":
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.keep_with_next = True
            _remove_following_signature_elements(p)
            tbl = _build_signature_table(
                doc,
                [
                    (
                        issued,
                        title.student_name.strip(),
                        "дата",
                        "подпись",
                        "инициалы, фамилия",
                    )
                ],
                widths_cm=[4.2, 0.6, 5.0, 0.6, 6.1],
            )
            p._element.addnext(tbl._tbl)
            break

    # Опциональная таблица календарного плана
    if extra.use_calendar_plan and extra.calendar_plan:
        _insert_calendar_plan_table(doc, extra)

    # Прижимаем Санкт-Петербург <год> к низу страницы задания
    if city_para is None:
        city_para = _add_styled_paragraph(
            doc,
            f"Санкт-Петербург {year}",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=12.0,
            space_before_pt=0.0,
            space_after_pt=0.0,
        )
    _pin_city_year_paragraph(city_para, year)

    _strip_outline_and_headings(doc)
    return doc


# ---------------------------------------------------------------------------
# 3. Отзыв руководителя от профильной организации (assets/templates/practice_review.docx)
# ---------------------------------------------------------------------------


def build_practice_review_document(
    title: TitleData,
    extra_meta: Mapping[str, Any] | DocExtraMeta | None = None,
    template_path: Path | str = PRACTICE_REVIEW_TEMPLATE,
) -> DocxDocument:
    """Заполнить отдельный бланк отзыва руководителя от профильной организации."""
    tpl_path = Path(template_path)
    if not tpl_path.exists():
        raise FileNotFoundError(f"Practice review template not found: {tpl_path}")
    extra = parse_extra_meta(extra_meta)
    doc = Document(str(tpl_path))

    # Нормализация полей A4
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(3.0)
    sec.right_margin = Cm(1.5)
    sec.gutter = Cm(0.0)

    # Очищаем тело шаблона и формируем чистый, аккуратный бланк без «висящих» подчёркиваний и табов
    body = doc.element.body
    for ch in list(body):
        if ch.tag != qn("w:sectPr"):
            body.remove(ch)

    student_raw = title.student_name.strip()
    student_short = student_raw or "_______________________________"
    student_gen = suggest_student_cases(student_raw)[0] if student_raw else ""
    student_gen_disp = student_gen or "_____________________________________"

    practice_kind = extra.practice_kind.strip() or "учебную"
    kind_acc = (
        practice_kind[:-2] + "ую"
        if practice_kind.lower().endswith("ая")
        else practice_kind
    )
    org_name = extra.org_name.strip() or "_________________________________"
    date_start = extra.practice_start_date.strip() or "____________"
    date_end = extra.practice_end_date.strip() or "______________"

    characteristic = extra.review_characteristic.strip()
    work_quality = (extra.external_org_work_quality or extra.review_performance).strip()
    personal_qualities = (extra.external_org_personal_qualities or extra.review_qualities).strip()
    remarks = extra.review_remarks.strip()
    grade = extra.review_grade.strip()

    # Заголовок бланка
    _add_styled_paragraph(
        doc,
        "Отзыв руководителя от профильной организации о практике обучающегося",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=12.0,
        bold=True,
        space_before_pt=0.0,
        space_after_pt=2.0,
        line_spacing=1.15,
    )
    _add_styled_paragraph(
        doc,
        "(оформляется на бланке организации)",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=10.0,
        italic=True,
        space_before_pt=0.0,
        space_after_pt=14.0,
        line_spacing=1.05,
    )

    # 1. Вводный абзац: студент, вид практики, организация, сроки
    _add_styled_paragraph(
        doc,
        f"Обучающийся {student_short} проходил {kind_acc} практику в организации {org_name} "
        f"с {date_start} по {date_end}.",
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        size_pt=12.0,
        space_after_pt=10.0,
        line_spacing=1.3,
        first_line_cm=1.25,
    )

    # 2. Характеристика прохождения практики
    if characteristic:
        _add_styled_paragraph(
            doc,
            f"В течение прохождения практики обучающийся {student_short} "
            f"{_ensure_sentence_end(_lowercase_mid_sentence(characteristic))}",
            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            size_pt=12.0,
            space_after_pt=10.0,
            line_spacing=1.3,
            first_line_cm=1.25,
        )
    else:
        _add_styled_paragraph(
            doc,
            f"В течение прохождения практики обучающийся {student_short}:",
            align=WD_ALIGN_PARAGRAPH.LEFT,
            size_pt=12.0,
            space_after_pt=2.0,
            line_spacing=1.2,
            first_line_cm=1.25,
        )
        _add_styled_paragraph(
            doc,
            "_____________________________________________________________________________.",
            align=WD_ALIGN_PARAGRAPH.LEFT,
            size_pt=12.0,
            space_after_pt=1.0,
            line_spacing=1.15,
        )
        _add_styled_paragraph(
            doc,
            "(внимательно относился к выполняемой работе, помогал сотрудникам с расчетами различных показателей и т.д.)",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=9.0,
            italic=True,
            space_after_pt=10.0,
            line_spacing=1.05,
        )

    # 3. Поручаемую работу выполнял
    if work_quality:
        _add_styled_paragraph(
            doc,
            f"Поручаемую работу обучающийся {student_short} выполнял "
            f"{_ensure_sentence_end(_lowercase_mid_sentence(work_quality))}",
            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            size_pt=12.0,
            space_after_pt=10.0,
            line_spacing=1.3,
            first_line_cm=1.25,
        )
    else:
        _add_styled_paragraph(
            doc,
            f"Поручаемую работу обучающийся {student_short} выполнял ____________________________________.",
            align=WD_ALIGN_PARAGRAPH.LEFT,
            size_pt=12.0,
            space_after_pt=1.0,
            line_spacing=1.2,
            first_line_cm=1.25,
        )
        _add_styled_paragraph(
            doc,
            "(добросовестно, аккуратно и в установленные сроки)",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=9.0,
            italic=True,
            space_after_pt=10.0,
            line_spacing=1.05,
        )

    # 4. Показал себя
    if personal_qualities:
        _add_styled_paragraph(
            doc,
            f"Показал себя {_ensure_sentence_end(_lowercase_mid_sentence(personal_qualities))}",
            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            size_pt=12.0,
            space_after_pt=10.0,
            line_spacing=1.3,
            first_line_cm=1.25,
        )
    else:
        _add_styled_paragraph(
            doc,
            "Показал себя _______________________________________________________________.",
            align=WD_ALIGN_PARAGRAPH.LEFT,
            size_pt=12.0,
            space_after_pt=1.0,
            line_spacing=1.2,
            first_line_cm=1.25,
        )
        _add_styled_paragraph(
            doc,
            "(дисциплинированным, ответственным и исполнительным работником)",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=9.0,
            italic=True,
            space_after_pt=10.0,
            line_spacing=1.05,
        )

    # 5. Замечания
    if remarks:
        _add_styled_paragraph(
            doc,
            f"Замечания о прохождении практики: {_ensure_sentence_end(_lowercase_mid_sentence(remarks))}",
            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            size_pt=12.0,
            space_after_pt=10.0,
            line_spacing=1.3,
            first_line_cm=1.25,
        )
    else:
        _add_styled_paragraph(
            doc,
            "Замечания о прохождении практики: _____________________________________________.",
            align=WD_ALIGN_PARAGRAPH.LEFT,
            size_pt=12.0,
            space_after_pt=10.0,
            line_spacing=1.2,
            first_line_cm=1.25,
        )

    # 6. Итоговая оценка (с корректным родительным падежом ФИО обучающегося)
    if grade:
        _add_styled_paragraph(
            doc,
            f"В целом работу обучающегося {student_gen_disp} можно оценить на {grade}.",
            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            size_pt=12.0,
            space_after_pt=18.0,
            line_spacing=1.3,
            first_line_cm=1.25,
        )
    else:
        _add_styled_paragraph(
            doc,
            f"В целом работу обучающегося {student_gen_disp} можно оценить на _______________________.",
            align=WD_ALIGN_PARAGRAPH.LEFT,
            size_pt=12.0,
            space_after_pt=1.0,
            line_spacing=1.2,
            first_line_cm=1.25,
        )
        _add_styled_paragraph(
            doc,
            "(отлично, хорошо, удовлетворительно, неудовлетворительно)",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=9.0,
            italic=True,
            space_after_pt=18.0,
            line_spacing=1.05,
        )

    # 7. Ровная таблица подписи руководителя от профильной организации + М.П.
    _add_styled_paragraph(
        doc,
        "Подпись руководителя практики от профильной организации:",
        align=WD_ALIGN_PARAGRAPH.LEFT,
        size_pt=12.0,
        space_before_pt=8.0,
        space_after_pt=4.0,
    )
    _build_signature_table(
        doc,
        [
            (
                extra.org_supervisor_position.strip(),
                extra.org_supervisor_name.strip(),
                "должность",
                "подпись, дата",
                "инициалы, фамилия",
            )
        ],
    )
    mp_p = _add_styled_paragraph(
        doc,
        "М.П.",
        align=WD_ALIGN_PARAGRAPH.LEFT,
        size_pt=12.0,
        space_before_pt=16.0,
        space_after_pt=0.0,
    )
    mp_p.paragraph_format.left_indent = Cm(2.0)

    _strip_outline_and_headings(doc)
    return doc


# ---------------------------------------------------------------------------
# 3B. Бланки ВКР: задание, отзыв руководителя (otz_2) и рецензия (rec)
# ---------------------------------------------------------------------------


def _replace_following_lined_table_with_text(
    doc: DocxDocument,
    heading_prefix: str,
    text: str,
    *,
    size_pt: float = 11.5,
    first_line_cm: float = 1.25,
    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    lowercase_if_inline: bool = False,
) -> bool:
    """Найти абзац-заголовок по префиксу; если ``text`` непуст — заменить следующую пустую таблицу линий текстом.

    Исключает висящие пустые строки ``__________`` под уже заполненным текстом.
    """
    clean = (text or "").strip()
    if not clean:
        return False
    prefix_low = heading_prefix.strip().lower()
    body = doc.element.body
    children = list(body)
    for idx, ch in enumerate(children):
        if ch.tag != qn("w:p"):
            continue
        p_text = "".join(ch.itertext()).strip().lower()
        if not p_text.startswith(prefix_low):
            continue
        # Нашли заголовок: ищем непосредственно следующую таблицу (пустую разлиновку)
        tbl_el = None
        for nxt in children[idx + 1 : idx + 3]:
            if nxt.tag == qn("w:tbl"):
                tbl_el = nxt
                break
            if nxt.tag == qn("w:p") and "".join(nxt.itertext()).strip():
                break
        if tbl_el is None:
            return False

        raw_lines = [ln.strip() for ln in clean.splitlines() if ln.strip()]
        if lowercase_if_inline and raw_lines:
            raw_lines[0] = _lowercase_mid_sentence(raw_lines[0])
        insert_after = ch
        for li, ln in enumerate(raw_lines):
            new_p_el = OxmlElement("w:p")
            insert_after.addnext(new_p_el)
            insert_after = new_p_el
            p_obj = Paragraph(new_p_el, doc)
            p_obj.alignment = align
            pf = p_obj.paragraph_format
            pf.left_indent = Cm(0)
            pf.right_indent = Cm(0)
            pf.first_line_indent = Cm(first_line_cm)
            pf.space_before = Pt(0.0)
            pf.space_after = Pt(1.5 if size_pt <= 10.5 else (3.0 if li == len(raw_lines) - 1 else 1.5))
            pf.line_spacing = 1.05 if size_pt <= 10.5 else 1.15
            run = p_obj.add_run(ln)
            _set_run_font(run, size_pt=size_pt)

        body.remove(tbl_el)
        return True
    return False


def _fill_vkr_review_header_tables(
    doc: DocxDocument,
    doc_type: str,
    title: TitleData,
    extra: DocExtraMeta,
) -> None:
    """Заполнить шапку (тема, студент, направление/специальность) в отзыве и рецензии."""
    spec = get_doc_type_spec(doc_type)

    # T0: на тему
    if len(doc.tables) > 0:
        _fill_wrapped_topic_table(doc.tables[0], title.work_title, max_first_len=60)

    # T1: выполненную студентом группы №
    if len(doc.tables) > 1:
        t1 = doc.tables[1]
        _set_cell_text(
            t1.rows[0].cells[1],
            title.student_group.strip(),
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=11.0,
            valign=WD_ALIGN_VERTICAL.BOTTOM,
            space_before_pt=6.0,
            space_after_pt=1.0,
        )
        _set_cell_text(
            t1.rows[0].cells[3],
            title.student_name.strip(),
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=11.0,
            valign=WD_ALIGN_VERTICAL.BOTTOM,
            space_before_pt=6.0,
            space_after_pt=1.0,
        )

    # T2: по направлению подготовки / по специальности
    if len(doc.tables) > 2:
        t2 = doc.tables[2]
        _set_cell_text(
            t2.rows[0].cells[0],
            spec.vkr_direction_label,
            align=WD_ALIGN_PARAGRAPH.LEFT,
            size_pt=11.5,
            valign=WD_ALIGN_VERTICAL.BOTTOM,
            space_before_pt=6.0,
            space_after_pt=1.0,
        )
        _set_cell_text(
            t2.rows[0].cells[1],
            extra.direction_code.strip(),
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=11.0,
            valign=WD_ALIGN_VERTICAL.BOTTOM,
            space_before_pt=6.0,
            space_after_pt=1.0,
        )
        _set_cell_text(
            t2.rows[0].cells[3],
            extra.direction_name.strip(),
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=11.0,
            valign=WD_ALIGN_VERTICAL.BOTTOM,
            space_before_pt=6.0,
            space_after_pt=1.0,
        )
        cap_name = (
            "(наименование специальности)"
            if spec.vkr_degree_level == "specialist"
            else "(наименование направления)"
        )
        _set_cell_text(
            t2.rows[1].cells[3],
            cap_name,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=8.5,
            italic=True,
            valign=WD_ALIGN_VERTICAL.TOP,
            space_before_pt=1.0,
            space_after_pt=0.0,
        )


def _fill_vkr_signer_table(table, position: str, name: str) -> None:
    _set_cell_text(
        table.rows[0].cells[0],
        position.strip(),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=11.0,
        valign=WD_ALIGN_VERTICAL.BOTTOM,
        space_before_pt=8.0,
        space_after_pt=1.0,
    )
    _set_cell_text(
        table.rows[0].cells[4],
        name.strip(),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=11.0,
        valign=WD_ALIGN_VERTICAL.BOTTOM,
        space_before_pt=8.0,
        space_after_pt=1.0,
    )


def _fill_vkr_consultants_table(table, extra: DocExtraMeta) -> None:
    n_slots = len(table.rows) // 2
    for idx in range(n_slots):
        cons = extra.vkr_consultants[idx] if idx < len(extra.vkr_consultants) else None
        if cons is None:
            continue
        pos = cons.position.strip()
        role = cons.role_or_section.strip()
        if pos and role:
            left_txt = f"{pos} ({role})"
        else:
            left_txt = pos or role
        vr = table.rows[2 * idx]
        sb = 6.0 if idx > 0 else 8.0
        _set_cell_text(
            vr.cells[0],
            left_txt,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=11.0,
            valign=WD_ALIGN_VERTICAL.BOTTOM,
            space_before_pt=sb,
            space_after_pt=1.0,
        )
        _set_cell_text(
            vr.cells[4],
            cons.name.strip(),
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=11.0,
            valign=WD_ALIGN_VERTICAL.BOTTOM,
            space_before_pt=sb,
            space_after_pt=1.0,
        )


def build_vkr_assignment_document(
    doc_type: str,
    title: TitleData,
    extra_meta: Mapping[str, Any] | DocExtraMeta | None = None,
) -> DocxDocument:
    """Сформировать бланк задания на ВКР (bak / mag / spec_dr / spec_dp)."""
    spec = get_doc_type_spec(doc_type)
    extra = parse_extra_meta(extra_meta)
    tpl_path = get_asset_path(*spec.vkr_assignment_template_rel_path.split("/"))
    if not tpl_path.exists():
        raise FileNotFoundError(f"VKR assignment template not found: {tpl_path}")

    doc = Document(str(tpl_path))

    # Заведующий кафедрой
    for p in doc.paragraphs:
        if "заведующий кафедрой" in p.text.lower():
            _set_paragraph_text(p, _format_vkr_head_dept_line(title.department, extra), size_pt=12.0)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(2)
            break

    # T0: подпись зав. кафедрой
    if len(doc.tables) > 0:
        _fill_vkr_signer_table(doc.tables[0], extra.head_of_dept_position, extra.head_of_dept_name)

    # T1: студенту группы № + ФИО в дательном падеже
    fio_dat = (
        extra.student_fio_dative.strip()
        or (suggest_student_dative(title.student_name.strip()) if title.student_name.strip() else "")
    )
    if len(doc.tables) > 1:
        t1 = doc.tables[1]
        _set_cell_text(
            t1.rows[0].cells[1],
            title.student_group.strip(),
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=11.0,
            valign=WD_ALIGN_VERTICAL.BOTTOM,
            space_before_pt=4.0,
            space_after_pt=1.0,
        )
        _set_cell_text(
            t1.rows[0].cells[3],
            fio_dat,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=11.0,
            valign=WD_ALIGN_VERTICAL.BOTTOM,
            space_before_pt=4.0,
            space_after_pt=1.0,
        )

    # T2: на тему (без двойных кавычек)
    if len(doc.tables) > 2:
        _fill_wrapped_topic_table(doc.tables[2], title.work_title, max_first_len=60)

    # T3: приказ ГУАП
    if len(doc.tables) > 3:
        t3 = doc.tables[3]
        _set_cell_text(
            t3.rows[0].cells[1],
            strip_outer_quotes(extra.order_date),
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=11.0,
            valign=WD_ALIGN_VERTICAL.BOTTOM,
            space_before_pt=6.0,
            space_after_pt=1.0,
        )
        _set_cell_text(
            t3.rows[0].cells[3],
            extra.order_number.strip(),
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size_pt=11.0,
            valign=WD_ALIGN_VERTICAL.BOTTOM,
            space_before_pt=6.0,
            space_after_pt=1.0,
        )

    # Подписи в конце — найдём по порядку с конца (студент, [консультанты], руководитель)
    # Сохраняем ссылки на таблицы ДО замены пустых разлиновок текстом!
    all_tables = list(doc.tables)
    student_tbl = all_tables[-1]
    if spec.has_consultants:
        cons_tbl = all_tables[-2]
        sup_tbl = all_tables[-3]
    else:
        cons_tbl = None
        sup_tbl = all_tables[-2]

    _fill_vkr_signer_table(sup_tbl, title.teacher_position, title.teacher_name)
    if cons_tbl is not None:
        _fill_vkr_consultants_table(cons_tbl, extra)

    _set_cell_text(
        student_tbl.rows[0].cells[1],
        title.student_group.strip(),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=11.0,
        valign=WD_ALIGN_VERTICAL.BOTTOM,
        space_before_pt=6.0,
        space_after_pt=1.0,
    )
    _set_cell_text(
        student_tbl.rows[0].cells[5],
        title.student_name.strip(),
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=11.0,
        valign=WD_ALIGN_VERTICAL.BOTTOM,
        space_before_pt=6.0,
        space_after_pt=1.0,
    )

    # Срок сдачи
    due_val = extra.due_date.strip()
    for p in doc.paragraphs:
        if p.text.strip().lower().startswith("срок сдачи"):
            if due_val:
                base_lbl = p.text.split("_")[0].strip()
                _set_paragraph_text(p, f"{base_lbl} {due_val}", size_pt=12.0)
            break

    # Заполнение разделов задания (удаляем пустые линии под заполненным текстом!)
    if spec.id in ("vkr_bachelor", "vkr_master"):
        if spec.id == "vkr_bachelor":
            pairs = [
                ("Цель работы:", extra.vkr_goal),
                ("Задачи, подлежащие решению:", extra.vkr_tasks),
                ("Содержание работы", extra.vkr_contents),
            ]
        else:
            pairs = [
                ("Цель исследования:", extra.vkr_goal),
                ("Задачи исследования:", extra.vkr_tasks),
                ("Содержание диссертации", extra.vkr_contents),
            ]
        for heading, val in pairs:
            _replace_following_lined_table_with_text(doc, heading, val, size_pt=11.5)
    elif spec.id == "vkr_spec_work":
        pairs = [
            ("1 Основные исходные данные", extra.vkr_spec_initial_data),
            ("2 Перечень и примерное содержание", extra.vkr_spec_sections),
            ("3 Задание на научно-библиографический поиск", extra.vkr_spec_bib_search),
            ("4 Задачи по разделу экономики", extra.vkr_spec_economics),
            ("5 Задачи по разделу охраны труда", extra.vkr_spec_safety),
            ("6 Перечень обязательных чертежей", extra.vkr_spec_drawings),
        ]
        for heading, val in pairs:
            _replace_following_lined_table_with_text(doc, heading, val, size_pt=10.5)
    elif spec.id == "vkr_spec_project":
        pairs = [
            ("1 Основные исходные данные", extra.vkr_spec_initial_data),
            ("2 Перечень и примерное содержание", extra.vkr_spec_sections),
            ("3 Задание на научно-библиографический поиск", extra.vkr_spec_bib_search),
            ("4 Задачи конструирования и технологии", extra.vkr_spec_design_tech),
            ("5 Задачи по разделу экономики", extra.vkr_spec_economics),
            ("6 Задачи по разделу охраны труда", extra.vkr_spec_safety),
            ("7 Перечень обязательных чертежей", extra.vkr_spec_drawings),
        ]
        for heading, val in pairs:
            _replace_following_lined_table_with_text(doc, heading, val, size_pt=10.5)

    _strip_outline_and_headings(doc)
    return doc


def _format_antiplagiat_sentence(extra: DocExtraMeta) -> str:
    sys_name = extra.antiplagiat_system.strip() or "_____________________________"
    date_val = extra.antiplagiat_date.strip()
    pct_raw = extra.antiplagiat_percent.strip().rstrip("%").strip()

    date_part = date_val if date_val else "«___» __________ 20___ г."
    pct_part = f"{pct_raw}%" if pct_raw else "___%"
    return (
        f"Проверка текста выпускной квалификационной работы с использованием системы {sys_name}, "
        f"проводившаяся {date_part}, показывает оригинальность содержания на уровне {pct_part}."
    )


def build_vkr_supervisor_review_document(
    doc_type: str,
    title: TitleData,
    extra_meta: Mapping[str, Any] | DocExtraMeta | None = None,
) -> DocxDocument:
    """Сформировать «Отзыв руководителя на ВКР» по очищенному шаблону ``vkr_supervisor_review.docx``."""
    extra = parse_extra_meta(extra_meta)
    if not VKR_SUPERVISOR_REVIEW_TEMPLATE.exists():
        raise FileNotFoundError(f"VKR supervisor review template not found: {VKR_SUPERVISOR_REVIEW_TEMPLATE}")

    doc = Document(str(VKR_SUPERVISOR_REVIEW_TEMPLATE))
    _fill_vkr_review_header_tables(doc, doc_type, title, extra)

    # Сохраняем ссылку на таблицу подписи руководителя ДО удаления пустых таблиц
    signer_tbl = doc.tables[-1]
    _fill_vkr_signer_table(signer_tbl, title.teacher_position, title.teacher_name)

    sections = [
        ("Актуальность и новизна темы работы:", extra.vkr_sup_actuality),
        ("Цель и задачи работы:", extra.vkr_sup_goal_tasks),
        ("Общая оценка выполнения поставленной перед студентом задачи", extra.vkr_sup_overall_eval),
        ("Степень самостоятельности и способности к исследовательской работе", extra.vkr_sup_independence),
        ("Степень грамотности изложения и оформления материала:", extra.vkr_sup_literacy),
        ("Оценка деятельности студента в период подготовки", extra.vkr_sup_activity),
        ("Общий вывод:", extra.vkr_sup_conclusion),
    ]
    for heading, val in sections:
        _replace_following_lined_table_with_text(doc, heading, val, size_pt=11.5)

    anti_text = _format_antiplagiat_sentence(extra)
    for p in doc.paragraphs:
        if p.text.strip().lower().startswith("проверка текста выпускной квалификационной работы"):
            _set_paragraph_text(p, anti_text, size_pt=11.5)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            break

    _strip_outline_and_headings(doc)
    return doc


def build_vkr_review_document(
    doc_type: str,
    title: TitleData,
    extra_meta: Mapping[str, Any] | DocExtraMeta | None = None,
) -> DocxDocument:
    """Сформировать «Рецензия на ВКР» по очищенному шаблону ``vkr_review.docx``."""
    extra = parse_extra_meta(extra_meta)
    if not VKR_REVIEW_TEMPLATE.exists():
        raise FileNotFoundError(f"VKR review template not found: {VKR_REVIEW_TEMPLATE}")

    doc = Document(str(VKR_REVIEW_TEMPLATE))
    _fill_vkr_review_header_tables(doc, doc_type, title, extra)

    signer_tbl = doc.tables[-1]
    _fill_vkr_signer_table(signer_tbl, extra.reviewer_position, extra.reviewer_name)

    sections = [
        ("Актуальность темы исследования:", extra.vkr_rec_actuality),
        ("Краткая характеристика структуры работы", extra.vkr_rec_structure),
        ("Достоинства работы", extra.vkr_rec_strengths),
        ("Недостатки работы", extra.vkr_rec_weaknesses),
        ("Общий вывод о выпускной квалификационной работе", extra.vkr_rec_conclusion),
        ("Мнение рецензента об оценке работы:", extra.vkr_rec_grade),
    ]
    for heading, val in sections:
        _replace_following_lined_table_with_text(doc, heading, val, size_pt=11.5)

    _strip_outline_and_headings(doc)
    return doc


# ---------------------------------------------------------------------------
# 4. Диспетчер и экспорт сопутствующих .docx-бланков
# ---------------------------------------------------------------------------


def build_assignment_document(
    doc_type: str,
    title: TitleData,
    extra_meta: Mapping[str, Any] | DocExtraMeta | None = None,
) -> DocxDocument | None:
    """Построить бланк задания для поддерживаемого типа работы (или None)."""
    spec = get_doc_type_spec(doc_type)
    if not spec.has_assignment_blank:
        return None
    if spec.is_vkr:
        return build_vkr_assignment_document(spec.id, title, extra_meta)
    if spec.id == "coursework":
        return build_coursework_assignment_document(title, extra_meta)
    if spec.id == "internship":
        return build_practice_assignment_document(title, extra_meta)
    return None


def export_companion_blanks(
    doc_type: str,
    title: TitleData,
    extra_meta: Mapping[str, Any] | DocExtraMeta | None,
    report_output_path: str | Path,
) -> list[Path]:
    """Сохранить отдельные сопутствующие бланки рядом с отчётом (``separate`` / отзыв / рецензия).

    Возвращает список созданных путей.
    """
    spec = get_doc_type_spec(doc_type)
    extra = parse_extra_meta(extra_meta)
    report_path = Path(report_output_path)
    out_dir = report_path.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = report_path.stem
    created: list[Path] = []

    if spec.has_assignment_blank and extra.include_assignment_blank and extra.assignment_blank_mode == "separate":
        blank_doc = build_assignment_document(spec.id, title, extra)
        if blank_doc is not None:
            blank_path = out_dir / f"{stem}_Задание.docx"
            blank_doc.save(str(blank_path))
            created.append(blank_path)

    if spec.has_external_review and extra.has_external_org:
        review_doc = build_practice_review_document(title, extra)
        review_path = out_dir / f"{stem}_Отзыв_организации.docx"
        review_doc.save(str(review_path))
        created.append(review_path)

    if spec.is_vkr:
        if extra.include_vkr_supervisor_review:
            sup_doc = build_vkr_supervisor_review_document(spec.id, title, extra)
            sup_path = out_dir / f"{stem}_Отзыв_руководителя.docx"
            sup_doc.save(str(sup_path))
            created.append(sup_path)
        if resolve_vkr_reviewer_enabled(spec.id, extra):
            rev_doc = build_vkr_review_document(spec.id, title, extra)
            rev_path = out_dir / f"{stem}_Рецензия.docx"
            rev_doc.save(str(rev_path))
            created.append(rev_path)

    return created
