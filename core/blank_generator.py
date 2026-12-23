"""Генератор бланков заданий (курсовая / практика) и отзыва от профильной организации (без PySide6)."""

from __future__ import annotations

from pathlib import Path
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
    format_department_heading,
    get_doc_type_spec,
    parse_extra_meta,
    resolve_team_students,
)
from core.models import TitleData
from core.paths import get_asset_path

PRACTICE_ASSIGNMENT_TEMPLATE = get_asset_path("templates", "practice_assignment.docx")
PRACTICE_REVIEW_TEMPLATE = get_asset_path("templates", "practice_review.docx")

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
) -> None:
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.line_spacing = 1.05
    _set_paragraph_text(p, text, size_pt=size_pt, bold=bold, italic=italic)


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
        space_before_pt=10.0,
        space_after_pt=2.0,
    )
    tbl = doc.add_table(rows=2, cols=5)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl, val="none")
    _set_table_fixed_width_cm(tbl, 16.5)
    _set_col_widths_cm(tbl, [6.2, 0.5, 4.0, 0.5, 5.3])

    _set_cell_text(tbl.rows[0].cells[0], left_value, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=11.0)
    _set_cell_text(tbl.rows[0].cells[2], "", align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=11.0)
    _set_cell_text(tbl.rows[0].cells[4], right_name, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=11.0)
    for col_idx in (0, 2, 4):
        _set_cell_bottom_border(tbl.rows[0].cells[col_idx])

    _set_cell_text(tbl.rows[1].cells[0], left_caption, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=8.5, italic=True)
    _set_cell_text(tbl.rows[1].cells[2], middle_caption, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=8.5, italic=True)
    _set_cell_text(tbl.rows[1].cells[4], right_caption, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=8.5, italic=True)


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

    # Шапка ГУАП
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
        "«САНКТ-ПЕТЕРБУРГСКИЙ ГОСУДАРСТВЕННЫЙ УНИВЕРСИТЕТ\nАЭРОКОСМИЧЕСКОГО ПРИБОРОСТРОЕНИЯ»",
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

    for idx, st in enumerate(students):
        role = "Задание принял к исполнению:" if idx == 0 else "Исполнитель:"
        _add_signature_table(
            doc,
            role,
            st.group or title.student_group.strip(),
            st.name,
            left_caption="группа",
            middle_caption="подпись, дата",
            right_caption="инициалы, фамилия",
        )

    year = title.year.strip() or "20__"
    _add_styled_paragraph(
        doc,
        f"Санкт-Петербург {year}",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size_pt=12.0,
        space_before_pt=24.0,
        space_after_pt=0.0,
    )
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
    heading_p.paragraph_format.space_before = Pt(10)
    heading_p.paragraph_format.space_after = Pt(4)
    hrun = heading_p.add_run("Календарный план прохождения практики")
    _set_run_font(hrun, size_pt=12.0, bold=True)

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
        spacer = anchor.insert_paragraph_before("")
        spacer.paragraph_format.space_before = Pt(0)
        spacer.paragraph_format.space_after = Pt(4)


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

    practice_kind = extra.practice_kind.strip() or "учебной"
    # Преобразуем базовые формы «учебная» / «производственная» / «преддипломная» в род. падеж
    kind_low = practice_kind.lower()
    if kind_low.endswith("ая"):
        kind_gen = practice_kind[:-2] + "ой"
    else:
        kind_gen = practice_kind
    type_str = extra.practice_type.strip()
    kind_full = f"{kind_gen} ({type_str})" if type_str else kind_gen

    direction = " ".join(p for p in (extra.direction_code.strip(), extra.direction_name.strip()) if p)
    fio_gen = extra.student_name_gen.strip() or title.student_name.strip()
    group = title.student_group.strip()
    topic = title.work_title.strip()
    initial_data = extra.initial_data.strip()
    due = extra.due_date.strip()
    year = title.year.strip() or "20__"

    # Заменяем строки по смысловым якорям (устойчиво к индексам)
    for idx, p in enumerate(list(doc.paragraphs)):
        low = p.text.lower()
        if "на прохождение" in low and "практики обучающегося" in low:
            dir_tail = f" {direction}" if direction else " ________________________"
            _set_paragraph_text(
                p,
                f"на прохождение {kind_full} практики обучающегося направления подготовки/специальности{dir_tail}",
                size_pt=12.0,
            )
        elif "фамилия, имя, отчество обучающегося:" in low:
            _set_paragraph_text(
                p,
                f"Фамилия, имя, отчество обучающегося: {fio_gen or '______________________________'}",
                size_pt=12.0,
            )
        elif low.strip().startswith("группа:"):
            _set_paragraph_text(p, f"Группа: {group or '________'}", size_pt=12.0)
        elif "тема индивидуального задания:" in low:
            if topic:
                _set_paragraph_text(p, f"Тема индивидуального задания: {topic}", size_pt=12.0)
        elif "исходные данные:" in low:
            if initial_data:
                _set_paragraph_text(p, f"Исходные данные: {initial_data}", size_pt=12.0)
        elif "срок представления отчета" in low:
            if due:
                _set_paragraph_text(p, f"Срок представления отчета на кафедру: {due}", size_pt=12.0)
        elif "санкт-петербург" in low or "санкт–петербург" in low:
            _set_paragraph_text(p, f"Санкт-Петербург {year}", size_pt=12.0)

    # Очищаем пустые линии-заполнители после темы/исходных данных, если поля заполнены
    paras = doc.paragraphs
    to_clear_after: list[str] = []
    if topic:
        to_clear_after.append("тема индивидуального задания:")
    if initial_data:
        to_clear_after.append("исходные данные:")
    for anchor_key in to_clear_after:
        for i, p in enumerate(paras):
            if anchor_key in p.text.lower():
                for j in range(i + 1, min(i + 4, len(paras))):
                    if paras[j].text.replace("\t", "").strip() == "":
                        _set_paragraph_text(paras[j], "")
                break

    # Подписи руководителя практики от вуза и обучающегося
    for i, p in enumerate(doc.paragraphs):
        txt = p.text.strip().lower()
        if txt == "руководитель практики" and i + 1 < len(doc.paragraphs):
            _set_paragraph_text(
                doc.paragraphs[i + 1],
                f"{title.teacher_position.strip()}\t\t\t\t{title.teacher_name.strip()}",
                size_pt=11.0,
            )
        elif txt == "обучающийся" and i + 1 < len(doc.paragraphs):
            _set_paragraph_text(
                doc.paragraphs[i + 1],
                f"{due}\t\t\t\t{title.student_name.strip()}",
                size_pt=11.0,
            )

    # Блок СОГЛАСОВАНО (для внешней профильной организации)
    agreed_idx = next(
        (i for i, p in enumerate(doc.paragraphs) if p.text.strip().upper() == "СОГЛАСОВАНО"),
        None,
    )
    if agreed_idx is not None:
        if extra.has_external_org:
            if agreed_idx + 2 < len(doc.paragraphs):
                _set_paragraph_text(
                    doc.paragraphs[agreed_idx + 2],
                    f"{extra.org_supervisor_position.strip()}\t\t\t\t{extra.org_supervisor_name.strip()}",
                    size_pt=11.0,
                )
        else:
            # Удаляем 4 строки блока СОГЛАСОВАНО (заголовок, роль, линия, подпись)
            for p_rm in list(doc.paragraphs[agreed_idx : agreed_idx + 4]):
                _remove_paragraph(p_rm)

    # Также удаляем пункт про отзыв организации из состава документации, если практика внутренняя
    if not extra.has_external_org:
        for p in list(doc.paragraphs):
            if "отзыв руководителя от профильной организации" in p.text.lower():
                _remove_paragraph(p)

    # Опциональная таблица календарного плана
    if extra.use_calendar_plan and extra.calendar_plan:
        _insert_calendar_plan_table(doc, extra)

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

    student_short = title.student_name.strip() or "_______________________________"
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
    performance = extra.review_performance.strip()
    qualities = extra.review_qualities.strip()
    remarks = extra.review_remarks.strip()
    grade = extra.review_grade.strip() or "___________________________________"

    for i, p in enumerate(doc.paragraphs):
        low = p.text.lower()
        if low.startswith("обучающийся") and "проходил" in low:
            _set_paragraph_text(
                p,
                f"Обучающийся {student_short} проходил {kind_acc} практику",
                size_pt=12.0,
            )
        elif low.startswith("в организации"):
            _set_paragraph_text(
                p,
                f"в организации {org_name} с {date_start} по {date_end}.",
                size_pt=12.0,
            )
        elif "в течение прохождения практики обучающийся" in low:
            tail = f" {characteristic}" if characteristic else " \t"
            _set_paragraph_text(
                p,
                f"В течение прохождения практики обучающийся {student_short}{tail}",
                size_pt=12.0,
            )
        elif "поручаемую работу" in low and "выполнял" in low:
            tail = f" {performance}" if performance else " \t"
            _set_paragraph_text(
                p,
                f"Поручаемую работу, обучающийся {student_short} выполнял{tail}",
                size_pt=12.0,
            )
        elif low.startswith("показал себя"):
            val = qualities or "_________________________________________________________________"
            _set_paragraph_text(p, f"Показал себя {val}.", size_pt=12.0)
        elif "замечания о прохождении практики:" in low:
            tail = f" {remarks}" if remarks else " \t"
            _set_paragraph_text(p, f"Замечания о прохождении практики:{tail}", size_pt=12.0)
        elif "в целом работу обучающегося" in low:
            _set_paragraph_text(
                p,
                f"В целом работу обучающегося {student_short} можно оценить",
                size_pt=12.0,
            )
        elif low.startswith("на ") and "___" in low:
            _set_paragraph_text(p, f"на {grade}.", size_pt=12.0)
        elif "подпись руководителя практики от профильной организации" in low:
            if i + 1 < len(doc.paragraphs):
                _set_paragraph_text(
                    doc.paragraphs[i + 1],
                    f"{extra.org_supervisor_position.strip()}\t\t\t\t{extra.org_supervisor_name.strip()}",
                    size_pt=11.0,
                )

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
    """Сохранить отдельные сопутствующие бланки рядом с отчётом (``separate`` / отзыв).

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

    return created
