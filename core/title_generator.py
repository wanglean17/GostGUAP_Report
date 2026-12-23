"""GUAP title page generator based on assets/title_template.docx."""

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
    strip_outer_quotes,
    suggest_student_cases,
)
from core.models import TitleData
from core.paths import get_asset_path


DEFAULT_TEMPLATE_PATH = get_asset_path("title_template.docx")

OFFICIAL_HEADER_LINES: tuple[str, ...] = (
    "МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ",
    "федеральное государственное автономное образовательное учреждение высшего образования",
    "«САНКТ-ПЕТЕРБУРГСКИЙ ГОСУДАРСТВЕННЫЙ УНИВЕРСИТЕТ АЭРОКОСМИЧЕСКОГО ПРИБОРОСТРОЕНИЯ»",
)
OFFICIAL_HEADER_FONT_SIZES: tuple[float, ...] = (12.0, 12.0, 10.0)


def _remove_leading_empty_paragraphs(doc: DocxDocument) -> None:
    """Remove stray empty paragraphs at the very top of the body before 'ГУАП'."""
    body = doc.element.body
    for child in list(body):
        if child.tag != qn("w:p"):
            break
        text = "".join(child.itertext()).strip()
        has_drawing = child.find(".//" + qn("w:drawing")) is not None
        if text or has_drawing:
            break
        body.remove(child)


def _find_paragraph_containing(
    doc: DocxDocument,
    needle: str,
    fallback_index: int | None = None,
    *,
    from_end: bool = False,
) -> Paragraph | None:
    needle_low = needle.lower()
    paragraphs = reversed(doc.paragraphs) if from_end else doc.paragraphs
    for paragraph in paragraphs:
        if needle_low in paragraph.text.lower():
            return paragraph
    if fallback_index is not None and 0 <= fallback_index < len(doc.paragraphs):
        return doc.paragraphs[fallback_index]
    return None


def _append_page_break(paragraph: Paragraph) -> None:
    run = paragraph.add_run()
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    run._r.append(br)


def _set_paragraph_text_preserving_style(paragraph: Paragraph, text: str) -> None:
    """Replace paragraph text while preserving the first run's formatting."""
    runs = paragraph.runs
    if not runs:
        paragraph.add_run(text)
        return
    runs[0].text = text
    for extra_run in runs[1:]:
        paragraph._p.remove(extra_run._r)


def _normalize_course_label(label: str) -> str:
    clean = label.strip() or "по дисциплине:"
    if not clean.endswith(":"):
        clean = f"{clean}:"
    return clean


def _style_header_paragraph(paragraph: Paragraph, text: str, size_pt: float = 12.0) -> None:
    """Format an official header line centered in Times New Roman."""
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    _set_paragraph_text_preserving_style(paragraph, text)
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run.font.size = Pt(size_pt)
        run.font.color.rgb = RGBColor(0, 0, 0)
        rpr = run._r.get_or_add_rPr()
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.insert(0, rfonts)
        for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
            rfonts.set(qn(attr), "Times New Roman")
        sz_el = rpr.find(qn("w:sz"))
        sz_cs = rpr.find(qn("w:szCs"))
        if sz_cs is None:
            sz_cs = OxmlElement("w:szCs")
            if sz_el is not None:
                sz_el.addnext(sz_cs)
            else:
                rpr.append(sz_cs)
        sz_cs.set(qn("w:val"), str(int(round(size_pt * 2))))


def _paragraph_has_page_break(paragraph: Paragraph) -> bool:
    for br in paragraph._p.findall(".//" + qn("w:br")):
        if br.get(qn("w:type")) == "page":
            return True
    return False


_PPR_BEFORE_FRAME_PR: frozenset[str] = frozenset(
    {
        qn("w:pStyle"),
        qn("w:keepNext"),
        qn("w:keepLines"),
        qn("w:pageBreakBefore"),
    }
)


def _strip_outline_and_heading_styles(doc: DocxDocument) -> None:
    """Remove outline levels and Heading styles from all title page paragraphs.

    Prevents any title page text (body or table cells) from appearing in
    Microsoft Word's automatic Table of Contents (TOC \\o "1-2" \\h \\z \\u),
    while preserving direct run/paragraph formatting.
    """
    heading_style_ids: set[str] = set()
    for style in doc.styles:
        name = (style.name or "").strip().lower()
        ppr = style.element.find(qn("w:pPr"))
        has_outline = ppr is not None and ppr.find(qn("w:outlineLvl")) is not None
        if name.startswith("heading") or name.startswith("заголовок") or has_outline:
            if style.style_id:
                heading_style_ids.add(style.style_id)

    for p_el in doc.element.body.iter(qn("w:p")):
        ppr = p_el.find(qn("w:pPr"))
        if ppr is None:
            continue
        for ol in list(ppr.findall(qn("w:outlineLvl"))):
            ppr.remove(ol)
        pstyle = ppr.find(qn("w:pStyle"))
        if pstyle is not None:
            val = pstyle.get(qn("w:val")) or ""
            val_low = val.strip().lower()
            if (
                val in heading_style_ids
                or val_low.startswith("heading")
                or val_low.startswith("заголовок")
            ):
                ppr.remove(pstyle)


def _pin_paragraph_to_bottom_margin(paragraph: Paragraph) -> None:
    """Pin a body paragraph to the bottom margin of page 1 using w:framePr."""
    ppr = paragraph._p.get_or_add_pPr()
    existing = ppr.find(qn("w:framePr"))
    if existing is not None:
        ppr.remove(existing)

    frame_pr = OxmlElement("w:framePr")
    frame_pr.set(qn("w:wrap"), "none")
    frame_pr.set(qn("w:vAnchor"), "margin")
    frame_pr.set(qn("w:yAlign"), "bottom")
    frame_pr.set(qn("w:hAnchor"), "margin")
    frame_pr.set(qn("w:xAlign"), "center")

    insert_idx = 0
    for idx, child in enumerate(ppr):
        if child.tag in _PPR_BEFORE_FRAME_PR:
            insert_idx = idx + 1
        else:
            break
    ppr.insert(insert_idx, frame_pr)

    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)


import copy


def _set_cell_text_preserving_style(cell, text: str) -> None:
    if not cell.paragraphs:
        cell.add_paragraph(text)
        return
    _set_paragraph_text_preserving_style(cell.paragraphs[0], text)
    for extra_p in list(cell.paragraphs[1:]):
        extra_p._element.getparent().remove(extra_p._element)


def _unique_row_cells(row) -> list:
    seen: set[int] = set()
    result = []
    for cell in row.cells:
        cid = id(cell._tc)
        if cid in seen:
            continue
        seen.add(cid)
        result.append(cell)
    return result


def _center_paragraph_clean(paragraph: Paragraph) -> None:
    """Strictly center a paragraph with zero left/right/first-line indents."""
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = paragraph.paragraph_format
    pf.left_indent = Cm(0)
    pf.right_indent = Cm(0)
    pf.first_line_indent = Cm(0)


def _normalize_single_col_work_table(table, width_cm: float = 16.5) -> None:
    """Align a single-column work title table to the exact text area width (16.5 cm)."""
    width_twips = str(int(round(width_cm / 2.54 * 1440)))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), width_twips)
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

    tbl_grid = table._tbl.find(qn("w:tblGrid"))
    if tbl_grid is not None:
        for ch in list(tbl_grid):
            tbl_grid.remove(ch)
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), width_twips)
        tbl_grid.append(gc)

    for row in table.rows:
        for cell in _unique_row_cells(row):
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), width_twips)
            tc_w.set(qn("w:type"), "dxa")
            tc_mar = tc_pr.find(qn("w:tcMar"))
            if tc_mar is not None:
                tc_pr.remove(tc_mar)
            for p in cell.paragraphs:
                _center_paragraph_clean(p)


def _fill_guap_classic_extended_title(
    doc: DocxDocument,
    title: TitleData,
    doc_type_id: str,
    extra: DocExtraMeta,
) -> None:
    """Заполнить очищенные шаблоны ``kurs_title.docx``, ``kontr_title.docx``, ``ref_title.docx``."""
    _remove_leading_empty_paragraphs(doc)

    # 0. Выравнивание всех 3 строк официальной шапки ГУАП строго по центру без JUSTIFY/склеек
    header_texts = (
        "МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ",
        "федеральное государственное автономное образовательное учреждение высшего образования",
        "«САНКТ-ПЕТЕРБУРГСКИЙ ГОСУДАРСТВЕННЫЙ УНИВЕРСИТЕТ \nАЭРОКОСМИЧЕСКОГО ПРИБОРОСТРОЕНИЯ»",
    )
    for idx, h_text in enumerate(header_texts):
        if idx < len(doc.paragraphs):
            p_hdr = doc.paragraphs[idx]
            _set_paragraph_text_preserving_style(p_hdr, h_text)
            _center_paragraph_clean(p_hdr)

    # 1. Кафедра (гибкая: номер или полное текстовое название)
    dept_para = _find_paragraph_containing(doc, "КАФЕДРА", 3)
    if dept_para is not None:
        _set_paragraph_text_preserving_style(
            dept_para,
            format_department_heading(title.department, extra),
        )
        _center_paragraph_clean(dept_para)

    # 2. Руководитель / преподаватель (Table 0)
    if doc.tables:
        teacher_tbl = doc.tables[0]
        _set_cell_text_preserving_style(teacher_tbl.rows[0].cells[0], title.teacher_position.strip())
        _set_cell_text_preserving_style(teacher_tbl.rows[0].cells[4], title.teacher_name.strip())

    # 3. Заголовок работы, тема и дисциплина (Table 1)
    if len(doc.tables) > 1:
        work_tbl = doc.tables[1]
        _normalize_single_col_work_table(work_tbl, width_cm=16.5)
        if doc_type_id == "coursework":
            is_project = extra.coursework_kind == "project"
            work_hdr = (
                "ПОЯСНИТЕЛЬНАЯ ЗАПИСКА \nК КУРСОВОМУ ПРОЕКТУ"
                if is_project
                else "ПОЯСНИТЕЛЬНАЯ ЗАПИСКА \nК КУРСОВОЙ РАБОТЕ"
            )
            _set_cell_text_preserving_style(work_tbl.rows[0].cells[0], work_hdr)
        elif doc_type_id == "control_work":
            num = title.work_number.strip()
            work_hdr = f"КОНТРОЛЬНАЯ РАБОТА № {num}" if num else "КОНТРОЛЬНАЯ РАБОТА"
            _set_cell_text_preserving_style(work_tbl.rows[0].cells[0], work_hdr)
        elif doc_type_id == "essay":
            _set_cell_text_preserving_style(work_tbl.rows[0].cells[0], "РЕФЕРАТ")

        _set_cell_text_preserving_style(work_tbl.rows[1].cells[0], title.work_title.strip())
        course_label = _normalize_course_label(title.course_label)
        course_name = title.course_name.strip()
        course_text = f"{course_label} {course_name}" if course_name else course_label
        _set_cell_text_preserving_style(work_tbl.rows[2].cells[0], course_text)

        for ri in range(min(3, len(work_tbl.rows))):
            for p in work_tbl.rows[ri].cells[0].paragraphs:
                _center_paragraph_clean(p)

    # 4. Студент (одиночный) или команда студентов (2+ человек для курсовой)
    if len(doc.tables) > 2:
        student_tbl = doc.tables[2]
        students = (
            resolve_team_students(title.student_group, title.student_name, extra)
            if doc_type_id == "coursework"
            else resolve_team_students(title.student_group, title.student_name, None)
        )
        if len(students) > 1:
            done_para = _find_paragraph_containing(doc, "ВЫПОЛНИЛ")
            if done_para is not None:
                _set_paragraph_text_preserving_style(done_para, "РАБОТУ ВЫПОЛНИЛИ")
            _set_cell_text_preserving_style(student_tbl.rows[0].cells[0], "СТУДЕНТЫ гр. №")
        first = students[0]
        _set_cell_text_preserving_style(student_tbl.rows[0].cells[1], first.group)
        _set_cell_text_preserving_style(student_tbl.rows[0].cells[5], first.name)

        if len(students) > 1:
            tbl_el = student_tbl._tbl
            proto_val_tr = student_tbl.rows[0]._tr
            proto_cap_tr = student_tbl.rows[1]._tr
            anchor_tr = proto_cap_tr
            for st in students[1:]:
                new_val_tr = copy.deepcopy(proto_val_tr)
                new_cap_tr = copy.deepcopy(proto_cap_tr)
                anchor_tr.addnext(new_val_tr)
                new_val_tr.addnext(new_cap_tr)
                anchor_tr = new_cap_tr

                # Найдём ячейки созданной строки через python-docx
                val_row = next(r for r in student_tbl.rows if r._tr is new_val_tr)
                _set_cell_text_preserving_style(val_row.cells[0], "")
                same_group = st.group == first.group
                _set_cell_text_preserving_style(val_row.cells[1], "" if same_group else st.group)
                _set_cell_text_preserving_style(val_row.cells[5], st.name)

    # 5. Город и год
    city_para = _find_paragraph_containing(
        doc,
        "Санкт-Петербург",
        len(doc.paragraphs) - 1,
        from_end=True,
    )
    if city_para is not None:
        year = title.year.strip() or "20__"
        _set_paragraph_text_preserving_style(city_para, f"Санкт-Петербург {year}")
        _pin_paragraph_to_bottom_margin(city_para)


def _ensure_paragraph_bottom_border(
    paragraph: Paragraph,
    *,
    color: str = "000000",
    sz: str = "4",
    space: str = "1",
) -> None:
    """Добавить аккуратную тонкую нижнюю линию подчёркивания к абзацу."""
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = p_pr.find(qn("w:pBdr"))
    if p_bdr is None:
        p_bdr = OxmlElement("w:pBdr")
        p_pr.append(p_bdr)
    bottom = p_bdr.find(qn("w:bottom"))
    if bottom is None:
        bottom = OxmlElement("w:bottom")
        p_bdr.append(bottom)
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), space)
    bottom.set(qn("w:color"), color)


def _fill_practice_title(
    doc: DocxDocument,
    title: TitleData,
    extra: DocExtraMeta,
) -> None:
    """Заполнить очищенный шаблон титульного листа отчёта по практике (``practice_title.docx``)."""
    # Кафедра
    dept_para = _find_paragraph_containing(doc, "Кафедра")
    if dept_para is not None:
        if extra.department_mode == "name" and extra.department_name.strip():
            dname = extra.department_name.strip()
            text = dname if dname.lower().startswith("кафедра") else f"Кафедра {dname}"
        else:
            num = title.department.strip() or "41"
            text = f"Кафедра № {num}"
        _set_paragraph_text_preserving_style(dept_para, text)
        _center_paragraph_clean(dept_para)
        _ensure_paragraph_bottom_border(dept_para)

    # Руководитель практики (Table 1, Row 1)
    if len(doc.tables) > 1 and len(doc.tables[1].rows) > 1:
        t1 = doc.tables[1]
        _set_cell_text_preserving_style(t1.rows[1].cells[0], title.teacher_position.strip())
        _set_cell_text_preserving_style(t1.rows[1].cells[4], title.teacher_name.strip())

    # Вид, тип практики и тема индивидуального задания (Table 2)
    if len(doc.tables) > 2:
        t2 = doc.tables[2]
        _set_cell_text_preserving_style(t2.rows[0].cells[1], extra.practice_kind.strip() or "учебная")
        _set_cell_text_preserving_style(t2.rows[1].cells[1], extra.practice_type.strip() or "ознакомительная")
        _set_cell_text_preserving_style(t2.rows[2].cells[2], title.work_title.strip())

    # ФИО в творительном падеже (Table 3)
    if len(doc.tables) > 3:
        t3 = doc.tables[3]
        fio_ins = extra.student_name_ins.strip() or title.student_name.strip()
        _set_cell_text_preserving_style(t3.rows[0].cells[1], fio_ins)

    # Направление и направленность (Table 4)
    if len(doc.tables) > 4:
        t4 = doc.tables[4]
        dir_code_cell = t4.rows[0].cells[1]
        dir_name_cell = t4.rows[0].cells[3]
        prof_code_cell = t4.rows[4].cells[1]
        prof_name_cell = t4.rows[4].cells[3]

        _set_cell_text_preserving_style(dir_code_cell, extra.direction_code.strip())
        _set_cell_text_preserving_style(dir_name_cell, extra.direction_name.strip())
        _set_cell_text_preserving_style(prof_code_cell, extra.profile_code.strip())
        _set_cell_text_preserving_style(prof_name_cell, extra.profile_name.strip())

        for code_cell in (dir_code_cell, prof_code_cell):
            code_cell.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM
            for p in code_cell.paragraphs:
                _center_paragraph_clean(p)
        for name_cell in (dir_name_cell, prof_name_cell):
            name_cell.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM
            for p in name_cell.paragraphs:
                _center_paragraph_clean(p)

    # Обучающийся группы № (Table 5)
    if len(doc.tables) > 5:
        t5 = doc.tables[5]
        _set_cell_text_preserving_style(t5.rows[0].cells[1], title.student_group.strip())
        _set_cell_text_preserving_style(t5.rows[0].cells[5], title.student_name.strip())

    # Город и год
    city_para = _find_paragraph_containing(
        doc,
        "Санкт",
        len(doc.paragraphs) - 1,
        from_end=True,
    )
    if city_para is not None:
        year = title.year.strip() or "20__"
        _set_paragraph_text_preserving_style(city_para, f"Санкт-Петербург {year}")
        _pin_paragraph_to_bottom_margin(city_para)


def _format_vkr_head_dept_line(department_num: str, extra: DocExtraMeta) -> str:
    """Сформировать строку «Заведующий кафедрой № ...» (или с полным названием)."""
    if extra.department_mode == "name" and extra.department_name.strip():
        dname = extra.department_name.strip()
        if dname.lower().startswith("кафедра"):
            dname = dname[len("кафедра") :].strip()
        return f"Заведующий кафедрой {dname}"
    num = (department_num or "").strip()
    return f"Заведующий кафедрой № {num}" if num else "Заведующий кафедрой № ___"


def _fill_wrapped_topic_table(table, topic: str, *, max_first_len: int = 58) -> None:
    """Заполнить таблицу «на тему» без раздувания строк и без двойных кавычек."""
    clean = strip_outer_quotes(topic)
    if not clean:
        return
    # Разбиваем на строки по границам слов, чтобы длинная тема красиво ложилась на подчёркивания
    rows = table.rows
    n_rows = len(rows)
    if n_rows == 0:
        return
    first_cell = rows[0].cells[1] if len(rows[0].cells) > 1 else rows[0].cells[0]
    if n_rows == 1 or len(clean) <= max_first_len:
        _set_cell_text_preserving_style(first_cell, clean)
        for p in first_cell.paragraphs:
            _center_paragraph_clean(p)
        return

    words = clean.split()
    lines: list[str] = []
    limits = [max_first_len] + [72] * (n_rows - 1)
    cur = ""
    row_idx = 0
    for w in words:
        lim = limits[row_idx]
        cand = f"{cur} {w}".strip() if cur else w
        if len(cand) <= lim or not cur:
            cur = cand
        elif row_idx < n_rows - 1:
            lines.append(cur)
            row_idx += 1
            cur = w
        else:
            cur = cand
    if cur:
        lines.append(cur)

    for idx, line_text in enumerate(lines[:n_rows]):
        target_cell = (rows[idx].cells[1] if idx == 0 and len(rows[idx].cells) > 1 else rows[idx].cells[0])
        _set_cell_text_preserving_style(target_cell, line_text)
        for p in target_cell.paragraphs:
            _center_paragraph_clean(p)


def _fill_vkr_title(
    doc: DocxDocument,
    title: TitleData,
    doc_type_id: str,
    extra: DocExtraMeta,
) -> None:
    """Заполнить очищенные шаблоны титульников ВКР (bak / mag / spec_dr / spec_dp)."""
    spec = get_doc_type_spec(doc_type_id)
    _remove_leading_empty_paragraphs(doc)

    # 0. Гарантируем строгий CENTER в 3-строчной шапке ГУАП (по 10 пт, чтобы строки не переносились) и сброс space_before
    for idx, line in enumerate(OFFICIAL_HEADER_LINES):
        if idx < len(doc.paragraphs):
            p_hdr = doc.paragraphs[idx]
            text = (
                "«САНКТ-ПЕТЕРБУРГСКИЙ ГОСУДАРСТВЕННЫЙ УНИВЕРСИТЕТ\nАЭРОКОСМИЧЕСКОГО ПРИБОРОСТРОЕНИЯ»"
                if idx == 2
                else line
            )
            _style_header_paragraph(p_hdr, text, size_pt=10.0)
            if idx == 2:
                p_hdr.paragraph_format.space_after = Pt(6 if spec.has_consultants else 10)

    # 1. Заведующий кафедрой
    dept_para = _find_paragraph_containing(doc, "Заведующий кафедрой")
    if dept_para is not None:
        _set_paragraph_text_preserving_style(
            dept_para,
            _format_vkr_head_dept_line(title.department, extra),
        )
        dept_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        dept_para.paragraph_format.space_before = Pt(0)
        dept_para.paragraph_format.space_after = Pt(2)

    # T0: подпись зав. кафедрой
    if len(doc.tables) > 0:
        t0 = doc.tables[0]
        _set_cell_text_preserving_style(t0.rows[0].cells[0], extra.head_of_dept_position.strip())
        _set_cell_text_preserving_style(t0.rows[0].cells[4], extra.head_of_dept_name.strip())
        for ci in (0, 4):
            for p in t0.rows[0].cells[ci].paragraphs:
                _center_paragraph_clean(p)

    # T1: на тему (3 строки, без двойных кавычек)
    if len(doc.tables) > 1:
        _fill_wrapped_topic_table(doc.tables[1], title.work_title, max_first_len=58)

    # T2: выполнена / выполнен (ФИО в творительном падеже)
    if len(doc.tables) > 2:
        t2 = doc.tables[2]
        fio_ins = (
            extra.student_name_ins.strip()
            or extra.student_fio_instrumental.strip()
            or (suggest_student_cases(title.student_name.strip())[1] if title.student_name.strip() else "")
        )
        cell_ins = t2.rows[0].cells[1]
        _set_cell_text_preserving_style(cell_ins, fio_ins)
        for p in cell_ins.paragraphs:
            _center_paragraph_clean(p)

    # T3: направление / специальность и направленность
    if len(doc.tables) > 3:
        t3 = doc.tables[3]
        for row_i, code_val, name_val in (
            (0, extra.direction_code.strip(), extra.direction_name.strip()),
            (2, extra.profile_code.strip(), extra.profile_name.strip()),
        ):
            if row_i < len(t3.rows):
                c_code = t3.rows[row_i].cells[1]
                c_name = t3.rows[row_i].cells[3]
                _set_cell_text_preserving_style(c_code, code_val)
                _set_cell_text_preserving_style(c_name, name_val)
                for cell in (c_code, c_name):
                    cell.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM
                    for p in cell.paragraphs:
                        _center_paragraph_clean(p)

    # T4: Студент группы №
    if len(doc.tables) > 4:
        t4 = doc.tables[4]
        _set_cell_text_preserving_style(t4.rows[0].cells[1], title.student_group.strip())
        _set_cell_text_preserving_style(t4.rows[0].cells[5], title.student_name.strip())
        for ci in (1, 5):
            for p in t4.rows[0].cells[ci].paragraphs:
                _center_paragraph_clean(p)

    # T5: Руководитель
    if len(doc.tables) > 5:
        t5 = doc.tables[5]
        _set_cell_text_preserving_style(t5.rows[0].cells[0], title.teacher_position.strip())
        _set_cell_text_preserving_style(t5.rows[0].cells[4], title.teacher_name.strip())
        for ci in (0, 4):
            for p in t5.rows[0].cells[ci].paragraphs:
                _center_paragraph_clean(p)

    # T6: Консультанты (spec_dr: 2, spec_dp: 3)
    if spec.has_consultants and len(doc.tables) > 6:
        t6 = doc.tables[6]
        n_slots = len(t6.rows) // 2
        for idx in range(n_slots):
            cons = extra.vkr_consultants[idx] if idx < len(extra.vkr_consultants) else None
            if cons is None:
                continue
            left_parts = [p for p in (cons.position.strip(), cons.role_or_section.strip()) if p]
            left_txt = ", ".join(left_parts) if left_parts else ""
            if len(left_parts) == 2 and cons.role_or_section.strip():
                left_txt = f"{cons.position.strip()} ({cons.role_or_section.strip()})"
            vr = t6.rows[2 * idx]
            _set_cell_text_preserving_style(vr.cells[0], left_txt)
            _set_cell_text_preserving_style(vr.cells[4], cons.name.strip())
            for ci in (0, 4):
                for p in vr.cells[ci].paragraphs:
                    _center_paragraph_clean(p)

    # Город и год (строго прижат к нижнему полю страницы 1 через w:framePr)
    city_para = _find_paragraph_containing(
        doc,
        "Санкт",
        len(doc.paragraphs) - 1,
        from_end=True,
    )
    if city_para is not None:
        year = title.year.strip() or "20__"
        _set_paragraph_text_preserving_style(city_para, f"Санкт-Петербург {year}")
        _pin_paragraph_to_bottom_margin(city_para)


def build_title_document(
    title: TitleData,
    template_path: Path | str | None = None,
    *,
    include_page_break: bool = True,
    header_mode: str = "short",
    doc_type: str = "lab",
    extra_meta: Mapping[str, Any] | DocExtraMeta | None = None,
) -> DocxDocument:
    """Fill the GUAP title page template with TitleData and return a Document.

    Supports all 6 student work types via ``doc_type`` (defaults to ``"lab"``
    for 100% backward compatibility with ``assets/title_template.docx``).
    """
    spec = get_doc_type_spec(doc_type)
    extra = parse_extra_meta(extra_meta)

    if template_path is None:
        tpl_path = (
            DEFAULT_TEMPLATE_PATH
            if spec.id in ("lab", "practice_work")
            else get_asset_path(*spec.template_rel_path.split("/"))
        )
    else:
        tpl_path = Path(template_path)

    if not tpl_path.exists():
        raise FileNotFoundError(f"Title template not found: {tpl_path}")

    doc = Document(str(tpl_path))

    if spec.is_vkr:
        _fill_vkr_title(doc, title, spec.id, extra)
    elif spec.id in ("coursework", "control_work", "essay"):
        _fill_guap_classic_extended_title(doc, title, spec.id, extra)
    elif spec.id == "internship":
        _fill_practice_title(doc, title, extra)
    else:
        _remove_leading_empty_paragraphs(doc)
        if doc.paragraphs:
            doc.paragraphs[0].paragraph_format.space_before = Pt(0)

        department = title.department.strip()
        work_type = (title.work_type.strip() or "ЛАБОРАТОРНОЙ").upper()
        work_number = title.work_number.strip()
        work_title = title.work_title.strip()
        course_label = _normalize_course_label(title.course_label)
        course_name = title.course_name.strip()
        teacher_position = title.teacher_position.strip()
        teacher_name = title.teacher_name.strip()
        student_group = title.student_group.strip()
        student_name = title.student_name.strip()
        year = title.year.strip()

        is_official = header_mode == "official"

        # 0. Header ("ГУАП" or 3 official Ministry/SUAI lines)
        if is_official and doc.paragraphs:
            header_para = doc.paragraphs[0]
            for line, size_pt in zip(OFFICIAL_HEADER_LINES[:-1], OFFICIAL_HEADER_FONT_SIZES[:-1]):
                p = header_para.insert_paragraph_before("")
                _style_header_paragraph(p, line, size_pt=size_pt)
            _style_header_paragraph(
                header_para,
                OFFICIAL_HEADER_LINES[-1],
                size_pt=OFFICIAL_HEADER_FONT_SIZES[-1],
            )

        # 1. Department
        dept_para = _find_paragraph_containing(doc, "КАФЕДРА", 1)
        if dept_para is not None:
            _set_paragraph_text_preserving_style(
                dept_para,
                f"КАФЕДРА № {department}",
            )
            if is_official:
                dept_para.paragraph_format.space_before = Pt(10)

        if is_official:
            grade_para = _find_paragraph_containing(doc, "ЗАЩИЩЕН")
            if grade_para is not None:
                grade_para.paragraph_format.space_before = Pt(22)
            done_para = _find_paragraph_containing(doc, "ВЫПОЛНИЛ")
            if done_para is not None:
                done_para.paragraph_format.space_before = Pt(40)

        # 2. Teacher block (table 0)
        teacher_tbl = doc.tables[0]
        _set_paragraph_text_preserving_style(
            teacher_tbl.rows[0].cells[0].paragraphs[0],
            teacher_position,
        )
        _set_paragraph_text_preserving_style(
            teacher_tbl.rows[0].cells[4].paragraphs[0],
            teacher_name,
        )

        # 3. Work title & course block (table 1)
        work_tbl = doc.tables[1]
        work_header = (
            f"ОТЧЕТ О {work_type} РАБОТЕ № {work_number}"
            if work_number
            else f"ОТЧЕТ О {work_type} РАБОТЕ"
        )
        _set_paragraph_text_preserving_style(
            work_tbl.rows[0].cells[0].paragraphs[0],
            work_header,
        )
        _set_paragraph_text_preserving_style(
            work_tbl.rows[1].cells[0].paragraphs[0],
            work_title,
        )
        course_text = f"{course_label} {course_name}" if course_name else course_label
        _set_paragraph_text_preserving_style(
            work_tbl.rows[2].cells[0].paragraphs[0],
            course_text,
        )

        # 4. Student block (table 2)
        student_tbl = doc.tables[2]
        _set_paragraph_text_preserving_style(
            student_tbl.rows[0].cells[1].paragraphs[0],
            student_group,
        )
        _set_paragraph_text_preserving_style(
            student_tbl.rows[0].cells[5].paragraphs[0],
            student_name,
        )

        # 5. City & year (pinned to bottom margin of page 1 inside document body via w:framePr)
        city_para = _find_paragraph_containing(
            doc,
            "Санкт-Петербург",
            len(doc.paragraphs) - 1,
            from_end=True,
        )
        if city_para is not None:
            _set_paragraph_text_preserving_style(
                city_para,
                f"Санкт-Петербург {year}",
            )
            _pin_paragraph_to_bottom_margin(city_para)

    # 6. Remove separate trailing empty paragraph with page break so page 1 never overflows
    while doc.paragraphs:
        last_paragraph = doc.paragraphs[-1]
        if not last_paragraph.text.strip() and _paragraph_has_page_break(last_paragraph):
            last_paragraph._element.getparent().remove(last_paragraph._element)
        else:
            break

    # 7. Strip any outlineLvl / Heading styles on the title page so nothing leaks into TOC
    _strip_outline_and_heading_styles(doc)

    # 8. Optional standalone page break AFTER city_para, outside w:framePr
    #    (Word ignores w:br[@w:type="page"] placed inside a framed paragraph).
    if include_page_break:
        brk_para = doc.add_paragraph()
        brk_pf = brk_para.paragraph_format
        brk_pf.space_before = Pt(0)
        brk_pf.space_after = Pt(0)
        brk_pf.line_spacing = 1.0
        _append_page_break(brk_para)

    return doc


def export_title_only(
    title: TitleData,
    output_path: Path | str,
    template_path: Path | str | None = None,
    *,
    header_mode: str = "short",
    doc_type: str = "lab",
    extra_meta: Mapping[str, Any] | DocExtraMeta | None = None,
) -> Path:
    """Generate a standalone single-page GUAP title sheet DOCX."""
    out_path = Path(output_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc = build_title_document(
        title=title,
        template_path=template_path,
        include_page_break=False,
        header_mode=header_mode,
        doc_type=doc_type,
        extra_meta=extra_meta,
    )
    doc.save(str(out_path))
    return out_path
