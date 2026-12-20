"""GUAP title page generator based on assets/title_template.docx."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.document import Document as DocxDocument
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.text.paragraph import Paragraph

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


def build_title_document(
    title: TitleData,
    template_path: Path | str = DEFAULT_TEMPLATE_PATH,
    *,
    include_page_break: bool = True,
    header_mode: str = "short",
) -> DocxDocument:
    """Fill the GUAP title page template with TitleData and return a Document.

    Template coordinates (assets/title_template.docx):
      - Header:            doc.paragraphs[0]                           -> "ГУАП" (short) or 3 official lines
      - Department:        paragraph containing "КАФЕДРА"              -> "КАФЕДРА № {department}"
      - Teacher position:  doc.tables[0].rows[0].cells[0].paragraphs[0]
      - Teacher name:      doc.tables[0].rows[0].cells[4].paragraphs[0]
      - Work type & num:   doc.tables[1].rows[0].cells[0].paragraphs[0] -> "ОТЧЕТ О {work_type} РАБОТЕ № {work_number}"
      - Work title:        doc.tables[1].rows[1].cells[0].paragraphs[0]
      - Course label/name: doc.tables[1].rows[2].cells[0].paragraphs[0] -> "{course_label} {course_name}"
      - Student group:     doc.tables[2].rows[0].cells[1].paragraphs[0]
      - Student name:      doc.tables[2].rows[0].cells[5].paragraphs[0]
      - Year:              paragraph containing "Санкт-Петербург"      -> "Санкт-Петербург {year}"
    """
    tpl_path = Path(template_path)
    if not tpl_path.exists():
        raise FileNotFoundError(f"Title template not found: {tpl_path}")

    doc = Document(str(tpl_path))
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
    template_path: Path | str = DEFAULT_TEMPLATE_PATH,
    *,
    header_mode: str = "short",
) -> Path:
    """Generate a standalone single-page GUAP title sheet DOCX."""
    out_path = Path(output_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc = build_title_document(
        title=title,
        template_path=template_path,
        include_page_break=False,
        header_mode=header_mode,
    )
    doc.save(str(out_path))
    return out_path
