"""GUAP title page generator based on assets/title_template.docx."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.document import Document as DocxDocument
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from core.models import TitleData


DEFAULT_TEMPLATE_PATH = (
    Path(__file__).resolve().parent.parent / "assets" / "title_template.docx"
)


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


def _normalize_course_name(name: str) -> str:
    clean = name.strip()
    if clean.startswith("«") and clean.endswith("»") and len(clean) >= 2:
        clean = clean[1:-1].strip()
    return clean


def _paragraph_has_page_break(paragraph: Paragraph) -> bool:
    for br in paragraph._p.findall(".//" + qn("w:br")):
        if br.get(qn("w:type")) == "page":
            return True
    return False


def build_title_document(
    title: TitleData,
    template_path: Path | str = DEFAULT_TEMPLATE_PATH,
    *,
    include_page_break: bool = True,
) -> DocxDocument:
    """Fill the GUAP title page template with TitleData and return a Document.

    Template coordinates (assets/title_template.docx):
      - Department:        doc.paragraphs[1]                           -> "КАФЕДРА № {department}"
      - Teacher position:  doc.tables[0].rows[0].cells[0].paragraphs[0]
      - Teacher name:      doc.tables[0].rows[0].cells[4].paragraphs[0]
      - Work type & num:   doc.tables[1].rows[0].cells[0].paragraphs[0] -> "ОТЧЕТ О {work_type} РАБОТЕ №{work_number}"
      - Work title:        doc.tables[1].rows[1].cells[0].paragraphs[0]
      - Course label/name: doc.tables[1].rows[2].cells[0].paragraphs[0] -> "{course_label} «{course_name}»"
      - Student group:     doc.tables[2].rows[0].cells[1].paragraphs[0]
      - Student name:      doc.tables[2].rows[0].cells[5].paragraphs[0]
      - Year:              doc.paragraphs[8]                           -> "Санкт-Петербург {year}"
      - Trailing break:    doc.paragraphs[9] (<w:br w:type="page"/>)
    """
    tpl_path = Path(template_path)
    if not tpl_path.exists():
        raise FileNotFoundError(f"Title template not found: {tpl_path}")

    doc = Document(str(tpl_path))

    department = title.department.strip()
    work_type = (title.work_type.strip() or "ЛАБОРАТОРНОЙ").upper()
    work_number = title.work_number.strip()
    work_title = title.work_title.strip()
    course_label = _normalize_course_label(title.course_label)
    course_name = _normalize_course_name(title.course_name)
    teacher_position = title.teacher_position.strip()
    teacher_name = title.teacher_name.strip()
    student_group = title.student_group.strip()
    student_name = title.student_name.strip()
    year = title.year.strip()

    # 1. Department
    _set_paragraph_text_preserving_style(
        doc.paragraphs[1],
        f"КАФЕДРА № {department}",
    )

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
    _set_paragraph_text_preserving_style(
        work_tbl.rows[0].cells[0].paragraphs[0],
        f"ОТЧЕТ О {work_type} РАБОТЕ №{work_number}",
    )
    _set_paragraph_text_preserving_style(
        work_tbl.rows[1].cells[0].paragraphs[0],
        work_title,
    )
    _set_paragraph_text_preserving_style(
        work_tbl.rows[2].cells[0].paragraphs[0],
        f"{course_label} «{course_name}»",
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

    # 5. City & year
    _set_paragraph_text_preserving_style(
        doc.paragraphs[8],
        f"Санкт-Петербург {year}",
    )

    # 6. Optional removal of trailing page break for standalone 1-page export
    if not include_page_break and doc.paragraphs:
        last_paragraph = doc.paragraphs[-1]
        if not last_paragraph.text and _paragraph_has_page_break(last_paragraph):
            last_paragraph._element.getparent().remove(last_paragraph._element)

    return doc


def export_title_only(
    title: TitleData,
    output_path: Path | str,
    template_path: Path | str = DEFAULT_TEMPLATE_PATH,
) -> Path:
    """Generate a standalone single-page GUAP title sheet DOCX."""
    out_path = Path(output_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc = build_title_document(
        title=title,
        template_path=template_path,
        include_page_break=False,
    )
    doc.save(str(out_path))
    return out_path
