"""Сборщик итогового ``.docx`` по правилам ГОСТ/ГУАП (AGENTS.md §3).

Основной вход — :func:`build_report_document` / :func:`build_report`.
Документ стартует с заполненного титульного листа (``build_title_document``),
дальше блоки ``ReportDocument`` преобразуются в абзацы, списки, таблицы,
листинги, рисунки, формулы (OMML) и спецразделы.
"""

from __future__ import annotations

from dataclasses import dataclass, field
import io
import re
from pathlib import Path
from typing import Any, Iterable, Mapping, Sequence

from docx import Document
from docx.document import Document as DocxDocument
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor, Twips
from lxml import etree
from PIL import Image

from core.blank_generator import build_assignment_document, export_companion_blanks
from core.cross_refs import block_anchor_kind, get_block_anchor_id, resolve_xrefs
from core.doc_types import get_doc_type_spec, parse_extra_meta, suggest_output_filename
from core.footnotes import assign_footnote_numbers, split_text_and_footnotes
from core.code_highlighter import (
    count_code_lines,
    fill_cell_with_code,
    language_from_path,
    slice_code_lines,
)
from core.formula_omml import (
    fill_numbered_formula_paragraph,
    render_block_math,
    render_inline_math,
)
from core.gost_flowchart import FlowchartSyntaxError, render_flowchart_png
from core.mermaid_renderer import (
    DEFAULT_MERMAID_CACHE_DIR,
    MermaidRenderError,
    find_cached_mermaid_png,
    render_mermaid_to_png,
)
from core.models import (
    DEFAULT_STYLE_NAMES,
    AssetSlot,
    BlockType,
    DocBlock,
    ReportDocument,
    ReportOptions,
    appendix_label,
    expand_appendix_label_range,
)
from core.parser import tokenize_inline
from core.tables_import import (
    TableImportError,
    load_table_from_csv,
    load_table_from_xlsx,
)
from core.title_generator import DEFAULT_TEMPLATE_PATH, build_title_document

FONT_NAME = "Times New Roman"
FONT_SIZE_PT = 12
LINE_SPACING = 1.5
FIRST_LINE_CM = 1.25
TEXT_WIDTH_CM = 16.5
TEXT_WIDTH_TWIPS = 9354  # 16.5 см
MAX_FIG_WIDTH_CM = 16.5
MAX_FIG_HEIGHT_CM = 13.5
HYPERLINK_COLOR = "0563C1"

TOC_TITLE = "СОДЕРЖАНИЕ"
INTRO_TITLE = "ВВЕДЕНИЕ"
CONCLUSIONS_TITLE = "Выводы"
CONCLUSIONS_STRICT_TITLE = "ЗАКЛЮЧЕНИЕ"
REFERENCES_TITLE = "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"

_BULLET_MARKERS = {
    "hyphen": "-",
    "en_dash": "–",
    "dot": "•",
}

_TEXTISH = {"paragraph", "list", "formula"}
_PIL_NATIVE = {"PNG", "JPEG", "GIF", "BMP", "TIFF"}

_REF_NUM_PAT = r"(?:[А-ЯЁA-Z]\.\d+|\d+(?:\.\d+)*)"
_REF_NUM_TOKEN_RE = re.compile(_REF_NUM_PAT)
_REF_NUM_SEQ = (
    rf"(?:№\s*)?{_REF_NUM_PAT}"
    rf"(?:(?:\s*[-–—]\s*|,\s*(?:(?:и|или)\s+)?|\s+(?:и|или)\s+){_REF_NUM_PAT})*"
)
_TABLE_REF_RE = re.compile(
    rf"(?P<prefix>(?<!\w)(?:таблиц[а-яё]*\s+|табл\.\s*))(?P<nums>{_REF_NUM_SEQ})",
    re.IGNORECASE,
)
_LISTING_REF_RE = re.compile(
    rf"(?P<prefix>(?<!\w)листинг[а-яё]*\s+)(?P<nums>{_REF_NUM_SEQ})",
    re.IGNORECASE,
)
_FIGURE_REF_RE = re.compile(
    rf"(?P<prefix>(?<!\w)(?:рисун(?:ок|к[а-яё]*)\s+|рис\.\s*))(?P<nums>{_REF_NUM_SEQ})",
    re.IGNORECASE,
)
_APP_LBL_PAT = r"(?:[А-ЯЁA-Z](?![А-ЯЁа-яёA-Za-z])|\d+)"
_APP_LBL_TOKEN_RE = re.compile(_APP_LBL_PAT)
_APP_LBL_SEQ = (
    rf"{_APP_LBL_PAT}"
    rf"(?:(?:\s*[-–—]\s*|,\s*(?:(?:и|или)\s+)?|\s+(?:и|или)\s+){_APP_LBL_PAT})*"
)
_APPENDIX_REF_RE = re.compile(
    rf"(?P<prefix>(?<!\w)(?i:приложени(?:е|я|ю|ем|и|й|ям|ями|ях)|прил\.)\s+)(?P<labels>{_APP_LBL_SEQ})"
)
_FORMULA_REF_RE = re.compile(rf"(?<!\w)\((?P<num>{_REF_NUM_PAT})\)")
_FORMULA_CONTEXT_RE = re.compile(
    r"(?<!\w)(?:формул|выражен|соотношен|уравнен|оцено?к|услови|правил|"
    r"сложност|равенств|неравенств|зависимост|границ)[а-яё]*",
    re.IGNORECASE,
)
_SENTENCE_SPLIT_RE = re.compile(
    r"(?<!\bсм)(?<!\bср)(?<!\bнапр)(?<!\bт\.е)(?<!\bт\.д)[.!?;]\s+|\n",
    re.IGNORECASE,
)
_PARA_END_PUNCT_RE = re.compile(r"^\s*[:.]\s*$")


class ReportBuildError(Exception):
    """Невозможно собрать отчёт (нет файла слота, битая картинка и т. п.)."""


# --------------------------------------------------------------------------
# Низкоуровневые помощники форматирования
# --------------------------------------------------------------------------


def _set_rfonts(rpr, font: str = FONT_NAME) -> None:
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), font)


def _style_run(
    run,
    *,
    bold: bool | None = None,
    italic: bool | None = None,
    color: str | None = None,
    underline: bool = False,
    size: float = FONT_SIZE_PT,
    font_name: str = FONT_NAME,
) -> None:
    run.font.name = font_name
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color or "000000")
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if underline:
        run.font.underline = True
    rpr = run._r.get_or_add_rPr()
    _set_rfonts(rpr, font=font_name)
    if rpr.find(qn("w:szCs")) is None:
        sz_cs = OxmlElement("w:szCs")
        sz_cs.set(qn("w:val"), str(int(size * 2)))
        rpr.find(qn("w:sz")).addnext(sz_cs)  # порядок схемы: sz, szCs, ..., u


def _add_run(paragraph, text: str, **kwargs: Any):
    run = paragraph.add_run(text)
    _style_run(run, **kwargs)
    return run


def _mark_font(paragraph, size: float = FONT_SIZE_PT, font_name: str = FONT_NAME) -> None:
    """Шрифт знака абзаца (важно для пустых строк ``¶``): TNR 12/14."""
    ppr = paragraph._p.get_or_add_pPr()
    rpr = ppr.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        ppr.append(rpr)
    _set_rfonts(rpr, font=font_name)
    for tag in ("w:sz", "w:szCs"):
        el = rpr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rpr.append(el)
        el.set(qn("w:val"), str(int(size * 2)))


_PPR_AFTER_SUPPRESS_HYPHENS = frozenset(
    {
        "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap",
        "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl",
        "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
    }
)


def _insert_ppr_element(ppr, el, after_tags: frozenset[str]) -> None:
    """Вставить дочерний элемент в ``w:pPr`` в валидном порядке схемы OOXML."""
    for child in ppr:
        if isinstance(child.tag, str) and child.tag.rsplit("}", 1)[-1] in after_tags:
            child.addprevious(el)
            return
    ppr.append(el)


def _set_suppress_auto_hyphens(paragraph) -> None:
    """Запретить автоматические переносы слов в заголовках (п. 3.9 ГУАП)."""
    ppr = paragraph._p.get_or_add_pPr()
    if ppr.find(qn("w:suppressAutoHyphens")) is not None:
        return
    el = OxmlElement("w:suppressAutoHyphens")
    _insert_ppr_element(ppr, el, _PPR_AFTER_SUPPRESS_HYPHENS)


def _set_ppr_outline_level(ppr, level: int | None) -> None:
    """Выставить или удалить ``w:outlineLvl`` на ``w:pPr``."""
    existing = ppr.find(qn("w:outlineLvl"))
    if level is None:
        if existing is not None:
            ppr.remove(existing)
        return
    if existing is None:
        existing = OxmlElement("w:outlineLvl")
        _insert_ppr_element(
            ppr,
            existing,
            frozenset({"divId", "cnfStyle", "rPr", "sectPr", "pPrChange"}),
        )
    existing.set(qn("w:val"), str(int(level)))


def _format_paragraph(
    paragraph,
    *,
    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    left_cm: float = 0.0,
    first_cm: float = 0.0,
    line: float | None = LINE_SPACING,
    keep_next: bool = False,
    keep_together: bool = True,
    page_break_before: bool = False,
    size: float = FONT_SIZE_PT,
    font_name: str = FONT_NAME,
) -> None:
    pf = paragraph.paragraph_format
    pf.alignment = align
    pf.left_indent = Cm(left_cm)
    pf.first_line_indent = Cm(first_cm)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    if line is None:
        pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    else:
        pf.line_spacing = line
    pf.widow_control = True
    pf.keep_together = keep_together
    pf.keep_with_next = keep_next
    if page_break_before:
        pf.page_break_before = True
    _mark_font(paragraph, size=size, font_name=font_name)


def _apply_em_dash(text: str, mode: str = "en_dash") -> str:
    """Обработать тире согласно настройке em_dash_mode."""
    if mode == "en_dash":
        return text.replace("\u2014", "\u2013")
    if mode == "em_dash":
        # Короткое тире между пробелами приводим к длинному «—», диапазоны 2020–2025 не трогаем
        return re.sub(r"(?<=\s)\u2013(?=\s)", "\u2014", text)
    if mode == "hyphen":
        return text.replace("\u2014", "-")
    return text


def _replace_em_dash(text: str) -> str:
    """Обратная совместимость: заменить '—' на '–'."""
    return _apply_em_dash(text, "en_dash")


def _caption_text(
    prefix: str,
    number: str,
    caption: str,
    em_dash_mode: str = "en_dash",
    caption_dash: str = "–",
) -> str:
    clean_caption = _apply_em_dash(caption, em_dash_mode)
    dash = caption_dash if caption_dash in ("–", "—") else "–"
    return f"{prefix} {number} {dash} {clean_caption}" if clean_caption else f"{prefix} {number}"


def _twips_from_cm(cm: float) -> int:
    return int(round(cm / 2.54 * 1440))


# --------------------------------------------------------------------------
# Настройка документа
# --------------------------------------------------------------------------


def _add_field(
    paragraph,
    instruction: str,
    placeholder: str = "",
    *,
    dirty: bool = False,
    size: float = FONT_SIZE_PT,
    font_name: str = FONT_NAME,
) -> None:
    """Сложное поле Word (begin / instrText / separate / текст / end)."""

    def fld(kind: str):
        run = paragraph.add_run()
        _style_run(run, size=size, font_name=font_name)
        el = OxmlElement("w:fldChar")
        el.set(qn("w:fldCharType"), kind)
        if dirty and kind == "begin":
            el.set(qn("w:dirty"), "true")
        run._r.append(el)

    fld("begin")
    run = paragraph.add_run()
    _style_run(run, size=size, font_name=font_name)
    instr = OxmlElement("w:instrText")
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr.text = f" {instruction} "
    run._r.append(instr)
    fld("separate")
    _add_run(paragraph, placeholder, size=size, font_name=font_name)
    fld("end")


def _add_tc_field(
    paragraph,
    entry_text: str,
    *,
    level: int = 1,
    table_id: str = "C",
    size: float = FONT_SIZE_PT,
    font_name: str = FONT_NAME,
) -> None:
    """Поле ``{ TC "entry_text" \\f C \\l 1 }`` для одной строки приложения в TOC.

    В OOXML/MS Word поле ``TC`` является безразделительным (строго ``begin`` ->
    ``instrText`` -> ``end``, без ``separate`` и без result-run) и скрывается
    средствами самого Word; добавлять ``w:vanish`` нельзя, иначе Word игнорирует
    такие поля при построении оглавления ``TOC \\f C``.
    """
    escaped = entry_text.replace("\\", "\\\\").replace('"', '\\"')

    def _tc_run():
        r = paragraph.add_run()
        _style_run(r, size=size, font_name=font_name)
        return r

    r_begin = _tc_run()
    fc_begin = OxmlElement("w:fldChar")
    fc_begin.set(qn("w:fldCharType"), "begin")
    r_begin._r.append(fc_begin)

    r_instr = _tc_run()
    instr = OxmlElement("w:instrText")
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr.text = f' TC "{escaped}" \\f {table_id} \\l {int(level)} '
    r_instr._r.append(instr)

    r_end = _tc_run()
    fc_end = OxmlElement("w:fldChar")
    fc_end.set(qn("w:fldCharType"), "end")
    r_end._r.append(fc_end)


def _setup_section(
    doc: DocxDocument,
    title_page: bool,
    body_font_size: int = FONT_SIZE_PT,
    *,
    margin_top_cm: float = 2.0,
    margin_bottom_cm: float = 2.0,
    margin_left_cm: float = 3.0,
    margin_right_cm: float = 1.5,
    font_name: str = FONT_NAME,
) -> None:
    section = doc.sections[0]
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Cm(margin_top_cm)
    section.bottom_margin = Cm(margin_bottom_cm)
    section.left_margin = Cm(margin_left_cm)
    section.right_margin = Cm(margin_right_cm)
    section.gutter = Cm(0)
    section.different_first_page_header_footer = title_page

    # основной нижний колонтитул: PAGE по центру, TNR 12/14, без точки
    footer = section.footer
    footer.is_linked_to_previous = False
    paragraph = footer.paragraphs[0]
    for child in list(paragraph._p):
        if child.tag != qn("w:pPr"):
            paragraph._p.remove(child)
    _format_paragraph(
        paragraph,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        line=None,
        keep_together=False,
        size=body_font_size,
        font_name=font_name,
    )
    _add_field(paragraph, "PAGE", "2", size=body_font_size, font_name=font_name)

    if title_page:
        first = section.first_page_footer
        first.is_linked_to_previous = False
        for p in first.paragraphs:
            for child in list(p._p):
                if child.tag != qn("w:pPr"):
                    p._p.remove(child)


def _ensure_style(doc: DocxDocument, name: str):
    try:
        return doc.styles[name]
    except KeyError:
        return doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)


def _strip_style_theme_attrs(style, font_name: str) -> None:
    rpr = style.element.get_or_add_rPr()
    _set_rfonts(rpr, font=font_name)
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is not None:
        for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            if rfonts.get(qn(attr)) is not None:
                del rfonts.attrib[qn(attr)]
    color = rpr.find(qn("w:color"))
    if color is not None:
        for attr in ("w:themeColor", "w:themeShade", "w:themeTint"):
            if color.get(qn(attr)) is not None:
                del color.attrib[qn(attr)]


_RPR_AFTER_CAPS = frozenset(
    {
        "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
        "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w",
        "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd",
        "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
        "specVanish", "oMath", "rPrChange",
    }
)


def _set_rpr_caps(rpr, enabled: bool, *, explicit_val: str | None = None) -> None:
    caps = rpr.find(qn("w:caps"))
    if enabled:
        if caps is None:
            caps = OxmlElement("w:caps")
            for child in rpr:
                if isinstance(child.tag, str) and child.tag.rsplit("}", 1)[-1] in _RPR_AFTER_CAPS:
                    child.addprevious(caps)
                    break
            else:
                rpr.append(caps)
        if explicit_val is not None:
            caps.set(qn("w:val"), explicit_val)
    elif caps is not None:
        rpr.remove(caps)


def _set_style_caps(style, enabled: bool) -> None:
    _set_rpr_caps(style.element.get_or_add_rPr(), enabled)


def _set_style_sz_cs(style, size_pt: int) -> None:
    rpr = style.element.get_or_add_rPr()
    sz_cs = rpr.find(qn("w:szCs"))
    if sz_cs is None:
        sz_cs = OxmlElement("w:szCs")
        sz_el = rpr.find(qn("w:sz"))
        if sz_el is not None:
            sz_el.addnext(sz_cs)
        else:
            rpr.append(sz_cs)
    sz_cs.set(qn("w:val"), str(int(size_pt) * 2))


def _configure_para_style(
    style,
    *,
    base_style=None,
    next_style=None,
    font_name: str = FONT_NAME,
    size_pt: int = FONT_SIZE_PT,
    bold: bool | None = False,
    italic: bool | None = False,
    caps: bool = False,
    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    left_twips: int = 0,
    first_line_twips: int = 0,
    space_before_pt: float = 0.0,
    space_after_pt: float = 0.0,
    line_spacing: float | None = LINE_SPACING,
    keep_next: bool = False,
    keep_together: bool = True,
    page_break_before: bool = False,
    suppress_hyphens: bool = False,
    outline_level: int | None = None,
    right_tab_pos_twips: int | None = None,
    left_tab_pos_twips: int | None = None,
) -> None:
    if base_style is not None:
        style.base_style = base_style
    if next_style is not None:
        style.next_paragraph_style = next_style
    style.font.name = font_name
    style.font.size = Pt(size_pt)
    if bold is not None:
        style.font.bold = bold
    if italic is not None:
        style.font.italic = italic
    style.font.color.rgb = RGBColor(0, 0, 0)
    _strip_style_theme_attrs(style, font_name)
    _set_style_sz_cs(style, size_pt)
    _set_style_caps(style, caps)

    pf = style.paragraph_format
    pf.alignment = align
    pf.left_indent = Twips(left_twips)
    pf.first_line_indent = Twips(first_line_twips)
    pf.space_before = Pt(space_before_pt)
    pf.space_after = Pt(space_after_pt)
    if line_spacing is None:
        pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    else:
        pf.line_spacing = line_spacing
    pf.keep_with_next = keep_next
    pf.keep_together = keep_together
    pf.widow_control = True
    pf.page_break_before = page_break_before

    ppr = style.element.get_or_add_pPr()
    existing_sh = ppr.find(qn("w:suppressAutoHyphens"))
    if suppress_hyphens:
        if existing_sh is None:
            _insert_ppr_element(
                ppr,
                OxmlElement("w:suppressAutoHyphens"),
                _PPR_AFTER_SUPPRESS_HYPHENS,
            )
    elif existing_sh is not None:
        ppr.remove(existing_sh)

    _set_ppr_outline_level(ppr, outline_level)

    if right_tab_pos_twips is not None or left_tab_pos_twips is not None:
        existing_tabs = ppr.find(qn("w:tabs"))
        if existing_tabs is not None:
            ppr.remove(existing_tabs)
        tabs = OxmlElement("w:tabs")
        if left_tab_pos_twips is not None:
            left_tab = OxmlElement("w:tab")
            left_tab.set(qn("w:val"), "left")
            left_tab.set(qn("w:leader"), "none")
            left_tab.set(qn("w:pos"), str(int(left_tab_pos_twips)))
            tabs.append(left_tab)
        if right_tab_pos_twips is not None:
            tab = OxmlElement("w:tab")
            tab.set(qn("w:val"), "right")
            tab.set(qn("w:leader"), "dot")
            tab.set(qn("w:pos"), str(int(right_tab_pos_twips)))
            tabs.append(tab)
        _insert_ppr_element(
            ppr,
            tabs,
            frozenset(
                {
                    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
                    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi",
                    "adjustRightInd", "snapToGrid", "spacing", "ind",
                    "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
                    "textDirection", "textAlignment", "textboxTightWrap",
                    "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
                }
            ),
        )


def _ensure_builtin_style(doc: DocxDocument, style_name: str, style_id: str):
    """Создать/найти встроенный стиль Word по styleId или name (без customStyle=1)."""
    name_low = style_name.strip().lower()
    for st in doc.styles:
        if st.style_id == style_id or (st.name or "").strip().lower() == name_low:
            old_id = st.style_id
            if st.element.get(qn("w:customStyle")) is not None:
                del st.element.attrib[qn("w:customStyle")]
            if old_id != style_id:
                st.element.set(qn("w:styleId"), style_id)
                styles_root = doc.styles.element
                for tag in ("w:basedOn", "w:next", "w:link"):
                    for ref in styles_root.iter(qn(tag)):
                        if ref.get(qn("w:val")) == old_id:
                            ref.set(qn("w:val"), style_id)
                for p_st in doc.element.body.iter(qn("w:pStyle")):
                    if p_st.get(qn("w:val")) == old_id:
                        p_st.set(qn("w:val"), style_id)
            return st
    style = doc.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
    el = style.element
    el.set(qn("w:styleId"), style_id)
    if el.get(qn("w:customStyle")) is not None:
        del el.attrib[qn("w:customStyle")]
    return style


def _ensure_builtin_toc_style(doc: DocxDocument, style_name: str, style_id: str):
    """Создать/найти встроенный стиль оглавления Word (toc 1/2/3 -> TOC1/TOC2/TOC3)."""
    return _ensure_builtin_style(doc, style_name, style_id)


def _setup_styles(
    doc: DocxDocument,
    body_font_size: int = FONT_SIZE_PT,
    *,
    options: ReportOptions | None = None,
    text_width_twips: int = TEXT_WIDTH_TWIPS,
) -> dict[str, Any]:
    """Настроить Heading 1/2/3 и (при use_guap_styles=True) официальную карту стилей ГУАП.

    Normal не трогаем, чтобы не сломать форматирование титульного листа.
    """
    opts = options or ReportOptions(body_font_size=body_font_size)
    font_name = opts.font_name or FONT_NAME
    first_line_twips = _twips_from_cm(opts.first_line_indent_cm)
    line_spacing = float(opts.line_spacing or LINE_SPACING)
    suppress_hyphens = bool(opts.suppress_heading_hyphens)
    normal = doc.styles["Normal"]

    for level in (1, 2, 3):
        style = _ensure_style(doc, f"Heading {level}")
        _configure_para_style(
            style,
            base_style=normal,
            next_style=normal,
            font_name=font_name,
            size_pt=body_font_size,
            bold=True,
            italic=False,
            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            left_twips=0,
            first_line_twips=first_line_twips,
            space_before_pt=0.0,
            space_after_pt=0.0,
            line_spacing=line_spacing,
            keep_next=True,
            keep_together=True,
            suppress_hyphens=suppress_hyphens,
            outline_level=level - 1,
        )

    if not opts.use_guap_styles:
        return {}

    names = dict(DEFAULT_STYLE_NAMES)
    if opts.style_names:
        names.update(opts.style_names)

    # В русском MS Word встроенный стиль "Body Text" отображается как «Основной текст».
    # Используем встроенный styleId="BodyText", чтобы не возникала коллизия «Основной текст1».
    raw_body_name = names["body"]
    if raw_body_name.strip().lower() in ("основной текст", "body text"):
        body_style = _ensure_builtin_style(doc, "Body Text", "BodyText")
    else:
        body_style = _ensure_style(doc, raw_body_name)
    _configure_para_style(
        body_style,
        base_style=normal,
        next_style=body_style,
        font_name=font_name,
        size_pt=body_font_size,
        bold=False,
        italic=False,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        left_twips=0,
        first_line_twips=first_line_twips,
        line_spacing=line_spacing,
        outline_level=None,
    )

    styles_map: dict[str, Any] = {"body": body_style}

    for role in ("list_numbered", "list_bulleted", "list_numbered_paren"):
        st = _ensure_style(doc, names[role])
        _configure_para_style(
            st,
            base_style=body_style,
            next_style=st,
            font_name=font_name,
            size_pt=body_font_size,
            bold=False,
            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            left_twips=0,
            first_line_twips=first_line_twips,
            line_spacing=line_spacing,
            outline_level=None,
        )
        styles_map[role] = st

    note_style = _ensure_style(doc, names["note"])
    _configure_para_style(
        note_style,
        base_style=body_style,
        next_style=body_style,
        font_name=font_name,
        size_pt=body_font_size,
        bold=False,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        left_twips=0,
        first_line_twips=first_line_twips,
        space_before_pt=6.0,
        line_spacing=line_spacing,
        outline_level=None,
    )
    styles_map["note"] = note_style

    struct_toc = _ensure_style(doc, names["structural_toc"])
    _configure_para_style(
        struct_toc,
        base_style=normal,
        next_style=body_style,
        font_name=font_name,
        size_pt=body_font_size,
        bold=True,
        caps=True,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        left_twips=0,
        first_line_twips=0,
        space_after_pt=6.0,
        line_spacing=line_spacing,
        keep_next=True,
        keep_together=True,
        page_break_before=True,
        suppress_hyphens=suppress_hyphens,
        outline_level=0,
    )
    styles_map["structural_toc"] = struct_toc

    struct_no_toc = _ensure_style(doc, names["structural_no_toc"])
    _configure_para_style(
        struct_no_toc,
        base_style=normal,
        next_style=body_style,
        font_name=font_name,
        size_pt=body_font_size,
        bold=True,
        caps=True,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        left_twips=0,
        first_line_twips=0,
        space_after_pt=6.0,
        line_spacing=line_spacing,
        keep_next=True,
        keep_together=True,
        page_break_before=True,
        suppress_hyphens=suppress_hyphens,
        outline_level=None,
    )
    styles_map["structural_no_toc"] = struct_no_toc

    h_sec = _ensure_style(doc, names["heading_section"])
    _configure_para_style(
        h_sec,
        base_style=normal,
        next_style=body_style,
        font_name=font_name,
        size_pt=body_font_size,
        bold=True,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        left_twips=0,
        first_line_twips=first_line_twips,
        space_before_pt=0.0,
        space_after_pt=0.0,
        line_spacing=line_spacing,
        keep_next=True,
        keep_together=True,
        page_break_before=bool(opts.section_page_breaks),
        suppress_hyphens=suppress_hyphens,
        outline_level=0,
    )
    styles_map["heading_section"] = h_sec

    h_sub = _ensure_style(doc, names["heading_subsection"])
    _configure_para_style(
        h_sub,
        base_style=normal,
        next_style=body_style,
        font_name=font_name,
        size_pt=body_font_size,
        bold=True,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        left_twips=0,
        first_line_twips=first_line_twips,
        space_before_pt=6.0,
        space_after_pt=0.0,
        line_spacing=line_spacing,
        keep_next=True,
        keep_together=True,
        page_break_before=False,
        suppress_hyphens=suppress_hyphens,
        outline_level=1,
    )
    styles_map["heading_subsection"] = h_sub

    h_item = _ensure_style(doc, names["heading_item"])
    _configure_para_style(
        h_item,
        base_style=normal,
        next_style=body_style,
        font_name=font_name,
        size_pt=body_font_size,
        bold=True,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        left_twips=0,
        first_line_twips=first_line_twips,
        space_before_pt=0.0,
        space_after_pt=0.0,
        line_spacing=line_spacing,
        keep_next=True,
        keep_together=True,
        page_break_before=False,
        suppress_hyphens=suppress_hyphens,
        outline_level=2,
    )
    styles_map["heading_item"] = h_item

    h_app = _ensure_style(doc, names["heading_appendix"])
    _configure_para_style(
        h_app,
        base_style=normal,
        next_style=body_style,
        font_name=font_name,
        size_pt=body_font_size,
        bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        left_twips=0,
        first_line_twips=0,
        space_after_pt=24.0,
        line_spacing=line_spacing,
        keep_next=True,
        keep_together=True,
        page_break_before=True,
        suppress_hyphens=suppress_hyphens,
        outline_level=0,
    )
    styles_map["heading_appendix"] = h_app

    cap_align = (
        WD_ALIGN_PARAGRAPH.LEFT
        if opts.table_caption_align == "left"
        else WD_ALIGN_PARAGRAPH.RIGHT
    )
    tbl_cap = _ensure_style(doc, names["table_caption"])
    _configure_para_style(
        tbl_cap,
        base_style=body_style,
        next_style=body_style,
        font_name=font_name,
        size_pt=body_font_size,
        bold=False,
        align=cap_align,
        left_twips=0,
        first_line_twips=0,
        line_spacing=line_spacing,
        keep_next=True,
        outline_level=None,
    )
    styles_map["table_caption"] = tbl_cap

    tbl_style = _ensure_style(doc, names["table"])
    _configure_para_style(
        tbl_style,
        base_style=normal,
        next_style=tbl_style,
        font_name=font_name,
        size_pt=body_font_size,
        bold=False,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        left_twips=0,
        first_line_twips=0,
        space_after_pt=0.0,
        line_spacing=line_spacing,
        outline_level=None,
    )
    styles_map["table"] = tbl_style

    fig_style = _ensure_style(doc, names["figure"])
    _configure_para_style(
        fig_style,
        base_style=body_style,
        next_style=body_style,
        font_name=font_name,
        size_pt=body_font_size,
        bold=False,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        left_twips=0,
        first_line_twips=0,
        line_spacing=None,
        keep_next=True,
        outline_level=None,
    )
    styles_map["figure"] = fig_style

    fig_cap = _ensure_style(doc, names["figure_caption"])
    _configure_para_style(
        fig_cap,
        base_style=body_style,
        next_style=body_style,
        font_name=font_name,
        size_pt=body_font_size,
        bold=False,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        left_twips=0,
        first_line_twips=0,
        line_spacing=None,
        outline_level=None,
    )
    styles_map["figure_caption"] = fig_cap
    fig_style.next_paragraph_style = fig_cap

    for role, style_id, left_twips, left_tab_twips in (
        ("toc_1", "TOC1", 0, 360),
        ("toc_2", "TOC2", 238, 720),
        ("toc_3", "TOC3", 482, 1140),
    ):
        st_name = names[role]
        if st_name.strip().lower() in ("toc 1", "toc 2", "toc 3"):
            toc_st = _ensure_builtin_toc_style(doc, st_name, style_id)
        else:
            toc_st = _ensure_style(doc, st_name)
        _configure_para_style(
            toc_st,
            base_style=normal,
            next_style=normal,
            font_name=font_name,
            size_pt=body_font_size,
            bold=False,
            align=WD_ALIGN_PARAGRAPH.LEFT,
            left_twips=left_twips,
            first_line_twips=0,
            space_after_pt=5.0,
            line_spacing=None,
            outline_level=None,
            left_tab_pos_twips=left_tab_twips,
            right_tab_pos_twips=text_width_twips,
        )
        styles_map[role] = toc_st

    return styles_map


_SETTINGS_AFTER = (
    "hdrShapeDefaults footnotePr endnotePr compat docVars rsids mathPr attachedSchema "
    "themeFontLang clrSchemeMapping doNotIncludeSubdocsInStats doNotAutoCompressPictures "
    "forceUpgrade captions readModeInkLockDown smartTagType schemaLibrary shapeDefaults "
    "doNotEmbedSmartTags decimalSymbol listSeparator"
).split()


def _enable_update_fields(doc: DocxDocument) -> None:
    settings = doc.settings.element
    existing = settings.find(qn("w:updateFields"))
    if existing is not None:
        existing.set(qn("w:val"), "true")
        return
    el = OxmlElement("w:updateFields")
    el.set(qn("w:val"), "true")
    for child in settings:
        if isinstance(child.tag, str) and child.tag.rsplit("}", 1)[-1] in _SETTINGS_AFTER:
            child.addprevious(el)
            return
    settings.append(el)


# --------------------------------------------------------------------------
# Файлы слотов
# --------------------------------------------------------------------------


def _read_text_file(path: Path) -> str:
    data = path.read_bytes()
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return data.decode("utf-16")
    for enc in ("utf-8-sig", "cp1251"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


def _load_picture_bytes(
    data: bytes,
    source_label: str = "image",
    *,
    max_width_cm: float = MAX_FIG_WIDTH_CM,
    max_height_cm: float = MAX_FIG_HEIGHT_CM,
) -> tuple[io.BytesIO, float, float]:
    """Прочитать картинку из bytes и вписать в текстовую область (только уменьшение)."""
    try:
        with Image.open(io.BytesIO(data)) as im:
            fmt = im.format or ""
            w_px, h_px = im.size
            dpi = im.info.get("dpi") or (96, 96)
            x_dpi = float(dpi[0]) if dpi[0] and float(dpi[0]) > 1 else 96.0
            y_dpi = float(dpi[1]) if dpi[1] and float(dpi[1]) > 1 else x_dpi
            if fmt not in _PIL_NATIVE:
                buf = io.BytesIO()
                im.convert("RGBA" if im.mode in ("RGBA", "LA", "P") else "RGB").save(buf, "PNG")
                data = buf.getvalue()
    except OSError as exc:
        raise ReportBuildError(f"Не удалось прочитать изображение {source_label}: {exc}") from exc
    if w_px <= 0 or h_px <= 0:
        raise ReportBuildError(f"Пустое изображение: {source_label}")
    w_cm = w_px / x_dpi * 2.54
    h_cm = h_px / y_dpi * 2.54
    scale = min(1.0, max_width_cm / w_cm, max_height_cm / h_cm)
    return io.BytesIO(data), w_cm * scale, h_cm * scale


def _load_picture(
    path: Path,
    *,
    max_width_cm: float = MAX_FIG_WIDTH_CM,
    max_height_cm: float = MAX_FIG_HEIGHT_CM,
) -> tuple[io.BytesIO, float, float]:
    """Прочитать картинку и вписать в текстовую область (только уменьшение)."""
    try:
        data = path.read_bytes()
    except OSError as exc:
        raise ReportBuildError(f"Не удалось прочитать изображение {path}: {exc}") from exc
    return _load_picture_bytes(
        data,
        str(path),
        max_width_cm=max_width_cm,
        max_height_cm=max_height_cm,
    )


# --------------------------------------------------------------------------
# Таблицы
# --------------------------------------------------------------------------


def _border_element(tag: str) -> Any:
    el = OxmlElement(tag)
    el.set(qn("w:val"), "single")
    el.set(qn("w:sz"), "4")
    el.set(qn("w:space"), "0")
    el.set(qn("w:color"), "000000")
    return el


def _style_table(table, widths: list[int]) -> None:
    """Ширина 16.5 см, фиксированная раскладка, тонкие чёрные границы, без заливки."""
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    for child in list(tbl_pr):
        tbl_pr.remove(child)
    tbl_w = OxmlElement("w:tblW")
    tbl_w.set(qn("w:w"), str(sum(widths)))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_pr.append(tbl_w)
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        borders.append(_border_element(f"w:{side}"))
    tbl_pr.append(borders)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tbl_pr.append(layout)

    grid = tbl.tblGrid
    for col, width in zip(grid.findall(qn("w:gridCol")), widths):
        col.set(qn("w:w"), str(width))
    for row in table.rows:
        for cell, width in zip(row.cells, widths):
            cell.width = Twips(width)


def _style_borderless_table(table, widths: list[int]) -> None:
    """2-колоночная таблица без видимых рамок (термины/сокращения, по shablon_1.dotx)."""
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    for child in list(tbl_pr):
        tbl_pr.remove(child)
    tbl_w = OxmlElement("w:tblW")
    tbl_w.set(qn("w:w"), str(sum(widths)))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_pr.append(tbl_w)
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "none")
        el.set(qn("w:sz"), "0")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")
        borders.append(el)
    tbl_pr.append(borders)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tbl_pr.append(layout)

    grid = tbl.tblGrid
    for col, width in zip(grid.findall(qn("w:gridCol")), widths):
        col.set(qn("w:w"), str(width))
    for row in table.rows:
        for cell, width in zip(row.cells, widths):
            cell.width = Twips(width)


def _term_column_widths(
    rows: list[list[str]],
    *,
    text_width_twips: int = TEXT_WIDTH_TWIPS,
) -> list[int]:
    """Автоширина 1-й колонки (20%–38% от текстовой области) для терминов и сокращений."""
    max_len = max((len(r[0]) if r else 0 for r in rows), default=6)
    # Примерно ~120 twips на символ при TNR 12/14 пт + запас
    raw_w = max_len * 135 + 320
    lo = int(round(text_width_twips * 0.20))
    hi = int(round(text_width_twips * 0.38))
    col1 = max(lo, min(hi, raw_w))
    return [col1, text_width_twips - col1]


def _column_widths(
    rows: list[list[str]],
    ncols: int,
    *,
    text_width_twips: int = TEXT_WIDTH_TWIPS,
) -> list[int]:
    weights = []
    for c in range(ncols):
        longest = max((len(r[c]) if c < len(r) else 0 for r in rows), default=0)
        weights.append(min(max(longest, 5), 40))
    total = sum(weights) or 1
    widths = [max(int(text_width_twips * w / total), 600) for w in weights]
    widths[-1] += text_width_twips - sum(widths)
    return widths


# --------------------------------------------------------------------------
# Сборщик
# --------------------------------------------------------------------------


class _Builder:
    def __init__(
        self,
        report: ReportDocument,
        doc: DocxDocument,
        assets: Mapping[str, Iterable[str]] | None,
        base_dir: Path | None,
        *,
        start_on_new_page: bool = False,
        mermaid_cache_dir: Path | None = None,
        extra_mermaid_cache_dirs: Sequence[Path] = (),
        styles_map: Mapping[str, Any] | None = None,
        text_width_cm: float = TEXT_WIDTH_CM,
        text_width_twips: int = TEXT_WIDTH_TWIPS,
    ) -> None:
        self.report = report
        self.doc = doc
        self.options = report.options
        raw_fs = getattr(self.options, "body_font_size", FONT_SIZE_PT)
        self.body_font_size: int = int(raw_fs) if int(raw_fs) in (12, 14) else FONT_SIZE_PT
        self.font_name: str = self.options.font_name or FONT_NAME
        self.line_spacing: float = float(self.options.line_spacing or LINE_SPACING)
        self.first_line_cm: float = float(
            self.options.first_line_indent_cm
            if self.options.first_line_indent_cm is not None
            else FIRST_LINE_CM
        )
        self.caption_dash: str = (
            self.options.caption_dash
            if self.options.caption_dash in ("–", "—")
            else "–"
        )
        self.references_title: str = (
            (self.options.references_title or REFERENCES_TITLE).strip()
        )
        self.use_guap_styles: bool = bool(self.options.use_guap_styles)
        self.styles_map: dict[str, Any] = dict(styles_map or {})
        self.text_width_cm: float = float(text_width_cm)
        self.text_width_twips: int = int(text_width_twips)
        self.base_dir = base_dir
        self.mermaid_cache_dir = mermaid_cache_dir or DEFAULT_MERMAID_CACHE_DIR
        self.extra_mermaid_cache_dirs = list(extra_mermaid_cache_dirs)
        self.warnings: list[str] = []
        self.slots: dict[str, AssetSlot] = {s.slot_id: s for s in report.slots}
        self.assets = {k: list(v) for k, v in (assets or {}).items()}
        self.last_kind: str | None = None
        self.last_blank = False
        self._has_content = False
        self._pending_page_break = start_on_new_page
        self.current_section: str | None = None
        self.current_appendix: str | None = None
        self._suppress_next_table_blank = False
        self.figure_counter = 0
        self.table_counter = 0
        self.listing_counter = 0
        self.formula_counter = 0
        self.sec_figure_counter = 0
        self.sec_table_counter = 0
        self.sec_listing_counter = 0
        self.sec_formula_counter = 0
        self.app_figure_counter = 0
        self.app_table_counter = 0
        self.app_listing_counter = 0
        self.app_formula_counter = 0
        self.list_counters: dict[int, int] = {1: 0, 2: 0}
        self.toc_mode = report.options.include_toc
        (
            self._abstract_blocks,
            self._main_blocks,
            self._resolved_appendices,
            self._all_final_blocks,
            self.appendix_label_map,
            self._moved_listing_map,
        ) = self._prepare_layout()
        (
            self.table_num_map,
            self.listing_num_map,
            self.formula_num_map,
            self.figure_num_map,
        ) = self._build_number_maps()
        for old_lnum, new_lnum in self._moved_listing_map.items():
            if old_lnum and old_lnum != new_lnum:
                self.listing_num_map[old_lnum] = new_lnum
        self.anchor_targets: dict[str, tuple[str, str]] = self._build_anchor_targets()
        fn_probe = ReportDocument(
            blocks=self._all_final_blocks,
            footnotes=list(getattr(report, "footnotes", None) or []),
        )
        self.footnote_id_map, self._ordered_footnotes = assign_footnote_numbers(fn_probe)

    # -- состояние ---------------------------------------------------------

    def _style(self, role: str):
        if not self.use_guap_styles:
            return None
        return self.styles_map.get(role)

    def _format_object_number(
        self,
        idx: int,
        *,
        kind: str = "table",
        section_num: str | None = None,
    ) -> str:
        mode = self.options.numbering_mode
        if mode == "by_section":
            if section_num is not None:
                return f"{section_num}.{idx}"
            return str(idx)
        if mode == "by_lab":
            if kind == "figure":
                return str(idx)
            work = (self.report.title.work_number or "1").strip()
            return f"{work}.{idx}"
        return str(idx)

    def _measure_listing_lines(self, block: DocBlock) -> tuple[int | None, str]:
        """Подсчитать строки листинга для автовыноса в приложение (или None, если файл недоступен)."""
        if block.block_type == BlockType.LISTING:
            return count_code_lines(block.text), block.caption.strip()
        if block.block_type == BlockType.EXTERNAL_LISTING:
            files = self._slot_files(block)
            if not files or not files[0].is_file():
                return None, block.caption.strip() or str(block.meta.get("file_hint") or "").strip()
            path = files[0]
            try:
                code = _read_text_file(path)
                line_start = block.meta.get("line_start")
                line_end = block.meta.get("line_end")
                if line_start is not None or line_end is not None:
                    code = slice_code_lines(code, line_start, line_end)
            except (OSError, ValueError):
                return None, block.caption.strip() or path.name
            return count_code_lines(code), block.caption.strip() or path.name
        return None, ""

    def _prepare_layout(
        self,
    ) -> tuple[
        list[DocBlock],
        list[DocBlock],
        list[tuple[str, DocBlock, list[DocBlock]]],
        list[DocBlock],
        dict[str, str],
        dict[str, str],
    ]:
        """Разделить блоки: РЕФЕРАТ -> (СОДЕРЖАНИЕ) -> основная часть -> приложения.

        При ``auto_move_long_code_to_appendix=True`` длинные листинги основной части
        выносятся в общее автоприложение «Листинги исходного кода» после ручных приложений.
        """
        abstract_blocks: list[DocBlock] = []
        main_blocks: list[DocBlock] = []
        appendix_groups: list[tuple[DocBlock, list[DocBlock]]] = []

        blocks = self.report.blocks
        i = 0
        n = len(blocks)
        abstract_captured = False
        while i < n:
            b = blocks[i]
            bt = b.block_type
            if (
                not abstract_captured
                and bt == BlockType.PAGE_BREAK_SECTION
                and b.meta.get("kind") == "abstract"
            ):
                abstract_captured = True
                abstract_blocks.append(b)
                i += 1
                while i < n and blocks[i].block_type not in (
                    BlockType.SECTION,
                    BlockType.SUBSECTION,
                    BlockType.ITEM_HEADING,
                    BlockType.PAGE_BREAK_SECTION,
                    BlockType.APPENDIX,
                ):
                    abstract_blocks.append(blocks[i])
                    i += 1
                continue
            if bt == BlockType.APPENDIX:
                children: list[DocBlock] = []
                i += 1
                while i < n and blocks[i].block_type not in (
                    BlockType.APPENDIX,
                    BlockType.SECTION,
                    BlockType.PAGE_BREAK_SECTION,
                ):
                    children.append(blocks[i])
                    i += 1
                appendix_groups.append((b, children))
                continue
            main_blocks.append(b)
            i += 1

        # Автовынос длинных листингов кода основной части в общее приложение
        moved_listings: list[DocBlock] = []
        moved_info: list[tuple[int, str, str]] = []  # (stub_idx_in_main, old_num, display_name)
        if self.options.auto_move_long_code_to_appendix:
            threshold = int(self.options.code_appendix_line_threshold or 60)
            new_main: list[DocBlock] = []
            for b in main_blocks:
                if b.block_type in (BlockType.LISTING, BlockType.EXTERNAL_LISTING):
                    line_cnt, disp_name = self._measure_listing_lines(b)
                    if line_cnt is not None and line_cnt > threshold:
                        stub = DocBlock(
                            BlockType.PARAGRAPH,
                            text="",
                            meta={"kind": "moved_code_stub"},
                            source_line=b.source_line,
                            source_end_line=b.source_end_line,
                        )
                        moved_info.append((len(new_main), (b.number or "").strip(), disp_name))
                        moved_listings.append(b)
                        new_main.append(stub)
                        continue
                new_main.append(b)
            main_blocks = new_main

        auto_app_idx: int | None = None
        if moved_listings:
            auto_hdr = DocBlock(
                BlockType.APPENDIX,
                text="Листинги исходного кода",
                number="",
                level=1,
                meta={"auto_generated": True, "raw_label": ""},
            )
            auto_app_idx = len(appendix_groups)
            appendix_groups.append((auto_hdr, moved_listings))

        # Назначаем последовательные допустимые обозначения приложений
        resolved_appendices: list[tuple[str, DocBlock, list[DocBlock]]] = []
        app_label_map: dict[str, str] = {}
        for idx, (hdr, children) in enumerate(appendix_groups, start=1):
            final_lbl = appendix_label(idx)
            old_num = (hdr.number or "").strip().upper()
            raw_lbl = str(hdr.meta.get("raw_label") or "").strip().upper()
            if old_num and old_num != final_lbl:
                app_label_map[old_num] = final_lbl
            if raw_lbl and raw_lbl != final_lbl:
                app_label_map[raw_lbl] = final_lbl
            resolved_appendices.append((final_lbl, hdr, children))

        moved_listing_map: dict[str, str] = {}
        if moved_listings and auto_app_idx is not None:
            auto_lbl = resolved_appendices[auto_app_idx][0]
            for local_idx, (stub_idx, old_num, disp_name) in enumerate(moved_info, start=1):
                new_num = f"{auto_lbl}.{local_idx}"
                if old_num and old_num != new_num:
                    moved_listing_map[old_num] = new_num
                if disp_name:
                    stub_text = (
                        f"Полный текст листинга «{disp_name}» приведён в приложении "
                        f"{auto_lbl} (листинг {new_num})."
                    )
                else:
                    stub_text = (
                        f"Полный текст листинга приведён в приложении "
                        f"{auto_lbl} (листинг {new_num})."
                    )
                main_blocks[stub_idx].text = stub_text

        all_final: list[DocBlock] = list(abstract_blocks) + list(main_blocks)
        for _lbl, hdr, children in resolved_appendices:
            all_final.append(hdr)
            all_final.extend(children)

        return (
            abstract_blocks,
            main_blocks,
            resolved_appendices,
            all_final,
            app_label_map,
            moved_listing_map,
        )

    def _build_number_maps(
        self,
    ) -> tuple[dict[str, str], dict[str, str], dict[str, str], dict[str, str]]:
        """Предварительный проход: карты перенумерации old_num -> new_num."""
        table_map: dict[str, str] = {}
        listing_map: dict[str, str] = {}
        formula_map: dict[str, str] = {}
        figure_map: dict[str, str] = {}
        cur_sec: str | None = None
        t_idx = l_idx = f_idx = fig_idx = 0
        sec_t = sec_l = sec_f = sec_fig = 0
        by_section = self.options.numbering_mode == "by_section"

        def _scan_main(blocks: Sequence[DocBlock]) -> None:
            nonlocal cur_sec, t_idx, l_idx, f_idx, fig_idx
            nonlocal sec_t, sec_l, sec_f, sec_fig
            for block in blocks:
                bt = block.block_type
                if bt == BlockType.SECTION:
                    cur_sec = (block.number or "").strip() or None
                    sec_t = sec_l = sec_f = sec_fig = 0
                    continue
                if bt == BlockType.PAGE_BREAK_SECTION:
                    if block.meta.get("kind") in (
                        "abstract",
                        "terms",
                        "abbreviations",
                        "introduction",
                        "conclusions",
                        "references",
                    ):
                        cur_sec = None
                    continue

                old_num = (block.number or "").strip()
                if bt in (BlockType.TABLE, BlockType.EXTERNAL_TABLE):
                    if by_section and cur_sec is not None:
                        sec_t += 1
                        new_num = self._format_object_number(sec_t, kind="table", section_num=cur_sec)
                    else:
                        t_idx += 1
                        new_num = self._format_object_number(t_idx, kind="table")
                    if old_num and old_num != new_num and old_num not in table_map:
                        table_map[old_num] = new_num
                elif bt in (BlockType.LISTING, BlockType.EXTERNAL_LISTING):
                    if by_section and cur_sec is not None:
                        sec_l += 1
                        new_num = self._format_object_number(sec_l, kind="listing", section_num=cur_sec)
                    else:
                        l_idx += 1
                        new_num = self._format_object_number(l_idx, kind="listing")
                    if old_num and old_num != new_num and old_num not in listing_map:
                        listing_map[old_num] = new_num
                elif bt == BlockType.FORMULA_BLOCK and (old_num or get_block_anchor_id(block)):
                    if by_section and cur_sec is not None:
                        sec_f += 1
                        new_num = self._format_object_number(sec_f, kind="formula", section_num=cur_sec)
                    else:
                        f_idx += 1
                        new_num = self._format_object_number(f_idx, kind="formula")
                    if old_num and old_num != new_num and old_num not in formula_map:
                        formula_map[old_num] = new_num
                elif bt in (BlockType.FIGURE, BlockType.FIGURE_GROUP, BlockType.DIAGRAM):
                    if by_section and cur_sec is not None:
                        sec_fig += 1
                        new_num = self._format_object_number(sec_fig, kind="figure", section_num=cur_sec)
                    else:
                        fig_idx += 1
                        new_num = self._format_object_number(fig_idx, kind="figure")
                    if old_num and old_num != new_num and old_num not in figure_map:
                        figure_map[old_num] = new_num

        _scan_main(self._abstract_blocks)
        _scan_main(self._main_blocks)

        # Объекты внутри приложений нумеруются локально (А.1, Б.1, ...) и не сдвигают основную часть.
        for final_lbl, _hdr, children in self._resolved_appendices:
            at = al = af = afig = 0
            for block in children:
                bt = block.block_type
                old_num = (block.number or "").strip()
                if bt in (BlockType.TABLE, BlockType.EXTERNAL_TABLE):
                    at += 1
                    new_num = f"{final_lbl}.{at}"
                    if old_num and old_num != new_num and old_num not in table_map:
                        table_map[old_num] = new_num
                elif bt in (BlockType.LISTING, BlockType.EXTERNAL_LISTING):
                    al += 1
                    new_num = f"{final_lbl}.{al}"
                    if old_num and old_num != new_num and old_num not in listing_map:
                        listing_map[old_num] = new_num
                elif bt == BlockType.FORMULA_BLOCK and (old_num or get_block_anchor_id(block)):
                    af += 1
                    new_num = f"{final_lbl}.{af}"
                    if old_num and old_num != new_num and old_num not in formula_map:
                        formula_map[old_num] = new_num
                elif bt in (BlockType.FIGURE, BlockType.FIGURE_GROUP, BlockType.DIAGRAM):
                    afig += 1
                    new_num = f"{final_lbl}.{afig}"
                    if old_num and old_num != new_num and old_num not in figure_map:
                        figure_map[old_num] = new_num

        return table_map, listing_map, formula_map, figure_map

    def _build_anchor_targets(self) -> dict[str, tuple[str, str]]:
        """Единый финальный проход построения карты ``anchor_id -> (kind, value)``.

        Выполняется ПОСЛЕ ``_prepare_layout()``, поэтому автоматически учитывает
        автовынос длинных листингов кода в приложения, локальную нумерацию
        приложений (``А.1``, ``Б.2``) и режим нумерации ``by_section``/``continuous``/``by_lab``.
        """
        targets: dict[str, tuple[str, str]] = {}
        cur_sec: str | None = None
        t_idx = l_idx = f_idx = fig_idx = 0
        sec_t = sec_l = sec_f = sec_fig = 0
        by_section = self.options.numbering_mode == "by_section"

        def _register(block: DocBlock, value: str) -> None:
            aid = get_block_anchor_id(block)
            kind = block_anchor_kind(block)
            if aid and kind and value and aid not in targets:
                targets[aid] = (kind, value)

        def _scan_main(blocks: Sequence[DocBlock]) -> None:
            nonlocal cur_sec, t_idx, l_idx, f_idx, fig_idx
            nonlocal sec_t, sec_l, sec_f, sec_fig
            for block in blocks:
                bt = block.block_type
                if bt == BlockType.SECTION:
                    cur_sec = (block.number or "").strip() or None
                    sec_t = sec_l = sec_f = sec_fig = 0
                    _register(block, (block.number or "").strip())
                    continue
                if bt in (BlockType.SUBSECTION, BlockType.ITEM_HEADING):
                    _register(block, (block.number or "").strip())
                    continue
                if bt == BlockType.PAGE_BREAK_SECTION:
                    if block.meta.get("kind") in (
                        "abstract",
                        "terms",
                        "abbreviations",
                        "introduction",
                        "conclusions",
                        "references",
                    ):
                        cur_sec = None
                    sp_title = str(block.meta.get("canonical_title") or block.text or "").strip()
                    _register(block, sp_title)
                    continue

                if bt in (BlockType.TABLE, BlockType.EXTERNAL_TABLE):
                    if by_section and cur_sec is not None:
                        sec_t += 1
                        new_num = self._format_object_number(sec_t, kind="table", section_num=cur_sec)
                    else:
                        t_idx += 1
                        new_num = self._format_object_number(t_idx, kind="table")
                    _register(block, new_num)
                elif bt in (BlockType.LISTING, BlockType.EXTERNAL_LISTING):
                    if by_section and cur_sec is not None:
                        sec_l += 1
                        new_num = self._format_object_number(sec_l, kind="listing", section_num=cur_sec)
                    else:
                        l_idx += 1
                        new_num = self._format_object_number(l_idx, kind="listing")
                    _register(block, new_num)
                elif bt == BlockType.FORMULA_BLOCK and (
                    (block.number or "").strip() or get_block_anchor_id(block)
                ):
                    if by_section and cur_sec is not None:
                        sec_f += 1
                        new_num = self._format_object_number(sec_f, kind="formula", section_num=cur_sec)
                    else:
                        f_idx += 1
                        new_num = self._format_object_number(f_idx, kind="formula")
                    _register(block, new_num)
                elif bt in (BlockType.FIGURE, BlockType.FIGURE_GROUP, BlockType.DIAGRAM):
                    if by_section and cur_sec is not None:
                        sec_fig += 1
                        new_num = self._format_object_number(sec_fig, kind="figure", section_num=cur_sec)
                    else:
                        fig_idx += 1
                        new_num = self._format_object_number(fig_idx, kind="figure")
                    _register(block, new_num)

        _scan_main(self._abstract_blocks)
        _scan_main(self._main_blocks)

        for final_lbl, hdr, children in self._resolved_appendices:
            _register(hdr, final_lbl)
            at = al = af = afig = 0
            for block in children:
                bt = block.block_type
                if bt in (BlockType.TABLE, BlockType.EXTERNAL_TABLE):
                    at += 1
                    _register(block, f"{final_lbl}.{at}")
                elif bt in (BlockType.LISTING, BlockType.EXTERNAL_LISTING):
                    al += 1
                    _register(block, f"{final_lbl}.{al}")
                elif bt == BlockType.FORMULA_BLOCK and (
                    (block.number or "").strip() or get_block_anchor_id(block)
                ):
                    af += 1
                    _register(block, f"{final_lbl}.{af}")
                elif bt in (BlockType.FIGURE, BlockType.FIGURE_GROUP, BlockType.DIAGRAM):
                    afig += 1
                    _register(block, f"{final_lbl}.{afig}")

        return targets

    def _rewrite_appendix_refs(self, text: str) -> str:
        if not self.appendix_label_map:
            return text

        def _repl(match: re.Match[str]) -> str:
            labels = _APP_LBL_TOKEN_RE.sub(
                lambda lm: self.appendix_label_map.get(lm.group(0), lm.group(0)),
                match.group("labels"),
            )
            return f"{match.group('prefix')}{labels}"

        return _APPENDIX_REF_RE.sub(_repl, text)

    def _rewrite_object_refs(
        self,
        text: str,
        pattern: re.Pattern[str],
        num_map: dict[str, str],
    ) -> str:
        if not num_map:
            return text

        def _repl(match: re.Match[str]) -> str:
            nums = _REF_NUM_TOKEN_RE.sub(
                lambda nm: num_map.get(nm.group(0), nm.group(0)),
                match.group("nums"),
            )
            return f"{match.group('prefix')}{nums}"

        return pattern.sub(_repl, text)

    def _rewrite_formula_refs(
        self,
        text: str,
        *,
        prefix_before: str = "",
        suffix_after: str = "",
    ) -> str:
        if not self.formula_num_map:
            return text

        def _repl(match: re.Match[str]) -> str:
            old_num = match.group("num")
            new_num = self.formula_num_map.get(old_num)
            if new_num is None:
                return match.group(0)
            if "." in old_num:
                return f"({new_num})"
            before_full = prefix_before + text[: match.start()]
            current_sentence = _SENTENCE_SPLIT_RE.split(before_full)[-1]
            if _FORMULA_CONTEXT_RE.search(current_sentence):
                return f"({new_num})"
            after_full = text[match.end() :] + suffix_after
            if _PARA_END_PUNCT_RE.match(after_full):
                return f"({new_num})"
            return match.group(0)

        return _FORMULA_REF_RE.sub(_repl, text)

    def _rewrite_references(
        self,
        text: str,
        *,
        prefix_before: str = "",
        suffix_after: str = "",
    ) -> str:
        if not (
            self.table_num_map
            or self.listing_num_map
            or self.formula_num_map
            or self.figure_num_map
            or self.appendix_label_map
        ):
            return text
        text = self._rewrite_object_refs(text, _TABLE_REF_RE, self.table_num_map)
        text = self._rewrite_object_refs(text, _LISTING_REF_RE, self.listing_num_map)
        text = self._rewrite_object_refs(text, _FIGURE_REF_RE, self.figure_num_map)
        text = self._rewrite_appendix_refs(text)
        text = self._rewrite_formula_refs(
            text,
            prefix_before=prefix_before,
            suffix_after=suffix_after,
        )
        return text

    def _fix_dashes(self, text: str) -> str:
        return _apply_em_dash(text, self.options.em_dash_mode)

    def _next_object_number(self, kind: str) -> str:
        if self.current_appendix is not None:
            if kind == "table":
                self.app_table_counter += 1
                return f"{self.current_appendix}.{self.app_table_counter}"
            if kind == "listing":
                self.app_listing_counter += 1
                return f"{self.current_appendix}.{self.app_listing_counter}"
            if kind == "formula":
                self.app_formula_counter += 1
                return f"{self.current_appendix}.{self.app_formula_counter}"
            if kind == "figure":
                self.app_figure_counter += 1
                return f"{self.current_appendix}.{self.app_figure_counter}"
            raise ValueError(f"Unknown object kind: {kind}")

        by_section = self.options.numbering_mode == "by_section"
        if by_section and self.current_section is not None:
            if kind == "table":
                self.sec_table_counter += 1
                idx = self.sec_table_counter
            elif kind == "listing":
                self.sec_listing_counter += 1
                idx = self.sec_listing_counter
            elif kind == "formula":
                self.sec_formula_counter += 1
                idx = self.sec_formula_counter
            elif kind == "figure":
                self.sec_figure_counter += 1
                idx = self.sec_figure_counter
            else:
                raise ValueError(f"Unknown object kind: {kind}")
            return self._format_object_number(idx, kind=kind, section_num=self.current_section)

        if kind == "table":
            self.table_counter += 1
            idx = self.table_counter
        elif kind == "listing":
            self.listing_counter += 1
            idx = self.listing_counter
        elif kind == "formula":
            self.formula_counter += 1
            idx = self.formula_counter
        elif kind == "figure":
            self.figure_counter += 1
            idx = self.figure_counter
        else:
            raise ValueError(f"Unknown object kind: {kind}")
        return self._format_object_number(idx, kind=kind)

    def _mark(self, kind: str) -> None:
        self.last_kind = kind
        self.last_blank = kind == "blank"
        if kind not in ("toc", "blank"):
            self._has_content = True
        if kind != "list":
            self.list_counters = {1: 0, 2: 0}

    def _new_paragraph(self):
        p = self.doc.add_paragraph()
        if self._pending_page_break:
            p.paragraph_format.page_break_before = True
            self._pending_page_break = False
        return p

    def _fmt(self, paragraph, **kwargs: Any) -> None:
        kwargs.setdefault("size", self.body_font_size)
        kwargs.setdefault("font_name", self.font_name)
        kwargs.setdefault("line", self.line_spacing)
        _format_paragraph(paragraph, **kwargs)

    def _run(self, paragraph, text: str, **kwargs: Any):
        kwargs.setdefault("size", self.body_font_size)
        kwargs.setdefault("font_name", self.font_name)
        return _add_run(paragraph, text, **kwargs)

    def blank(self) -> None:
        p = self._new_paragraph()
        self._fmt(p, keep_next=False)
        self._mark("blank")

    def _blank_after_block(self) -> None:
        self.blank()

    # -- файлы -------------------------------------------------------------

    def _slot_files(self, block: DocBlock) -> list[Path]:
        files = self.assets.get(block.slot_id)
        if files is None:
            slot = self.slots.get(block.slot_id)
            files = list(slot.files) if slot else []
        result: list[Path] = []
        for f in files:
            path = Path(f)
            if not path.is_absolute() and self.base_dir is not None:
                path = self.base_dir / path
            result.append(path)
        return result

    def _require_files(self, block: DocBlock, what: str) -> list[Path]:
        files = self._slot_files(block)
        if not files:
            raise ReportBuildError(f"Для слота «{block.slot_id}» ({what}) не прикреплён файл.")
        for path in files:
            if not path.is_file():
                raise ReportBuildError(f"Файл слота «{block.slot_id}» не найден: {path}")
        return files

    # -- инлайны -----------------------------------------------------------

    def _add_hyperlink(self, paragraph, url: str, text: str) -> None:
        r_id = paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True)
        link = OxmlElement("w:hyperlink")
        link.set(qn("r:id"), r_id)
        link.set(qn("w:history"), "1")
        run = paragraph.add_run(self._fix_dashes(text))
        _style_run(
            run,
            color=HYPERLINK_COLOR,
            underline=True,
            size=self.body_font_size,
            font_name=self.font_name,
        )
        link.append(run._r)  # переносим run внутрь w:hyperlink
        paragraph._p.append(link)

    def _ensure_footnote_styles(self) -> None:
        """Создать (при необходимости) встроенные стили FootnoteText и FootnoteReference."""
        styles = self.doc.styles
        w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

        def _find_style_by_id(style_id: str):
            for el in styles.element.findall(f"{{{w_ns}}}style"):
                if el.get(f"{{{w_ns}}}styleId") == style_id:
                    return el
            return None

        if _find_style_by_id("FootnoteText") is None:
            st_el = OxmlElement("w:style")
            st_el.set(qn("w:type"), "paragraph")
            st_el.set(qn("w:styleId"), "FootnoteText")
            name_el = OxmlElement("w:name")
            name_el.set(qn("w:val"), "footnote text")
            st_el.append(name_el)
            based = OxmlElement("w:basedOn")
            based.set(qn("w:val"), "Normal")
            st_el.append(based)
            ppr = OxmlElement("w:pPr")
            spacing = OxmlElement("w:spacing")
            spacing.set(qn("w:before"), "0")
            spacing.set(qn("w:after"), "0")
            spacing.set(qn("w:line"), "240")
            spacing.set(qn("w:lineRule"), "auto")
            ppr.append(spacing)
            ind = OxmlElement("w:ind")
            ind.set(qn("w:left"), "0")
            ind.set(qn("w:firstLine"), "0")
            ppr.append(ind)
            jc = OxmlElement("w:jc")
            jc.set(qn("w:val"), "both")
            ppr.append(jc)
            st_el.append(ppr)
            rpr = OxmlElement("w:rPr")
            _set_rfonts(rpr, self.font_name)
            sz = OxmlElement("w:sz")
            sz.set(qn("w:val"), "20")
            rpr.append(sz)
            sz_cs = OxmlElement("w:szCs")
            sz_cs.set(qn("w:val"), "20")
            rpr.append(sz_cs)
            st_el.append(rpr)
            styles.element.append(st_el)

        if _find_style_by_id("FootnoteReference") is None:
            st_el = OxmlElement("w:style")
            st_el.set(qn("w:type"), "character")
            st_el.set(qn("w:styleId"), "FootnoteReference")
            name_el = OxmlElement("w:name")
            name_el.set(qn("w:val"), "footnote reference")
            st_el.append(name_el)
            rpr = OxmlElement("w:rPr")
            _set_rfonts(rpr, self.font_name)
            va = OxmlElement("w:vertAlign")
            va.set(qn("w:val"), "superscript")
            rpr.append(va)
            st_el.append(rpr)
            styles.element.append(st_el)

    def _add_footnote_ref(self, paragraph, num: int) -> None:
        """Вставить нативный ``<w:footnoteReference w:id="N"/>`` со стилем верхнего индекса."""
        r = OxmlElement("w:r")
        rpr = OxmlElement("w:rPr")
        rstyle = OxmlElement("w:rStyle")
        rstyle.set(qn("w:val"), "FootnoteReference")
        rpr.append(rstyle)
        _set_rfonts(rpr, self.font_name)
        va = OxmlElement("w:vertAlign")
        va.set(qn("w:val"), "superscript")
        rpr.append(va)
        r.append(rpr)
        fref = OxmlElement("w:footnoteReference")
        fref.set(qn("w:id"), str(num))
        r.append(fref)
        paragraph._p.append(r)

    def _build_footnote_run_rpr(self, *, italic: bool = False, color_hex: str | None = None, underline: bool = False):
        rpr = OxmlElement("w:rPr")
        _set_rfonts(rpr, self.font_name)
        if italic:
            rpr.append(OxmlElement("w:i"))
            rpr.append(OxmlElement("w:iCs"))
        if color_hex:
            col = OxmlElement("w:color")
            col.set(qn("w:val"), color_hex)
            rpr.append(col)
        if underline:
            u = OxmlElement("w:u")
            u.set(qn("w:val"), "single")
            rpr.append(u)
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), "20")  # 10 пт
        rpr.append(sz)
        sz_cs = OxmlElement("w:szCs")
        sz_cs.set(qn("w:val"), "20")
        rpr.append(sz_cs)
        return rpr

    def _write_footnotes_part(self) -> None:
        """Создать и подключить валидную часть OOXML ``word/footnotes.xml``."""
        if not self._ordered_footnotes:
            return
        self._ensure_footnote_styles()

        w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        xml_ns = "http://www.w3.org/XML/1998/namespace"
        nsmap = {"w": w_ns, "r": r_ns}

        root = etree.Element(f"{{{w_ns}}}footnotes", nsmap=nsmap)

        def _append_separator_node(fn_type: str, fn_id: str, tag: str) -> None:
            fn = etree.SubElement(root, f"{{{w_ns}}}footnote")
            fn.set(f"{{{w_ns}}}type", fn_type)
            fn.set(f"{{{w_ns}}}id", fn_id)
            p = etree.SubElement(fn, f"{{{w_ns}}}p")
            ppr = etree.SubElement(p, f"{{{w_ns}}}pPr")
            sp = etree.SubElement(ppr, f"{{{w_ns}}}spacing")
            sp.set(f"{{{w_ns}}}after", "0")
            sp.set(f"{{{w_ns}}}line", "240")
            sp.set(f"{{{w_ns}}}lineRule", "auto")
            r = etree.SubElement(p, f"{{{w_ns}}}r")
            etree.SubElement(r, f"{{{w_ns}}}{tag}")

        # Обязательные системные разделители для MS Word и LibreOffice
        _append_separator_node("separator", "-1", "separator")
        _append_separator_node("continuationSeparator", "0", "continuationSeparator")

        def _add_fn_text_run(p_el, text: str, *, italic: bool = False) -> None:
            if not text:
                return
            r = etree.SubElement(p_el, f"{{{w_ns}}}r")
            r.append(self._build_footnote_run_rpr(italic=italic))
            t = etree.SubElement(r, f"{{{w_ns}}}t")
            t.set(f"{{{xml_ns}}}space", "preserve")
            t.text = text

        for idx, fn_def in enumerate(self._ordered_footnotes, start=1):
            fn = etree.SubElement(root, f"{{{w_ns}}}footnote")
            fn.set(f"{{{w_ns}}}id", str(idx))
            p = etree.SubElement(fn, f"{{{w_ns}}}p")
            ppr = etree.SubElement(p, f"{{{w_ns}}}pPr")
            ps = etree.SubElement(ppr, f"{{{w_ns}}}pStyle")
            ps.set(f"{{{w_ns}}}val", "FootnoteText")
            sp = etree.SubElement(ppr, f"{{{w_ns}}}spacing")
            sp.set(f"{{{w_ns}}}before", "0")
            sp.set(f"{{{w_ns}}}after", "0")
            sp.set(f"{{{w_ns}}}line", "240")
            sp.set(f"{{{w_ns}}}lineRule", "auto")
            ind = etree.SubElement(ppr, f"{{{w_ns}}}ind")
            ind.set(f"{{{w_ns}}}left", "0")
            ind.set(f"{{{w_ns}}}firstLine", "0")
            jc = etree.SubElement(ppr, f"{{{w_ns}}}jc")
            jc.set(f"{{{w_ns}}}val", "both")

            # Маркер номера сноски в самой сноске
            ref_r = etree.SubElement(p, f"{{{w_ns}}}r")
            ref_rpr = etree.SubElement(ref_r, f"{{{w_ns}}}rPr")
            rs = etree.SubElement(ref_rpr, f"{{{w_ns}}}rStyle")
            rs.set(f"{{{w_ns}}}val", "FootnoteReference")
            _set_rfonts(ref_rpr, self.font_name)
            va = etree.SubElement(ref_rpr, f"{{{w_ns}}}vertAlign")
            va.set(f"{{{w_ns}}}val", "superscript")
            etree.SubElement(ref_r, f"{{{w_ns}}}footnoteRef")

            # Пробел после номера сноски
            _add_fn_text_run(p, " ")

            tokens = [tok.to_dict() for tok in tokenize_inline(fn_def.text)]
            for tok in tokens:
                kind = tok.get("type")
                if kind == "hyperlink":
                    url = str(tok.get("url", ""))
                    label = str(tok.get("text") or url)
                    # Для гиперссылки внутри footnotes.xml оставляем читаемый текст с синим подчёркиванием
                    # (относительный rels footnotes.xml.rels можно добавить при наличии части).
                    r = etree.SubElement(p, f"{{{w_ns}}}r")
                    r.append(self._build_footnote_run_rpr(color_hex="0563C1", underline=True))
                    t = etree.SubElement(r, f"{{{w_ns}}}t")
                    t.set(f"{{{xml_ns}}}space", "preserve")
                    t.text = label
                    if label != url and url:
                        _add_fn_text_run(p, f" ({url})")
                elif kind == "math":
                    render = render_inline_math(str(tok.get("latex", "")))
                    if render.kind == "omml":
                        p.append(render.element)
                    else:
                        _add_fn_text_run(p, render.text)
                else:
                    txt = str(tok.get("text", ""))
                    if not tok.get("code"):
                        txt = self._rewrite_references(txt)
                        if self.anchor_targets:
                            txt = resolve_xrefs(txt, self.anchor_targets)
                        txt = self._fix_dashes(txt)
                    _add_fn_text_run(p, txt, italic=bool(tok.get("italic")))

        xml_bytes = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        existing_rel = None
        for rel in self.doc.part.rels.values():
            if rel.reltype == RT.FOOTNOTES and not rel.is_external:
                existing_rel = rel
                break
        if existing_rel is not None:
            existing_rel.target_part._blob = xml_bytes
        else:
            part = Part(
                PackURI("/word/footnotes.xml"),
                CT.WML_FOOTNOTES,
                xml_bytes,
                self.doc.part.package,
            )
            self.doc.part.relate_to(part, RT.FOOTNOTES)

    def _add_inline_tokens(
        self,
        paragraph,
        tokens: list[dict[str, Any]],
        *,
        bold: bool | None = None,
        rewrite_refs: bool = False,
        resolve_anchors: bool = True,
        allow_footnotes: bool = True,
    ) -> None:
        token_texts: list[str] = []
        if rewrite_refs:
            for tok in tokens:
                kind = tok.get("type")
                if kind == "hyperlink":
                    token_texts.append(tok.get("text") or tok.get("url", ""))
                elif kind == "math":
                    token_texts.append(" [math] ")
                elif tok.get("code"):
                    token_texts.append(" [code] ")
                else:
                    token_texts.append(tok.get("text", ""))

        for idx, tok in enumerate(tokens):
            kind = tok.get("type")
            if kind == "hyperlink":
                self._add_hyperlink(paragraph, tok["url"], tok.get("text") or tok["url"])
            elif kind == "math":
                render = render_inline_math(tok.get("latex", ""))
                if render.kind == "omml":
                    paragraph._p.append(render.element)
                else:
                    self._run(paragraph, render.text, bold=bold)
            else:
                text = tok.get("text", "")
                if not tok.get("code"):
                    if allow_footnotes and self.footnote_id_map and "[^" in text:
                        segments = split_text_and_footnotes(text)
                    else:
                        segments = [("text", text)]
                    for seg_kind, seg_val in segments:
                        if seg_kind == "footnote":
                            fn_num = self.footnote_id_map.get(seg_val)
                            if fn_num is not None:
                                self._add_footnote_ref(paragraph, fn_num)
                            else:
                                self._run(
                                    paragraph,
                                    f"[^{seg_val}]",
                                    italic=True if tok.get("italic") else None,
                                    bold=bold,
                                )
                        else:
                            # Сначала старые ручные ссылки (пока [рис:id] ещё не раскрыт),
                            # затем именованные кросс-ссылки — без двойного переписывания.
                            seg_text = seg_val
                            if rewrite_refs:
                                seg_text = self._rewrite_references(
                                    seg_text,
                                    prefix_before="".join(token_texts[:idx]),
                                    suffix_after="".join(token_texts[idx + 1 :]),
                                )
                            if resolve_anchors and self.anchor_targets:
                                seg_text = resolve_xrefs(seg_text, self.anchor_targets)
                            seg_text = self._fix_dashes(seg_text)
                            self._run(
                                paragraph,
                                seg_text,
                                italic=True if tok.get("italic") else None,
                                bold=bold,
                            )
                else:
                    self._run(
                        paragraph,
                        text,
                        italic=True if tok.get("italic") else None,
                        bold=bold,
                    )

    def _add_inlines(
        self,
        paragraph,
        block: DocBlock,
        *,
        bold: bool | None = None,
        rewrite_refs: bool = False,
        resolve_anchors: bool = True,
    ) -> None:
        tokens = block.meta.get("inlines")
        if not tokens:
            tokens = [{"type": "text", "text": block.text, "italic": False}]
        self._add_inline_tokens(
            paragraph,
            tokens,
            bold=bold,
            rewrite_refs=rewrite_refs,
            resolve_anchors=resolve_anchors,
        )

    def _add_cell_inlines(self, paragraph, raw_text: str) -> None:
        """Разобрать и вставить инлайн-разметку и формулы внутри ячейки таблицы."""
        if not raw_text:
            return
        tokens = [t.to_dict() for t in tokenize_inline(raw_text)]
        if not tokens:
            return
        self._add_inline_tokens(paragraph, tokens)

    # -- заголовки ---------------------------------------------------------

    def _heading_paragraph(
        self,
        text: str,
        level: int,
        *,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_cm: float | None = None,
        page_break_before: bool = False,
        style_role: str | None = None,
    ):
        p = self._new_paragraph()
        if self.use_guap_styles:
            role = style_role or (
                "heading_section" if level == 1
                else "heading_subsection" if level == 2
                else "heading_item"
            )
            st = self._style(role)
            if st is not None:
                p.style = st
        elif self.toc_mode:
            p.style = self.doc.styles[f"Heading {level}"]
        self._fmt(
            p,
            align=align,
            first_cm=self.first_line_cm if first_cm is None else first_cm,
            keep_next=True,
            page_break_before=page_break_before,
        )
        if self.options.suppress_heading_hyphens:
            _set_suppress_auto_hyphens(p)
        run = self._run(p, self._fix_dashes(text), bold=True)
        if self.use_guap_styles and style_role == "structural_toc" and not text.isupper():
            # Убираем унаследованное w:caps со стиля структурного элемента для «Выводы» / «Введение»
            _set_rpr_caps(run._r.get_or_add_rPr(), True, explicit_val="0")
        return p

    def section(self, block: DocBlock, level: int) -> None:
        if level == 1:
            self.current_section = (block.number or "").strip() or None
            self.sec_table_counter = 0
            self.sec_listing_counter = 0
            self.sec_formula_counter = 0
            self.sec_figure_counter = 0
        need_break = (
            level == 1
            and self.options.section_page_breaks
            and self._has_content
        )
        if not need_break and not self.last_blank and self.last_kind in _TEXTISH:
            self.blank()
        text = f"{block.number}\t{block.text}" if block.number else block.text
        self._heading_paragraph(text, level, page_break_before=need_break)
        self._mark("section" if level == 1 else "subsection")

    def special_section(self, block: DocBlock) -> None:
        kind = block.meta.get("kind")
        if kind in (
            "abstract",
            "terms",
            "abbreviations",
            "introduction",
            "conclusions",
            "references",
        ):
            self.current_section = None
        need_break = self._has_content
        if kind == "conclusions":
            if self.options.conclusion_title == CONCLUSIONS_STRICT_TITLE:
                self._heading_paragraph(
                    CONCLUSIONS_STRICT_TITLE,
                    1,
                    align=WD_ALIGN_PARAGRAPH.CENTER,
                    first_cm=0.0,
                    page_break_before=need_break,
                    style_role="structural_toc",
                )
            else:
                self._heading_paragraph(
                    CONCLUSIONS_TITLE,
                    1,
                    page_break_before=need_break,
                    style_role="structural_toc",
                )
        elif kind == "introduction":
            strict = (
                self.options.section_page_breaks
                or self.options.conclusion_title == CONCLUSIONS_STRICT_TITLE
                or block.text.isupper()
            )
            if strict:
                self._heading_paragraph(
                    INTRO_TITLE,
                    1,
                    align=WD_ALIGN_PARAGRAPH.CENTER,
                    first_cm=0.0,
                    page_break_before=need_break,
                    style_role="structural_toc",
                )
            else:
                self._heading_paragraph(
                    block.text,
                    1,
                    page_break_before=need_break,
                    style_role="structural_toc",
                )
        elif kind == "abstract":
            self._heading_paragraph(
                block.meta.get("canonical_title") or "РЕФЕРАТ",
                1,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                first_cm=0.0,
                page_break_before=need_break,
                style_role="structural_no_toc",
            )
        elif kind == "terms":
            self._heading_paragraph(
                block.meta.get("canonical_title") or "ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ",
                1,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                first_cm=0.0,
                page_break_before=need_break,
                style_role="structural_no_toc",
            )
        elif kind == "abbreviations":
            self._heading_paragraph(
                block.meta.get("canonical_title") or "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ",
                1,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                first_cm=0.0,
                page_break_before=need_break,
                style_role="structural_no_toc",
            )
        else:
            self.references_heading(page_break_before=need_break)
        self._mark("section")

    def appendix_heading(self, final_label: str, block: DocBlock) -> None:
        """Заголовок приложения: 2 абзаца в тексте + скрытое поле TC для 1 строки в СОДЕРЖАНИЕ."""
        clean_title = self._fix_dashes((block.text or "").strip().rstrip("."))
        st = self._style("heading_appendix")

        p_label = self._new_paragraph()
        if st is not None:
            p_label.style = st
        self._fmt(
            p_label,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            left_cm=0.0,
            first_cm=0.0,
            keep_next=True,
            keep_together=True,
            page_break_before=True,
        )
        if not clean_title:
            p_label.paragraph_format.space_after = Pt(12)
        if self.options.suppress_heading_hyphens:
            _set_suppress_auto_hyphens(p_label)
        # Скрываем оба абзаца из outline-сбора TOC (outlineLvl=0 остаётся на стиле!).
        _set_ppr_outline_level(p_label._p.get_or_add_pPr(), 9)
        self._run(p_label, f"ПРИЛОЖЕНИЕ {final_label}", bold=True)
        tc_entry = (
            f"ПРИЛОЖЕНИЕ {final_label}. {clean_title}"
            if clean_title
            else f"ПРИЛОЖЕНИЕ {final_label}"
        )
        _add_tc_field(
            p_label,
            tc_entry,
            level=1,
            table_id="C",
            size=self.body_font_size,
            font_name=self.font_name,
        )

        if clean_title:
            p_title = self._new_paragraph()
            if st is not None:
                p_title.style = st
            self._fmt(
                p_title,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                left_cm=0.0,
                first_cm=0.0,
                keep_next=True,
                keep_together=True,
                page_break_before=False,
            )
            # Явно сбрасываем pageBreakBefore, унаследованный от стиля «Заголовок приложения».
            p_title.paragraph_format.page_break_before = False
            p_title.paragraph_format.space_after = Pt(12)
            if self.options.suppress_heading_hyphens:
                _set_suppress_auto_hyphens(p_title)
            _set_ppr_outline_level(p_title._p.get_or_add_pPr(), 9)
            self._run(p_title, clean_title, bold=True)

        self._mark("section")

    def _abstract_counts(self) -> tuple[int, int, int, int]:
        source = self._all_final_blocks
        n_fig = sum(
            1
            for b in source
            if b.block_type in (BlockType.FIGURE, BlockType.FIGURE_GROUP, BlockType.DIAGRAM)
        )
        n_tbl = sum(
            1
            for b in source
            if b.block_type in (BlockType.TABLE, BlockType.EXTERNAL_TABLE)
        )
        n_ref = len(self.report.references) if self.options.include_references else 0
        n_app = sum(
            1
            for b in source
            if b.block_type == BlockType.APPENDIX
            or (
                b.block_type == BlockType.PAGE_BREAK_SECTION
                and b.meta.get("kind") == "appendix"
            )
        )
        return n_fig, n_tbl, n_ref, n_app

    def abstract_stats(self) -> None:
        """Строка количественных показателей отчёта в РЕФЕРАТЕ с полем { NUMPAGES }."""
        n_fig, n_tbl, n_ref, n_app = self._abstract_counts()
        p = self._new_paragraph()
        st = self._style("body")
        if st is not None:
            p.style = st
        self._fmt(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_cm=self.first_line_cm)
        self._run(p, "Отчёт ")
        _add_field(
            p,
            "NUMPAGES",
            "1",
            dirty=True,
            size=self.body_font_size,
            font_name=self.font_name,
        )
        parts = ["с."]
        if n_fig > 0:
            parts.append(f"{n_fig}\u00A0рис.")
        if n_tbl > 0:
            parts.append(f"{n_tbl}\u00A0табл.")
        if n_ref > 0:
            parts.append(f"{n_ref}\u00A0источн.")
        if n_app > 0:
            parts.append(f"{n_app}\u00A0прил.")
        self._run(p, "\u00A0" + ", ".join(parts))
        _enable_update_fields(self.doc)
        self._mark("paragraph")

    def abstract_keywords(self, block: DocBlock) -> None:
        """Строка ключевых слов в РЕФЕРАТЕ (ГОСТ 7.32: прописными, без точки, отдельно)."""
        if not self.last_blank and self.last_kind in _TEXTISH:
            self.blank()
        kw_text = (block.text or "").strip().rstrip(".").upper()
        p = self._new_paragraph()
        st = self._style("body")
        if st is not None:
            p.style = st
        self._fmt(p, align=WD_ALIGN_PARAGRAPH.LEFT, first_cm=0.0)
        self._run(p, kw_text)
        self._mark("paragraph")

    def note(self, block: DocBlock) -> None:
        """Одиночное примечание или нумерованная группа «Примечания» (по shablon_1.dotx)."""
        note_style = self._style("note")
        mode = str(block.meta.get("mode") or "single")
        if mode == "group":
            hdr = self._new_paragraph()
            if note_style is not None:
                hdr.style = note_style
            self._fmt(hdr, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_cm=self.first_line_cm, keep_next=True)
            hdr.paragraph_format.space_before = Pt(6)
            self._run(hdr, "Примечания")
            for idx, item in enumerate(block.items):
                p = self._new_paragraph()
                if note_style is not None:
                    p.style = note_style
                self._fmt(
                    p,
                    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                    left_cm=0.0,
                    first_cm=self.first_line_cm,
                    keep_next=(idx < len(block.items) - 1),
                )
                self._run(p, f"{item.get('index', idx + 1)} ")
                inlines = item.get("inlines") or [{"type": "text", "text": item.get("text", ""), "italic": False}]
                self._add_inline_tokens(p, inlines, rewrite_refs=True)
        else:
            p = self._new_paragraph()
            if note_style is not None:
                p.style = note_style
            self._fmt(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, left_cm=0.0, first_cm=self.first_line_cm)
            p.paragraph_format.space_before = Pt(6)
            self._run(p, f"Примечание {self.caption_dash} ")
            inlines = block.meta.get("inlines") or [{"type": "text", "text": block.text, "italic": False}]
            self._add_inline_tokens(p, inlines, rewrite_refs=True)
        self._mark("note")
        self.blank()

    def term_table(self, block: DocBlock) -> None:
        """2-колоночная таблица без рамок для ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ / ПЕРЕЧЕНЬ СОКРАЩЕНИЙ."""
        rows = [r for r in block.rows if r and (r[0].strip() or (len(r) > 1 and r[1].strip()))]
        if not rows:
            return
        norm_rows = [[r[0].strip(), r[1].strip() if len(r) > 1 else ""] for r in rows]
        table = self.doc.add_table(rows=len(norm_rows), cols=2)
        _style_borderless_table(
            table,
            _term_column_widths(norm_rows, text_width_twips=self.text_width_twips),
        )
        tbl_p_style = self._style("table")
        for r_idx, (term, defn) in enumerate(norm_rows):
            tr_pr = table.rows[r_idx]._tr.get_or_add_trPr()
            tr_pr.append(OxmlElement("w:cantSplit"))
            p_left = table.cell(r_idx, 0).paragraphs[0]
            if tbl_p_style is not None:
                p_left.style = tbl_p_style
            self._fmt(
                p_left,
                align=WD_ALIGN_PARAGRAPH.LEFT,
                line=None,
                keep_together=True,
            )
            self._add_cell_inlines(p_left, term)

            p_right = table.cell(r_idx, 1).paragraphs[0]
            if tbl_p_style is not None:
                p_right.style = tbl_p_style
            self._fmt(
                p_right,
                align=WD_ALIGN_PARAGRAPH.LEFT,
                line=None,
                keep_together=True,
            )
            self._add_cell_inlines(p_right, defn)
        self._mark("table")
        self.blank()

    def references_heading(self, *, page_break_before: bool = True) -> None:
        self._heading_paragraph(
            self.references_title,
            1,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            first_cm=0.0,
            page_break_before=page_break_before,
            style_role="structural_toc",
        )

    # -- текст и списки ----------------------------------------------------

    def paragraph(self, block: DocBlock) -> None:
        p = self._new_paragraph()
        st = self._style("body")
        if st is not None:
            p.style = st
        intro = block.text.rstrip().endswith(":")
        self._fmt(p, first_cm=self.first_line_cm, keep_next=intro)
        rewrite_refs = block.meta.get("kind") != "moved_code_stub"
        self._add_inlines(
            p,
            block,
            rewrite_refs=rewrite_refs,
            resolve_anchors=rewrite_refs,
        )
        self._mark("paragraph")

    def list_item(self, block: DocBlock) -> None:
        level = 2 if block.level >= 2 else 1
        if block.ordered:
            self.list_counters[level] += 1
            index = block.list_index or self.list_counters[level]
            self.list_counters[level] = index
            marker = f"{index})"
            role = "list_numbered_paren"
        else:
            marker = _BULLET_MARKERS.get(self.options.bullet_style, "-")
            role = "list_bulleted"
        if level == 1:
            self.list_counters[2] = 0
        p = self._new_paragraph()
        st = self._style(role)
        if st is not None:
            p.style = st
        self._fmt(
            p,
            left_cm=0.0 if level == 1 else self.first_line_cm,
            first_cm=self.first_line_cm,
        )
        self._run(p, f"{marker}\t")
        self._add_inlines(p, block, rewrite_refs=True)
        self._mark("list")

    def reference_item(self, block: DocBlock) -> None:
        """Запись раздела «СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ» по п. 8.1 правил ГУАП."""
        self.ref_counter += 1
        index = block.list_index if block.ordered and block.list_index else self.ref_counter
        self.ref_counter = index
        p = self._new_paragraph()
        st = self._style("list_numbered")
        if st is not None:
            p.style = st
        self._fmt(
            p,
            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            left_cm=0.0,
            first_cm=self.first_line_cm,
        )
        self._run(p, f"{index}. ")
        self._add_inlines(p, block, rewrite_refs=False, resolve_anchors=False)
        self._mark("list")

    # -- формулы -----------------------------------------------------------

    def formula(self, block: DocBlock) -> None:
        p = self._new_paragraph()
        self._fmt(p)
        if block.number or get_block_anchor_id(block):
            number = self._next_object_number("formula")
            fill_numbered_formula_paragraph(p, block.text, number)
            _mark_font(p, size=self.body_font_size)
        else:
            render = render_block_math(block.text, display=True)
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Cm(0)
            if render.kind == "omml":
                p._p.append(render.element)  # m:oMathPara — центр средствами Word
            else:
                self._run(p, render.text)
        self._mark("formula")

    # -- таблицы -----------------------------------------------------------

    def table(self, block: DocBlock, rows: list[list[str]]) -> None:
        if not rows or not any(rows):
            raise ReportBuildError(f"Таблица {block.number} пуста.")
        ncols = max(len(r) for r in rows)
        rows = [r + [""] * (ncols - len(r)) for r in rows]

        number = self._next_object_number("table")
        cap = self._new_paragraph()
        cap_style = self._style("table_caption")
        if cap_style is not None:
            cap.style = cap_style
        cap_align = (
            WD_ALIGN_PARAGRAPH.LEFT
            if self.options.table_caption_align == "left"
            else WD_ALIGN_PARAGRAPH.RIGHT
        )
        self._fmt(cap, align=cap_align, left_cm=0.0, first_cm=0.0, keep_next=True)
        self._run(
            cap,
            _caption_text(
                "Таблица",
                number,
                block.caption,
                self.options.em_dash_mode,
                self.caption_dash,
            ),
        )

        raw_rows = block.meta.get("raw_rows") if block.block_type == BlockType.TABLE else None
        use_raw = (
            isinstance(raw_rows, list)
            and len(raw_rows) == len(rows)
            and all(isinstance(r, list) for r in raw_rows)
        )

        has_header = bool(block.meta.get("header", True))
        add_col_nums = (
            self.options.table_continuation
            and has_header
            and (len(rows) - 1 > 5)
        )

        total_rows = len(rows) + (1 if add_col_nums else 0)
        table = self.doc.add_table(rows=total_rows, cols=ncols)
        _style_table(table, _column_widths(rows, ncols, text_width_twips=self.text_width_twips))

        tbl_p_style = self._style("table")
        target_row_idx = 0
        for r_idx, row in enumerate(rows):
            tr = table.rows[target_row_idx]._tr
            tr_pr = tr.get_or_add_trPr()
            tr_pr.append(OxmlElement("w:cantSplit"))
            if r_idx == 0 and has_header and self.options.table_continuation:
                tr_pr.append(OxmlElement("w:tblHeader"))
            raw_row = raw_rows[r_idx] if use_raw else None
            for c_idx, value in enumerate(row):
                paragraph = table.cell(target_row_idx, c_idx).paragraphs[0]
                if tbl_p_style is not None:
                    paragraph.style = tbl_p_style
                self._fmt(
                    paragraph,
                    align=WD_ALIGN_PARAGRAPH.LEFT,
                    keep_together=True,
                )
                cell_source = (
                    raw_row[c_idx]
                    if raw_row is not None and c_idx < len(raw_row)
                    else value
                )
                self._add_cell_inlines(paragraph, cell_source)
            target_row_idx += 1

            # Вторая заголовочная строка с номерами столбцов для длинных таблиц (> 5 строк данных)
            if r_idx == 0 and add_col_nums:
                num_tr = table.rows[target_row_idx]._tr
                num_tr_pr = num_tr.get_or_add_trPr()
                num_tr_pr.append(OxmlElement("w:cantSplit"))
                num_tr_pr.append(OxmlElement("w:tblHeader"))
                for c_idx in range(ncols):
                    paragraph = table.cell(target_row_idx, c_idx).paragraphs[0]
                    if tbl_p_style is not None:
                        paragraph.style = tbl_p_style
                    _format_paragraph(
                        paragraph,
                        align=WD_ALIGN_PARAGRAPH.CENTER,
                        line=None,
                        keep_together=True,
                        font_name=self.font_name,
                    )
                    _add_run(paragraph, str(c_idx + 1), size=11, font_name=self.font_name)
                target_row_idx += 1

        # Подтабличные источники/примечания — привязаны к таблице без пустой строки
        table_notes = block.meta.get("notes") or []
        if table_notes:
            note_style = self._style("note")
            for n_idx, note_entry in enumerate(table_notes):
                p = self._new_paragraph()
                if note_style is not None:
                    p.style = note_style
                is_source = note_entry.get("kind") == "source"
                self._fmt(
                    p,
                    align=WD_ALIGN_PARAGRAPH.LEFT if is_source else WD_ALIGN_PARAGRAPH.JUSTIFY,
                    left_cm=0.0,
                    first_cm=0.0 if is_source else self.first_line_cm,
                    keep_next=(n_idx < len(table_notes) - 1),
                )
                prefix = "Источник: " if is_source else f"Примечание {self.caption_dash} "
                self._run(p, prefix)
                inlines = note_entry.get("inlines") or [
                    {"type": "text", "text": note_entry.get("text", ""), "italic": False}
                ]
                self._add_inline_tokens(p, inlines, rewrite_refs=True)

        self._mark("table")
        if not self._suppress_next_table_blank:
            self.blank()
        self._suppress_next_table_blank = False

    def external_table(self, block: DocBlock) -> None:
        files = self._require_files(block, "таблица")
        path = files[0]
        try:
            if path.suffix.lower() in (".xlsx", ".xlsm"):
                rows = load_table_from_xlsx(path)
            else:
                rows = load_table_from_csv(path)
        except (TableImportError, OSError) as exc:
            raise ReportBuildError(f"Не удалось импортировать таблицу {path}: {exc}") from exc
        self.table(block, rows)

    # -- листинги ----------------------------------------------------------

    def listing(self, block: DocBlock, code: str, language: str, filename: str = "") -> None:
        number = self._next_object_number("listing")
        cap = self._new_paragraph()
        cap_style = self._style("table_caption")
        if cap_style is not None:
            cap.style = cap_style
        self._fmt(cap, align=WD_ALIGN_PARAGRAPH.LEFT, keep_next=True)
        self._run(
            cap,
            _caption_text(
                "Листинг",
                number,
                block.caption,
                self.options.em_dash_mode,
                self.caption_dash,
            ),
        )

        table = self.doc.add_table(rows=1, cols=1)
        _style_table(table, [self.text_width_twips])
        fill_cell_with_code(
            table.cell(0, 0),
            code,
            language=language,
            filename=filename,
            highlight=self.options.syntax_highlight,
            soft_wrap=self.options.code_soft_wrap,
            wrap_width=self.options.code_wrap_width,
            code_font=self.options.code_font_name or "Courier New",
            code_size_pt=int(self.options.code_font_size or 10),
        )
        self._mark("listing")
        self.blank()

    def external_listing(self, block: DocBlock) -> None:
        files = self._require_files(block, "листинг")
        path = files[0]
        language = block.language or language_from_path(path)
        code = _read_text_file(path)
        line_start = block.meta.get("line_start")
        line_end = block.meta.get("line_end")
        if line_start is not None or line_end is not None:
            try:
                code = slice_code_lines(code, line_start, line_end)
            except ValueError as exc:
                raise ReportBuildError(
                    f"Некорректный диапазон строк для листинга «{path.name}»: {exc}"
                ) from exc
        self.listing(block, code, language, path.name)

    # -- рисунки -----------------------------------------------------------

    def _emit_figure_note(self, block: DocBlock) -> None:
        """Вывести пояснительный текст (`Подрисуночный текст`) над подписью рисунка."""
        fig_note = block.meta.get("figure_note")
        if not fig_note:
            return
        p = self._new_paragraph()
        cap_style = self._style("figure_caption")
        if cap_style is not None:
            p.style = cap_style
        self._fmt(p, align=WD_ALIGN_PARAGRAPH.CENTER, line=None, keep_next=True)
        inlines = block.meta.get("figure_note_inlines") or [
            {"type": "text", "text": str(fig_note), "italic": False}
        ]
        self._add_inline_tokens(p, inlines, rewrite_refs=True)

    def figure(self, block: DocBlock) -> None:
        files = self._require_files(block, "скриншот")
        many = len(files) > 1
        fig_num = self._next_object_number("figure")
        name = self._fix_dashes(block.caption)
        fig_style = self._style("figure")
        cap_style = self._style("figure_caption")
        for idx, path in enumerate(files, start=1):
            stream, w_cm, h_cm = _load_picture(path, max_width_cm=self.text_width_cm)
            pic = self._new_paragraph()
            if fig_style is not None:
                pic.style = fig_style
            _format_paragraph(
                pic,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                line=None,
                keep_next=True,
                size=self.body_font_size,
                font_name=self.font_name,
            )
            pic.add_run().add_picture(stream, width=Cm(w_cm), height=Cm(h_cm))

            if idx == len(files):
                self._emit_figure_note(block)

            label = _caption_text("Рисунок", fig_num, name, self.options.em_dash_mode, self.caption_dash)
            if many:
                label += f" (часть {idx})"
            cap = self._new_paragraph()
            if cap_style is not None:
                cap.style = cap_style
            self._fmt(cap, align=WD_ALIGN_PARAGRAPH.CENTER, keep_next=True)
            self._run(cap, label)
            self._mark("figure")  # части одного слота склеены без пустой строки
        grouped = block.meta.get("is_grouped", False)
        if not grouped or block.meta.get("group_pos") == "last":
            self.blank()

    def _emit_figure_caption(self, fig_num: str, name: str) -> None:
        label = _caption_text("Рисунок", fig_num, name, self.options.em_dash_mode, self.caption_dash)
        cap = self._new_paragraph()
        cap_style = self._style("figure_caption")
        if cap_style is not None:
            cap.style = cap_style
        self._fmt(cap, align=WD_ALIGN_PARAGRAPH.CENTER, keep_next=False)
        self._run(cap, label)

    def _emit_diagram_placeholder(self, fig_num: str, name: str, notice: str) -> None:
        """Вставить рамку-заглушку 1×1 с пояснением и подписью рисунка (сохраняя нумерацию)."""
        if self._pending_page_break:
            # Переносим page_break на абзац внутри рамки невозможно без лишнего абзаца,
            # поэтому ставим мягкий сброс через первый абзац ячейки после создания таблицы
            pass
        table = self.doc.add_table(rows=1, cols=1)
        _style_table(table, [self.text_width_twips])
        p = table.cell(0, 0).paragraphs[0]
        self._fmt(
            p,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            keep_next=True,
            page_break_before=self._pending_page_break,
        )
        self._pending_page_break = False
        self._run(p, notice, italic=True)
        self._emit_figure_caption(fig_num, name)
        self._mark("figure")

    def diagram(self, block: DocBlock) -> None:
        fig_num = self._next_object_number("figure")
        name = self._fix_dashes(block.caption)
        engine = str(block.meta.get("engine") or block.language or "").lower()

        stream: io.BytesIO | None = None
        w_cm = 0.0
        h_cm = 0.0

        if engine == "gost-flow":
            try:
                png_bytes = render_flowchart_png(
                    block.text,
                    arrow_style=self.options.flowchart_arrow_style,
                    dpi=300,
                )
            except FlowchartSyntaxError as exc:
                raise ReportBuildError(
                    f"Ошибка синтаксиса блок-схемы gost-flow (Рисунок {fig_num}): {exc}"
                ) from exc
            stream, w_cm, h_cm = _load_picture_bytes(
                png_bytes,
                f"gost-flow Рисунок {fig_num}",
                max_width_cm=self.text_width_cm,
            )
        elif engine == "mermaid":
            search_dirs = [self.mermaid_cache_dir, *self.extra_mermaid_cache_dirs]
            cached = find_cached_mermaid_png(block.text, search_dirs)
            png_path: Path | None = cached
            notice: str | None = None
            if png_path is None:
                if self.options.render_mermaid_online:
                    try:
                        png_path = render_mermaid_to_png(
                            block.text,
                            cache_dir=self.mermaid_cache_dir,
                            fallback_cache_dirs=self.extra_mermaid_cache_dirs,
                        )
                    except MermaidRenderError as exc:
                        notice = (
                            f"[Диаграмма Mermaid не отрендерена: {exc} "
                            "Проверьте доступ к сети или замените диаграмму изображением.]"
                        )
                        self.warnings.append(f"Рисунок {fig_num}: {exc}")
                else:
                    notice = (
                        "[Диаграмма Mermaid не отрендерена: включите «Онлайн-рендер диаграмм Mermaid» "
                        "в настройках вкладки 1 или замените блок на изображение.]"
                    )
                    self.warnings.append(
                        f"Рисунок {fig_num} (Mermaid): вставлена заглушка (онлайн-рендер выключен и кэш отсутствует)."
                    )
            if png_path is not None:
                stream, w_cm, h_cm = _load_picture(png_path, max_width_cm=self.text_width_cm)
            else:
                self._emit_diagram_placeholder(fig_num, name, notice or "[Диаграмма Mermaid не отрендерена]")
        else:
            raise ReportBuildError(f"Неподдерживаемый движок диаграммы: {engine}")

        if stream is not None:
            pic = self._new_paragraph()
            fig_style = self._style("figure")
            if fig_style is not None:
                pic.style = fig_style
            _format_paragraph(
                pic,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                line=None,
                keep_next=True,
                size=self.body_font_size,
                font_name=self.font_name,
            )
            pic.add_run().add_picture(stream, width=Cm(w_cm), height=Cm(h_cm))
            self._emit_figure_note(block)
            self._emit_figure_caption(fig_num, name)
            self._mark("figure")

        grouped = block.meta.get("is_grouped", False)
        if not grouped or block.meta.get("group_pos") == "last":
            self.blank()

    # -- оглавление и итоговые разделы -------------------------------------

    def toc(self) -> None:
        title = self._new_paragraph()
        st = self._style("structural_no_toc")
        if st is not None:
            title.style = st
        self._fmt(
            title,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            keep_next=True,
            page_break_before=self._has_content or self._pending_page_break,
        )
        if self.options.suppress_heading_hyphens:
            _set_suppress_auto_hyphens(title)
        self._run(title, TOC_TITLE, bold=True)
        field_p = self._new_paragraph()
        self._fmt(field_p, align=WD_ALIGN_PARAGRAPH.LEFT)
        has_h3 = any(b.block_type == BlockType.ITEM_HEADING for b in self._all_final_blocks)
        levels = "1-3" if (self.use_guap_styles or has_h3) else "1-2"
        if self._resolved_appendices:
            toc_instr = f'TOC \\o "{levels}" \\f C \\h \\z \\u'
        else:
            toc_instr = f'TOC \\o "{levels}" \\h \\z \\u'
        _add_field(
            field_p,
            toc_instr,
            "Нажмите F9 (Обновить поле), чтобы построить содержание.",
            dirty=True,
            size=self.body_font_size,
            font_name=self.font_name,
        )
        _enable_update_fields(self.doc)
        # Следующий блок начнётся с новой страницы через page_break_before
        # (без пустого абзаца ¶ с w:br в самом верху следующей страницы).
        self._pending_page_break = True
        self._mark("toc")

    # -- основной цикл -----------------------------------------------------

    def _run_sequence(
        self,
        blocks: Sequence[DocBlock],
        *,
        include_refs: bool,
        in_abstract_init: bool = False,
    ) -> bool:
        skipping_refs = False
        in_refs = False
        refs_emitted = False
        in_abstract = in_abstract_init
        abstract_has_stats = False
        if in_abstract_init and blocks:
            for nb in blocks[1:]:
                if nb.meta.get("kind") == "abstract_stats":
                    abstract_has_stats = True
                    break
                if nb.block_type == BlockType.PARAGRAPH and re.match(
                    r"^Отч[её]т\b.*\bс\.",
                    nb.text.strip(),
                    re.IGNORECASE,
                ):
                    abstract_has_stats = True
                    break

        for idx, block in enumerate(blocks):
            bt = block.block_type
            if skipping_refs:
                if bt in (BlockType.LIST_ITEM, BlockType.PARAGRAPH):
                    continue
                skipping_refs = False
            if bt == BlockType.PAGE_BREAK_SECTION and block.meta.get("kind") == "references":
                in_abstract = False
                if include_refs:
                    refs_emitted = True
                    in_refs = True
                    self.ref_counter = 0
                    self.special_section(block)
                else:
                    skipping_refs = True
                    in_refs = False
                continue
            if bt in (BlockType.SECTION, BlockType.SUBSECTION, BlockType.ITEM_HEADING, BlockType.PAGE_BREAK_SECTION):
                in_refs = False
                if bt == BlockType.PAGE_BREAK_SECTION and block.meta.get("kind") == "abstract":
                    in_abstract = True
                    if not abstract_has_stats:
                        for k in range(idx + 1, len(blocks)):
                            nb = blocks[k]
                            if nb.block_type in (
                                BlockType.SECTION,
                                BlockType.SUBSECTION,
                                BlockType.ITEM_HEADING,
                                BlockType.PAGE_BREAK_SECTION,
                            ):
                                break
                            if nb.meta.get("kind") == "abstract_stats":
                                abstract_has_stats = True
                                break
                            if nb.block_type == BlockType.PARAGRAPH and re.match(
                                r"^Отч[её]т\b.*\bс\.",
                                nb.text.strip(),
                                re.IGNORECASE,
                            ):
                                abstract_has_stats = True
                                break
                    self.special_section(block)
                    if not abstract_has_stats:
                        self.abstract_stats()
                        abstract_has_stats = True
                    continue
                in_abstract = False
            if in_refs and bt in (BlockType.LIST_ITEM, BlockType.PARAGRAPH):
                self.reference_item(block)
                continue
            if in_abstract and bt == BlockType.PARAGRAPH:
                pkind = block.meta.get("kind")
                if pkind == "abstract_stats":
                    self.abstract_stats()
                    continue
                if pkind == "abstract_keywords":
                    self.abstract_keywords(block)
                    continue
            if bt in (BlockType.TABLE, BlockType.EXTERNAL_TABLE):
                next_b = blocks[idx + 1] if idx + 1 < len(blocks) else None
                self._suppress_next_table_blank = bool(
                    next_b is not None and next_b.block_type == BlockType.NOTE
                )
            self._dispatch(block)
        return refs_emitted

    def run(self) -> None:
        include_refs = self.options.include_references
        self.ref_counter = 0

        # ГОСТ 7.32: Титульник -> РЕФЕРАТ -> СОДЕРЖАНИЕ -> основная часть -> Источники -> Приложения
        if self._abstract_blocks:
            self._run_sequence(self._abstract_blocks, include_refs=include_refs, in_abstract_init=True)
            self._pending_page_break = True

        if self.toc_mode:
            self.toc()

        refs_emitted = self._run_sequence(self._main_blocks, include_refs=include_refs)

        if include_refs and not refs_emitted:
            self.references_heading(page_break_before=self._has_content)
            self._mark("section")
            for ref in self.report.references:
                self.reference_item(
                    DocBlock(BlockType.LIST_ITEM, text=ref, ordered=True, level=1)
                )

        # Все приложения всегда размещаются после СПИСКА ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ (п. 7.7 ГУАП).
        for final_lbl, hdr, children in self._resolved_appendices:
            self.current_appendix = final_lbl
            self.current_section = None
            self.app_figure_counter = 0
            self.app_table_counter = 0
            self.app_listing_counter = 0
            self.app_formula_counter = 0
            self.appendix_heading(final_lbl, hdr)
            self._run_sequence(children, include_refs=False)
        self.current_appendix = None

        if self._ordered_footnotes:
            self._write_footnotes_part()

    def _dispatch(self, block: DocBlock) -> None:
        bt = block.block_type
        if bt == BlockType.SECTION:
            self.section(block, 1)
        elif bt == BlockType.SUBSECTION:
            self.section(block, 2)
        elif bt == BlockType.ITEM_HEADING:
            self.section(block, 3)
        elif bt == BlockType.PAGE_BREAK_SECTION:
            self.special_section(block)
        elif bt == BlockType.PARAGRAPH:
            self.paragraph(block)
        elif bt == BlockType.LIST_ITEM:
            self.list_item(block)
        elif bt == BlockType.NOTE:
            self.note(block)
        elif bt == BlockType.FORMULA_BLOCK:
            self.formula(block)
        elif bt == BlockType.TABLE:
            self.table(block, block.rows)
        elif bt == BlockType.TERM_TABLE:
            self.term_table(block)
        elif bt == BlockType.EXTERNAL_TABLE:
            self.external_table(block)
        elif bt == BlockType.LISTING:
            self.listing(block, block.text, block.language)
        elif bt == BlockType.EXTERNAL_LISTING:
            self.external_listing(block)
        elif bt in (BlockType.FIGURE, BlockType.FIGURE_GROUP):
            self.figure(block)
        elif bt == BlockType.DIAGRAM:
            self.diagram(block)
        else:  # pragma: no cover - защитная ветка для будущих типов
            raise ReportBuildError(f"Неподдерживаемый тип блока: {bt}")


# --------------------------------------------------------------------------
# Публичный API
# --------------------------------------------------------------------------


def _splice_assignment_blank(target_doc: DocxDocument, blank_doc: DocxDocument) -> None:
    """Встроить тело бланка задания в конец ``target_doc`` (чистый переход через ``page_break_before``)."""
    import copy

    body = target_doc.element.body
    sect_pr = body.find(qn("w:sectPr"))

    # Убираем возможные хвостовые пустые абзацы после «Санкт-Петербург <год>» на титульнике,
    # чтобы на 1-й странице не появлялся пустой ¶ или видимый разрыв страницы поверх года.
    while True:
        children = [ch for ch in list(body) if ch.tag != qn("w:sectPr")]
        if not children:
            break
        last_el = children[-1]
        if last_el.tag != qn("w:p"):
            break
        has_text = bool("".join(last_el.itertext()).strip())
        has_drawing = last_el.find(".//" + qn("w:drawing")) is not None
        ppr = last_el.find(qn("w:pPr"))
        has_frame = ppr is not None and ppr.find(qn("w:framePr")) is not None
        if has_text or has_drawing or has_frame:
            break
        body.remove(last_el)

    # Убираем завершающие пустые абзацы у бланка
    elements = [ch for ch in list(blank_doc.element.body) if ch.tag != qn("w:sectPr")]
    while elements and elements[-1].tag == qn("w:p"):
        if "".join(elements[-1].itertext()).strip():
            break
        elements.pop()

    page_break_applied = False
    for el in elements:
        cloned = copy.deepcopy(el)
        # Убираем outlineLvl и Heading-стили, чтобы бланк задания не попал в авто-оглавление
        for ol in list(cloned.findall(".//" + qn("w:outlineLvl"))):
            ol.getparent().remove(ol)
        # Начинаем встроенный бланк с чистого pageBreakBefore на первом абзаце
        if not page_break_applied and cloned.tag == qn("w:p"):
            ppr = cloned.find(qn("w:pPr"))
            if ppr is None:
                ppr = OxmlElement("w:pPr")
                cloned.insert(0, ppr)
            if ppr.find(qn("w:pageBreakBefore")) is None:
                ppr.append(OxmlElement("w:pageBreakBefore"))
            page_break_applied = True
        if sect_pr is not None:
            sect_pr.addprevious(cloned)
        else:
            body.append(cloned)


def build_report_document(
    report: ReportDocument,
    *,
    assets: Mapping[str, Iterable[str]] | None = None,
    base_dir: str | Path | None = None,
    template_path: str | Path | None = None,
    mermaid_cache_dir: str | Path | None = None,
    extra_mermaid_cache_dirs: Sequence[str | Path] = (),
) -> DocxDocument:
    """Собрать ``Document`` отчёта (без сохранения на диск).

    ``assets`` — переопределение файлов слотов ``slot_id -> [пути]``
    (по умолчанию берутся ``AssetSlot.files``). Относительные пути
    разрешаются от ``base_dir``.
    """
    doc_type = getattr(report, "doc_type", "lab") or "lab"
    extra_raw = getattr(report, "extra_meta", None) or {}
    spec = get_doc_type_spec(doc_type)
    extra = parse_extra_meta(extra_raw)

    if report.options.include_title_page:
        custom_title_tpl = ""
        if template_path is None:
            custom_title_tpl = str(
                getattr(report.options, "custom_title_template", "") or ""
            ).strip()
            if not custom_title_tpl:
                prof_id = str(getattr(report.options, "profile_id", "") or "").strip()
                if prof_id and prof_id not in (
                    "guap_lab_12",
                    "guap_gost_14",
                    "guap_humanities_14",
                ):
                    from core.profiles import ProfileManager

                    prof = ProfileManager().get(prof_id)
                    if prof is not None and prof.custom_title_template.strip():
                        custom_title_tpl = prof.custom_title_template.strip()
        doc = build_title_document(
            report.title,
            template_path,
            include_page_break=False,
            header_mode=report.options.title_header_mode,
            doc_type=spec.id,
            extra_meta=extra_raw if custom_title_tpl else extra,
            custom_title_template=custom_title_tpl or None,
        )
    else:
        doc = Document()

    embedded_assignment = False
    if (
        spec.has_assignment_blank
        and extra.include_assignment_blank
        and extra.assignment_blank_mode == "embed"
    ):
        blank_doc = build_assignment_document(spec.id, report.title, extra)
        if blank_doc is not None:
            _splice_assignment_blank(doc, blank_doc)
            embedded_assignment = True

    body_font_size = int(getattr(report.options, "body_font_size", FONT_SIZE_PT) or FONT_SIZE_PT)
    if body_font_size not in (12, 14):
        body_font_size = FONT_SIZE_PT
    opts = report.options
    margin_top_cm = float(getattr(opts, "margin_top_cm", 2.0) or 2.0)
    margin_bottom_cm = float(getattr(opts, "margin_bottom_cm", 2.0) or 2.0)
    margin_left_cm = float(getattr(opts, "margin_left_cm", 3.0) or 3.0)
    margin_right_cm = float(getattr(opts, "margin_right_cm", 1.5) or 1.5)
    font_name = str(getattr(opts, "font_name", FONT_NAME) or FONT_NAME)
    text_width_cm = max(5.0, 21.0 - margin_left_cm - margin_right_cm)
    text_width_twips = _twips_from_cm(text_width_cm)
    _setup_section(
        doc,
        opts.include_title_page,
        body_font_size=body_font_size,
        margin_top_cm=margin_top_cm,
        margin_bottom_cm=margin_bottom_cm,
        margin_left_cm=margin_left_cm,
        margin_right_cm=margin_right_cm,
        font_name=font_name,
    )
    styles_map = _setup_styles(
        doc,
        body_font_size=body_font_size,
        options=opts,
        text_width_twips=text_width_twips,
    )
    builder = _Builder(
        report,
        doc,
        assets,
        Path(base_dir) if base_dir else None,
        start_on_new_page=opts.include_title_page or embedded_assignment,
        mermaid_cache_dir=Path(mermaid_cache_dir) if mermaid_cache_dir else None,
        extra_mermaid_cache_dirs=[Path(d) for d in extra_mermaid_cache_dirs if d],
        styles_map=styles_map,
        text_width_cm=text_width_cm,
        text_width_twips=text_width_twips,
    )
    builder.run()
    return doc


def build_report(
    report: ReportDocument,
    output_path: str | Path,
    *,
    assets: Mapping[str, Iterable[str]] | None = None,
    base_dir: str | Path | None = None,
    template_path: str | Path | None = None,
    mermaid_cache_dir: str | Path | None = None,
    extra_mermaid_cache_dirs: Sequence[str | Path] = (),
) -> Path:
    """Собрать отчёт и сохранить в ``output_path`` (папки создаются)."""
    doc = build_report_document(
        report,
        assets=assets,
        base_dir=base_dir,
        template_path=template_path,
        mermaid_cache_dir=mermaid_cache_dir,
        extra_mermaid_cache_dirs=extra_mermaid_cache_dirs,
    )
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))
    return out


@dataclass
class VkrBundleResult:
    """Итог пакетного экспорта комплекта ВКР в выбранную папку (без PySide6)."""

    output_dir: Path
    main_docx_path: Path
    companion_paths: list[Path]
    created_files: list[tuple[Path, str]]  # (путь, человекочитаемое описание)
    fields_updated: bool = False
    backend_used: str = "none"
    warnings: list[str] = field(default_factory=list)
    pptx_path: Path | None = None


def _describe_companion_path(path: Path) -> str:
    name = path.name
    if name.endswith("_Задание.docx"):
        return "Бланк задания на ВКР"
    if name.endswith("_Отзыв_руководителя.docx"):
        return "Отзыв руководителя на ВКР"
    if name.endswith("_Рецензия.docx"):
        return "Рецензия на ВКР"
    if name.endswith("_Отзыв_организации.docx"):
        return "Отзыв профильной организации"
    return "Сопутствующий документ"


def export_vkr_bundle(
    report: ReportDocument,
    output_dir: str | Path,
    *,
    assets: Mapping[str, Iterable[str]] | None = None,
    base_dir: str | Path | None = None,
    template_path: str | Path | None = None,
    mermaid_cache_dir: str | Path | None = None,
    extra_mermaid_cache_dirs: Sequence[str | Path] = (),
    update_fields: bool = False,
    include_pptx: bool = False,
    presentation_spec: dict[str, Any] | Any | None = None,
    progress_callback=None,
    backend_status=None,
) -> VkrBundleResult:
    """Пакетно собрать комплект ВКР в ``output_dir`` (чистый core/ API, без PySide6).

    Создаёт:
    1. Основную пояснительную записку (``.docx``).
    2. При режиме ``separate`` — отдельный лист задания (``_Задание.docx``).
    3. При включённых флагах — «Отзыв руководителя» и «Рецензию».

    При ``update_fields=True`` обновляет поля (``NUMPAGES`` в ``РЕФЕРАТ`` и
    ``СОДЕРЖАНИЕ``) строго на основном ``.docx`` ПЗ через ``office_backend``.
    """
    target_dir = Path(output_dir)
    target_dir.mkdir(parents=True, exist_ok=True)

    extra = parse_extra_meta(getattr(report, "extra_meta", None) or {})
    main_filename = suggest_output_filename(report.doc_type, report.title, extra)
    main_path = target_dir / main_filename

    if progress_callback is not None:
        progress_callback("Сборка пояснительной записки ВКР...")

    build_report(
        report,
        main_path,
        assets=assets,
        base_dir=base_dir,
        template_path=template_path,
        mermaid_cache_dir=mermaid_cache_dir,
        extra_mermaid_cache_dirs=extra_mermaid_cache_dirs,
    )

    if progress_callback is not None:
        progress_callback("Формирование сопутствующих бланков ВКР...")

    companion_paths = export_companion_blanks(
        report.doc_type,
        report.title,
        extra,
        main_path,
    )

    fields_updated = False
    backend_used = "none"
    warnings: list[str] = []

    if update_fields:
        from core.office_backend import detect_office_backend, postprocess_docx

        status = backend_status if backend_status is not None else detect_office_backend()
        if status.word_available:
            if progress_callback is not None:
                progress_callback("Обновление полей и содержания в MS Word...")
            try:
                pp = postprocess_docx(
                    main_path,
                    report.options,
                    backend_status=status,
                    use_word_postprocess=True,
                    export_pdf=False,
                    status_callback=progress_callback,
                )
                backend_used = pp.backend_used
                fields_updated = bool(pp.toc_updated or pp.backend_used == "word")
                warnings.extend(pp.warnings)
            except Exception as exc:  # noqa: BLE001
                warnings.append(f"Не удалось обновить поля в MS Word: {exc}")
        else:
            warnings.append(
                "MS Word недоступен — поля и содержание основного .docx нужно обновить вручную (Ctrl+A → F9)."
            )

    created_files: list[tuple[Path, str]] = [
        (main_path, "Пояснительная записка (основной .docx)")
    ]
    for cp in companion_paths:
        created_files.append((cp, _describe_companion_path(cp)))

    saved_pptx: Path | None = None
    if include_pptx:
        if progress_callback is not None:
            progress_callback("Сборка фирменной презентации ГУАП (.pptx)...")
        try:
            from core.pptx_builder import build_presentation
            from core.pptx_extractor import (
                extract_markdown_from_report_document,
                spec_from_project_or_extract,
                suggest_presentation_filename,
            )

            md_fallback = extract_markdown_from_report_document(report)
            p_spec = spec_from_project_or_extract(
                presentation_spec=presentation_spec,
                markdown=md_fallback,
                title_data=report.title,
                extra_meta=extra,
                doc_type=report.doc_type,
                assets=assets,
                base_dir=base_dir,
            )
            pptx_target = target_dir / suggest_presentation_filename(report.title)
            saved_pptx = build_presentation(
                p_spec,
                pptx_target,
                base_dir=Path(base_dir) if base_dir is not None else None,
            )
            created_files.append((saved_pptx, "Презентация для защиты (.pptx)"))
        except Exception as exc:  # noqa: BLE001
            warnings.append(f"Не удалось собрать презентацию .pptx: {exc}")

    return VkrBundleResult(
        output_dir=target_dir,
        main_docx_path=main_path,
        companion_paths=companion_paths,
        created_files=created_files,
        fields_updated=fields_updated,
        backend_used=backend_used,
        warnings=warnings,
        pptx_path=saved_pptx,
    )
