"""Сборщик итогового ``.docx`` по правилам ГОСТ/ГУАП (AGENTS.md §3).

Основной вход — :func:`build_report_document` / :func:`build_report`.
Документ стартует с заполненного титульного листа (``build_title_document``),
дальше блоки ``ReportDocument`` преобразуются в абзацы, списки, таблицы,
листинги, рисунки, формулы (OMML) и спецразделы.
"""

from __future__ import annotations

import io
import re
from pathlib import Path
from typing import Any, Iterable, Mapping, Sequence

from docx import Document
from docx.document import Document as DocxDocument
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor, Twips
from PIL import Image

from core.code_highlighter import (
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
from core.models import AssetSlot, BlockType, DocBlock, ReportDocument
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

_REF_NUM_TOKEN_RE = re.compile(r"\d+(?:\.\d+)*")
_REF_NUM_SEQ = (
    r"(?:№\s*)?\d+(?:\.\d+)*"
    r"(?:(?:\s*[-–—]\s*|,\s*(?:(?:и|или)\s+)?|\s+(?:и|или)\s+)\d+(?:\.\d+)*)*"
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
    rf"(?P<prefix>(?<!\w)(?:рисунк[а-яё]*\s+|рис\.\s*))(?P<nums>{_REF_NUM_SEQ})",
    re.IGNORECASE,
)
_FORMULA_REF_RE = re.compile(r"(?<!\w)\((?P<num>\d+(?:\.\d+)*)\)")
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
) -> None:
    run.font.name = FONT_NAME
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color or "000000")
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if underline:
        run.font.underline = True
    rpr = run._r.get_or_add_rPr()
    _set_rfonts(rpr)
    if rpr.find(qn("w:szCs")) is None:
        sz_cs = OxmlElement("w:szCs")
        sz_cs.set(qn("w:val"), str(int(size * 2)))
        rpr.find(qn("w:sz")).addnext(sz_cs)  # порядок схемы: sz, szCs, ..., u


def _add_run(paragraph, text: str, **kwargs: Any):
    run = paragraph.add_run(text)
    _style_run(run, **kwargs)
    return run


def _mark_font(paragraph, size: float = FONT_SIZE_PT) -> None:
    """Шрифт знака абзаца (важно для пустых строк ``¶``): TNR 12/14."""
    ppr = paragraph._p.get_or_add_pPr()
    rpr = ppr.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        ppr.append(rpr)
    _set_rfonts(rpr)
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


def _set_suppress_auto_hyphens(paragraph) -> None:
    """Запретить автоматические переносы слов в заголовках (п. 3.9 ГУАП)."""
    ppr = paragraph._p.get_or_add_pPr()
    if ppr.find(qn("w:suppressAutoHyphens")) is not None:
        return
    el = OxmlElement("w:suppressAutoHyphens")
    for child in ppr:
        if isinstance(child.tag, str) and child.tag.rsplit("}", 1)[-1] in _PPR_AFTER_SUPPRESS_HYPHENS:
            child.addprevious(el)
            return
    ppr.append(el)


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
    _mark_font(paragraph, size=size)


def _apply_em_dash(text: str, mode: str = "en_dash") -> str:
    """Обработать длинное тире '—' (U+2014) согласно настройке em_dash_mode."""
    if mode == "en_dash":
        return text.replace("\u2014", "\u2013")
    if mode == "hyphen":
        return text.replace("\u2014", "-")
    return text


def _replace_em_dash(text: str) -> str:
    """Обратная совместимость: заменить '—' на '–'."""
    return _apply_em_dash(text, "en_dash")


def _caption_text(prefix: str, number: str, caption: str, em_dash_mode: str = "en_dash") -> str:
    clean_caption = _apply_em_dash(caption, em_dash_mode)
    return f"{prefix} {number} – {clean_caption}" if clean_caption else f"{prefix} {number}"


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
) -> None:
    """Сложное поле Word (begin / instrText / separate / текст / end)."""

    def fld(kind: str):
        run = paragraph.add_run()
        _style_run(run, size=size)
        el = OxmlElement("w:fldChar")
        el.set(qn("w:fldCharType"), kind)
        if dirty and kind == "begin":
            el.set(qn("w:dirty"), "true")
        run._r.append(el)

    fld("begin")
    run = paragraph.add_run()
    _style_run(run, size=size)
    instr = OxmlElement("w:instrText")
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr.text = f" {instruction} "
    run._r.append(instr)
    fld("separate")
    _add_run(paragraph, placeholder, size=size)
    fld("end")


def _setup_section(doc: DocxDocument, title_page: bool, body_font_size: int = FONT_SIZE_PT) -> None:
    section = doc.sections[0]
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(3.0)
    section.right_margin = Cm(1.5)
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
    )
    _add_field(paragraph, "PAGE", "2", size=body_font_size)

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


def _setup_styles(doc: DocxDocument, body_font_size: int = FONT_SIZE_PT) -> None:
    """Heading 1/2 строго под TNR 12/14 Bold. Normal не трогаем (титульник)."""
    normal = doc.styles["Normal"]

    for level in (1, 2):
        style = _ensure_style(doc, f"Heading {level}")
        style.base_style = normal
        style.next_paragraph_style = normal
        style.font.name = FONT_NAME
        style.font.size = Pt(body_font_size)
        style.font.bold = True
        style.font.italic = False
        style.font.color.rgb = RGBColor(0, 0, 0)
        rpr = style.element.get_or_add_rPr()
        _set_rfonts(rpr)
        for tag in ("w:rFonts",):
            rfonts = rpr.find(qn(tag))
            for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
                if rfonts is not None and rfonts.get(qn(attr)) is not None:
                    del rfonts.attrib[qn(attr)]
        # убрать темовые цвета, если они были в стиле
        color = rpr.find(qn("w:color"))
        if color is not None:
            for attr in ("w:themeColor", "w:themeShade", "w:themeTint"):
                if color.get(qn(attr)) is not None:
                    del color.attrib[qn(attr)]
        pf = style.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf.left_indent = Cm(0)
        pf.first_line_indent = Cm(FIRST_LINE_CM)
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing = LINE_SPACING
        pf.keep_with_next = True
        pf.keep_together = True
        pf.widow_control = True
        ppr = style.element.get_or_add_pPr()
        outline = ppr.find(qn("w:outlineLvl"))
        if outline is None:
            outline = OxmlElement("w:outlineLvl")
            ppr.append(outline)
        outline.set(qn("w:val"), str(level - 1))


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


def _load_picture_bytes(data: bytes, source_label: str = "image") -> tuple[io.BytesIO, float, float]:
    """Прочитать картинку из bytes и вписать в 16.5×13.5 см (только уменьшение)."""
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
    scale = min(1.0, MAX_FIG_WIDTH_CM / w_cm, MAX_FIG_HEIGHT_CM / h_cm)
    return io.BytesIO(data), w_cm * scale, h_cm * scale


def _load_picture(path: Path) -> tuple[io.BytesIO, float, float]:
    """Прочитать картинку и вписать в 16.5×13.5 см (только уменьшение)."""
    try:
        data = path.read_bytes()
    except OSError as exc:
        raise ReportBuildError(f"Не удалось прочитать изображение {path}: {exc}") from exc
    return _load_picture_bytes(data, str(path))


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


def _column_widths(rows: list[list[str]], ncols: int) -> list[int]:
    weights = []
    for c in range(ncols):
        longest = max((len(r[c]) if c < len(r) else 0 for r in rows), default=0)
        weights.append(min(max(longest, 5), 40))
    total = sum(weights) or 1
    widths = [max(int(TEXT_WIDTH_TWIPS * w / total), 600) for w in weights]
    widths[-1] += TEXT_WIDTH_TWIPS - sum(widths)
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
    ) -> None:
        self.report = report
        self.doc = doc
        self.options = report.options
        raw_fs = getattr(self.options, "body_font_size", FONT_SIZE_PT)
        self.body_font_size: int = int(raw_fs) if int(raw_fs) in (12, 14) else FONT_SIZE_PT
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
        self.figure_counter = 0
        self.table_counter = 0
        self.listing_counter = 0
        self.formula_counter = 0
        self.list_counters: dict[int, int] = {1: 0, 2: 0}
        self.toc_mode = report.options.include_toc
        (
            self.table_num_map,
            self.listing_num_map,
            self.formula_num_map,
            self.figure_num_map,
        ) = self._build_number_maps()

    # -- состояние ---------------------------------------------------------

    def _format_object_number(self, idx: int) -> str:
        if self.options.numbering_mode == "by_lab":
            work = (self.report.title.work_number or "1").strip()
            return f"{work}.{idx}"
        return str(idx)

    def _build_number_maps(
        self,
    ) -> tuple[dict[str, str], dict[str, str], dict[str, str], dict[str, str]]:
        """Предварительный проход: карты перенумерации old_num -> new_num."""
        table_map: dict[str, str] = {}
        listing_map: dict[str, str] = {}
        formula_map: dict[str, str] = {}
        figure_map: dict[str, str] = {}
        t_idx = 0
        l_idx = 0
        f_idx = 0
        fig_idx = 0

        for block in self.report.blocks:
            bt = block.block_type
            old_num = (block.number or "").strip()
            if bt in (BlockType.TABLE, BlockType.EXTERNAL_TABLE):
                t_idx += 1
                new_num = self._format_object_number(t_idx)
                if old_num and old_num != new_num and old_num not in table_map:
                    table_map[old_num] = new_num
            elif bt in (BlockType.LISTING, BlockType.EXTERNAL_LISTING):
                l_idx += 1
                new_num = self._format_object_number(l_idx)
                if old_num and old_num != new_num and old_num not in listing_map:
                    listing_map[old_num] = new_num
            elif bt == BlockType.FORMULA_BLOCK and old_num:
                f_idx += 1
                new_num = self._format_object_number(f_idx)
                if old_num != new_num and old_num not in formula_map:
                    formula_map[old_num] = new_num
            elif bt in (BlockType.FIGURE, BlockType.FIGURE_GROUP, BlockType.DIAGRAM):
                fig_idx += 1
                new_num = str(fig_idx)
                if old_num and old_num != new_num and old_num not in figure_map:
                    figure_map[old_num] = new_num

        return table_map, listing_map, formula_map, figure_map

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
        ):
            return text
        text = self._rewrite_object_refs(text, _TABLE_REF_RE, self.table_num_map)
        text = self._rewrite_object_refs(text, _LISTING_REF_RE, self.listing_num_map)
        text = self._rewrite_object_refs(text, _FIGURE_REF_RE, self.figure_num_map)
        text = self._rewrite_formula_refs(
            text,
            prefix_before=prefix_before,
            suffix_after=suffix_after,
        )
        return text

    def _fix_dashes(self, text: str) -> str:
        return _apply_em_dash(text, self.options.em_dash_mode)

    def _next_object_number(self, kind: str) -> str:
        if kind == "table":
            self.table_counter += 1
            idx = self.table_counter
        elif kind == "listing":
            self.listing_counter += 1
            idx = self.listing_counter
        elif kind == "formula":
            self.formula_counter += 1
            idx = self.formula_counter
        else:
            raise ValueError(f"Unknown object kind: {kind}")
        return self._format_object_number(idx)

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
        _format_paragraph(paragraph, **kwargs)

    def _run(self, paragraph, text: str, **kwargs: Any):
        kwargs.setdefault("size", self.body_font_size)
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
        _style_run(run, color=HYPERLINK_COLOR, underline=True, size=self.body_font_size)
        link.append(run._r)  # переносим run внутрь w:hyperlink
        paragraph._p.append(link)

    def _add_inline_tokens(
        self,
        paragraph,
        tokens: list[dict[str, Any]],
        *,
        bold: bool | None = None,
        rewrite_refs: bool = False,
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
                    if rewrite_refs:
                        text = self._rewrite_references(
                            text,
                            prefix_before="".join(token_texts[:idx]),
                            suffix_after="".join(token_texts[idx + 1 :]),
                        )
                    text = self._fix_dashes(text)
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
    ) -> None:
        tokens = block.meta.get("inlines")
        if not tokens:
            tokens = [{"type": "text", "text": block.text, "italic": False}]
        self._add_inline_tokens(paragraph, tokens, bold=bold, rewrite_refs=rewrite_refs)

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
        first_cm: float = FIRST_LINE_CM,
        page_break_before: bool = False,
    ):
        p = self._new_paragraph()
        if self.toc_mode:
            p.style = self.doc.styles[f"Heading {level}"]
        self._fmt(
            p,
            align=align,
            first_cm=first_cm,
            keep_next=True,
            page_break_before=page_break_before,
        )
        _set_suppress_auto_hyphens(p)
        self._run(p, self._fix_dashes(text), bold=True)
        return p

    def section(self, block: DocBlock, level: int) -> None:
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
        if kind == "conclusions":
            need_break = self._has_content
            if self.options.conclusion_title == CONCLUSIONS_STRICT_TITLE:
                self._heading_paragraph(
                    CONCLUSIONS_STRICT_TITLE,
                    1,
                    align=WD_ALIGN_PARAGRAPH.CENTER,
                    first_cm=0.0,
                    page_break_before=need_break,
                )
            else:
                self._heading_paragraph(
                    CONCLUSIONS_TITLE,
                    1,
                    page_break_before=need_break,
                )
        elif kind == "introduction":
            need_break = self.options.section_page_breaks and self._has_content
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
                )
            else:
                if not need_break and not self.last_blank and self.last_kind in _TEXTISH:
                    self.blank()
                self._heading_paragraph(block.text, 1, page_break_before=need_break)
        else:
            self.references_heading(page_break_before=self._has_content)
        self._mark("section")

    def references_heading(self, *, page_break_before: bool = True) -> None:
        self._heading_paragraph(
            REFERENCES_TITLE,
            1,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            first_cm=0.0,
            page_break_before=page_break_before,
        )

    # -- текст и списки ----------------------------------------------------

    def paragraph(self, block: DocBlock) -> None:
        p = self._new_paragraph()
        intro = block.text.rstrip().endswith(":")
        self._fmt(p, first_cm=FIRST_LINE_CM, keep_next=intro)
        self._add_inlines(p, block, rewrite_refs=True)
        self._mark("paragraph")

    def list_item(self, block: DocBlock) -> None:
        level = 2 if block.level >= 2 else 1
        if block.ordered:
            self.list_counters[level] += 1
            index = block.list_index or self.list_counters[level]
            self.list_counters[level] = index
            marker = f"{index})"
        else:
            marker = _BULLET_MARKERS.get(self.options.bullet_style, "-")
        if level == 1:
            self.list_counters[2] = 0
        p = self._new_paragraph()
        self._fmt(
            p,
            left_cm=0.0 if level == 1 else FIRST_LINE_CM,
            first_cm=FIRST_LINE_CM,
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
        self._fmt(
            p,
            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            left_cm=0.0,
            first_cm=FIRST_LINE_CM,
        )
        self._run(p, f"{index}. ")
        self._add_inlines(p, block, rewrite_refs=False)
        self._mark("list")

    # -- формулы -----------------------------------------------------------

    def formula(self, block: DocBlock) -> None:
        p = self._new_paragraph()
        self._fmt(p)
        if block.number:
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
        cap_align = (
            WD_ALIGN_PARAGRAPH.LEFT
            if self.options.table_caption_align == "left"
            else WD_ALIGN_PARAGRAPH.RIGHT
        )
        self._fmt(cap, align=cap_align, left_cm=0.0, first_cm=0.0, keep_next=True)
        self._run(cap, _caption_text("Таблица", number, block.caption, self.options.em_dash_mode))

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
        _style_table(table, _column_widths(rows, ncols))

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
                    _format_paragraph(
                        paragraph,
                        align=WD_ALIGN_PARAGRAPH.CENTER,
                        line=None,
                        keep_together=True,
                    )
                    _add_run(paragraph, str(c_idx + 1), size=11)
                target_row_idx += 1

        self._mark("table")
        self.blank()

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
        self._fmt(cap, align=WD_ALIGN_PARAGRAPH.LEFT, keep_next=True)
        self._run(cap, _caption_text("Листинг", number, block.caption, self.options.em_dash_mode))

        table = self.doc.add_table(rows=1, cols=1)
        _style_table(table, [TEXT_WIDTH_TWIPS])
        fill_cell_with_code(
            table.cell(0, 0),
            code,
            language=language,
            filename=filename,
            highlight=self.options.syntax_highlight,
            soft_wrap=self.options.code_soft_wrap,
            wrap_width=self.options.code_wrap_width,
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

    def figure(self, block: DocBlock) -> None:
        files = self._require_files(block, "скриншот")
        many = len(files) > 1
        self.figure_counter += 1
        fig_num = self.figure_counter
        name = self._fix_dashes(block.caption)
        for idx, path in enumerate(files, start=1):
            stream, w_cm, h_cm = _load_picture(path)
            pic = self._new_paragraph()
            _format_paragraph(
                pic,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                line=None,
                keep_next=True,
            )
            pic.add_run().add_picture(stream, width=Cm(w_cm), height=Cm(h_cm))

            label = f"Рисунок {fig_num}"
            if name:
                label += f" – {name}"
            if many:
                label += f" (часть {idx})"
            cap = self._new_paragraph()
            self._fmt(cap, align=WD_ALIGN_PARAGRAPH.CENTER, keep_next=True)
            self._run(cap, label)
            self._mark("figure")  # части одного слота склеены без пустой строки
        grouped = block.meta.get("is_grouped", False)
        if not grouped or block.meta.get("group_pos") == "last":
            self.blank()

    def _emit_figure_caption(self, fig_num: int, name: str) -> None:
        label = f"Рисунок {fig_num}"
        if name:
            label += f" – {name}"
        cap = self._new_paragraph()
        self._fmt(cap, align=WD_ALIGN_PARAGRAPH.CENTER, keep_next=False)
        self._run(cap, label)

    def _emit_diagram_placeholder(self, fig_num: int, name: str, notice: str) -> None:
        """Вставить рамку-заглушку 1×1 с пояснением и подписью рисунка (сохраняя нумерацию)."""
        if self._pending_page_break:
            # Переносим page_break на абзац внутри рамки невозможно без лишнего абзаца,
            # поэтому ставим мягкий сброс через первый абзац ячейки после создания таблицы
            pass
        table = self.doc.add_table(rows=1, cols=1)
        _style_table(table, [TEXT_WIDTH_TWIPS])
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
        self.figure_counter += 1
        fig_num = self.figure_counter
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
            stream, w_cm, h_cm = _load_picture_bytes(png_bytes, f"gost-flow Рисунок {fig_num}")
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
                stream, w_cm, h_cm = _load_picture(png_path)
            else:
                self._emit_diagram_placeholder(fig_num, name, notice or "[Диаграмма Mermaid не отрендерена]")
        else:
            raise ReportBuildError(f"Неподдерживаемый движок диаграммы: {engine}")

        if stream is not None:
            pic = self._new_paragraph()
            _format_paragraph(
                pic,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                line=None,
                keep_next=True,
            )
            pic.add_run().add_picture(stream, width=Cm(w_cm), height=Cm(h_cm))
            self._emit_figure_caption(fig_num, name)
            self._mark("figure")

        grouped = block.meta.get("is_grouped", False)
        if not grouped or block.meta.get("group_pos") == "last":
            self.blank()

    # -- оглавление и итоговые разделы -------------------------------------

    def toc(self) -> None:
        title = self._new_paragraph()
        self._fmt(title, align=WD_ALIGN_PARAGRAPH.CENTER, keep_next=True)
        _set_suppress_auto_hyphens(title)
        self._run(title, TOC_TITLE, bold=True)
        field_p = self._new_paragraph()
        self._fmt(field_p, align=WD_ALIGN_PARAGRAPH.LEFT)
        _add_field(
            field_p,
            'TOC \\o "1-2" \\h \\z \\u',
            "Нажмите F9 (Обновить поле), чтобы построить содержание.",
            dirty=True,
            size=self.body_font_size,
        )
        _enable_update_fields(self.doc)
        # Следующий блок начнётся с новой страницы через page_break_before
        # (без пустого абзаца ¶ с w:br в самом верху следующей страницы).
        self._pending_page_break = True
        self._mark("toc")

    # -- основной цикл -----------------------------------------------------

    def run(self) -> None:
        if self.toc_mode:
            self.toc()

        include_refs = self.options.include_references
        skipping_refs = False
        in_refs = False
        refs_emitted = False
        self.ref_counter = 0

        for block in self.report.blocks:
            bt = block.block_type
            if skipping_refs:
                if bt in (BlockType.LIST_ITEM, BlockType.PARAGRAPH):
                    continue
                skipping_refs = False
            if bt == BlockType.PAGE_BREAK_SECTION and block.meta.get("kind") == "references":
                if include_refs:
                    refs_emitted = True
                    in_refs = True
                    self.ref_counter = 0
                    self.special_section(block)
                else:
                    skipping_refs = True
                    in_refs = False
                continue
            if bt in (BlockType.SECTION, BlockType.SUBSECTION, BlockType.PAGE_BREAK_SECTION):
                in_refs = False
            if in_refs and bt in (BlockType.LIST_ITEM, BlockType.PARAGRAPH):
                self.reference_item(block)
                continue
            self._dispatch(block)

        if include_refs and not refs_emitted:
            self.references_heading(page_break_before=self._has_content)
            self._mark("section")
            for ref in self.report.references:
                self.reference_item(
                    DocBlock(BlockType.LIST_ITEM, text=ref, ordered=True, level=1)
                )

    def _dispatch(self, block: DocBlock) -> None:
        bt = block.block_type
        if bt == BlockType.SECTION:
            self.section(block, 1)
        elif bt == BlockType.SUBSECTION:
            self.section(block, 2)
        elif bt == BlockType.PAGE_BREAK_SECTION:
            self.special_section(block)
        elif bt == BlockType.PARAGRAPH:
            self.paragraph(block)
        elif bt == BlockType.LIST_ITEM:
            self.list_item(block)
        elif bt == BlockType.FORMULA_BLOCK:
            self.formula(block)
        elif bt == BlockType.TABLE:
            self.table(block, block.rows)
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


def build_report_document(
    report: ReportDocument,
    *,
    assets: Mapping[str, Iterable[str]] | None = None,
    base_dir: str | Path | None = None,
    template_path: str | Path = DEFAULT_TEMPLATE_PATH,
    mermaid_cache_dir: str | Path | None = None,
    extra_mermaid_cache_dirs: Sequence[str | Path] = (),
) -> DocxDocument:
    """Собрать ``Document`` отчёта (без сохранения на диск).

    ``assets`` — переопределение файлов слотов ``slot_id -> [пути]``
    (по умолчанию берутся ``AssetSlot.files``). Относительные пути
    разрешаются от ``base_dir``.
    """
    if report.options.include_title_page:
        doc = build_title_document(
            report.title,
            template_path,
            include_page_break=False,
            header_mode=report.options.title_header_mode,
        )
    else:
        doc = Document()
    body_font_size = int(getattr(report.options, "body_font_size", FONT_SIZE_PT) or FONT_SIZE_PT)
    if body_font_size not in (12, 14):
        body_font_size = FONT_SIZE_PT
    _setup_section(doc, report.options.include_title_page, body_font_size=body_font_size)
    _setup_styles(doc, body_font_size=body_font_size)
    builder = _Builder(
        report,
        doc,
        assets,
        Path(base_dir) if base_dir else None,
        start_on_new_page=report.options.include_title_page,
        mermaid_cache_dir=Path(mermaid_cache_dir) if mermaid_cache_dir else None,
        extra_mermaid_cache_dirs=[Path(d) for d in extra_mermaid_cache_dirs if d],
    )
    builder.run()
    return doc


def build_report(
    report: ReportDocument,
    output_path: str | Path,
    *,
    assets: Mapping[str, Iterable[str]] | None = None,
    base_dir: str | Path | None = None,
    template_path: str | Path = DEFAULT_TEMPLATE_PATH,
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
