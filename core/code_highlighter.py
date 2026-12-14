"""Подсветка синтаксиса для листингов Word (AGENTS.md §3.7).

Код превращается в ОДИН абзац внутри ячейки таблицы 1×1:
Courier New 10 пт, одинарный интервал, переносы строк через ``<w:br/>``,
цветные runs без фоновой заливки (палитра рассчитана на белую бумагу).
"""

from __future__ import annotations

from pathlib import Path
from typing import Iterator

from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from pygments.lexer import Lexer
from pygments.lexers import TextLexer, get_lexer_by_name, get_lexer_for_filename
from pygments.token import (
    Comment,
    Error,
    Generic,
    Keyword,
    Name,
    Number,
    Operator,
    String,
)
from pygments.util import ClassNotFound

CODE_FONT = "Courier New"
CODE_SIZE_PT = 10
TAB_AS_SPACES = 4

# Светлая палитра, читаемая на белой бумаге (RRGGBB). Порядок: от частных к общим.
PALETTE: list[tuple[object, str]] = [
    (Comment.Preproc, "7F6A00"),
    (Comment, "5F7F5F"),  # серо-зелёные комментарии
    (String.Doc, "5F7F5F"),
    (String, "1B6E1B"),  # тёмно-зелёные строки
    (Number, "1A4FD6"),  # синие числа
    (Keyword.Type, "0B5C8E"),
    (Keyword.Constant, "00008B"),
    (Keyword, "00008B"),  # тёмно-синие ключевые слова
    (Name.Decorator, "7A3E9D"),
    (Name.Builtin, "7A3E9D"),
    (Name.Function, "7A4A00"),
    (Name.Class, "7A4A00"),
    (Name.Exception, "A01010"),
    (Name.Tag, "00008B"),
    (Name.Attribute, "7A4A00"),
    (Operator.Word, "00008B"),
    (Generic.Deleted, "A01010"),
    (Generic.Inserted, "1B6E1B"),
    (Error, "A01010"),
]
DEFAULT_COLOR = "000000"


def color_for_token(token_type: object) -> str:
    """Цвет (RRGGBB) для типа токена Pygments; по умолчанию чёрный."""
    for ttype, color in PALETTE:
        if token_type in ttype:  # type: ignore[operator]
            return color
    return DEFAULT_COLOR


def get_lexer(language: str = "", filename: str = "", code: str = "") -> Lexer:
    """Выбрать лексер: язык -> расширение файла -> ``TextLexer``."""
    if language:
        try:
            return get_lexer_by_name(language.strip().lower())
        except ClassNotFound:
            pass
    if filename:
        try:
            return get_lexer_for_filename(filename, code or None)
        except ClassNotFound:
            pass
    return TextLexer()


def iter_highlighted(
    code: str, language: str = "", filename: str = "", highlight: bool = True
) -> Iterator[tuple[str, str]]:
    """Итератор ``(текст, цвет RRGGBB)`` с нормализованными переводами строк."""
    code = code.replace("\r\n", "\n").replace("\r", "\n").replace("\t", " " * TAB_AS_SPACES)
    code = code.rstrip("\n")
    if not highlight:
        yield code, DEFAULT_COLOR
        return
    lexer = get_lexer(language, filename, code)
    lexer.stripnl = False
    lexer.ensurenl = False
    for ttype, value in lexer.get_tokens(code):
        if not value:
            continue
        yield value, color_for_token(ttype)


def _style_code_run(run, color: str) -> None:
    run.font.name = CODE_FONT
    run.font.size = Pt(CODE_SIZE_PT)
    run.font.color.rgb = RGBColor.from_string(color)
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    for attr in ("w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), CODE_FONT)
    sz_cs = rpr.find(qn("w:szCs"))
    if sz_cs is None:
        sz_cs = OxmlElement("w:szCs")
        rpr.find(qn("w:sz")).addnext(sz_cs)
    sz_cs.set(qn("w:val"), str(CODE_SIZE_PT * 2))


def _add_text(paragraph, text: str, color: str) -> None:
    """Добавить текст одним run; ``\\n`` -> ``<w:br/>``; пробелы сохраняются."""
    parts = text.split("\n")
    for idx, part in enumerate(parts):
        if idx > 0:
            br_run = paragraph.add_run()
            _style_code_run(br_run, DEFAULT_COLOR)
            br_run._r.append(OxmlElement("w:br"))
        if part:
            run = paragraph.add_run()
            _style_code_run(run, color)
            t = OxmlElement("w:t")
            t.text = part
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            run._r.append(t)


def format_code_paragraph(paragraph) -> None:
    """Параметры абзаца листинга: слева, одинарный интервал, без отступов."""
    pf = paragraph.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf.left_indent = Pt(0)
    pf.first_line_indent = Pt(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    pf.keep_together = False
    pf.keep_with_next = False
    pf.widow_control = False
    # шрифт знака абзаца — тоже Courier New 10, чтобы не раздувать высоту строки
    ppr = paragraph._p.get_or_add_pPr()
    rpr = ppr.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        ppr.append(rpr)
    for tag in ("w:rFonts", "w:sz", "w:szCs"):
        old = rpr.find(qn(tag))
        if old is not None:
            rpr.remove(old)
    rfonts = OxmlElement("w:rFonts")
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), CODE_FONT)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(CODE_SIZE_PT * 2))
    sz_cs = OxmlElement("w:szCs")
    sz_cs.set(qn("w:val"), str(CODE_SIZE_PT * 2))
    rpr.extend([rfonts, sz, sz_cs])


def fill_cell_with_code(
    cell,
    code: str,
    language: str = "",
    filename: str = "",
    highlight: bool = True,
) -> None:
    """Заполнить ячейку 1×1 кодом одним абзацем (без хвостового переноса)."""
    paragraph = cell.paragraphs[0]
    for run in list(paragraph.runs):
        run._r.getparent().remove(run._r)
    format_code_paragraph(paragraph)
    for text, color in iter_highlighted(code, language, filename, highlight):
        _add_text(paragraph, text, color)


def language_from_path(path: str | Path) -> str:
    """Имя лексера Pygments по расширению файла (пусто, если не найден)."""
    try:
        return get_lexer_for_filename(str(path)).aliases[0]
    except (ClassNotFound, IndexError):
        return ""
