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
DEFAULT_CODE_WRAP_WIDTH = 86
_WRAP_DELIMITERS = frozenset(",;()[]{}.=+-*/:")


def validate_line_range(
    total_lines: int | None,
    line_start: int | None,
    line_end: int | None,
) -> str | None:
    """Проверить 1-based включительный диапазон строк. Возвращает текст ошибки или None."""
    if line_start is None and line_end is None:
        return None
    if line_start is not None and line_start < 1:
        return f"начальная строка ({line_start}) должна быть не меньше 1"
    if line_end is not None and line_end < 1:
        return f"конечная строка ({line_end}) должна быть не меньше 1"
    if line_start is not None and line_end is not None and line_start > line_end:
        return f"начальная строка ({line_start}) больше конечной ({line_end})"
    if total_lines is not None:
        if total_lines == 0:
            return "файл пуст (0 строк)"
        if line_start is not None and line_start > total_lines:
            return f"начальная строка ({line_start}) превышает число строк файла ({total_lines})"
        if line_end is not None and line_end > total_lines:
            return f"конечная строка ({line_end}) превышает число строк файла ({total_lines})"
    return None


def count_code_lines(code: str) -> int:
    """Подсчитать количество строк в тексте исходного файла (1-based)."""
    if not code:
        return 0
    normalized = code.replace("\r\n", "\n").replace("\r", "\n")
    lines = normalized.split("\n")
    if lines and lines[-1] == "":
        lines.pop()
    return len(lines)


def slice_code_lines(
    code: str,
    line_start: int | None = None,
    line_end: int | None = None,
) -> str:
    """Вырезать 1-based включительный диапазон строк из исходного текста."""
    if line_start is None and line_end is None:
        return code
    normalized = code.replace("\r\n", "\n").replace("\r", "\n")
    lines = normalized.split("\n")
    if lines and lines[-1] == "":
        lines.pop()
    err = validate_line_range(len(lines), line_start, line_end)
    if err is not None:
        raise ValueError(err)
    start_idx = (line_start - 1) if line_start is not None else 0
    end_idx = line_end if line_end is not None else len(lines)
    return "\n".join(lines[start_idx:end_idx])


def _wrap_single_line(line: str, max_width: int) -> list[str]:
    """Мягко перенести одну строку кода длиной > max_width с отступом продолжения."""
    if len(line) <= max_width:
        return [line]

    base_indent = len(line) - len(line.lstrip(" "))
    cont_indent_len = min(base_indent + TAB_AS_SPACES, max(0, max_width - 20))
    cont_prefix = " " * cont_indent_len

    result: list[str] = []
    remaining = line
    first = True

    while True:
        prefix = "" if first else cont_prefix
        avail = max_width - len(prefix)
        if avail < 10:
            avail = max_width
            prefix = ""
        if len(remaining) <= avail:
            result.append(prefix + remaining)
            break

        chunk = remaining[:avail]
        min_pos = max(1, avail // 3)

        # 1. Ищем последний пробел для чистого переноса
        cut = chunk.rfind(" ")
        if cut >= min_pos:
            head = remaining[:cut].rstrip(" ")
            tail = remaining[cut + 1 :].lstrip(" ")
            if head:
                result.append(prefix + head)
                remaining = tail
                first = False
                if not remaining:
                    break
                continue

        # 2. Ищем последний разделитель кода (после него оставляем на текущей строке)
        delim_cut = -1
        for idx in range(len(chunk) - 1, min_pos - 1, -1):
            if chunk[idx] in _WRAP_DELIMITERS:
                delim_cut = idx + 1
                break
        if delim_cut > 0 and delim_cut < len(remaining):
            result.append(prefix + remaining[:delim_cut])
            remaining = remaining[delim_cut:].lstrip(" ")
            first = False
            if not remaining:
                break
            continue

        # 3. Жёсткий перенос по границе
        result.append(prefix + chunk)
        remaining = remaining[avail:]
        first = False
        if not remaining:
            break

    return result


def soft_wrap_code(code: str, max_width: int = DEFAULT_CODE_WRAP_WIDTH) -> str:
    """Применить мягкий перенос длинных строк ко всему листингу."""
    if max_width < 20:
        return code
    normalized = code.replace("\r\n", "\n").replace("\r", "\n").replace("\t", " " * TAB_AS_SPACES)
    out: list[str] = []
    for line in normalized.split("\n"):
        out.extend(_wrap_single_line(line, max_width))
    return "\n".join(out)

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
    code: str,
    language: str = "",
    filename: str = "",
    highlight: bool = True,
    *,
    soft_wrap: bool = False,
    wrap_width: int = DEFAULT_CODE_WRAP_WIDTH,
) -> Iterator[tuple[str, str]]:
    """Итератор ``(текст, цвет RRGGBB)`` с нормализованными переводами строк."""
    code = code.replace("\r\n", "\n").replace("\r", "\n").replace("\t", " " * TAB_AS_SPACES)
    code = code.rstrip("\n")
    if soft_wrap and wrap_width > 0:
        code = soft_wrap_code(code, wrap_width)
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


def _style_code_run(
    run,
    color: str,
    *,
    code_font: str = CODE_FONT,
    code_size_pt: int = CODE_SIZE_PT,
) -> None:
    run.font.name = code_font
    run.font.size = Pt(code_size_pt)
    run.font.color.rgb = RGBColor.from_string(color)
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    for attr in ("w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), code_font)
    sz_cs = rpr.find(qn("w:szCs"))
    if sz_cs is None:
        sz_cs = OxmlElement("w:szCs")
        rpr.find(qn("w:sz")).addnext(sz_cs)
    sz_cs.set(qn("w:val"), str(int(code_size_pt) * 2))


def _add_text(
    paragraph,
    text: str,
    color: str,
    *,
    code_font: str = CODE_FONT,
    code_size_pt: int = CODE_SIZE_PT,
) -> None:
    """Добавить текст одним run; ``\\n`` -> ``<w:br/>``; пробелы сохраняются."""
    parts = text.split("\n")
    for idx, part in enumerate(parts):
        if idx > 0:
            br_run = paragraph.add_run()
            _style_code_run(
                br_run,
                DEFAULT_COLOR,
                code_font=code_font,
                code_size_pt=code_size_pt,
            )
            br_run._r.append(OxmlElement("w:br"))
        if part:
            run = paragraph.add_run()
            _style_code_run(
                run,
                color,
                code_font=code_font,
                code_size_pt=code_size_pt,
            )
            t = OxmlElement("w:t")
            t.text = part
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            run._r.append(t)


def format_code_paragraph(
    paragraph,
    *,
    code_font: str = CODE_FONT,
    code_size_pt: int = CODE_SIZE_PT,
) -> None:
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
        rfonts.set(qn(attr), code_font)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(code_size_pt) * 2))
    sz_cs = OxmlElement("w:szCs")
    sz_cs.set(qn("w:val"), str(int(code_size_pt) * 2))
    rpr.extend([rfonts, sz, sz_cs])


def fill_cell_with_code(
    cell,
    code: str,
    language: str = "",
    filename: str = "",
    highlight: bool = True,
    *,
    soft_wrap: bool = False,
    wrap_width: int = DEFAULT_CODE_WRAP_WIDTH,
    code_font: str = CODE_FONT,
    code_size_pt: int = CODE_SIZE_PT,
) -> None:
    """Заполнить ячейку 1×1 кодом одним абзацем (без хвостового переноса)."""
    paragraph = cell.paragraphs[0]
    for run in list(paragraph.runs):
        run._r.getparent().remove(run._r)
    format_code_paragraph(
        paragraph,
        code_font=code_font,
        code_size_pt=code_size_pt,
    )
    for text, color in iter_highlighted(
        code,
        language,
        filename,
        highlight,
        soft_wrap=soft_wrap,
        wrap_width=wrap_width,
    ):
        _add_text(
            paragraph,
            text,
            color,
            code_font=code_font,
            code_size_pt=code_size_pt,
        )


def language_from_path(path: str | Path) -> str:
    """Имя лексера Pygments по расширению файла (пусто, если не найден)."""
    try:
        return get_lexer_for_filename(str(path)).aliases[0]
    except (ClassNotFound, IndexError):
        return ""
