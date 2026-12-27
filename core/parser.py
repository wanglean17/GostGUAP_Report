"""Разбор Markdown-отчёта (вывод ИИ) в ReportDocument.

Соглашения по блокам (`DocBlock`):

* SECTION / SUBSECTION / ITEM_HEADING — ``number`` + ``text`` (уровни 1 / 2 / 3).
* PAGE_BREAK_SECTION (SpecialSection) — ``meta["kind"]`` =
  ``abstract`` | ``terms`` | ``abbreviations`` | ``introduction`` | ``conclusions`` | ``references``.
* PARAGRAPH / LIST_ITEM — ``text`` (плоский текст) и ``meta["inlines"]`` (токены).
  LIST_ITEM: ``level`` 1|2, ``ordered``, ``list_index``.
* NOTE — одиночное примечание (``meta["mode"]="single"``) или группа «Примечания»
  (``meta["mode"]="group"``, ``items=[{"index", "text", "inlines"}]``).
* TABLE — ``number``, ``caption`` (только название), ``rows`` (первая строка — шапка),
  необязательно ``meta["notes"]`` (подтабличные источники/примечания).
  Если подпись не найдена: номер ``{work}.{idx}``, ``caption=""``, ``meta["auto_caption"]=True``.
* TERM_TABLE — 2-колоночная таблица без рамок для терминов или сокращений
  (``meta["kind"] = "terms" | "abbreviations"``), отсортирована кириллица → латиница.
* LISTING — ``number``, ``caption``, ``language``, ``text`` (код).
* FIGURE — слот скриншота: ``slot_id``, ``number``, ``caption``,
  ``meta["hint"]`` (подсказка «Что должно быть на скриншоте»), ``meta["is_grouped"]``.
* EXTERNAL_LISTING / EXTERNAL_TABLE — слоты внешних файлов/таблиц.
* FORMULA_BLOCK — ``text`` (LaTeX), ``number`` (``X.Y`` без скобок, если есть).

Метки ``[ВСТАВИТЬ ...]`` и подсказки в ``text`` блоков не попадают для слотов.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any

from core.cross_refs import extract_anchor_id
from core.footnotes import extract_footnote_definitions
from core.models import (
    APPENDIX_FORBIDDEN_LABELS,
    AssetSlot,
    BlockType,
    DocBlock,
    ReportDocument,
    TitleData,
    appendix_label,
)

# --------------------------------------------------------------------------
# Инлайн-токены
# --------------------------------------------------------------------------


@dataclass
class TextToken:
    text: str
    italic: bool = False
    code: bool = False

    def to_dict(self) -> dict[str, Any]:
        data: dict[str, Any] = {"type": "text", "text": self.text, "italic": self.italic}
        if self.code:
            data["code"] = True
        return data


@dataclass
class HyperlinkToken:
    text: str
    url: str

    def to_dict(self) -> dict[str, Any]:
        return {"type": "hyperlink", "text": self.text, "url": self.url}


@dataclass
class InlineMathToken:
    latex: str

    def to_dict(self) -> dict[str, Any]:
        return {"type": "math", "latex": self.latex}


InlineToken = TextToken | HyperlinkToken | InlineMathToken

_INLINE_RE = re.compile(
    r"""
    (?P<link>\[(?P<ltext>[^\]\n]+)\]\((?P<lurl>[^)\s]+)\))
  | (?P<math>(?<![\\$])\$(?![\s$])(?P<mbody>[^$\n]+?)(?<![\s\\])\$(?!\$))
  | (?P<code>`(?P<cbody>[^`\n]+)`)
  | (?P<bold>(?:\*\*|__)(?P<bbody>.+?)(?:\*\*|__))
  | (?P<url>https?://[^\s<>\]]+)
  | (?P<ital>(?<![*\w])\*(?![\s*])(?P<ibody>[^*\n]+?)(?<![\s*])\*(?![*\w]))
    """,
    re.VERBOSE,
)

_URL_TRAIL = ".,;:!?)»\"'"


def _merge(tokens: list[InlineToken]) -> list[InlineToken]:
    out: list[InlineToken] = []
    for tok in tokens:
        if (
            isinstance(tok, TextToken)
            and out
            and isinstance(out[-1], TextToken)
            and out[-1].italic == tok.italic
            and out[-1].code == tok.code
        ):
            out[-1] = TextToken(out[-1].text + tok.text, tok.italic, tok.code)
        elif isinstance(tok, TextToken) and not tok.text:
            continue
        else:
            out.append(tok)
    return out


def tokenize_inline(text: str) -> list[InlineToken]:
    """Разбор инлайна: ``**``/`` ` `` удаляются, ``*x*`` -> курсив, ссылки, ``$..$``."""
    tokens: list[InlineToken] = []
    pos = 0
    for m in _INLINE_RE.finditer(text):
        if m.start() > pos:
            tokens.append(TextToken(text[pos : m.start()]))
        pos = m.end()
        if m.group("link"):
            url = m.group("lurl")
            tokens.append(HyperlinkToken(m.group("ltext").strip(), url))
        elif m.group("math"):
            tokens.append(InlineMathToken(m.group("mbody").strip()))
        elif m.group("code"):
            tokens.append(TextToken(m.group("cbody"), code=True))
        elif m.group("bold"):
            tokens.extend(tokenize_inline(m.group("bbody")))
        elif m.group("url"):
            url = m.group("url")
            trail = ""
            while url and url[-1] in _URL_TRAIL:
                trail = url[-1] + trail
                url = url[:-1]
            tokens.append(HyperlinkToken(url, url))
            if trail:
                tokens.append(TextToken(trail))
        elif m.group("ital"):
            for tok in tokenize_inline(m.group("ibody")):
                if isinstance(tok, TextToken):
                    tok = TextToken(tok.text, True, tok.code)
                tokens.append(tok)
    if pos < len(text):
        tokens.append(TextToken(text[pos:]))
    return _merge(tokens)


def tokens_to_plain(tokens: list[InlineToken]) -> str:
    parts: list[str] = []
    for tok in tokens:
        if isinstance(tok, TextToken):
            parts.append(tok.text)
        elif isinstance(tok, HyperlinkToken):
            parts.append(tok.text)
        else:
            parts.append(f"${tok.latex}$")
    return "".join(parts)


def strip_inline_markup(text: str) -> str:
    """Плоский текст без ``**``, `` ` `` и ``*``."""
    return tokens_to_plain(tokenize_inline(text)).strip()


# --------------------------------------------------------------------------
# Регулярные выражения структуры
# --------------------------------------------------------------------------

_H1_STRUCT_RE = re.compile(r"^#(?!#)\s+(.+?)\s*#*\s*$")
_APPENDIX_PREFIX_RE = re.compile(r"^#{1,2}(?!#)\s+(?i:приложение)\b(?P<rest>.*?)\s*#*\s*$")
_APPENDIX_TITLE_ONLY_RE = re.compile(r"^\s*[:–—-]\s*(?P<title>.+)$")
_APPENDIX_LABEL_SEP_RE = re.compile(
    r"^\s+(?P<label>[А-ЯЁа-яёA-Za-z]|\d+)(?:\s*[.:–—-]\s*(?P<title>.+)|\s*)$"
)
_APPENDIX_LABEL_SPACE_RE = re.compile(
    r"^\s+(?P<label>[А-ЯЁA-Z]|\d+)\s+(?P<title>.+)$"
)
_SECTION_RE = re.compile(r"^##(?!#)\s+(?:(\d+)[.)]?\s+)?(.+?)\s*#*\s*$")
_SUBSECTION_RE = re.compile(r"^###(?!#)\s+(?:(\d+(?:\.\d+)+)[.)]?\s+)?(.+?)\s*#*\s*$")
_ITEM_H4_RE = re.compile(r"^####(?!#)\s+(?:(\d+(?:\.\d+)+)[.)]?\s+)?(.+?)\s*#*\s*$")
_TITLE_PAGE_RE = re.compile(r"^#{1,2}\s+Титульный\s+лист\b", re.IGNORECASE)
_MEMO_RE = re.compile(r"^#{1,6}\s+.*памятк", re.IGNORECASE)
_HR_RE = re.compile(r"^\s*(?:-{3,}|\*{3,}|_{3,})\s*$")
_HINT_RE = re.compile(
    r"^[\s*_>-]*Что\s+должно\s+быть\s+на\s+скриншоте\s*[:：]?[\s*_]*[:：]?\s*(.*)$",
    re.IGNORECASE,
)
_FIG_NOTE_RE = re.compile(
    r"^(?:>\s*)?[\s*_]*(?:Подрисуночный\s+текст|Пояснения(?:\s+к\s+рисунку)?)\s*[:：]\s*(.+?)\s*$",
    re.IGNORECASE,
)
_NOTE_SINGLE_RE = re.compile(
    r"^(?:>\s*)?[\s*_]*Примечание(?:\s*[–—:-]+|\s+[–—-])\s*(.+?)\s*$",
    re.IGNORECASE,
)
_NOTES_GROUP_HEADER_RE = re.compile(
    r"^(?:>\s*)?[\s*_]*Примечания\s*:?[\s*_]*$",
    re.IGNORECASE,
)
_NOTES_GROUP_ITEM_RE = re.compile(r"^(?:>\s*)?(\d+)[.)]?\s+(.+?)\s*$")
_TABLE_SOURCE_RE = re.compile(
    r"^(?:>\s*)?[\s*_]*Источник(?:и)?\s*[:：]\s*(.+?)\s*$",
    re.IGNORECASE,
)
_ABSTRACT_STATS_MARKER_RE = re.compile(
    r"^\[АВТОСТАТИСТИКА\s+РЕФЕРАТА\]$",
    re.IGNORECASE,
)
_ABSTRACT_KEYWORDS_RE = re.compile(
    r"^[\s*_]*Ключевые\s+слова\s*[:：]\s*(.+?)\s*$",
    re.IGNORECASE,
)
_PAIR_SPLIT_DASH_RE = re.compile(r"^(.+?)\s+[–—-]\s+(.+?)$")
_INSTR_RE = re.compile(r"^[\s*_>-]*Инструкция\s*[:：]", re.IGNORECASE)
_MARKER_RE = re.compile(r"^[\s*_>•-]*\[ВСТАВИТЬ\s+(.+?)\][\s*_]*$", re.IGNORECASE)
_CAP_NUM_PATTERN = r"(?:[А-ЯЁA-Z]|\d+)(?:\.\d+)*"
_CAPTION_RE = re.compile(
    rf"^[\s*_]*(Таблица|Листинг|Рисунок)"
    rf"(?:\s+({_CAP_NUM_PATTERN})(?:\s*[–—-]+\s*(.*?))?|\s+[–—-]+\s*(.*?))"
    rf"[\s*_]*$"
)


def _match_caption(line: str) -> tuple[str, str | None, str, str] | None:
    """Распознать подпись Таблица/Листинг/Рисунок с номером или без номера и меткой ``{#id}``."""
    m = _CAPTION_RE.match(line)
    if not m:
        return None
    kind = m.group(1)
    explicit_num = m.group(2)
    raw_title = (m.group(3) if explicit_num is not None else m.group(4)) or ""
    raw_title, anchor_id = extract_anchor_id(raw_title)
    title = strip_inline_markup(raw_title).rstrip(".").strip()
    return kind, explicit_num, title, anchor_id
_LIST_RE = re.compile(r"^(\s*)([-*+•]|\d+[.)])\s+(.*)$")
_SEP_CELL_RE = re.compile(r"^:?-+:?$")
_FILE_SLICE_RE = re.compile(
    r"^(?P<fname>[^\s:][^:\n]*?):(?P<start>\d*)\s*[-–—]\s*(?P<end>\d*)(?:\s+(?P<extra>.*))?$"
)

# Алфавитная сортировка для терминов и сокращений: кириллица А–Я -> латиница A–Z -> прочее
_CYR_ALPHABET = "абвгдеёжзийклмнопрстуфхцчшщъыьэюя"
_CYR_ORDER = {ch: idx for idx, ch in enumerate(_CYR_ALPHABET)}


def gost_sort_key(term: str) -> tuple[int, list[tuple[int, int]]]:
    """Ключ сортировки терминов/сокращений по п. 3.14 ГУАП (кириллица А–Я, затем латиница A–Z)."""
    clean = strip_inline_markup(term).strip().lstrip("«\"'(").lower()
    if not clean:
        return (3, [])
    first = clean[0]
    if first in _CYR_ORDER:
        group = 0
    elif "a" <= first <= "z":
        group = 1
    else:
        group = 2
    seq: list[tuple[int, int]] = []
    for ch in clean:
        if ch in _CYR_ORDER:
            seq.append((0, _CYR_ORDER[ch]))
        elif "a" <= ch <= "z":
            seq.append((1, ord(ch) - ord("a")))
        elif ch.isdigit():
            seq.append((2, ord(ch)))
        else:
            seq.append((3, ord(ch)))
    return (group, seq)


def _parse_file_slice_hint(rest: str) -> tuple[str, int | None, int | None, str]:
    """Разобрать подсказку файла с необязательным срезом строк (1-based).

    Примеры:
      ``main.py`` -> ``("main.py", None, None, "")``
      ``main.py:15-64`` -> ``("main.py", 15, 64, "15-64")``
      ``main.py:15-`` -> ``("main.py", 15, None, "15-")``
      ``main.py:-40`` -> ``("main.py", None, 40, "-40")``
    """
    cleaned = rest.strip().strip("`\"'«»")
    if not cleaned:
        return "", None, None, ""
    m = _FILE_SLICE_RE.match(cleaned)
    if m:
        raw_start = m.group("start")
        raw_end = m.group("end")
        if raw_start or raw_end:
            fname = m.group("fname").strip().strip("`\"'«»")
            line_start = int(raw_start) if raw_start else None
            line_end = int(raw_end) if raw_end else None
            range_raw = f"{raw_start}-{raw_end}"
            return fname, line_start, line_end, range_raw
    return cleaned, None, None, ""

SPECIAL_SECTIONS = {
    "реферат": "abstract",
    "термины и определения": "terms",
    "перечень сокращений и обозначений": "abbreviations",
    "обозначения и сокращения": "abbreviations",
    "сокращения и обозначения": "abbreviations",
    "введение": "introduction",
    "выводы": "conclusions",
    "вывод": "conclusions",
    "заключение": "conclusions",
    "список использованных источников": "references",
    "список литературы": "references",
    "список использованной литературы": "references",
    "библиографический список": "references",
    "использованные источники": "references",
    "литература": "references",
}

_TERM_HEADER_COL1 = {"термин", "обозначение", "сокращение", "сокращения", "термины", "обозначение / сокращение"}
_TERM_HEADER_COL2 = {"определение", "расшифровка", "значение", "описание", "пояснение"}

_SPECIAL_CANONICAL_TITLES = {
    "abstract": "РЕФЕРАТ",
    "terms": "ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ",
    "abbreviations": "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ",
}

_LANG_BY_EXT = {
    "py": "python", "js": "javascript", "ts": "typescript", "java": "java",
    "c": "c", "h": "c", "cpp": "cpp", "hpp": "cpp", "cs": "csharp",
    "go": "go", "rs": "rust", "php": "php", "sql": "sql", "html": "html",
    "css": "css", "json": "json", "xml": "xml", "sh": "bash", "ps1": "powershell",
    "kt": "kotlin", "rb": "ruby", "swift": "swift", "yml": "yaml", "yaml": "yaml",
}

_DIAGRAM_LANGS = {
    "gost-flow": "gost-flow",
    "gost_flow": "gost-flow",
    "gostflow": "gost-flow",
    "mermaid": "mermaid",
}


@dataclass
class ParserWarning:
    message: str
    source_line: int | None = None

    def __str__(self) -> str:
        if self.source_line is not None:
            return f"{self.message} (стр. {self.source_line})"
        return self.message


@dataclass
class ParseResult:
    document: ReportDocument
    title_hints: dict[str, str] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    warning_items: list[ParserWarning] = field(default_factory=list)


# --------------------------------------------------------------------------
# Очистка шума ИИ
# --------------------------------------------------------------------------


def _is_fence(line: str) -> bool:
    return line.strip().startswith("```")


def _extract_title_hints(lines: list[str]) -> dict[str, str]:
    hints: dict[str, str] = {}
    for raw in lines:
        line = re.sub(r"^[\s>*+•-]+", "", raw).strip()
        if ":" not in line:
            continue
        key, _, value = line.partition(":")
        key = re.sub(r"[*_`]", "", key).strip().lower()
        value = re.sub(r"[*_`]", "", value).strip().strip("«»\"")
        if not key or not value:
            continue
        if "кафедр" in key:
            hints["department"] = re.sub(r"\D", "", value) or value
        elif "должност" in key:
            hints["teacher_position"] = value
        elif "преподав" in key:
            hints["teacher_name"] = value
        elif "тип" in key or "вид" in key:
            low = value.lower()
            if "лабор" in low:
                hints["work_type"] = "ЛАБОРАТОРНОЙ"
            elif "практ" in low:
                hints["work_type"] = "ПРАКТИЧЕСКОЙ"
        elif "номер" in key:
            hints["work_number"] = re.sub(r"\D", "", value) or value
        elif "дисциплин" in key or "курс" in key:
            hints["course_name"] = value
            hints["course_label"] = "по курсу:" if "курс" in key else "по дисциплине:"
        elif "работ" in key or "тема" in key or "назван" in key:
            hints["work_title"] = value
        elif "групп" in key:
            hints["student_group"] = value
        elif "студент" in key or "фио" in key or "автор" in key:
            hints["student_name"] = value
        elif "год" in key:
            hints["year"] = re.sub(r"\D", "", value) or value
    return hints


def _parse_appendix_header_with_anchor(line: str) -> tuple[str, str, str] | None:
    """Распознать заголовок приложения; вернуть ``(raw_label, title, anchor_id)`` или ``None``."""
    cleaned_line, anchor_id = extract_anchor_id(line.strip())
    m = _APPENDIX_PREFIX_RE.match(cleaned_line)
    if not m:
        return None
    rest = m.group("rest") or ""
    if not rest.strip():
        return "", "", anchor_id
    m_to = _APPENDIX_TITLE_ONLY_RE.match(rest)
    if m_to:
        title = strip_inline_markup(m_to.group("title")).rstrip(".").strip()
        return "", title, anchor_id
    m_ls = _APPENDIX_LABEL_SEP_RE.match(rest)
    if m_ls:
        raw_lbl = m_ls.group("label").strip()
        raw_title = m_ls.group("title") or ""
        # Защита от ложного срабатывания «## Приложение к» / «## Приложение в» без заголовка
        if not raw_title and len(raw_lbl) == 1 and raw_lbl.islower():
            return None
        title = strip_inline_markup(raw_title).rstrip(".").strip()
        return raw_lbl.upper(), title, anchor_id
    m_sp = _APPENDIX_LABEL_SPACE_RE.match(rest)
    if m_sp:
        raw_lbl = m_sp.group("label").strip()
        title = strip_inline_markup(m_sp.group("title")).rstrip(".").strip()
        return raw_lbl.upper(), title, anchor_id
    return None


def _parse_appendix_header(line: str) -> tuple[str, str] | None:
    """Распознать заголовок приложения; вернуть ``(raw_label, title)`` или ``None``."""
    parsed = _parse_appendix_header_with_anchor(line)
    if parsed is None:
        return None
    return parsed[0], parsed[1]


def _looks_like_appendix_title_line(line: str) -> bool:
    """Эвристика: следующая непустая строка после ``## Приложение А`` — это заголовок."""
    s = line.strip()
    if not s or len(s) > 120:
        return False
    if s.startswith(("#", "```", "|", "[", ">", "-", "*", "+", "•", "$$")):
        return False
    if re.match(r"^\d+[.)]\s+", s):
        return False
    if re.match(r"^(?:Таблица|Листинг|Рисунок|Примечани[ея]|Источник)", s, re.IGNORECASE):
        return False
    plain = strip_inline_markup(s).strip()
    if not plain or plain.endswith(".") or ". " in plain:
        return False
    return True


def _is_special_h1_line(line: str) -> bool:
    if _parse_appendix_header(line) is not None and line.strip().startswith("# ") :
        return True
    m = _H1_STRUCT_RE.match(line.strip())
    if not m:
        return False
    raw_title, _anchor = extract_anchor_id(m.group(1))
    title = strip_inline_markup(raw_title).rstrip(".").strip().lower()
    return title in SPECIAL_SECTIONS


def _clean_ai_noise_with_lines(text: str) -> tuple[list[tuple[int, str]], dict[str, str]]:
    """Убрать шум ИИ, сохранив 1-based номера строк исходного Markdown."""
    lines = text.replace("\r\n", "\n").replace("\r", "\n").replace("\t", "\t").split("\n")
    kept: list[tuple[int, str]] = []
    title_lines: list[str] = []
    in_code = False
    in_title = False
    for line_no, line in enumerate(lines, start=1):
        if _is_fence(line):
            in_code = not in_code
            if not in_title:
                kept.append((line_no, line))
            continue
        if in_code:
            if not in_title:
                kept.append((line_no, line))
            continue
        if _MEMO_RE.match(line.strip()):
            break  # памятка и всё после неё
        if _TITLE_PAGE_RE.match(line.strip()):
            in_title = True
            continue
        if in_title:
            if _SECTION_RE.match(line.strip()) or _is_special_h1_line(line):
                in_title = False
            else:
                title_lines.append(line)
                continue
        if _HR_RE.match(line):
            continue
        if _INSTR_RE.match(line):
            continue
        kept.append((line_no, line))

    # отбросить преамбулу до первого раздела «##» или спецраздела «# РЕФЕРАТ / ВВЕДЕНИЕ ...»
    in_code = False
    first = None
    for idx, (_, line) in enumerate(kept):
        if _is_fence(line):
            in_code = not in_code
        elif not in_code and (_SECTION_RE.match(line.strip()) or _is_special_h1_line(line)):
            first = idx
            break
    if first is not None:
        kept = kept[first:]
    return kept, _extract_title_hints(title_lines)


def clean_ai_noise(text: str) -> tuple[list[str], dict[str, str]]:
    """Убрать шум ИИ. Возвращает (строки отчёта, подсказки для титульника)."""
    kept, hints = _clean_ai_noise_with_lines(text)
    return [line for _, line in kept], hints


# --------------------------------------------------------------------------
# Парсер структуры
# --------------------------------------------------------------------------


def _split_row(line: str) -> list[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]
    cells = re.split(r"(?<!\\)\|", s)
    return [c.replace("\\|", "|").strip() for c in cells]


def _parse_table(lines: list[str]) -> tuple[list[list[str]], list[list[str]]]:
    plain_rows: list[list[str]] = []
    raw_rows: list[list[str]] = []
    for line in lines:
        cells = _split_row(line)
        if cells and all(_SEP_CELL_RE.match(c) for c in cells if c) and any(cells):
            continue
        raw_rows.append(cells)
        plain_rows.append([strip_inline_markup(c) for c in cells])
    width = max((len(r) for r in plain_rows), default=0)
    plain_padded = [r + [""] * (width - len(r)) for r in plain_rows]
    raw_padded = [r + [""] * (width - len(r)) for r in raw_rows]
    return plain_padded, raw_padded


_FORMULA_NUM_PAT = r"(?:[А-ЯЁA-Z]\.\d+|\d+(?:\.\d+)*)"


def _formula_number(latex: str, tail: str) -> tuple[str, str]:
    m = re.search(rf"\(\s*({_FORMULA_NUM_PAT})\s*\)", tail)
    if m:
        return latex, m.group(1)
    m = re.search(r"\\tag\{\s*\(?([^})]+?)\)?\s*\}", latex)
    if m:
        return (latex[: m.start()] + latex[m.end() :]).strip(), m.group(1)
    m = re.search(
        rf"(?:\\q?quad|\\;|\\,|\s)*\(\s*({_FORMULA_NUM_PAT})\s*\)\s*$", latex
    )
    if m:
        return latex[: m.start()].strip(), m.group(1)
    return latex, ""


def _inline_meta(text: str) -> tuple[str, dict[str, Any]]:
    tokens = tokenize_inline(text)
    return tokens_to_plain(tokens).strip(), {"inlines": [t.to_dict() for t in tokens]}


def _strip_outer_emphasis(text: str) -> str:
    """Снять парные внешние маркеры *...* / **...** / _..._ у строки примечания."""
    s = text.strip()
    for delim in ("**", "__", "*", "_"):
        if s.startswith(delim) and s.endswith(delim) and len(s) > 2 * len(delim):
            s = s[len(delim) : -len(delim)].strip()
    return s


def _strip_trailing_emph(text: str) -> str:
    """Снять закрывающие маркеры * / _, оставшиеся после `*Примечание: текст*`."""
    s = text.strip()
    while s.endswith(("*", "_")) and s.count(s[-1]) % 2 == 1:
        s = s[:-1].rstrip()
    return s


def _parse_single_note_body(raw_body: str) -> tuple[str, dict[str, Any]]:
    body = _strip_trailing_emph(raw_body.strip())
    return _inline_meta(body)


def _is_term_header_row(row: list[str]) -> bool:
    if len(row) < 2:
        return False
    c1 = strip_inline_markup(row[0]).strip().lower().rstrip(":")
    c2 = strip_inline_markup(row[1]).strip().lower().rstrip(":")
    return c1 in _TERM_HEADER_COL1 and c2 in _TERM_HEADER_COL2


def _normalize_keywords_line(raw_kw: str) -> tuple[str, list[str]]:
    raw_clean = strip_inline_markup(_strip_trailing_emph(raw_kw))
    parts = [p.strip().rstrip(".").strip().upper() for p in re.split(r"[,;]+", raw_clean)]
    keywords = [p for p in parts if p]
    return ", ".join(keywords), keywords


def _looks_like_caps_keywords(line: str) -> bool:
    s = line.strip()
    if not s or "," not in s:
        return False
    if s.startswith(("#", "|", "[", ">", "-", "*", "•")):
        return False
    plain = strip_inline_markup(s)
    if re.search(r"[a-zа-яё]", plain):
        return False
    if not re.search(r"[A-ZА-ЯЁ]{2,}", plain):
        return False
    parts = [p.strip() for p in plain.split(",") if p.strip()]
    return len(parts) >= 2


def _finalize_term_tables(blocks: list[DocBlock]) -> list[DocBlock]:
    """Собрать записи внутри ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ / ПЕРЕЧЕНЬ СОКРАЩЕНИЙ в единый TERM_TABLE."""
    out: list[DocBlock] = []
    i = 0
    while i < len(blocks):
        b = blocks[i]
        out.append(b)
        if b.block_type == BlockType.PAGE_BREAK_SECTION and b.meta.get("kind") in (
            "terms",
            "abbreviations",
        ):
            kind = str(b.meta["kind"])
            j = i + 1
            entries: list[list[str]] = []
            start_line: int | None = None
            end_line: int | None = None
            before_unmatched: list[DocBlock] = []
            after_unmatched: list[DocBlock] = []

            while j < len(blocks):
                cur = blocks[j]
                if cur.block_type in (
                    BlockType.SECTION,
                    BlockType.SUBSECTION,
                    BlockType.ITEM_HEADING,
                    BlockType.PAGE_BREAK_SECTION,
                    BlockType.APPENDIX,
                ):
                    break

                matched_any = False
                if cur.block_type == BlockType.TABLE and cur.rows:
                    raw_rows = cur.meta.get("raw_rows") or cur.rows
                    for r_idx, row in enumerate(raw_rows):
                        if r_idx == 0 and _is_term_header_row(row):
                            continue
                        if len(row) >= 2 and (row[0].strip() or row[1].strip()):
                            entries.append(
                                [
                                    strip_inline_markup(row[0]).strip(),
                                    strip_inline_markup(row[1]).strip(),
                                ]
                            )
                            matched_any = True
                elif cur.block_type in (BlockType.PARAGRAPH, BlockType.LIST_ITEM):
                    lines_in_block = cur.text.splitlines() if "\n" in cur.text else [cur.text]
                    for ln in lines_in_block:
                        m_pair = _PAIR_SPLIT_DASH_RE.match(ln.strip())
                        if m_pair:
                            term = strip_inline_markup(m_pair.group(1)).strip()
                            defn = strip_inline_markup(m_pair.group(2)).strip()
                            if term and defn:
                                entries.append([term, defn])
                                matched_any = True

                if matched_any:
                    if start_line is None:
                        start_line = cur.source_line
                    end_line = cur.source_end_line or cur.source_line
                else:
                    if not entries:
                        before_unmatched.append(cur)
                    else:
                        after_unmatched.append(cur)
                j += 1

            out.extend(before_unmatched)
            if entries:
                entries.sort(key=lambda pair: gost_sort_key(pair[0]))
                out.append(
                    DocBlock(
                        BlockType.TERM_TABLE,
                        rows=entries,
                        meta={"kind": kind, "sorted": True},
                        source_line=start_line,
                        source_end_line=end_line,
                    )
                )
            out.extend(after_unmatched)
            i = j
            continue
        i += 1
    return out


def parse_markdown(text: str, work_num: str | int = "1") -> ParseResult:
    """Разобрать Markdown-отчёт. ``work_num`` — номер работы для подписей."""
    work = str(work_num)
    numbered_lines, hints = _clean_ai_noise_with_lines(text)
    numbered_lines, footnotes, fn_warnings = extract_footnote_definitions(numbered_lines)
    lines = [ln for _, ln in numbered_lines]
    line_nos = [no for no, _ in numbered_lines]
    n = len(lines)
    blocks: list[DocBlock] = []
    slots: list[AssetSlot] = []
    warnings: list[str] = []
    warning_items: list[ParserWarning] = []
    counters = {"table": 0, "listing": 0, "figure": 0}
    app_counters = {"table": 0, "listing": 0, "figure": 0}
    appendix_seq = 0
    current_appendix_label = ""
    slot_counters = {"figure": 0, "listing": 0, "table": 0}
    listing_file_slots: dict[str, str] = {}
    para: list[str] = []
    para_lines: list[int] = []
    state: dict[str, Any] = {
        "last_item": None,
        "hint": "",
        "fig_note": None,
        "caption": None,
    }
    current_h1_num = ""
    current_h2_num = ""
    item_counter = 0
    current_special_kind: str | None = None

    def add_warning(message: str, source_line: int | None = None) -> None:
        item = ParserWarning(message=message, source_line=source_line)
        warning_items.append(item)
        warnings.append(str(item))

    for fn_msg, fn_line in fn_warnings:
        add_warning(fn_msg, source_line=fn_line)

    def new_slot(
        kind: str,
        label: str,
        raw: str,
        language: str = "",
        source_line: int | None = None,
    ) -> str:
        slot_counters[kind] += 1
        slot_id = f"{kind}_{slot_counters[kind]}"
        slots.append(
            AssetSlot(
                slot_id=slot_id,
                kind=kind,
                label=label,
                raw_marker=raw,
                language=language,
                source_line=source_line,
            )
        )
        return slot_id

    def emit(block: DocBlock) -> None:
        if current_appendix_label and block.block_type != BlockType.APPENDIX:
            block.meta.setdefault("appendix_label", current_appendix_label)
        blocks.append(block)
        state["last_item"] = None
        state["hint"] = ""
        state["fig_note"] = None
        state["caption"] = None

    def _apply_fig_note(meta: dict[str, Any], note_info: tuple[str, list[dict[str, Any]], int] | None) -> None:
        if note_info is not None:
            meta["figure_note"] = note_info[0]
            meta["figure_note_inlines"] = note_info[1]
            meta["figure_note_line"] = note_info[2]

    def _consume_table_footers(j: int) -> tuple[list[dict[str, Any]], int]:
        """Собрать подтабличные строки `Источник:` / `*Примечание:` сразу после таблицы."""
        notes: list[dict[str, Any]] = []
        cur = j
        while cur < n:
            line_s = lines[cur].strip()
            if not line_s:
                break
            sm = _TABLE_SOURCE_RE.match(line_s)
            if sm:
                plain, meta = _parse_single_note_body(sm.group(1))
                notes.append(
                    {
                        "kind": "source",
                        "text": plain,
                        "inlines": meta["inlines"],
                        "source_line": line_nos[cur],
                    }
                )
                cur += 1
                continue
            nm = _NOTE_SINGLE_RE.match(line_s)
            if nm:
                plain, meta = _parse_single_note_body(nm.group(1))
                notes.append(
                    {
                        "kind": "note",
                        "text": plain,
                        "inlines": meta["inlines"],
                        "source_line": line_nos[cur],
                    }
                )
                cur += 1
                continue
            break
        return notes, cur

    def flush_para() -> None:
        if para:
            plain, meta = _inline_meta(" ".join(p.strip() for p in para))
            start_line = para_lines[0] if para_lines else None
            end_line = para_lines[-1] if para_lines else None
            para.clear()
            para_lines.clear()
            if plain:
                emit(
                    DocBlock(
                        BlockType.PARAGRAPH,
                        text=plain,
                        meta=meta,
                        source_line=start_line,
                        source_end_line=end_line,
                    )
                )

    def next_nonblank(j: int) -> int:
        while j < n and not lines[j].strip():
            j += 1
        return j

    def auto_number(kind: str, explicit: str | None) -> str:
        if current_appendix_label:
            if explicit:
                if "." in explicit:
                    prefix, tail = explicit.rsplit(".", 1)
                    if prefix.upper() == current_appendix_label and tail.isdigit():
                        app_counters[kind] = max(app_counters[kind], int(tail))
                elif explicit.isdigit():
                    app_counters[kind] = max(app_counters[kind], int(explicit))
                return explicit
            app_counters[kind] += 1
            return f"{current_appendix_label}.{app_counters[kind]}"
        if explicit:
            tail = explicit.split(".")[-1]
            if tail.isdigit():
                counters[kind] = max(counters[kind], int(tail))
            return explicit
        counters[kind] += 1
        return f"{work}.{counters[kind]}" if kind != "figure" else str(counters[kind])

    def take_caption(prefix: str, j: int) -> tuple[tuple[str | None, str, str] | None, int]:
        """Подпись ``prefix [N] – ... {#id}`` в строке j (после пропуска пустых)."""
        j = next_nonblank(j)
        if j < n:
            mc = _match_caption(lines[j].strip())
            if mc and mc[0] == prefix:
                return (mc[1], mc[2], mc[3]), j + 1
        return None, j

    i = 0
    while i < n:
        raw = lines[i]
        cur_line = line_nos[i]
        s = raw.strip()
        if not s:
            flush_para()
            state["last_item"] = None
            i += 1
            continue

        # --- fenced code (и встроенные диаграммы gost-flow / mermaid) ---
        if s.startswith("```"):
            flush_para()
            start_line = cur_line
            fence_info, fence_anchor = extract_anchor_id(s[3:].strip())
            lang = fence_info.split()[0] if fence_info else ""
            diagram_engine = _DIAGRAM_LANGS.get(lang.lower())
            code_start_line = line_nos[i + 1] if (i + 1) < n else start_line + 1
            code: list[str] = []
            i += 1
            while i < n and not lines[i].strip().startswith("```"):
                code.append(lines[i].rstrip())
                i += 1
            if i >= n:
                add_warning("Незакрытый блок кода ```", source_line=start_line)
                end_line = line_nos[n - 1]
            else:
                end_line = line_nos[i]
                i += 1
            while code and not code[-1].strip():
                code.pop()

            if diagram_engine:
                fig_note = state["fig_note"]
                j_scan = i
                k_scan = next_nonblank(j_scan)
                if k_scan < n:
                    fnm = _FIG_NOTE_RE.match(lines[k_scan].strip())
                    if fnm:
                        fn_plain, fn_meta = _parse_single_note_body(fnm.group(1))
                        fig_note = (fn_plain, fn_meta["inlines"], line_nos[k_scan])
                        j_scan = k_scan + 1
                cap_after, j_after = take_caption("Рисунок", j_scan)
                cap_before = state["caption"]
                cap_anchor = ""
                if cap_after is not None:
                    explicit, name, cap_anchor = cap_after
                    auto_cap = False
                    end_line = line_nos[min(max(j_after - 1, 0), n - 1)]
                    i = j_after
                elif cap_before and cap_before[0] == "Рисунок":
                    explicit, name, cap_anchor = cap_before[1], cap_before[2], cap_before[3]
                    auto_cap = False
                    i = j_scan
                else:
                    explicit = None
                    name = (
                        "Схема алгоритма"
                        if diagram_engine == "gost-flow"
                        else "Диаграмма"
                    )
                    auto_cap = True
                    i = j_scan
                number = auto_number("figure", explicit)
                diag_meta: dict[str, Any] = {
                    "engine": diagram_engine,
                    "code_start_line": code_start_line,
                    "auto_caption": auto_cap,
                    "is_grouped": False,
                }
                final_anchor = cap_anchor or fence_anchor
                if final_anchor:
                    diag_meta["anchor_id"] = final_anchor
                _apply_fig_note(diag_meta, fig_note)
                emit(
                    DocBlock(
                        BlockType.DIAGRAM,
                        text="\n".join(code),
                        number=number,
                        caption=name,
                        language=diagram_engine,
                        meta=diag_meta,
                        source_line=start_line,
                        source_end_line=end_line,
                    )
                )
                continue

            cap = state["caption"]
            ok_cap = bool(cap and cap[0] == "Листинг")
            number = auto_number("listing", cap[1] if ok_cap else None)
            name = cap[2] if ok_cap else ""
            lst_meta: dict[str, Any] = {"auto_caption": not ok_cap}
            lst_anchor = (cap[3] if ok_cap else "") or fence_anchor
            if lst_anchor:
                lst_meta["anchor_id"] = lst_anchor
            emit(
                DocBlock(
                    BlockType.LISTING,
                    text="\n".join(code),
                    number=number,
                    caption=name,
                    language=lang,
                    meta=lst_meta,
                    source_line=start_line,
                    source_end_line=end_line,
                )
            )
            continue

        # --- заголовки приложений ГОСТ 7.32 / пп. 7.1–7.7 ГУАП ---
        app_hdr = _parse_appendix_header_with_anchor(s)
        if app_hdr is not None:
            flush_para()
            raw_lbl, app_title, app_anchor = app_hdr
            end_line = cur_line
            next_i = i + 1
            if not app_title:
                k = next_nonblank(i + 1)
                if k < n and _looks_like_appendix_title_line(lines[k]):
                    t_clean, t_anchor = extract_anchor_id(lines[k])
                    app_title = strip_inline_markup(t_clean).rstrip(".").strip()
                    if not app_anchor and t_anchor:
                        app_anchor = t_anchor
                    end_line = line_nos[k]
                    next_i = k + 1
            appendix_seq += 1
            assigned_lbl = appendix_label(appendix_seq)
            current_appendix_label = assigned_lbl
            app_counters["table"] = 0
            app_counters["listing"] = 0
            app_counters["figure"] = 0
            current_h1_num = ""
            current_h2_num = ""
            item_counter = 0
            current_special_kind = None
            app_meta: dict[str, Any] = {
                "raw_label": raw_lbl,
                "appendix_label": assigned_lbl,
                "auto_generated": False,
            }
            if app_anchor:
                app_meta["anchor_id"] = app_anchor
            if raw_lbl in APPENDIX_FORBIDDEN_LABELS:
                app_meta["has_forbidden_label"] = True
            emit(
                DocBlock(
                    BlockType.APPENDIX,
                    text=app_title,
                    number=assigned_lbl,
                    level=1,
                    meta=app_meta,
                    source_line=cur_line,
                    source_end_line=end_line,
                )
            )
            i = next_i
            continue

        # --- headings ---
        m = _ITEM_H4_RE.match(s)
        if m:
            flush_para()
            current_special_kind = None
            explicit_num = m.group(1) or ""
            raw_title, h_anchor = extract_anchor_id(m.group(2))
            title = strip_inline_markup(raw_title).rstrip(".")
            if explicit_num:
                item_num = explicit_num
                tail = explicit_num.split(".")[-1]
                if tail.isdigit():
                    item_counter = int(tail)
            elif current_h2_num:
                item_counter += 1
                item_num = f"{current_h2_num}.{item_counter}"
            elif current_h1_num:
                item_counter += 1
                item_num = f"{current_h1_num}.{item_counter}"
            else:
                item_num = ""
            h_meta: dict[str, Any] = {"anchor_id": h_anchor} if h_anchor else {}
            emit(
                DocBlock(
                    BlockType.ITEM_HEADING,
                    text=title,
                    number=item_num,
                    level=3,
                    meta=h_meta,
                    source_line=cur_line,
                    source_end_line=cur_line,
                )
            )
            i += 1
            continue
        m = _SUBSECTION_RE.match(s)
        if m:
            flush_para()
            current_special_kind = None
            num = m.group(1) or ""
            raw_title, h_anchor = extract_anchor_id(m.group(2))
            title = strip_inline_markup(raw_title).rstrip(".")
            h_meta = {"anchor_id": h_anchor} if h_anchor else {}
            if num and num.count(".") >= 2:
                # Явный трёхуровневый заголовок ### 2.1.1 Название -> уровень 3
                tail = num.split(".")[-1]
                if tail.isdigit():
                    item_counter = int(tail)
                emit(
                    DocBlock(
                        BlockType.ITEM_HEADING,
                        text=title,
                        number=num,
                        level=3,
                        meta=h_meta,
                        source_line=cur_line,
                        source_end_line=cur_line,
                    )
                )
            else:
                current_h2_num = num
                item_counter = 0
                emit(
                    DocBlock(
                        BlockType.SUBSECTION,
                        text=title,
                        number=num,
                        level=2,
                        meta=h_meta,
                        source_line=cur_line,
                        source_end_line=cur_line,
                    )
                )
            i += 1
            continue
        m = _SECTION_RE.match(s)
        if m:
            flush_para()
            raw_title, h_anchor = extract_anchor_id(m.group(2))
            title = strip_inline_markup(raw_title).rstrip(".")
            kind = SPECIAL_SECTIONS.get(title.lower())
            if kind and not m.group(1):
                current_h1_num = ""
                current_h2_num = ""
                item_counter = 0
                current_appendix_label = ""
                current_special_kind = kind
                sp_meta: dict[str, Any] = {"kind": kind}
                if kind in _SPECIAL_CANONICAL_TITLES:
                    sp_meta["canonical_title"] = _SPECIAL_CANONICAL_TITLES[kind]
                if h_anchor:
                    sp_meta["anchor_id"] = h_anchor
                emit(
                    DocBlock(
                        BlockType.PAGE_BREAK_SECTION,
                        text=title,
                        meta=sp_meta,
                        source_line=cur_line,
                        source_end_line=cur_line,
                    )
                )
            else:
                current_h1_num = m.group(1) or ""
                current_h2_num = ""
                item_counter = 0
                current_appendix_label = ""
                current_special_kind = None
                h_meta = {"anchor_id": h_anchor} if h_anchor else {}
                emit(
                    DocBlock(
                        BlockType.SECTION,
                        text=title,
                        number=current_h1_num,
                        meta=h_meta,
                        source_line=cur_line,
                        source_end_line=cur_line,
                    )
                )
            i += 1
            continue
        m = _H1_STRUCT_RE.match(s)
        if m:
            raw_title, h_anchor = extract_anchor_id(m.group(1))
            title = strip_inline_markup(raw_title).rstrip(".")
            kind = SPECIAL_SECTIONS.get(title.lower())
            if kind:
                flush_para()
                current_h1_num = ""
                current_h2_num = ""
                item_counter = 0
                current_appendix_label = ""
                current_special_kind = kind
                sp_meta = {"kind": kind}
                if kind in _SPECIAL_CANONICAL_TITLES:
                    sp_meta["canonical_title"] = _SPECIAL_CANONICAL_TITLES[kind]
                if h_anchor:
                    sp_meta["anchor_id"] = h_anchor
                emit(
                    DocBlock(
                        BlockType.PAGE_BREAK_SECTION,
                        text=title,
                        meta=sp_meta,
                        source_line=cur_line,
                        source_end_line=cur_line,
                    )
                )
                i += 1
                continue
        if s.startswith("#"):  # прочие заголовки (# и #####+) — как абзац без #
            flush_para()
            plain, meta = _inline_meta(s.lstrip("#").strip())
            if plain:
                emit(
                    DocBlock(
                        BlockType.PARAGRAPH,
                        text=plain,
                        meta=meta,
                        source_line=cur_line,
                        source_end_line=cur_line,
                    )
                )
            i += 1
            continue

        # --- спецблоки внутри РЕФЕРАТ ---
        if current_special_kind == "abstract":
            if _ABSTRACT_STATS_MARKER_RE.match(s):
                flush_para()
                emit(
                    DocBlock(
                        BlockType.PARAGRAPH,
                        text="",
                        meta={"kind": "abstract_stats"},
                        source_line=cur_line,
                        source_end_line=cur_line,
                    )
                )
                i += 1
                continue
            kwm = _ABSTRACT_KEYWORDS_RE.match(s)
            if kwm:
                flush_para()
                kw_text, kw_list = _normalize_keywords_line(kwm.group(1))
                emit(
                    DocBlock(
                        BlockType.PARAGRAPH,
                        text=kw_text,
                        meta={"kind": "abstract_keywords", "keywords": kw_list},
                        source_line=cur_line,
                        source_end_line=cur_line,
                    )
                )
                i += 1
                continue
            if _looks_like_caps_keywords(s):
                flush_para()
                kw_text, kw_list = _normalize_keywords_line(s)
                emit(
                    DocBlock(
                        BlockType.PARAGRAPH,
                        text=kw_text,
                        meta={"kind": "abstract_keywords", "keywords": kw_list},
                        source_line=cur_line,
                        source_end_line=cur_line,
                    )
                )
                i += 1
                continue

        # --- подсказка скриншота / подрисуночный текст (вне слота) ---
        hm = _HINT_RE.match(s)
        if hm:
            flush_para()
            state["hint"] = re.sub(r"[*_\s]+$", "", hm.group(1)).strip()
            i += 1
            continue
        fnm = _FIG_NOTE_RE.match(s)
        if fnm:
            flush_para()
            fn_plain, fn_meta = _parse_single_note_body(fnm.group(1))
            state["fig_note"] = (fn_plain, fn_meta["inlines"], cur_line)
            i += 1
            continue

        # --- нумерованная группа примечаний «Примечания» ---
        if _NOTES_GROUP_HEADER_RE.match(s):
            j_notes = next_nonblank(i + 1)
            note_items: list[dict[str, Any]] = []
            end_note_line = cur_line
            while j_notes < n:
                ns = lines[j_notes].strip()
                if not ns:
                    break
                nim = _NOTES_GROUP_ITEM_RE.match(ns)
                if not nim:
                    break
                ni_plain, ni_meta = _parse_single_note_body(nim.group(2))
                note_items.append(
                    {
                        "index": nim.group(1),
                        "text": ni_plain,
                        "inlines": ni_meta["inlines"],
                        "source_line": line_nos[j_notes],
                    }
                )
                end_note_line = line_nos[j_notes]
                j_notes += 1
            if note_items:
                flush_para()
                emit(
                    DocBlock(
                        BlockType.NOTE,
                        text="\n".join(f"{it['index']} {it['text']}" for it in note_items),
                        items=note_items,
                        meta={"mode": "group"},
                        source_line=cur_line,
                        source_end_line=end_note_line,
                    )
                )
                i = j_notes
                continue

        # --- одиночное примечание «Примечание — / – / - / :» ---
        snm = _NOTE_SINGLE_RE.match(s)
        if snm:
            flush_para()
            note_plain, note_meta = _parse_single_note_body(snm.group(1))
            emit(
                DocBlock(
                    BlockType.NOTE,
                    text=note_plain,
                    meta={"mode": "single", "inlines": note_meta["inlines"]},
                    source_line=cur_line,
                    source_end_line=cur_line,
                )
            )
            i += 1
            continue

        # --- метки ВСТАВИТЬ ---
        mm = _MARKER_RE.match(s)
        if mm:
            detail, marker_anchor = extract_anchor_id(mm.group(1).strip())
            up = detail.upper()
            rest = re.sub(
                r"^[\s—–:-]+", "",
                re.sub(r"^(СКРИНШОТ\S*|ТЕКСТ\s+ФАЙЛА|ТАБЛИЦ\S*)", "", detail, flags=re.IGNORECASE),
            )
            if up.startswith("СКРИНШОТ"):
                flush_para()
                start_line = cur_line
                hint = state["hint"]
                fig_note = state["fig_note"]
                cap = None
                j = i + 1
                for _ in range(3):
                    k = next_nonblank(j)
                    if k >= n:
                        break
                    hm2 = _HINT_RE.match(lines[k].strip())
                    if hm2:
                        hint = re.sub(r"[*_\s]+$", "", hm2.group(1)).strip()
                        j = k + 1
                        continue
                    fnm2 = _FIG_NOTE_RE.match(lines[k].strip())
                    if fnm2:
                        fn_plain, fn_meta = _parse_single_note_body(fnm2.group(1))
                        fig_note = (fn_plain, fn_meta["inlines"], line_nos[k])
                        j = k + 1
                        continue
                    if cap is None:
                        cap2, j2 = take_caption("Рисунок", k)
                        if cap2:
                            cap, j = cap2, j2
                            continue
                    break
                cap_anchor = ""
                if cap is None:
                    nm = re.search(
                        rf"(?i:Рисунок)\s+({_CAP_NUM_PATTERN})(?=\s*(?:[–—:-]|$))",
                        detail,
                    )
                    explicit = nm.group(1) if nm else None
                    if explicit is not None:
                        name = strip_inline_markup(
                            re.sub(
                                rf"^(?i:Рисунок)\s+{re.escape(explicit)}\s*[–—:-]?\s*",
                                "",
                                rest,
                            )
                        )
                    else:
                        name = strip_inline_markup(
                            re.sub(
                                r"^(?i:Рисунок)\s*[–—:-]\s*",
                                "",
                                rest,
                            )
                        )
                else:
                    explicit, name, cap_anchor = cap
                number = auto_number("figure", explicit)
                label = f"Рисунок {number}" + (f" – {name}" if name else "")
                slot_id = new_slot("figure", label, s, source_line=start_line)
                end_line = line_nos[min(max(j - 1, i), n - 1)]
                fig_meta: dict[str, Any] = {"hint": hint, "is_grouped": False}
                final_anchor = marker_anchor or cap_anchor
                if final_anchor:
                    fig_meta["anchor_id"] = final_anchor
                _apply_fig_note(fig_meta, fig_note)
                emit(
                    DocBlock(
                        BlockType.FIGURE,
                        number=number,
                        caption=name,
                        slot_id=slot_id,
                        meta=fig_meta,
                        source_line=start_line,
                        source_end_line=end_line,
                    )
                )
                i = j
                continue
            if up.startswith("ТЕКСТ ФАЙЛА"):
                flush_para()
                start_line = cur_line
                cap = state["caption"]
                if not (cap and cap[0] == "Листинг"):
                    cap, j = take_caption("Листинг", i + 1)
                    cap = ("Листинг", *cap) if cap else None
                else:
                    j = i + 1
                number = auto_number("listing", cap[1] if cap else None)
                name = cap[2] if cap else ""
                file_name, line_start, line_end, range_raw = _parse_file_slice_hint(rest)
                ext_source = file_name or detail
                fm = re.search(r"\.([A-Za-z0-9]+)\b", ext_source)
                lang = _LANG_BY_EXT.get(fm.group(1).lower(), "") if fm else ""

                # Общий slot_id для одного и того же файла исходника (без дублирования во вкладке 3)
                file_key = file_name.strip().lower() if file_name else ""
                if file_key and file_key in listing_file_slots:
                    slot_id = listing_file_slots[file_key]
                else:
                    slot_label = (
                        file_name
                        if file_name and range_raw
                        else f"Листинг {number}" + (f" – {name}" if name else "")
                    )
                    slot_id = new_slot(
                        "listing",
                        slot_label,
                        s,
                        lang,
                        source_line=start_line,
                    )
                    if file_key:
                        listing_file_slots[file_key] = slot_id

                block_meta: dict[str, Any] = {
                    "auto_caption": cap is None,
                    "file_hint": file_name or rest,
                }
                final_anchor = marker_anchor or (cap[3] if cap else "")
                if final_anchor:
                    block_meta["anchor_id"] = final_anchor
                if line_start is not None:
                    block_meta["line_start"] = line_start
                if line_end is not None:
                    block_meta["line_end"] = line_end
                if range_raw:
                    block_meta["line_range_raw"] = range_raw

                end_line = line_nos[min(max(j - 1, i), n - 1)]
                emit(
                    DocBlock(
                        BlockType.EXTERNAL_LISTING,
                        number=number,
                        caption=name,
                        slot_id=slot_id,
                        language=lang,
                        meta=block_meta,
                        source_line=start_line,
                        source_end_line=end_line,
                    )
                )
                i = j
                continue
            if up.startswith("ТАБЛИЦ"):
                flush_para()
                start_line = cur_line
                cap = state["caption"]
                if not (cap and cap[0] == "Таблица"):
                    cap, j = take_caption("Таблица", i + 1)
                    cap = ("Таблица", *cap) if cap else None
                else:
                    j = i + 1
                number = auto_number("table", cap[1] if cap else None)
                name = cap[2] if cap else ""
                slot_id = new_slot(
                    "table",
                    f"Таблица {number}" + (f" – {name}" if name else ""),
                    s,
                    source_line=start_line,
                )
                table_notes, j = _consume_table_footers(j)
                end_line = line_nos[min(max(j - 1, i), n - 1)]
                ext_meta: dict[str, Any] = {"auto_caption": cap is None, "file_hint": rest}
                final_anchor = marker_anchor or (cap[3] if cap else "")
                if final_anchor:
                    ext_meta["anchor_id"] = final_anchor
                if table_notes:
                    ext_meta["notes"] = table_notes
                emit(
                    DocBlock(
                        BlockType.EXTERNAL_TABLE,
                        number=number,
                        caption=name,
                        slot_id=slot_id,
                        meta=ext_meta,
                        source_line=start_line,
                        source_end_line=end_line,
                    )
                )
                i = j
                continue
            # неизвестная метка: оставляем текстом, валидатор сообщит
            add_warning(f"Нераспознанная метка вставки: {s}", source_line=cur_line)
        # --- подписи таблиц/листингов/диаграмм перед блоком ---
        cm = _match_caption(s)
        if cm and cm[0] in ("Таблица", "Листинг", "Рисунок"):
            c_kind, c_num, c_title, c_anchor = cm
            j = next_nonblank(i + 1)
            nxt = lines[j].strip() if j < n else ""
            nm = _MARKER_RE.match(nxt)
            nxt_lang = nxt[3:].strip().split()[0].lower() if nxt.startswith("```") and nxt[3:].strip() else ""
            is_target = (
                (c_kind == "Таблица" and (nxt.startswith("|") or (nm and nm.group(1).upper().startswith("ТАБЛИЦ"))))
                or (c_kind == "Листинг" and ((nxt.startswith("```") and nxt_lang not in _DIAGRAM_LANGS) or (nm and nm.group(1).upper().startswith("ТЕКСТ"))))
                or (c_kind == "Рисунок" and nxt.startswith("```") and nxt_lang in _DIAGRAM_LANGS)
            )
            if is_target:
                flush_para()
                state["caption"] = (c_kind, c_num, c_title, c_anchor)
                i = j
                continue

        # --- таблица ---
        if s.startswith("|"):
            flush_para()
            start_line = cur_line
            tbl: list[str] = []
            while i < n and lines[i].strip().startswith("|"):
                tbl.append(lines[i])
                i += 1
            table_notes, i = _consume_table_footers(i)
            end_line = line_nos[i - 1]
            cap = state["caption"]
            ok = bool(cap and cap[0] == "Таблица")
            number = auto_number("table", cap[1] if ok else None)
            plain_rows, raw_rows = _parse_table(tbl)
            tbl_meta: dict[str, Any] = {
                "auto_caption": not ok,
                "header": True,
                "raw_rows": raw_rows,
            }
            if ok and cap[3]:
                tbl_meta["anchor_id"] = cap[3]
            if table_notes:
                tbl_meta["notes"] = table_notes
            emit(
                DocBlock(
                    BlockType.TABLE,
                    number=number,
                    caption=cap[2] if ok else "",
                    rows=plain_rows,
                    meta=tbl_meta,
                    source_line=start_line,
                    source_end_line=end_line,
                )
            )
            continue

        # --- блочная формула ---
        if s.startswith("$$"):
            start_line = cur_line
            buf = [s]
            j = i
            if s.count("$$") < 2:
                j = i + 1
                while j < n and "$$" not in lines[j]:
                    buf.append(lines[j])
                    j += 1
                if j < n:
                    buf.append(lines[j])
            fm = re.match(r"^\$\$(.*?)\$\$(.*)$", "\n".join(buf).strip(), re.S)
            if fm:
                flush_para()
                tail_clean, eq_anchor = extract_anchor_id(fm.group(2))
                latex, number = _formula_number(fm.group(1).strip(), tail_clean)
                eq_meta: dict[str, Any] = {"anchor_id": eq_anchor} if eq_anchor else {}
                end_line = line_nos[min(j, n - 1)]
                emit(
                    DocBlock(
                        BlockType.FORMULA_BLOCK,
                        text=latex,
                        number=number,
                        meta=eq_meta,
                        source_line=start_line,
                        source_end_line=end_line,
                    )
                )
                i = j + 1
                continue
            add_warning("Незакрытый блок формулы $$", source_line=start_line)

        # --- списки ---
        lm = _LIST_RE.match(raw.replace("\t", "    "))
        if lm:
            flush_para()
            indent = len(lm.group(1))
            marker = lm.group(2)
            ordered = marker[0].isdigit()
            plain, meta = _inline_meta(lm.group(3))
            block = DocBlock(
                BlockType.LIST_ITEM,
                text=plain,
                level=2 if indent >= 2 else 1,
                ordered=ordered,
                list_index=int(marker[:-1]) if ordered else 0,
                meta=meta,
                source_line=cur_line,
                source_end_line=cur_line,
            )
            emit(block)
            state["last_item"] = block
            i += 1
            continue
        if state["last_item"] is not None and raw[:1] in (" ", "\t"):
            item: DocBlock = state["last_item"]
            plain, meta = _inline_meta(item.text + " " + s)
            item.text, item.meta = plain, meta
            item.source_end_line = cur_line
            i += 1
            continue

        # --- пары «Термин — определение» внутри терминов/сокращений (по строкам) ---
        if current_special_kind in ("terms", "abbreviations") and _PAIR_SPLIT_DASH_RE.match(s):
            flush_para()
            plain, meta = _inline_meta(s)
            emit(
                DocBlock(
                    BlockType.PARAGRAPH,
                    text=plain,
                    meta=meta,
                    source_line=cur_line,
                    source_end_line=cur_line,
                )
            )
            i += 1
            continue

        # --- обычный текст ---
        para.append(s[1:].strip() if s.startswith(">") else s)
        para_lines.append(cur_line)
        i += 1
    flush_para()

    blocks = _finalize_term_tables(blocks)
    _group_figures(blocks)
    references = _collect_references(blocks)
    doc = ReportDocument(
        title=TitleData(work_number=work),
        blocks=blocks,
        slots=slots,
        references=references,
        footnotes=footnotes,
    )
    return ParseResult(doc, hints, warnings, warning_items)


def _unused(s: str) -> str:
    """Для сопоставления префиксов метки без учёта регистра."""
    return s.upper()


def _group_figures(blocks: list[DocBlock]) -> None:
    """Подряд идущие FIGURE / DIAGRAM -> «стена рисунков» (is_grouped)."""
    fig_types = (BlockType.FIGURE, BlockType.DIAGRAM)
    group_id = 0
    i = 0
    while i < len(blocks):
        if blocks[i].block_type not in fig_types:
            i += 1
            continue
        j = i
        while j < len(blocks) and blocks[j].block_type in fig_types:
            j += 1
        if j - i > 1:
            group_id += 1
            for k in range(i, j):
                blocks[k].meta["is_grouped"] = True
                blocks[k].meta["group_id"] = group_id
                blocks[k].meta["group_pos"] = (
                    "first" if k == i else "last" if k == j - 1 else "middle"
                )
        i = j


def _collect_references(blocks: list[DocBlock]) -> list[str]:
    refs: list[str] = []
    active = False
    for b in blocks:
        if b.block_type in (
            BlockType.SECTION,
            BlockType.SUBSECTION,
            BlockType.ITEM_HEADING,
            BlockType.APPENDIX,
        ):
            active = False
        elif b.block_type == BlockType.PAGE_BREAK_SECTION:
            active = b.meta.get("kind") == "references"
        elif active and b.block_type in (BlockType.LIST_ITEM, BlockType.PARAGRAPH):
            refs.append(b.text)
    return refs


