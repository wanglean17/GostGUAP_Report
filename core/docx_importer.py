"""Автономный импортер и ГОСТ-аудитор произвольных файлов .docx (без PySide6)."""

from __future__ import annotations

import hashlib
import io
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Iterator

from core.security import validate_zip_archive
from docx import Document as DocxDocument
from docx.document import Document as DocumentType
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from lxml import etree
from PIL import Image

from core.models import ReportOptions
from core.paths import get_data_path

# ---------------------------------------------------------------------------
# Константы и правила ГОСТ ГУАП
# ---------------------------------------------------------------------------

DEFAULT_IMPORTED_IMAGES_DIR: Path = get_data_path("imported_images")

_EXT_TO_LANG: dict[str, str] = {
    "cs": "csharp",
    "py": "python",
    "pyw": "python",
    "cpp": "cpp",
    "cc": "cpp",
    "cxx": "cpp",
    "hpp": "cpp",
    "hh": "cpp",
    "hxx": "cpp",
    "c": "c",
    "h": "c",
    "js": "javascript",
    "mjs": "javascript",
    "cjs": "javascript",
    "jsx": "javascript",
    "ts": "typescript",
    "tsx": "typescript",
    "java": "java",
    "kt": "kotlin",
    "kts": "kotlin",
    "go": "go",
    "rs": "rust",
    "php": "php",
    "rb": "ruby",
    "swift": "swift",
    "dart": "dart",
    "sql": "sql",
    "html": "html",
    "htm": "html",
    "css": "css",
    "scss": "css",
    "less": "css",
    "json": "json",
    "xml": "xml",
    "xaml": "xml",
    "csproj": "xml",
    "yaml": "yaml",
    "yml": "yaml",
    "sh": "bash",
    "bash": "bash",
    "ps1": "powershell",
    "bat": "bat",
    "cmd": "bat",
    "pas": "pascal",
    "dpr": "pascal",
    "m": "matlab",
    "r": "r",
}

_EXT_ALTERNATION = "|".join(sorted(_EXT_TO_LANG.keys(), key=len, reverse=True))
_CAPTION_FILE_EXT_RE = re.compile(
    rf"(?<![A-Za-z0-9_])[A-Za-z0-9_][A-Za-z0-9_.\-]*\.({_EXT_ALTERNATION})(?![A-Za-z0-9_])",
    re.IGNORECASE,
)

# Порядок важен: C# / C++ / TypeScript / JavaScript проверяются до C / Java.
_CAPTION_LANG_PATTERNS: tuple[tuple[re.Pattern[str], str], ...] = (
    (re.compile(r"(?i)(?<![A-Za-zА-Яа-я0-9_])(?:c#|csharp|си[\s\-]*шарп)(?![A-Za-zА-Яа-я0-9_])"), "csharp"),
    (re.compile(r"(?i)(?<![A-Za-zА-Яа-я0-9_])(?:c\+\+|cpp)(?![A-Za-zА-Яа-я0-9_])"), "cpp"),
    (re.compile(r"(?i)\btypescript\b"), "typescript"),
    (re.compile(r"(?i)\bjavascript\b"), "javascript"),
    (re.compile(r"(?i)(?<![A-Za-zА-Яа-я0-9_])(?:python|питон\w*)(?![A-Za-zА-Яа-я0-9_])"), "python"),
    (re.compile(r"(?i)\bpowershell\b"), "powershell"),
    (re.compile(r"(?i)\bbash\b"), "bash"),
    (re.compile(r"(?i)\bkotlin\b"), "kotlin"),
    (re.compile(r"(?i)(?:\bgolang\b|(?:язык\w*|на|код|скрипт)\s+go\b)"), "go"),
    (re.compile(r"(?i)\brust\b"), "rust"),
    (re.compile(r"(?i)\bswift\b"), "swift"),
    (re.compile(r"(?i)\bdart\b"), "dart"),
    (re.compile(r"(?i)\bjava\b"), "java"),
    (re.compile(r"(?i)\bphp\b"), "php"),
    (re.compile(r"(?i)\bruby\b"), "ruby"),
    (re.compile(r"(?i)(?<![A-Za-zА-Яа-я0-9_])sql(?![A-Za-zА-Яа-я0-9_])"), "sql"),
    (re.compile(r"(?i)\bhtml\b"), "html"),
    (re.compile(r"(?i)\b(?:css|scss|less)\b"), "css"),
    (re.compile(r"(?i)\bjson\b"), "json"),
    (re.compile(r"(?i)\b(?:xml|xaml)\b"), "xml"),
    (re.compile(r"(?i)\byaml\b"), "yaml"),
    (re.compile(r"(?i)(?<![A-Za-zА-Яа-я0-9_])(?:pascal|delphi|паскал\w*)(?![A-Za-zА-Яа-я0-9_])"), "pascal"),
    (re.compile(r"(?i)\bmatlab\b"), "matlab"),
    (re.compile(r"(?i)(?:язык\w*|на|код|программ\w*)\s+c(?![#\+A-Za-z0-9_])"), "c"),
)


def detect_code_language(caption: str = "", code: str = "") -> str:
    """Определить идентификатор языка для Pygments (``core/code_highlighter.py``).

    Приоритет:
    1) расширение файла в подписи листинга (``ThrowBall.cs`` → ``csharp``);
    2) явное упоминание языка в подписи (``на языке C#`` → ``csharp``);
    3) лёгкая эвристика по самому коду.

    Если уверенного совпадения нет — возвращает ``""``.
    """
    cap = caption or ""
    if cap:
        ext_match = _CAPTION_FILE_EXT_RE.search(cap)
        if ext_match:
            ext = ext_match.group(1).lower()
            lang = _EXT_TO_LANG.get(ext, "")
            if lang:
                return lang
        for pattern, lang in _CAPTION_LANG_PATTERNS:
            if pattern.search(cap):
                return lang

    src = code or ""
    if not src.strip():
        return ""
    stripped = src.lstrip()
    low = stripped.lower()

    if low.startswith("<!doctype html") or ("<html" in low and "</html>" in low):
        return "html"
    if low.startswith("<?xml"):
        return "xml"
    if low.startswith("<?php"):
        return "php"
    if re.match(r"^#!\s*/(?:usr/)?bin/(?:env\s+)?(?:ba)?sh\b", stripped):
        return "bash"
    if re.match(r"^#!\s*/(?:usr/)?bin/(?:env\s+)?python", stripped):
        return "python"

    # C# (Unity / .NET)
    if (
        re.search(r"(?m)^\s*using\s+(?:System|UnityEngine|Microsoft)\b[^;]*;", src)
        and re.search(r"\b(?:class|struct|interface|namespace|public\s+void|private\s+void|MonoBehaviour)\b", src)
    ):
        return "csharp"
    if re.search(r"\bMonoBehaviour\b", src) or (
        re.search(r"(?m)^\s*namespace\s+[\w.]+\s*\{", src)
        and re.search(r"\b(?:public|private|protected|internal)\s+(?:static\s+)?(?:class|void|string|int|bool)\b", src)
    ):
        return "csharp"

    # C / C++
    if re.search(r"(?m)^\s*#include\s*[<\"][^>\"]+[>\"]", src):
        if re.search(r"\b(?:std::|cout\b|cin\b|vector\s*<|string\b|namespace\s+\w+|class\s+\w+|nullptr\b)", src):
            return "cpp"
        return "c"

    # Python
    if re.search(r"(?m)^\s*if\s+__name__\s*==\s*['\"]__main__['\"]\s*:", src):
        return "python"
    if re.search(r"(?m)^\s*def\s+[A-Za-z_]\w*\s*\([^)]*\)\s*(?:->\s*[^:]+)?:", src) and re.search(
        r"(?m)(?:^\s*(?:import|from)\s+\w+|\bself\b|\breturn\b|\bprint\s*\(|\belif\b)", src
    ):
        return "python"

    # Java
    if re.search(r"\bpublic\s+static\s+void\s+main\s*\(\s*String", src) or "System.out.print" in src:
        return "java"

    # Go / Rust
    if re.search(r"(?m)^\s*package\s+\w+", src) and re.search(r"(?m)^\s*func\s+\w+\s*\(", src):
        return "go"
    if re.search(r"(?m)^\s*(?:pub\s+)?fn\s+\w+\s*\(", src) and re.search(r"\b(?:let\s+mut|println!|impl\s+)\b", src):
        return "rust"

    # SQL
    if re.search(r"(?is)\bselect\b.+\bfrom\b", src) or re.search(
        r"(?i)\b(?:create\s+table|insert\s+into|alter\s+table|update\s+\w+\s+set)\b", src
    ):
        return "sql"

    # JavaScript / TypeScript
    if re.search(r"\b(?:console\.log\s*\(|document\.getElementById\s*\(|export\s+default\b)", src):
        if re.search(r":\s*(?:string|number|boolean|any|void)\b|\binterface\s+\w+\s*\{", src):
            return "typescript"
        return "javascript"
    if re.search(r"(?m)^\s*function\s+\w+\s*\(", src) and re.search(r"\b(?:const|let|var)\s+\w+\s*=", src):
        return "javascript"

    # PowerShell
    if re.search(r"(?i)\b(?:Write-Host|Get-ChildItem|Set-Location|New-Object)\b", src):
        return "powershell"

    # Pascal
    if re.search(r"(?i)(?m)^\s*program\s+\w+\s*;", src) and re.search(r"(?is)\bbegin\b.+\bend\.", src):
        return "pascal"

    # JSON (строгий парсинг только если объект/массив)
    if (stripped.startswith("{") and stripped.endswith("}")) or (
        stripped.startswith("[") and stripped.endswith("]")
    ):
        import json

        try:
            json.loads(stripped)
            return "json"
        except (ValueError, TypeError):
            pass

    return ""

GOST_PAGE_WIDTH_CM = 21.0
GOST_PAGE_HEIGHT_CM = 29.7
GOST_MARGIN_TOP_CM = 2.0
GOST_MARGIN_BOTTOM_CM = 2.0
GOST_MARGIN_LEFT_CM = 3.0
GOST_MARGIN_RIGHT_CM = 1.5
GOST_MARGIN_TOLERANCE_CM = 0.1
GOST_PAGE_SIZE_TOLERANCE_CM = 0.3

GOST_FONT_NAME = "Times New Roman"
GOST_LINE_SPACING = 1.5
GOST_LINE_SPACING_TOLERANCE = 0.08
GOST_FIRST_LINE_INDENT_CM = 1.25
GOST_INDENT_TOLERANCE_CM = 0.12
GOST_TEXT_WIDTH_CM = 16.5

MONOSPACE_FONTS = frozenset(
    {
        "courier new",
        "courier",
        "consolas",
        "dejavu sans mono",
        "fira code",
        "jetbrains mono",
        "source code pro",
        "lucida console",
        "menlo",
        "monaco",
        "cascadia code",
        "cascadia mono",
    }
)

AUDIT_CATEGORIES: tuple[str, ...] = (
    "Поля и колонтитулы",
    "Шрифты и абзацы",
    "Заголовки",
    "Таблицы",
    "Рисунки",
    "Формулы",
    "Списки",
    "Ссылки",
    "Структура",
)

# --- Карты стилей (стандартные Word + официальные стили ГУАП) ---

_BODY_STYLES = frozenset(
    {
        "normal",
        "обычный",
        "body text",
        "основной текст",
        "примечание",
        "normal (web)",
        "default",
    }
)
_HEADING1_STYLES = frozenset(
    {
        "heading 1",
        "heading1",
        "заголовок 1",
        "заголовок раздела",
    }
)
_HEADING2_STYLES = frozenset(
    {
        "heading 2",
        "heading2",
        "заголовок 2",
        "заголовок подраздела",
    }
)
_HEADING3_STYLES = frozenset(
    {
        "heading 3",
        "heading3",
        "заголовок 3",
        "заголовок пункта",
    }
)
_SPECIAL_SECTION_STYLES = frozenset(
    {
        "структурный элемент (содержание)",
        "структурный элемент (без содержания)",
    }
)
_APPENDIX_STYLES = frozenset(
    {
        "заголовок приложения",
    }
)
_NOTE_STYLES = frozenset(
    {
        "примечание",
    }
)
_FIGURE_CAPTION_STYLES = frozenset(
    {
        "подрисуночный текст",
    }
)
_LIST_STYLES = frozenset(
    {
        "list paragraph",
        "абзац списка",
        "list bullet",
        "list bullet 2",
        "list bullet 3",
        "list number",
        "list number 2",
        "list number 3",
        "список нумерованный",
        "список маркированный",
        "список нумерованный со скобкой",
    }
)
_CAPTION_STYLES = frozenset(
    {
        "название объекта, таблицы",
        "рисунок",
        "подрисуночный текст",
        "caption",
        "название объекта",
    }
)
_TOC_STYLE_PREFIXES = ("toc", "оглавление", "содержание")

# --- Регулярные выражения ---

_TITLE_MARKERS_RE = re.compile(
    r"(министерство\s+науки|минобрнауки|"
    r"санкт[\-–—]петербургский\s+государственный\s+университет|"
    r"аэрокосмического\s+приборостроения|\bгуап\b|"
    r"отч[её]т\s+о\s+выполнении|отч[её]т\s+(?:о|по)\s+(?:лабораторной|практической|практике)|"
    r"кафедра\s+№?\s*\d+|санкт[\-–—]петербург\s+20\d{2}|"
    r"защищ[её]н[ао]?\s+с\s+оценкой|работу\s+выполнил|допустить\s+к\s+защите)",
    re.IGNORECASE,
)
_ASSIGNMENT_BLANK_HEADER_RE = re.compile(
    r"^\s*(?:"
    r"задание\s+на\s+(?:выполнение\s+)?(?:"
    r"курсов(?:ую\s+работу|ой\s+проект|ой\s+работы|ого\s+проекта)(?:\s*\([^)]*\))?"
    r"|выпускн(?:ую|ой)\s+квалификационн(?:ую|ой)\s+работ[уы]"
    r"|бакалаврск(?:ую|ой)\s+работ[уы]"
    r"|магистерск(?:ую\s+диссертацию|ой\s+диссертации)"
    r"|дипломн(?:ый\s+проект|ого\s+проекта|ую\s+работу|ой\s+работы)"
    r"|вкр"
    r")"
    r"|индивидуальное\s+задание(?:\s+(?:на|по)\s+.{0,160})?"
    r")\s*$",
    re.IGNORECASE,
)
_ASSIGNMENT_BLANK_FOOTER_RE = re.compile(
    r"(задание\s+принял[и]?\s+к\s+исполнению|санкт[\-–—]петербург\s+20\d{2}|"
    r"срок\s+(?:сдачи|представления))",
    re.IGNORECASE,
)
_ASSIGNMENT_BLANK_NON_CONTENT_RE = re.compile(
    r"(министерство\s+науки|минобрнауки|утверждаю|согласовано|кафедра\s+|"
    r"календарный\s+план|руководител|консультант|задание\s+принял|"
    r"основные\s+исходные\s+данные|перечень\s+и\s+примерное\s+содержание|"
    r"санкт[\-–—]петербург\s+20\d{2})",
    re.IGNORECASE,
)
_TOC_TITLE_RE = re.compile(r"^\s*(?:содержание|оглавление)\s*$", re.IGNORECASE)
_SPECIAL_TITLES_MAP: dict[str, tuple[str, str]] = {
    "содержание": ("toc", "СОДЕРЖАНИЕ"),
    "оглавление": ("toc", "ОГЛАВЛЕНИЕ"),
    "реферат": ("abstract", "РЕФЕРАТ"),
    "термины и определения": ("terms", "ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ"),
    "перечень сокращений и обозначений": ("abbreviations", "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ"),
    "обозначения и сокращения": ("abbreviations", "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ"),
    "сокращения и обозначения": ("abbreviations", "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ"),
    "введение": ("intro", "ВВЕДЕНИЕ"),
    "заключение": ("conclusions", "ЗАКЛЮЧЕНИЕ"),
    "выводы": ("conclusions", "Выводы"),
    "вывод": ("conclusions", "Выводы"),
    "список использованных источников": ("references", "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"),
    "список литературы": ("references", "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"),
    "список использованной литературы": ("references", "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"),
    "библиографический список": ("references", "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"),
    "использованные источники": ("references", "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"),
    "литература": ("references", "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"),
}
_CAPTION_LINE_RE = re.compile(
    r"^\s*(Таблица|Рисунок|Листинг)\s+((?:(?-i:[А-ЯЁA-Z])\.\d+|\d+(?:\.\d+)*))?\s*(?:[–—\-:.]\s*(.*?))?\s*$",
    re.IGNORECASE,
)
_APPENDIX_LABEL_ONLY_RE = re.compile(
    r"^\s*ПРИЛОЖЕНИЕ(?:\s+([А-ЯЁA-Z]|\d+))?\s*$",
    re.IGNORECASE,
)
_APPENDIX_SINGLE_LINE_RE = re.compile(
    r"^\s*ПРИЛОЖЕНИЕ\s+([А-ЯЁA-Z]|\d+)\s*[.:–—-]\s*(.+?)\s*$",
    re.IGNORECASE,
)
_NOTE_SINGLE_LINE_RE = re.compile(
    r"^\s*Примечание\s*(?:[–—:-]+)\s*(.+?)\s*$",
    re.IGNORECASE,
)
_NOTES_GROUP_HEADER_RE = re.compile(r"^\s*Примечания\s*:?\s*$", re.IGNORECASE)
_NOTES_GROUP_ITEM_RE = re.compile(r"^\s*(\d+)[.)]?\s+(.+?)\s*$")
_TABLE_SOURCE_LINE_RE = re.compile(r"^\s*Источник(?:и)?\s*[:：]\s*(.+?)\s*$", re.IGNORECASE)
_ABSTRACT_STATS_RE = re.compile(r"^\s*Отч[её]т\s+\d*\s*с\.", re.IGNORECASE)
_NUMPAGES_FIELD_RE = re.compile(r"\bNUMPAGES\b", re.IGNORECASE)
_TERM_HEADER_COL1 = frozenset(
    {"термин", "обозначение", "сокращение", "сокращения", "термины", "обозначение / сокращение"}
)
_TERM_HEADER_COL2 = frozenset({"определение", "расшифровка", "значение", "описание", "пояснение"})
_NUMERIC_H1_RE = re.compile(r"^\s*(\d+)([.)]?)\s+(.+?)\s*$")
_NUMERIC_H2_RE = re.compile(r"^\s*(\d+\.\d+)([.)]?)\s+(.+?)\s*$")
_NUMERIC_H3_RE = re.compile(r"^\s*(\d+\.\d+\.\d+(?:\.\d+)*)([.)]?)\s+(.+?)\s*$")
_BIB_ITEM_RE = re.compile(r"^\s*([1-9]\d{0,2})(?:\s*([.)]))?\s+(.+?)\s*$")
_PLAIN_BULLET_RE = re.compile(r"^\s*([•\-–—*])\s+(.+?)\s*$")
_PLAIN_NUMBERED_RE = re.compile(r"^\s*(\d+)([.)])\s+(.+?)\s*$")
_PAGE_NUMBER_TAIL_RE = re.compile(r"^(.+?)\s*\.{2,}\s*\d+\s*$")
_TAB_PAGE_TAIL_RE = re.compile(r"^(.+?)\t+\d+\s*$")
_TOC_FIELD_RE = re.compile(r"\bTOC\b", re.IGNORECASE)
_PAGE_FIELD_RE = re.compile(r"\bPAGE\b", re.IGNORECASE)

_EMU_PER_CM = 360000.0
_TWIPS_PER_CM = 566.929133858
_NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_NS_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_NS_WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
_NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
_NS_DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
_NS_V = "urn:schemas-microsoft-com:vml"

_EXT_BY_CONTENT_TYPE = {
    "image/png": ".png",
    "image/jpeg": ".jpg",
    "image/jpg": ".jpg",
    "image/gif": ".gif",
    "image/bmp": ".bmp",
    "image/webp": ".webp",
    "image/tiff": ".png",
    "image/x-emf": ".png",
    "image/x-wmf": ".png",
}

_ALIGN_LABELS = {
    WD_ALIGN_PARAGRAPH.LEFT: "по левому краю",
    WD_ALIGN_PARAGRAPH.CENTER: "по центру",
    WD_ALIGN_PARAGRAPH.RIGHT: "по правому краю",
    WD_ALIGN_PARAGRAPH.JUSTIFY: "по ширине",
    WD_ALIGN_PARAGRAPH.DISTRIBUTE: "распределённое",
}


# ---------------------------------------------------------------------------
# Структуры данных
# ---------------------------------------------------------------------------


@dataclass
class AuditEntry:
    """Одна запись журнала ГОСТ-аудита («что было → к чему приводится»)."""

    category: str
    location: str
    snippet: str
    before: str
    after: str
    severity: str = "fixed"  # "fixed" | "manual"
    markdown_line: int | None = None


@dataclass
class DocxImportOptions:
    """Параметры импорта и перевёрстки готового .docx."""

    skip_title_page: bool = True
    skip_toc: bool = True
    extract_images: bool = True
    target_options: ReportOptions = field(default_factory=ReportOptions)


@dataclass
class DocxImportResult:
    """Результат разбора .docx в Markdown, слоты рисунков и отчёт аудита."""

    source_path: str
    markdown: str
    image_attachments: dict[str, list[str]] = field(default_factory=dict)
    stats: dict[str, int] = field(default_factory=dict)
    audit_entries: list[AuditEntry] = field(default_factory=list)
    manual_review_items: list[AuditEntry] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Утилиты для OpenXML и форматирования
# ---------------------------------------------------------------------------


def _snippet(text: str, limit: int = 60) -> str:
    clean = re.sub(r"\s+", " ", (text or "")).strip()
    if len(clean) <= limit:
        return clean
    return clean[: limit - 1].rstrip() + "…"


def _emu_to_cm(val: Any) -> float | None:
    if val is None:
        return None
    try:
        return float(val) / _EMU_PER_CM
    except (TypeError, ValueError):
        return None


def _fmt_cm(val: float | None) -> str:
    if val is None:
        return "не задано"
    return f"{val:.2f}".rstrip("0").rstrip(".") + " см"


def _iter_body_items(doc: DocumentType) -> Iterator[Paragraph | Table]:
    """Обход дочерних ``<w:p>`` и ``<w:tbl>`` тела документа в исходном порядке."""
    body = doc.element.body
    p_tag = qn("w:p")
    tbl_tag = qn("w:tbl")
    for child in body:
        if child.tag == p_tag:
            yield Paragraph(child, doc)
        elif child.tag == tbl_tag:
            yield Table(child, doc)


def _style_name(paragraph: Paragraph) -> str:
    try:
        name = paragraph.style.name if paragraph.style is not None else ""
    except Exception:  # noqa: BLE001
        name = ""
    return (name or "").strip()


def _style_name_low(paragraph: Paragraph) -> str:
    return _style_name(paragraph).lower()


def _style_id_low(paragraph: Paragraph) -> str:
    try:
        sid = paragraph.style.style_id if paragraph.style is not None else ""
    except Exception:  # noqa: BLE001
        sid = ""
    if not sid:
        ppr = paragraph._p.find(qn("w:pPr"))
        if ppr is not None:
            pst = ppr.find(qn("w:pStyle"))
            if pst is not None:
                sid = pst.get(qn("w:val")) or ""
    return (sid or "").strip().lower()


def _resolve_style_chain(style: Any) -> list[Any]:
    """Цепочка стилей от текущего до базового (без циклов)."""
    chain: list[Any] = []
    seen: set[int] = set()
    cur = style
    while cur is not None and id(cur) not in seen:
        seen.add(id(cur))
        chain.append(cur)
        try:
            cur = getattr(cur, "base_style", None)
        except Exception:  # noqa: BLE001
            break
    return chain


def _get_doc_defaults_font(doc: DocumentType) -> tuple[str | None, float | None]:
    """Извлечь шрифт и размер из ``w:docDefaults`` (styles.xml), если заданы."""
    font_name: str | None = None
    font_size_pt: float | None = None
    try:
        styles_el = doc.styles.element
        rpr_default = styles_el.find(f".//{{{_NS_W}}}docDefaults/{{{_NS_W}}}rPrDefault/{{{_NS_W}}}rPr")
        if rpr_default is not None:
            rfonts = rpr_default.find(f"{{{_NS_W}}}rFonts")
            if rfonts is not None:
                font_name = (
                    rfonts.get(f"{{{_NS_W}}}ascii")
                    or rfonts.get(f"{{{_NS_W}}}hAnsi")
                    or rfonts.get(f"{{{_NS_W}}}cs")
                )
            sz = rpr_default.find(f"{{{_NS_W}}}sz")
            if sz is not None and sz.get(f"{{{_NS_W}}}val"):
                font_size_pt = int(sz.get(f"{{{_NS_W}}}val")) / 2.0
    except Exception:  # noqa: BLE001
        pass
    return font_name, font_size_pt


def _effective_run_font_name(
    run: Any, paragraph: Paragraph, default_font: str | None
) -> str | None:
    if run.font.name:
        return str(run.font.name)
    rpr = run._r.find(f"{{{_NS_W}}}rPr")
    if rpr is not None:
        rfonts = rpr.find(f"{{{_NS_W}}}rFonts")
        if rfonts is not None:
            fn = (
                rfonts.get(f"{{{_NS_W}}}ascii")
                or rfonts.get(f"{{{_NS_W}}}hAnsi")
                or rfonts.get(f"{{{_NS_W}}}cs")
            )
            if fn:
                return str(fn)
    for st in _resolve_style_chain(paragraph.style):
        try:
            if st.font is not None and st.font.name:
                return str(st.font.name)
        except Exception:  # noqa: BLE001
            continue
    return default_font


def _effective_run_font_size(
    run: Any, paragraph: Paragraph, default_size: float | None
) -> float | None:
    if run.font.size is not None:
        try:
            return float(run.font.size.pt)
        except Exception:  # noqa: BLE001
            pass
    for st in _resolve_style_chain(paragraph.style):
        try:
            if st.font is not None and st.font.size is not None:
                return float(st.font.size.pt)
        except Exception:  # noqa: BLE001
            continue
    return default_size


def _effective_paragraph_format(paragraph: Paragraph) -> dict[str, Any]:
    """Собрать эффективные параметры форматирования абзаца с учётом наследования стилей."""
    alignment = paragraph.alignment
    line_spacing = paragraph.paragraph_format.line_spacing
    first_line_indent = paragraph.paragraph_format.first_line_indent
    left_indent = paragraph.paragraph_format.left_indent
    space_before = paragraph.paragraph_format.space_before
    space_after = paragraph.paragraph_format.space_after

    for st in _resolve_style_chain(paragraph.style):
        pf = getattr(st, "paragraph_format", None)
        if pf is None:
            continue
        if alignment is None and pf.alignment is not None:
            alignment = pf.alignment
        if line_spacing is None and pf.line_spacing is not None:
            line_spacing = pf.line_spacing
        if first_line_indent is None and pf.first_line_indent is not None:
            first_line_indent = pf.first_line_indent
        if left_indent is None and pf.left_indent is not None:
            left_indent = pf.left_indent
        if space_before is None and pf.space_before is not None:
            space_before = pf.space_before
        if space_after is None and pf.space_after is not None:
            space_after = pf.space_after

    # Если w:line задано в pt (Length), переведём условно для сравнения; если float — это множитель.
    line_spacing_mult: float | None = None
    line_spacing_pt: float | None = None
    if isinstance(line_spacing, (int, float)):
        # python-docx возвращает float как множитель (1.0, 1.15, 1.5), Length — как int EMU
        if isinstance(line_spacing, float):
            line_spacing_mult = float(line_spacing)
        else:
            # Length (EMU)
            line_spacing_pt = float(line_spacing) / 12700.0
    elif line_spacing is not None and hasattr(line_spacing, "pt"):
        line_spacing_pt = float(line_spacing.pt)

    return {
        "alignment": alignment,
        "line_spacing_mult": line_spacing_mult,
        "line_spacing_pt": line_spacing_pt,
        "first_line_indent_cm": _emu_to_cm(first_line_indent),
        "left_indent_cm": _emu_to_cm(left_indent),
        "space_before_pt": float(space_before.pt) if space_before is not None and hasattr(space_before, "pt") else None,
        "space_after_pt": float(space_after.pt) if space_after is not None and hasattr(space_after, "pt") else None,
    }


def _effective_paragraph_fonts(
    paragraph: Paragraph,
    default_font: str | None,
    default_size: float | None,
) -> dict[str, Any]:
    """Собрать доминирующий шрифт, размер, признаки жирного и цветного текста."""
    fonts: list[str] = []
    sizes: list[float] = []
    has_bold = False
    has_color = False
    non_empty_runs = 0

    style_bold = False
    for st in _resolve_style_chain(paragraph.style):
        try:
            b_val = st.font.bold if st.font is not None else None
            if b_val is not None:
                style_bold = bool(b_val)
                break
        except Exception:  # noqa: BLE001
            continue

    bold_flags: list[bool] = []
    for run in paragraph.runs:
        txt = run.text or ""
        if not txt.strip():
            continue
        non_empty_runs += 1
        fn = _effective_run_font_name(run, paragraph, default_font)
        if fn:
            fonts.append(fn)
        fs = _effective_run_font_size(run, paragraph, default_size)
        if fs is not None:
            sizes.append(fs)
        is_run_bold = (run.bold is True) or (run.bold is None and style_bold)
        bold_flags.append(is_run_bold)
        if is_run_bold:
            has_bold = True
        try:
            rgb = run.font.color.rgb if run.font.color is not None else None
            if rgb is not None and str(rgb).upper() not in ("000000", "AUTO"):
                has_color = True
        except Exception:  # noqa: BLE001
            pass

    if non_empty_runs == 0:
        # Берём значения из стиля абзаца
        for st in _resolve_style_chain(paragraph.style):
            try:
                if st.font.name and not fonts:
                    fonts.append(str(st.font.name))
                if st.font.size is not None and not sizes:
                    sizes.append(float(st.font.size.pt))
            except Exception:  # noqa: BLE001
                continue

    dominant_font = max(set(fonts), key=fonts.count) if fonts else (default_font or "")
    dominant_size = max(set(sizes), key=sizes.count) if sizes else default_size
    all_bold = bool(bold_flags) and all(bold_flags)
    return {
        "font": dominant_font,
        "fonts": sorted(set(fonts)),
        "size": dominant_size,
        "sizes": sorted(set(sizes)),
        "has_bold": has_bold,
        "all_bold": all_bold,
        "has_color": has_color,
    }


def _has_explicit_page_break_after(paragraph: Paragraph) -> bool:
    for br in paragraph._p.iter(qn("w:br")):
        if br.get(qn("w:type")) == "page":
            return True
    return False


def _has_page_break_before(paragraph: Paragraph) -> bool:
    ppr = paragraph._p.find(qn("w:pPr"))
    if ppr is not None:
        el = ppr.find(qn("w:pageBreakBefore"))
        if el is not None:
            val = el.get(qn("w:val"))
            if val is None or val.lower() not in ("0", "false", "off"):
                return True
    return False


def _has_page_break(paragraph: Paragraph) -> bool:
    return _has_explicit_page_break_after(paragraph) or _has_page_break_before(paragraph)


def _has_numpages_field(paragraph: Paragraph) -> bool:
    for instr in paragraph._p.iter(qn("w:instrText")):
        if instr.text and _NUMPAGES_FIELD_RE.search(instr.text):
            return True
    for fld in paragraph._p.iter(qn("w:fldSimple")):
        instr = fld.get(qn("w:instr")) or ""
        if _NUMPAGES_FIELD_RE.search(instr):
            return True
    return False


def _is_borderless_table(table: Table) -> bool:
    """Проверить, оформлена ли таблица без видимых границ (как TERM_TABLE в ГУАП)."""
    tbl_pr = table._tbl.find(qn("w:tblPr"))
    if tbl_pr is not None:
        borders = tbl_pr.find(qn("w:tblBorders"))
        if borders is not None:
            vals = [
                (borders.find(qn(f"w:{side}")).get(qn("w:val")) or "").lower()
                for side in ("top", "left", "bottom", "right", "insideH", "insideV")
                if borders.find(qn(f"w:{side}")) is not None
            ]
            if vals and all(v in ("none", "nil") for v in vals):
                return True
    return False


def _is_term_header_row(row: list[str]) -> bool:
    if len(row) < 2:
        return False
    c1 = row[0].strip().lower()
    c2 = row[1].strip().lower()
    return c1 in _TERM_HEADER_COL1 and c2 in _TERM_HEADER_COL2


def _row_is_tbl_header(table: Table, row_idx: int) -> bool:
    try:
        tr = table.rows[row_idx]._tr
    except IndexError:
        return False
    tr_pr = tr.find(qn("w:trPr"))
    return tr_pr is not None and tr_pr.find(qn("w:tblHeader")) is not None


def _looks_like_caps_keywords_line(text: str) -> bool:
    s = text.strip()
    if not s or "," not in s:
        return False
    if re.search(r"[a-zа-яё]", s):
        return False
    if not re.search(r"[A-ZА-ЯЁ]{2,}", s):
        return False
    parts = [p.strip() for p in s.split(",") if p.strip()]
    return len(parts) >= 2


def _has_toc_field(paragraph: Paragraph) -> bool:
    for instr in paragraph._p.iter(qn("w:instrText")):
        if instr.text and _TOC_FIELD_RE.search(instr.text):
            return True
    for fld in paragraph._p.iter(qn("w:fldSimple")):
        instr = fld.get(qn("w:instr")) or ""
        if _TOC_FIELD_RE.search(instr):
            return True
    return False


_ORDERED_NUM_FMTS = frozenset(
    {
        "decimal",
        "decimalzero",
        "lowerletter",
        "upperletter",
        "lowerroman",
        "upperroman",
        "russianlower",
        "russianupper",
    }
)
_HEADING_NUM_FMTS = frozenset({"decimal", "decimalzero"})
_HEADING_LVL_TEXT_RE = re.compile(r"^\s*(%\d+(?:\.%\d+)*)\.?\s*$")
_LEADING_SECTION_NUM_RE = re.compile(r"^\s*\d+(?:\.\d+)*[.)]?\s+")
_MULTI_SENTENCE_RE = re.compile(r"(?<![А-ЯЁA-Z])\.\s+[А-ЯЁA-Z]|[!?]\s+\S")
_TERM_PREFIX_RE = re.compile(r"^[A-Za-zА-Яа-яЁё0-9 ()_/\-«»\"']{1,42}:\s+\S")


@dataclass
class _NumberingLevelInfo:
    num_fmt: str | None = None
    start: int | None = None
    lvl_text: str | None = None
    lvl_left_cm: float | None = None


def _is_heading_candidate_text(
    plain_text: str,
    *,
    allow_trailing_dot: bool = False,
    max_len: int = 140,
) -> bool:
    """Проверить, что текст похож на заголовок, а не на длинный абзац или элемент перечисления."""
    s = plain_text.strip()
    if not s or len(s) > max_len:
        return False
    if s.endswith((";", ":", ",", "?", "!")):
        return False
    if not allow_trailing_dot and s.endswith("."):
        return False
    body = _LEADING_SECTION_NUM_RE.sub("", s, count=1).strip() or s
    if _MULTI_SENTENCE_RE.search(body):
        return False
    return True


def _heading_level_from_lvl_text(lvl_text: str | None, ilvl: int) -> int | None:
    """Определить уровень заголовка (1..3) по ``w:lvlText`` (``%1``, ``%1.``, ``%1.%2``)."""
    if not lvl_text:
        return None
    if not _HEADING_LVL_TEXT_RE.match(lvl_text):
        return None
    placeholders = re.findall(r"%\d+", lvl_text)
    if len(placeholders) >= 2:
        return min(len(placeholders), 3)
    return min(max(ilvl, 0) + 1, 3)


def _effective_outline_level(paragraph: Paragraph) -> int | None:
    """Вернуть эффективный ``w:outlineLvl`` (0..8) из абзаца или цепочки стилей."""
    ppr = paragraph._p.find(qn("w:pPr"))
    if ppr is not None:
        ol = ppr.find(qn("w:outlineLvl"))
        if ol is not None and ol.get(qn("w:val")) is not None:
            try:
                val = int(ol.get(qn("w:val")))
                return val if 0 <= val <= 8 else None
            except ValueError:
                pass
    for st in _resolve_style_chain(paragraph.style):
        st_el = getattr(st, "element", None)
        if st_el is None:
            continue
        st_ppr = st_el.find(qn("w:pPr"))
        if st_ppr is None:
            continue
        ol = st_ppr.find(qn("w:outlineLvl"))
        if ol is not None and ol.get(qn("w:val")) is not None:
            try:
                val = int(ol.get(qn("w:val")))
                return val if 0 <= val <= 8 else None
            except ValueError:
                continue
    return None


def _resolve_effective_num_pr(paragraph: Paragraph) -> tuple[str | None, int]:
    """Разрешить эффективные ``(num_id, ilvl)`` по цепочке OOXML ``pPr -> style/basedOn``.

    Возвращает ``(None, 0)``, если ``numId`` отсутствует или явно сброшен в ``"0"``.
    """
    ppr = paragraph._p.find(qn("w:pPr"))
    num_id: str | None = None
    ilvl: int | None = None

    if ppr is not None:
        np_el = ppr.find(qn("w:numPr"))
        if np_el is not None:
            nid_el = np_el.find(qn("w:numId"))
            if nid_el is not None and nid_el.get(qn("w:val")) is not None:
                raw_nid = str(nid_el.get(qn("w:val"))).strip()
                if raw_nid == "0":
                    return None, 0
                num_id = raw_nid
            ilvl_el = np_el.find(qn("w:ilvl"))
            if ilvl_el is not None and ilvl_el.get(qn("w:val")) is not None:
                try:
                    ilvl = max(0, int(ilvl_el.get(qn("w:val"))))
                except ValueError:
                    ilvl = 0

    if num_id is None:
        for st in _resolve_style_chain(paragraph.style):
            st_el = getattr(st, "element", None)
            if st_el is None:
                continue
            st_ppr = st_el.find(qn("w:pPr"))
            if st_ppr is None:
                continue
            np_el = st_ppr.find(qn("w:numPr"))
            if np_el is None:
                continue
            nid_el = np_el.find(qn("w:numId"))
            if nid_el is not None and nid_el.get(qn("w:val")) is not None:
                raw_nid = str(nid_el.get(qn("w:val"))).strip()
                if raw_nid == "0":
                    return None, 0
                num_id = raw_nid
            if ilvl is None:
                ilvl_el = np_el.find(qn("w:ilvl"))
                if ilvl_el is not None and ilvl_el.get(qn("w:val")) is not None:
                    try:
                        ilvl = max(0, int(ilvl_el.get(qn("w:val"))))
                    except ValueError:
                        ilvl = 0
            if num_id is not None:
                break

    if not num_id or num_id == "0":
        return None, 0
    return num_id, (ilvl if ilvl is not None else 0)


def _lookup_numbering_level(
    doc: DocumentType, num_id: str, level: int
) -> _NumberingLevelInfo:
    """Прочитать ``(numFmt, start, lvlText, lvl_left_cm)`` из ``word/numbering.xml`` с учётом ``w:lvlOverride``."""
    try:
        numbering_part = doc.part.numbering_part
        if numbering_part is None:
            return _NumberingLevelInfo()
        root = numbering_part.element
        target_num = None
        for num in root.findall(f"{{{_NS_W}}}num"):
            if num.get(f"{{{_NS_W}}}numId") == str(num_id):
                target_num = num
                break
        if target_num is None:
            return _NumberingLevelInfo()

        start_override: int | None = None
        lvl_override_lvl = None
        for ov in target_num.findall(f"{{{_NS_W}}}lvlOverride"):
            if ov.get(f"{{{_NS_W}}}ilvl") == str(level):
                so = ov.find(f"{{{_NS_W}}}startOverride")
                if so is not None and so.get(f"{{{_NS_W}}}val") is not None:
                    try:
                        start_override = int(so.get(f"{{{_NS_W}}}val"))
                    except ValueError:
                        pass
                cand_lvl = ov.find(f"{{{_NS_W}}}lvl")
                if cand_lvl is not None:
                    lvl_override_lvl = cand_lvl
                break

        target_lvl = lvl_override_lvl
        if target_lvl is None:
            ab = target_num.find(f"{{{_NS_W}}}abstractNumId")
            abstract_id = ab.get(f"{{{_NS_W}}}val") if ab is not None else None
            if abstract_id is None:
                return _NumberingLevelInfo(start=start_override)
            for ab_el in root.findall(f"{{{_NS_W}}}abstractNum"):
                if ab_el.get(f"{{{_NS_W}}}abstractNumId") == abstract_id:
                    for lvl in ab_el.findall(f"{{{_NS_W}}}lvl"):
                        if lvl.get(f"{{{_NS_W}}}ilvl") == str(level):
                            target_lvl = lvl
                            break
                    if target_lvl is None:
                        target_lvl = ab_el.find(f"{{{_NS_W}}}lvl")
                    break

        if target_lvl is None:
            return _NumberingLevelInfo(start=start_override)

        fmt_el = target_lvl.find(f"{{{_NS_W}}}numFmt")
        num_fmt = (fmt_el.get(f"{{{_NS_W}}}val") or "").strip().lower() if fmt_el is not None else None
        lt_el = target_lvl.find(f"{{{_NS_W}}}lvlText")
        lvl_text = lt_el.get(f"{{{_NS_W}}}val") if lt_el is not None else None

        start_val = start_override
        if start_val is None:
            st_el = target_lvl.find(f"{{{_NS_W}}}start")
            if st_el is not None and st_el.get(f"{{{_NS_W}}}val") is not None:
                try:
                    start_val = int(st_el.get(f"{{{_NS_W}}}val"))
                except ValueError:
                    start_val = None

        lvl_left_cm: float | None = None
        lvl_ppr = target_lvl.find(f"{{{_NS_W}}}pPr")
        if lvl_ppr is not None:
            ind_el = lvl_ppr.find(f"{{{_NS_W}}}ind")
            if ind_el is not None and ind_el.get(f"{{{_NS_W}}}left") is not None:
                try:
                    lvl_left_cm = int(ind_el.get(f"{{{_NS_W}}}left")) / _TWIPS_PER_CM
                except ValueError:
                    lvl_left_cm = None

        return _NumberingLevelInfo(
            num_fmt=num_fmt,
            start=start_val,
            lvl_text=lvl_text,
            lvl_left_cm=lvl_left_cm,
        )
    except Exception:  # noqa: BLE001
        return _NumberingLevelInfo()


def _get_list_info(
    paragraph: Paragraph, doc: DocumentType
) -> tuple[bool, bool, int, str | None, int | None, str | None, float | None]:
    """Вернуть ``(is_list, is_ordered, level_0_based, num_id, start_val, lvl_text, lvl_left_cm)`` строго по ``numbering.xml``.

    Стиль ``List Paragraph`` (``Абзац списка``) и наличие ``<w:numPr>`` с ``numId="0"``
    или ``numFmt="none"`` НЕ считаются списком.
    """
    num_id, level = _resolve_effective_num_pr(paragraph)
    if num_id is None:
        return False, False, 0, None, None, None, None

    lvl_info = _lookup_numbering_level(doc, num_id, level)
    num_fmt = lvl_info.num_fmt
    if not num_fmt or num_fmt == "none":
        return False, False, 0, None, None, None, None
    if num_fmt == "bullet":
        return True, False, level, num_id, lvl_info.start, lvl_info.lvl_text, lvl_info.lvl_left_cm
    if num_fmt in _ORDERED_NUM_FMTS:
        return True, True, level, num_id, lvl_info.start, lvl_info.lvl_text, lvl_info.lvl_left_cm
    return False, False, 0, None, None, None, None


# ---------------------------------------------------------------------------
# Преобразование OMML -> приближённый LaTeX
# ---------------------------------------------------------------------------


def _omml_to_latex(element: etree._Element) -> str:
    """Рекурсивно извлечь приближённый LaTeX/текст из узла ``m:oMath`` / ``m:oMathPara``."""
    tag = etree.QName(element).localname

    if tag in ("t",):
        return element.text or ""
    if tag == "f":  # дробь
        num_el = element.find(f"{{{_NS_M}}}num")
        den_el = element.find(f"{{{_NS_M}}}den")
        num = _omml_to_latex(num_el) if num_el is not None else ""
        den = _omml_to_latex(den_el) if den_el is not None else ""
        return f"\\frac{{{num.strip()}}}{{{den.strip()}}}"
    if tag == "sSup":  # верхний индекс
        e_el = element.find(f"{{{_NS_M}}}e")
        sup_el = element.find(f"{{{_NS_M}}}sup")
        base = _omml_to_latex(e_el) if e_el is not None else ""
        sup = _omml_to_latex(sup_el) if sup_el is not None else ""
        return f"{base.strip()}^{{{sup.strip()}}}"
    if tag == "sSub":  # нижний индекс
        e_el = element.find(f"{{{_NS_M}}}e")
        sub_el = element.find(f"{{{_NS_M}}}sub")
        base = _omml_to_latex(e_el) if e_el is not None else ""
        sub = _omml_to_latex(sub_el) if sub_el is not None else ""
        return f"{base.strip()}_{{{sub.strip()}}}"
    if tag == "sSubSup":
        e_el = element.find(f"{{{_NS_M}}}e")
        sub_el = element.find(f"{{{_NS_M}}}sub")
        sup_el = element.find(f"{{{_NS_M}}}sup")
        base = _omml_to_latex(e_el) if e_el is not None else ""
        sub = _omml_to_latex(sub_el) if sub_el is not None else ""
        sup = _omml_to_latex(sup_el) if sup_el is not None else ""
        return f"{base.strip()}_{{{sub.strip()}}}^{{{sup.strip()}}}"
    if tag == "rad":  # корень
        deg_el = element.find(f"{{{_NS_M}}}deg")
        e_el = element.find(f"{{{_NS_M}}}e")
        deg = _omml_to_latex(deg_el).strip() if deg_el is not None else ""
        body = _omml_to_latex(e_el).strip() if e_el is not None else ""
        if deg:
            return f"\\sqrt[{deg}]{{{body}}}"
        return f"\\sqrt{{{body}}}"
    if tag == "nary":  # сумма / интеграл
        chr_el = element.find(f"{{{_NS_M}}}naryPr/{{{_NS_M}}}chr")
        sym = chr_el.get(f"{{{_NS_M}}}val") if chr_el is not None else "∑"
        sym_map = {"∑": "\\sum", "∫": "\\int", "∏": "\\prod"}
        cmd = sym_map.get(sym, sym)
        sub_el = element.find(f"{{{_NS_M}}}sub")
        sup_el = element.find(f"{{{_NS_M}}}sup")
        e_el = element.find(f"{{{_NS_M}}}e")
        sub = _omml_to_latex(sub_el).strip() if sub_el is not None else ""
        sup = _omml_to_latex(sup_el).strip() if sup_el is not None else ""
        body = _omml_to_latex(e_el).strip() if e_el is not None else ""
        res = cmd
        if sub:
            res += f"_{{{sub}}}"
        if sup:
            res += f"^{{{sup}}}"
        return f"{res} {body}".strip()
    if tag == "d":  # скобки
        beg_el = element.find(f"{{{_NS_M}}}dPr/{{{_NS_M}}}begChr")
        end_el = element.find(f"{{{_NS_M}}}dPr/{{{_NS_M}}}endChr")
        beg = beg_el.get(f"{{{_NS_M}}}val") if beg_el is not None else "("
        end = end_el.get(f"{{{_NS_M}}}val") if end_el is not None else ")"
        inner = "".join(_omml_to_latex(c) for c in element if etree.QName(c).localname == "e")
        return f"{beg}{inner}{end}"
    if tag in ("rPr", "ctrlPr", "fPr", "radPr", "sSupPr", "sSubPr", "sSubSupPr", "naryPr", "dPr", "oMathParaPr"):
        return ""

    return "".join(_omml_to_latex(child) for child in element)


# ---------------------------------------------------------------------------
# Извлечение текста абзаца с гиперссылками, формулами и картинками
# ---------------------------------------------------------------------------


@dataclass
class _ExtractedImage:
    embed_id: str
    is_floating: bool  # True для wp:anchor, False для wp:inline


def _load_docx_footnotes(doc: DocumentType) -> dict[str, str]:
    """Прочитать пользовательские сноски из ``word/footnotes.xml`` (``w:id -> текст``)."""
    fn_part = None
    try:
        for rel in doc.part.rels.values():
            if rel.reltype == RT.FOOTNOTES and not rel.is_external:
                fn_part = rel.target_part
                break
    except Exception:  # noqa: BLE001
        return {}
    if fn_part is None:
        return {}
    blob = getattr(fn_part, "blob", b"")
    if not blob:
        return {}
    try:
        parser = etree.XMLParser(resolve_entities=False, no_network=True, dtd_validation=False)
        root = etree.fromstring(blob, parser=parser)
    except etree.XMLSyntaxError:
        return {}

    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    result: dict[str, str] = {}
    for fn_el in root.findall(f"{{{w_ns}}}footnote"):
        fn_type = (fn_el.get(f"{{{w_ns}}}type") or "").strip().lower()
        fn_id = (fn_el.get(f"{{{w_ns}}}id") or "").strip()
        if not fn_id or fn_id in ("-1", "0") or fn_type in ("separator", "continuationseparator"):
            continue
        p_texts: list[str] = []
        for p_el in fn_el.findall(f"{{{w_ns}}}p"):
            buf: list[str] = []
            for child in p_el:
                ln = child.tag.rsplit("}", 1)[-1] if isinstance(child.tag, str) else ""
                if ln == "r":
                    for r_ch in child:
                        r_ln = r_ch.tag.rsplit("}", 1)[-1] if isinstance(r_ch.tag, str) else ""
                        if r_ln == "t" and r_ch.text:
                            buf.append(r_ch.text)
                        elif r_ln == "tab":
                            buf.append(" ")
                        elif r_ln == "br":
                            buf.append(" ")
                        # footnoteRef пропускаем, чтобы не дублировать номер
                elif ln == "hyperlink":
                    link_buf: list[str] = []
                    for r_el in child.findall(f"{{{w_ns}}}r"):
                        for r_ch in r_el:
                            r_ln = r_ch.tag.rsplit("}", 1)[-1] if isinstance(r_ch.tag, str) else ""
                            if r_ln == "t" and r_ch.text:
                                link_buf.append(r_ch.text)
                    if link_buf:
                        buf.append("".join(link_buf))
            joined = "".join(buf).strip()
            if joined:
                p_texts.append(joined)
        full_text = " ".join(p_texts).strip()
        if full_text:
            result[fn_id] = full_text
    return result


def _extract_paragraph_contents(
    paragraph: Paragraph,
    footnote_resolver: Any = None,
) -> tuple[str, list[tuple[str, bool]], list[tuple[str, str]], list[_ExtractedImage], list[str]]:
    """Разобрать содержимое ``<w:p>``:

    Возвращает:
    - ``text``: собранный текст с ``[текст](url)`` и инлайн ``$...$`` формулами;
    - ``formulas``: список ``(latex, is_block)``;
    - ``hyperlinks``: список ``(display_text, url)``;
    - ``images``: список ``_ExtractedImage``;
    - ``risky_objects``: список описаний непереносимых объектов (надпись, диаграмма, SmartArt, сноска).
    """
    p_el = paragraph._p
    part = paragraph.part
    parts: list[str] = []
    formulas: list[tuple[str, bool]] = []
    hyperlinks: list[tuple[str, str]] = []
    images: list[_ExtractedImage] = []
    risky_objects: list[str] = []
    seen_risky: set[str] = set()

    def _add_risky(label: str) -> None:
        if label not in seen_risky:
            seen_risky.add(label)
            risky_objects.append(label)

    def _read_run_text(r_el: etree._Element) -> str:
        buf: list[str] = []
        for child in r_el:
            ln = etree.QName(child).localname
            if ln == "t":
                buf.append(child.text or "")
            elif ln == "tab":
                buf.append("\t")
            elif ln == "br":
                if child.get(qn("w:type")) != "page":
                    buf.append("\n")
            elif ln == "cr":
                buf.append("\n")
            elif ln == "drawing":
                _inspect_drawing(child)
            elif ln == "pict":
                _inspect_pict(child)
            elif ln == "footnoteReference":
                fn_id = (child.get(qn("w:id")) or "").strip()
                marker = footnote_resolver(fn_id) if (footnote_resolver is not None and fn_id) else None
                if marker:
                    buf.append(marker)
                else:
                    _add_risky("сноска")
            elif ln == "endnoteReference":
                _add_risky("сноска")
        return "".join(buf)

    def _inspect_drawing(drawing_el: etree._Element) -> None:
        is_floating = drawing_el.find(f"{{{_NS_WP}}}anchor") is not None
        # Надпись / текстовое поле внутри фигуры
        if (
            drawing_el.find(f".//{{{_NS_WPS}}}txbx") is not None
            or drawing_el.find(f".//{{{_NS_W}}}txbxContent") is not None
        ):
            _add_risky("надпись/текстовое поле (TextBox)")
        if drawing_el.find(f".//{{{_NS_C}}}chart") is not None:
            _add_risky("диаграмма Word (Chart)")
        if drawing_el.find(f".//{{{_NS_DGM}}}relIds") is not None:
            _add_risky("объект SmartArt")
        for blip in drawing_el.iter(f"{{{_NS_A}}}blip"):
            embed = blip.get(f"{{{_NS_R}}}embed")
            if embed:
                images.append(_ExtractedImage(embed_id=embed, is_floating=is_floating))

    def _inspect_pict(pict_el: etree._Element) -> None:
        if pict_el.find(f".//{{{_NS_W}}}txbxContent") is not None:
            _add_risky("надпись/текстовое поле (VML TextBox)")
        for imgdata in pict_el.iter(f"{{{_NS_V}}}imagedata"):
            embed = imgdata.get(f"{{{_NS_R}}}id")
            if embed:
                images.append(_ExtractedImage(embed_id=embed, is_floating=False))

    for child in p_el:
        tag = etree.QName(child).localname
        ns = etree.QName(child).namespace

        if tag == "r" and ns == _NS_W:
            parts.append(_read_run_text(child))
        elif tag == "hyperlink" and ns == _NS_W:
            r_id = child.get(f"{{{_NS_R}}}id")
            anchor = child.get(f"{{{_NS_W}}}anchor")
            link_text = "".join(_read_run_text(r) for r in child.findall(f"{{{_NS_W}}}r")).strip()
            url = ""
            if r_id and r_id in part.rels:
                rel = part.rels[r_id]
                url = str(getattr(rel, "target_ref", "") or "")
            elif anchor:
                url = f"#{anchor}"
            if url:
                hyperlinks.append((link_text, url))
                if not link_text or link_text == url:
                    parts.append(url)
                else:
                    parts.append(f"[{link_text}]({url})")
            elif link_text:
                parts.append(link_text)
        elif tag == "oMathPara" and ns == _NS_M:
            latex = _omml_to_latex(child).strip()
            if latex:
                formulas.append((latex, True))
                parts.append(f"$${latex}$$")
        elif tag == "oMath" and ns == _NS_M:
            latex = _omml_to_latex(child).strip()
            if latex:
                formulas.append((latex, False))
                parts.append(f"${latex}$")
        elif tag in ("ins", "smartTag", "sdtContent") and ns == _NS_W:
            for r in child.iter(f"{{{_NS_W}}}r"):
                parts.append(_read_run_text(r))

    text = "".join(parts)
    # Дополнительно ловим текстовые поля, оказавшиеся на уровне sdt/alternateContent
    if p_el.find(f".//{{{_NS_W}}}txbxContent") is not None or p_el.find(f".//{{{_NS_WPS}}}txbx") is not None:
        _add_risky("надпись/текстовое поле (TextBox)")
    if p_el.find(f".//{{{_NS_C}}}chart") is not None:
        _add_risky("диаграмма Word (Chart)")
    if p_el.find(f".//{{{_NS_DGM}}}relIds") is not None:
        _add_risky("объект SmartArt")

    return text, formulas, hyperlinks, images, risky_objects


# ---------------------------------------------------------------------------
# Извлечение изображений
# ---------------------------------------------------------------------------


def _save_image_blob(
    blob: bytes,
    content_type: str,
    target_dir: Path,
    stem_prefix: str,
    fig_index: int,
) -> Path | None:
    """Сохранить бинарные данные изображения в ``target_dir`` с уникальным именем."""
    target_dir.mkdir(parents=True, exist_ok=True)
    digest = hashlib.sha1(blob).hexdigest()[:8]
    ext = _EXT_BY_CONTENT_TYPE.get((content_type or "").lower(), ".png")

    # Проверяем и при необходимости конвертируем редкие форматы в PNG
    data_to_write = blob
    if content_type.lower() in ("image/tiff", "image/x-emf", "image/x-wmf", "image/bmp"):
        try:
            with Image.open(io.BytesIO(blob)) as im:
                buf = io.BytesIO()
                im.convert("RGBA" if im.mode in ("RGBA", "LA", "P") else "RGB").save(buf, format="PNG")
                data_to_write = buf.getvalue()
                ext = ".png"
        except Exception:  # noqa: BLE001
            pass

    safe_prefix = re.sub(r"[^A-Za-zА-Яа-я0-9_-]+", "_", stem_prefix).strip("_") or "docx"
    filename = f"{safe_prefix}_fig{fig_index:02d}_{digest}{ext}"
    out_path = target_dir / filename
    if not out_path.exists():
        out_path.write_bytes(data_to_write)
    return out_path


# ---------------------------------------------------------------------------
# Анализ таблиц и листингов
# ---------------------------------------------------------------------------


def _is_monospace_font(font_name: str | None) -> bool:
    if not font_name:
        return False
    low = font_name.strip().lower()
    return low in MONOSPACE_FONTS or "mono" in low or "courier" in low


def _read_xml_paragraph_text(p_el: etree._Element) -> str:
    """Извлечь текст из ``<w:p>`` с конвертацией ``<w:br/>``/``<w:cr/>`` в ``\\n`` и ``<w:tab/>`` в пробелы."""
    buf: list[str] = []
    for child in p_el.iter():
        ln = etree.QName(child).localname
        ns = etree.QName(child).namespace
        if ns != _NS_W:
            continue
        if ln == "t":
            buf.append(child.text or "")
        elif ln == "tab":
            buf.append("    ")
        elif ln in ("br", "cr"):
            buf.append("\n")
    return "".join(buf)


def _extract_table_grid_info(tbl: Table) -> tuple[list[list[str]], bool, bool, bool]:
    """Вернуть ``(rows, has_merged_cells, has_nested_tables, is_1x1_code_box)``."""
    tbl_el = tbl._tbl
    has_nested = tbl_el.find(f".//{{{_NS_W}}}tr/{{{_NS_W}}}tc/{{{_NS_W}}}tbl") is not None
    has_merged = False

    rows_data: list[list[str]] = []
    tr_els = tbl_el.findall(f"{{{_NS_W}}}tr")
    for tr in tr_els:
        row_cells: list[str] = []
        for tc in tr.findall(f"{{{_NS_W}}}tc"):
            tc_pr = tc.find(f"{{{_NS_W}}}tcPr")
            if tc_pr is not None:
                gs = tc_pr.find(f"{{{_NS_W}}}gridSpan")
                if gs is not None:
                    try:
                        if int(gs.get(f"{{{_NS_W}}}val") or "1") > 1:
                            has_merged = True
                    except ValueError:
                        pass
                vm = tc_pr.find(f"{{{_NS_W}}}vMerge")
                if vm is not None:
                    has_merged = True
            # Собираем текст всех абзацев внутри ячейки
            p_texts: list[str] = [_read_xml_paragraph_text(p_el) for p_el in tc.findall(f"{{{_NS_W}}}p")]
            cell_text = " ".join(s.strip() for s in p_texts if s.strip())
            row_cells.append(cell_text)
        rows_data.append(row_cells)

    # Проверяем, является ли таблица 1×1 листингом кода
    is_code_box = False
    if len(tr_els) == 1 and len(rows_data) == 1 and len(rows_data[0]) == 1 and not has_nested:
        tc = tr_els[0].find(f"{{{_NS_W}}}tc")
        if tc is not None:
            checked_fonts: list[str] = []
            for p_el in tc.findall(f"{{{_NS_W}}}p"):
                p = Paragraph(p_el, tbl._parent)
                ppr_el = p_el.find(f"{{{_NS_W}}}pPr")
                p_rpr_font: str | None = None
                if ppr_el is not None:
                    p_rpr = ppr_el.find(f"{{{_NS_W}}}rPr")
                    if p_rpr is not None:
                        prf = p_rpr.find(f"{{{_NS_W}}}rFonts")
                        if prf is not None:
                            p_rpr_font = (
                                prf.get(f"{{{_NS_W}}}ascii")
                                or prf.get(f"{{{_NS_W}}}hAnsi")
                                or prf.get(f"{{{_NS_W}}}cs")
                            )
                for r in p.runs:
                    if not (r.text or "").strip():
                        continue
                    fn = r.font.name
                    if not fn:
                        rpr = r._r.find(f"{{{_NS_W}}}rPr")
                        if rpr is not None:
                            rf = rpr.find(f"{{{_NS_W}}}rFonts")
                            if rf is not None:
                                fn = (
                                    rf.get(f"{{{_NS_W}}}ascii")
                                    or rf.get(f"{{{_NS_W}}}hAnsi")
                                    or rf.get(f"{{{_NS_W}}}cs")
                                )
                    if not fn and p_rpr_font:
                        fn = p_rpr_font
                    if not fn:
                        for st in _resolve_style_chain(p.style):
                            try:
                                if st.font and st.font.name:
                                    fn = str(st.font.name)
                                    break
                            except Exception:  # noqa: BLE001
                                continue
                    if fn:
                        checked_fonts.append(str(fn))
            if checked_fonts and sum(1 for f in checked_fonts if _is_monospace_font(f)) / len(checked_fonts) >= 0.7:
                is_code_box = True

    return rows_data, has_merged, has_nested, is_code_box


def _extract_code_box_text(tbl: Table) -> str:
    """Извлечь текст из таблицы 1×1 с сохранением переносов строк (включая ``<w:br/>``)."""
    tbl_el = tbl._tbl
    tc = tbl_el.find(f"{{{_NS_W}}}tr/{{{_NS_W}}}tc")
    if tc is None:
        return ""
    p_els = tc.findall(f"{{{_NS_W}}}p")
    if not p_els:
        p_els = tc.findall(f".//{{{_NS_W}}}p")
    lines = [_read_xml_paragraph_text(p_el).replace("\xa0", " ") for p_el in p_els]
    return "\n".join(lines).rstrip("\n")


def _inspect_table_style_deviations(
    tbl: Table,
    default_font: str | None,
    default_size: float | None,
    target_font_size: int,
) -> list[str]:
    """Собрать список обнаруженных отклонений оформления таблицы от ГОСТ."""
    issues: list[str] = []
    tbl_el = tbl._tbl
    tbl_pr = tbl_el.find(f"{{{_NS_W}}}tblPr")

    # 1. Ширина таблицы
    if tbl_pr is not None:
        tbl_w = tbl_pr.find(f"{{{_NS_W}}}tblW")
        if tbl_w is not None:
            w_type = (tbl_w.get(f"{{{_NS_W}}}type") or "").lower()
            w_val = tbl_w.get(f"{{{_NS_W}}}w")
            if w_type == "dxa" and w_val:
                try:
                    w_cm = int(w_val) / _TWIPS_PER_CM
                    if abs(w_cm - GOST_TEXT_WIDTH_CM) > 0.6:
                        issues.append(f"ширина {_fmt_cm(w_cm)} (вместо 16.5 см)")
                except ValueError:
                    pass

        # 2. Границы таблицы
        borders = tbl_pr.find(f"{{{_NS_W}}}tblBorders")
        if borders is None:
            issues.append("не заданы явные границы таблицы")
        else:
            missing = []
            for side in ("top", "bottom", "left", "right", "insideH", "insideV"):
                el = borders.find(f"{{{_NS_W}}}{side}")
                if el is None or (el.get(f"{{{_NS_W}}}val") or "").lower() in ("none", "nil"):
                    missing.append(side)
            if missing:
                issues.append("отсутствуют часть границ")

    # 3. Жирная шапка / заливка ячеек / шрифт в ячейках
    header_bold = False
    has_shading = False
    wrong_fonts: set[str] = set()
    wrong_sizes: set[float] = set()
    tr_els = tbl_el.findall(f"{{{_NS_W}}}tr")
    for r_idx, tr in enumerate(tr_els):
        for tc in tr.findall(f"{{{_NS_W}}}tc"):
            tc_pr = tc.find(f"{{{_NS_W}}}tcPr")
            if tc_pr is not None:
                shd = tc_pr.find(f"{{{_NS_W}}}shd")
                if shd is not None:
                    fill = (shd.get(f"{{{_NS_W}}}fill") or "").upper()
                    if fill and fill not in ("AUTO", "FFFFFF", "NONE"):
                        has_shading = True
            for p_el in tc.findall(f"{{{_NS_W}}}p"):
                p = Paragraph(p_el, tbl._parent)
                if not p.text.strip():
                    continue
                finfo = _effective_paragraph_fonts(p, default_font, default_size)
                if r_idx == 0 and finfo["has_bold"]:
                    header_bold = True
                if finfo["font"] and finfo["font"].lower() != GOST_FONT_NAME.lower():
                    wrong_fonts.add(finfo["font"])
                if finfo["size"] is not None and abs(finfo["size"] - target_font_size) > 0.2:
                    wrong_sizes.add(finfo["size"])

    if header_bold:
        issues.append("жирная шапка таблицы")
    if has_shading:
        issues.append("цветная заливка ячеек")
    if wrong_fonts:
        issues.append(f"шрифт в ячейках {', '.join(sorted(wrong_fonts))}")
    if wrong_sizes:
        sz_str = ", ".join(f"{s:g} пт" for s in sorted(wrong_sizes))
        issues.append(f"кегль в ячейках {sz_str}")

    return issues


def _escape_md_cell(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip().replace("|", "\\|")


# ---------------------------------------------------------------------------
# Основная функция импорта и аудита
# ---------------------------------------------------------------------------


def import_docx_for_gost(
    docx_path: str | Path,
    options: DocxImportOptions | None = None,
    output_images_dir: str | Path | None = None,
) -> DocxImportResult:
    """Разобрать произвольный ``.docx``, выполнить ГОСТ-аудит и вернуть ``DocxImportResult``."""
    src_path = Path(docx_path)
    if not src_path.is_file():
        raise FileNotFoundError(f"Файл .docx не найден: {src_path}")
    validate_zip_archive(src_path, archive_label="файле .docx")

    opts = options or DocxImportOptions()
    target = opts.target_options or ReportOptions()
    target_fs = int(target.body_font_size) if int(target.body_font_size) in (12, 14) else 12
    images_dir = Path(output_images_dir) if output_images_dir is not None else DEFAULT_IMPORTED_IMAGES_DIR
    table_cap_align_label = (
        "по левому краю" if target.table_caption_align == "left" else "по правому краю"
    )

    doc = DocxDocument(str(src_path))
    default_font, default_size = _get_doc_defaults_font(doc)
    docx_fn_texts = _load_docx_footnotes(doc)
    used_fn_map: dict[str, int] = {}
    ordered_fn_defs: list[tuple[int, str]] = []

    def _resolve_footnote(fn_id: str) -> str | None:
        if fn_id not in docx_fn_texts:
            return None
        seq = used_fn_map.get(fn_id)
        if seq is None:
            seq = len(ordered_fn_defs) + 1
            used_fn_map[fn_id] = seq
            ordered_fn_defs.append((seq, docx_fn_texts[fn_id]))
        return f"[^{seq}]"

    audit_entries: list[AuditEntry] = []
    manual_items: list[AuditEntry] = []
    image_attachments: dict[str, list[str]] = {}
    md_lines: list[str] = []

    stats: dict[str, int] = {
        "headings": 0,
        "paragraphs": 0,
        "lists": 0,
        "tables": 0,
        "images": 0,
        "code_blocks": 0,
        "formulas": 0,
        "references": 0,
        "fixed_issues": 0,
        "manual_checks": 0,
    }

    def _cur_line() -> int:
        return len(md_lines) + 1

    def _emit_line(line: str = "") -> int:
        md_lines.append(line)
        return len(md_lines)

    def _ensure_blank_line() -> None:
        if md_lines and md_lines[-1] != "":
            md_lines.append("")

    def _add_audit(
        category: str,
        location: str,
        snippet_text: str,
        before: str,
        after: str,
        *,
        severity: str = "fixed",
        markdown_line: int | None = None,
    ) -> None:
        entry = AuditEntry(
            category=category,
            location=location,
            snippet=_snippet(snippet_text),
            before=before,
            after=after,
            severity=severity,
            markdown_line=markdown_line,
        )
        if severity == "manual":
            manual_items.append(entry)
        else:
            audit_entries.append(entry)

    # 1. Аудит геометрии страниц и колонтитулов
    for s_idx, section in enumerate(doc.sections, start=1):
        w_cm = _emu_to_cm(section.page_width)
        h_cm = _emu_to_cm(section.page_height)
        top_cm = _emu_to_cm(section.top_margin)
        bot_cm = _emu_to_cm(section.bottom_margin)
        left_cm = _emu_to_cm(section.left_margin)
        right_cm = _emu_to_cm(section.right_margin)

        diffs: list[str] = []
        if w_cm is not None and h_cm is not None:
            if w_cm > h_cm:
                diffs.append(f"ориентация альбомная ({_fmt_cm(w_cm)}×{_fmt_cm(h_cm)})")
            elif abs(w_cm - GOST_PAGE_WIDTH_CM) > GOST_PAGE_SIZE_TOLERANCE_CM or abs(
                h_cm - GOST_PAGE_HEIGHT_CM
            ) > GOST_PAGE_SIZE_TOLERANCE_CM:
                diffs.append(f"формат {_fmt_cm(w_cm)}×{_fmt_cm(h_cm)}")
        margin_diffs: list[str] = []
        if top_cm is None or abs(top_cm - GOST_MARGIN_TOP_CM) > GOST_MARGIN_TOLERANCE_CM:
            margin_diffs.append(f"верх {_fmt_cm(top_cm)}")
        if bot_cm is None or abs(bot_cm - GOST_MARGIN_BOTTOM_CM) > GOST_MARGIN_TOLERANCE_CM:
            margin_diffs.append(f"низ {_fmt_cm(bot_cm)}")
        if left_cm is None or abs(left_cm - GOST_MARGIN_LEFT_CM) > GOST_MARGIN_TOLERANCE_CM:
            margin_diffs.append(f"лево {_fmt_cm(left_cm)}")
        if right_cm is None or abs(right_cm - GOST_MARGIN_RIGHT_CM) > GOST_MARGIN_TOLERANCE_CM:
            margin_diffs.append(f"право {_fmt_cm(right_cm)}")
        if margin_diffs:
            diffs.append("Поля: " + ", ".join(margin_diffs))

        if diffs:
            _add_audit(
                "Поля и колонтитулы",
                f"Страница / секция {s_idx}",
                f"Секция {s_idx}",
                "; ".join(diffs),
                "A4 книжная; поля: верх 2 см, низ 2 см, лево 3 см, право 1.5 см",
                severity="fixed",
                markdown_line=1,
            )

        # Проверяем нумерацию страниц в нижнем колонтитуле
        footer_xml = etree.tostring(section.footer._element, encoding="unicode") if section.footer is not None else ""
        if not section.different_first_page_header_footer:
            _add_audit(
                "Поля и колонтитулы",
                f"Страница / секция {s_idx}",
                "Нижний колонтитул",
                "Не включён особый колонтитул первой страницы",
                "Титульный лист без номера, со 2-й страницы номер по центру снизу",
                severity="fixed",
                markdown_line=1,
            )
        if not _PAGE_FIELD_RE.search(footer_xml):
            _add_audit(
                "Поля и колонтитулы",
                f"Страница / секция {s_idx}",
                "Нижний колонтитул",
                "Отсутствует поле нумерации страниц PAGE",
                f"Поле PAGE в нижнем колонтитуле по центру (Times New Roman {target_fs} пт)",
                severity="fixed",
                markdown_line=1,
            )

    # 2. Обход элементов body
    items = list(_iter_body_items(doc))

    # Предварительное определение титульного листа (если включён пропуск)
    skip_until_idx = 0
    if opts.skip_title_page and items:
        title_hits = 0
        scan_limit = min(len(items), 45)
        cut_idx: int | None = None
        for idx in range(scan_limit):
            el = items[idx]
            if isinstance(el, Table):
                tbl_text = " ".join(c for r in _extract_table_grid_info(el)[0] for c in r)
                if _TITLE_MARKERS_RE.search(tbl_text):
                    title_hits += 1
                continue
            txt = el.text.strip()
            st_low = _style_name_low(el)
            st_id_low = _style_id_low(el)
            if idx > 0 and (
                st_low in _HEADING1_STYLES
                or st_id_low in _HEADING1_STYLES
                or st_low in _SPECIAL_SECTION_STYLES
                or st_low in _APPENDIX_STYLES
                or _TOC_TITLE_RE.match(txt)
                or re.sub(r"[.:]+$", "", txt).strip().lower() in _SPECIAL_TITLES_MAP
                or _has_page_break_before(el)
            ):
                cut_idx = idx
                break
            if _TITLE_MARKERS_RE.search(txt):
                title_hits += 1
            if _has_explicit_page_break_after(el):
                # Разрыв после абзаца титульника — пропускаем до разрыва включительно
                cut_idx = idx + 1
                break
        if title_hits >= 2 and cut_idx is not None:
            skip_until_idx = cut_idx
            _add_audit(
                "Структура",
                "Начало документа (титульный лист)",
                f"Пропущено элементов: {cut_idx}",
                "Обнаружен встроенный титульный лист",
                "Пропущен при импорте (титульный лист формируется из вкладки 1)",
                severity="fixed",
                markdown_line=1,
            )

        # Пропуск встроенного бланка задания (курсовая / практика / ВКР),
        # расположенного между титульным листом и началом содержательной части.
        assign_start = skip_until_idx
        assign_hdr_idx: int | None = None
        assign_hdr_text = ""
        header_probe_limit = min(len(items), assign_start + 18)
        for idx in range(assign_start, header_probe_limit):
            el = items[idx]
            if isinstance(el, Table):
                continue
            txt = el.text.strip()
            if not txt:
                continue
            st_low = _style_name_low(el)
            st_id_low = _style_id_low(el)
            if _ASSIGNMENT_BLANK_HEADER_RE.match(txt):
                assign_hdr_idx = idx
                assign_hdr_text = txt
                break
            norm_probe = re.sub(r"[.:]+$", "", txt).strip().lower()
            if (
                st_low in _HEADING1_STYLES
                or st_id_low in _HEADING1_STYLES
                or st_low in _SPECIAL_SECTION_STYLES
                or st_low in _APPENDIX_STYLES
                or _TOC_TITLE_RE.match(txt)
                or (
                    norm_probe in _SPECIAL_TITLES_MAP
                    and not txt.endswith((";", ","))
                    and (txt.isupper() or _has_page_break_before(el))
                )
            ):
                break

        if assign_hdr_idx is not None:
            assign_cut_idx: int | None = None
            seen_assign_footer = False
            prev_ended_page = False
            fallback_after_footer_idx: int | None = None
            assign_scan_limit = min(len(items), assign_start + 120)
            for idx in range(assign_hdr_idx + 1, assign_scan_limit):
                el = items[idx]
                if isinstance(el, Table):
                    tbl_text = " ".join(c for r in _extract_table_grid_info(el)[0] for c in r)
                    if _ASSIGNMENT_BLANK_FOOTER_RE.search(tbl_text):
                        seen_assign_footer = True
                    prev_ended_page = False
                    continue

                txt = el.text.strip()
                st_low = _style_name_low(el)
                st_id_low = _style_id_low(el)
                pb_before = _has_page_break_before(el)
                pb_after = _has_explicit_page_break_after(el)

                if not txt:
                    if pb_after or pb_before:
                        prev_ended_page = True
                    continue

                on_new_page = pb_before or prev_ended_page
                norm_low = re.sub(r"[.:]+$", "", txt).strip().lower()
                is_heading_style = (
                    st_low in _HEADING1_STYLES
                    or st_id_low in _HEADING1_STYLES
                    or st_low in _SPECIAL_SECTION_STYLES
                    or st_low in _APPENDIX_STYLES
                )
                is_toc_hdr = bool(_TOC_TITLE_RE.match(txt))
                is_special_hdr = False
                if norm_low in _SPECIAL_TITLES_MAP and not txt.endswith((";", ",")):
                    finfo_probe = _effective_paragraph_fonts(el, default_font, default_size)
                    if (
                        txt.isupper()
                        or on_new_page
                        or (finfo_probe["all_bold"] and not txt.endswith("."))
                    ):
                        is_special_hdr = True

                is_first_section_hdr = False
                if on_new_page and not _ASSIGNMENT_BLANK_NON_CONTENT_RE.search(txt):
                    m_h1 = _NUMERIC_H1_RE.match(txt)
                    if m_h1 and m_h1.group(2) != ")":
                        finfo_probe = _effective_paragraph_fonts(el, default_font, default_size)
                        if finfo_probe["all_bold"] or len(txt) <= 120:
                            is_first_section_hdr = True

                if is_heading_style or is_toc_hdr or is_special_hdr or is_first_section_hdr:
                    assign_cut_idx = idx
                    break

                if (
                    seen_assign_footer
                    and on_new_page
                    and fallback_after_footer_idx is None
                    and not _ASSIGNMENT_BLANK_NON_CONTENT_RE.search(txt)
                ):
                    fallback_after_footer_idx = idx

                if _ASSIGNMENT_BLANK_FOOTER_RE.search(txt):
                    seen_assign_footer = True
                prev_ended_page = pb_after

            if assign_cut_idx is None and fallback_after_footer_idx is not None:
                assign_cut_idx = fallback_after_footer_idx

            if assign_cut_idx is not None and assign_cut_idx > assign_start:
                skipped_cnt = assign_cut_idx - assign_start
                skip_until_idx = assign_cut_idx
                _add_audit(
                    "Структура",
                    "Начало документа (бланк задания)",
                    f"{_snippet(assign_hdr_text, 55)} (пропущено элементов: {skipped_cnt})",
                    "Обнаружен встроенный бланк задания",
                    "Пропущен при импорте (бланк задания формируется отдельно или из вкладки 1)",
                    severity="fixed",
                    markdown_line=1,
                )

    # Состояние парсера тела документа
    para_counter = 0
    table_counter = 0
    listing_counter = 0
    fig_counter = 0
    bib_counter = 0
    in_toc = False
    in_references = False
    current_special_section: str | None = None
    pending_caption: tuple[str, str, str] | None = None  # (kind, number, text)
    cur_h1 = 0
    cur_h2 = 0
    cur_h3 = 0
    seen_heading_num_keys: set[tuple[str, int]] = set()
    active_list_num_id: str | None = None
    active_list_left_cm: float | None = None
    list_counters: dict[int, int] = {}
    bullet_semicolon_count = 0
    bullet_closed_by_period = False

    def _reset_list_state() -> None:
        nonlocal active_list_num_id, active_list_left_cm
        nonlocal bullet_semicolon_count, bullet_closed_by_period
        active_list_num_id = None
        active_list_left_cm = None
        list_counters.clear()
        bullet_semicolon_count = 0
        bullet_closed_by_period = False

    idx = skip_until_idx
    while idx < len(items):
        el = items[idx]
        idx += 1

        # ------------------------------------------------------------------
        # ТАБЛИЦА / ЛИСТИНГ 1×1
        # ------------------------------------------------------------------
        if isinstance(el, Table):
            if in_toc:
                continue
            rows_data, has_merged, has_nested, is_code_box = _extract_table_grid_info(el)
            # Если в ячейках пусто — пропускаем декоративные пустые таблицы
            if not any(cell.strip() for row in rows_data for cell in row):
                continue

            # Если перед таблицей 1×1 стоит подпись «Листинг ...», всегда считаем её листингом кода
            if (
                not is_code_box
                and not has_nested
                and len(rows_data) == 1
                and len(rows_data[0]) == 1
                and pending_caption is not None
                and pending_caption[0] == "Листинг"
            ):
                is_code_box = True

            if is_code_box:
                _reset_list_state()
                listing_counter += 1
                code_text = _extract_code_box_text(el)
                cap_title = ""
                cap_num_out = str(listing_counter)
                if pending_caption and pending_caption[0] == "Листинг":
                    if pending_caption[1] and re.match(r"^[А-ЯЁA-Z]\.\d+$", pending_caption[1]):
                        cap_num_out = pending_caption[1]
                    cap_title = pending_caption[2]
                    pending_caption = None
                else:
                    cap_title = f"Листинг кода {listing_counter}"

                _ensure_blank_line()
                cap_line = _emit_line(f"Листинг {cap_num_out} – {cap_title}")
                detected_lang = detect_code_language(cap_title, code_text)
                _emit_line(f"```{detected_lang}")
                for cline in code_text.split("\n"):
                    _emit_line(cline)
                _emit_line("```")
                _ensure_blank_line()
                stats["code_blocks"] += 1

                after_desc = "Оформлен как листинг кода (Courier New 10 пт, интервал 1.0, подпись слева)"
                if detected_lang:
                    after_desc += f", язык: {detected_lang}"
                _add_audit(
                    "Таблицы",
                    f"Листинг №{listing_counter}",
                    cap_title,
                    "Таблица 1×1 с моноширинным шрифтом",
                    after_desc,
                    severity="fixed",
                    markdown_line=cap_line,
                )
                continue

            # 2-колоночная безрамочная таблица внутри ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ / ПЕРЕЧЕНЬ СОКРАЩЕНИЙ
            max_cols = max((len(r) for r in rows_data), default=0)
            if (
                current_special_section in ("terms", "abbreviations")
                and max_cols == 2
                and (pending_caption is None or _is_borderless_table(el))
            ):
                _reset_list_state()
                _ensure_blank_line()
                for r_idx, row in enumerate(rows_data):
                    padded = row + [""] * (2 - len(row))
                    if r_idx == 0 and _is_term_header_row(padded):
                        continue
                    term = padded[0].strip()
                    defn = padded[1].strip()
                    if term and defn:
                        _emit_line(f"{term} — {defn}")
                    elif term:
                        _emit_line(term)
                _ensure_blank_line()
                continue

            # Обычная таблица
            _reset_list_state()
            table_counter += 1
            cap_title = ""
            cap_num_out = str(table_counter)
            if pending_caption and pending_caption[0] == "Таблица":
                if pending_caption[1] and re.match(r"^[А-ЯЁA-Z]\.\d+$", pending_caption[1]):
                    cap_num_out = pending_caption[1]
                cap_title = pending_caption[2]
                pending_caption = None
            else:
                cap_title = f"Таблица {table_counter}"

            _ensure_blank_line()
            cap_line = _emit_line(f"Таблица {cap_num_out} – {cap_title}")
            # Нормализуем ширину строк
            norm_rows = [r + [""] * (max_cols - len(r)) for r in rows_data]
            # Убираем автогенерированную строку нумерации столбцов (1 | 2 | 3 ...) под шапкой
            if (
                len(norm_rows) >= 3
                and max_cols >= 2
                and _row_is_tbl_header(el, 1)
                and [c.strip() for c in norm_rows[1]] == [str(k) for k in range(1, max_cols + 1)]
            ):
                norm_rows = [norm_rows[0], *norm_rows[2:]]
            if norm_rows:
                _emit_line("| " + " | ".join(_escape_md_cell(c) for c in norm_rows[0]) + " |")
                _emit_line("| " + " | ".join("---" for _ in range(max_cols)) + " |")
                for row in norm_rows[1:]:
                    _emit_line("| " + " | ".join(_escape_md_cell(c) for c in row) + " |")

            # Поглощаем привязанные к таблице строки `Источник: ...` / `Примечание — ...` (без пустой строки)
            while idx < len(items) and isinstance(items[idx], Paragraph):
                nxt_p = items[idx]
                nxt_raw, _, _, nxt_imgs, _ = _extract_paragraph_contents(nxt_p)
                nxt_txt = nxt_raw.strip()
                if not nxt_txt or nxt_imgs:
                    break
                nxt_st_low = _style_name_low(nxt_p)
                sm_src = _TABLE_SOURCE_LINE_RE.match(nxt_txt)
                if sm_src:
                    _emit_line(f"Источник: {sm_src.group(1).strip()}")
                    idx += 1
                    continue
                sm_note = _NOTE_SINGLE_LINE_RE.match(nxt_txt)
                if sm_note and (nxt_st_low in _NOTE_STYLES or not _has_page_break_before(nxt_p)):
                    _emit_line(f"Примечание — {sm_note.group(1).strip()}")
                    idx += 1
                    continue
                break

            _ensure_blank_line()
            stats["tables"] += 1

            tbl_issues = _inspect_table_style_deviations(el, default_font, default_size, target_fs)
            if tbl_issues:
                _add_audit(
                    "Таблицы",
                    f"Таблица №{table_counter}",
                    f"{cap_title} ({len(norm_rows)}×{max_cols})",
                    "; ".join(tbl_issues),
                    f"Ширина 16.5 см, тонкие чёрные границы, обычная шапка, без заливки, "
                    f"Times New Roman {target_fs} пт, подпись {table_cap_align_label}",
                    severity="fixed",
                    markdown_line=cap_line,
                )
            if has_merged or has_nested:
                reasons = []
                if has_merged:
                    reasons.append("объединённые ячейки")
                if has_nested:
                    reasons.append("вложенные таблицы")
                _add_audit(
                    "Таблицы",
                    f"Таблица №{table_counter}",
                    f"{cap_title} ({len(norm_rows)}×{max_cols})",
                    f"Таблица №{table_counter} содержит {', '.join(reasons)}",
                    "Проверьте структуру таблицы вручную после импорта",
                    severity="manual",
                    markdown_line=cap_line,
                )
            continue

        # ------------------------------------------------------------------
        # АБЗАЦ
        # ------------------------------------------------------------------
        p = el
        para_counter += 1
        st_name = _style_name(p)
        st_low = st_name.lower()
        st_id_low = _style_id_low(p)
        raw_text, formulas, hyperlinks, images, risky_objects = _extract_paragraph_contents(
            p, footnote_resolver=_resolve_footnote
        )
        text = raw_text.strip()
        plain_text = p.text.strip()

        # Проверка пропуска автооглавления (TOC)
        if opts.skip_toc:
            if _TOC_TITLE_RE.match(plain_text) or _has_toc_field(p):
                if not in_toc:
                    _add_audit(
                        "Структура",
                        f"Абзац №{para_counter}",
                        plain_text or "Поле TOC",
                        "Обнаружено автооглавление (СОДЕРЖАНИЕ / поле TOC)",
                        "Пропущено при импорте (при необходимости пересобирается автоматически)",
                        severity="fixed",
                        markdown_line=_cur_line(),
                    )
                in_toc = True
                continue
            if in_toc:
                is_toc_line = (
                    st_low.startswith(_TOC_STYLE_PREFIXES)
                    or st_id_low.startswith(_TOC_STYLE_PREFIXES)
                    or _has_toc_field(p)
                    or bool(_PAGE_NUMBER_TAIL_RE.match(plain_text))
                    or bool(_TAB_PAGE_TAIL_RE.match(plain_text))
                    or not plain_text
                )
                if is_toc_line:
                    continue
                in_toc = False

        # Рискованные объекты (TextBox, Chart, SmartArt, сноски)
        for ro in risky_objects:
            _add_audit(
                "Структура",
                f"Абзац №{para_counter}",
                plain_text or ro,
                f"Обнаружен непереносимый/рискованный объект: {ro}",
                "Проверьте содержимое вручную и при необходимости вставьте как рисунок или текст",
                severity="manual",
                markdown_line=_cur_line(),
            )

        # Встроенные / плавающие изображения
        if images:
            _reset_list_state()
            # Ищем подрисуночный текст и подпись сразу после картинки
            fig_caption_text = ""
            fig_caption_num = ""
            fig_note_text = ""
            if idx < len(items) and isinstance(items[idx], Paragraph):
                nxt_p = items[idx]
                nxt_plain = nxt_p.text.strip()
                cm_next = _CAPTION_LINE_RE.match(nxt_plain)
                if cm_next and cm_next.group(1).lower() == "рисунок":
                    fig_caption_num = (cm_next.group(2) or "").strip()
                    fig_caption_text = (cm_next.group(3) or "").strip().rstrip(".")
                    idx += 1  # поглощаем подпись
                elif (
                    nxt_plain
                    and idx + 1 < len(items)
                    and isinstance(items[idx + 1], Paragraph)
                ):
                    nxt2_plain = items[idx + 1].text.strip()
                    cm_next2 = _CAPTION_LINE_RE.match(nxt2_plain)
                    nxt_st_low = _style_name_low(nxt_p)
                    nxt_raw, _, _, nxt_imgs, _ = _extract_paragraph_contents(nxt_p)
                    if (
                        not nxt_imgs
                        and cm_next2
                        and cm_next2.group(1).lower() == "рисунок"
                        and (nxt_st_low in _FIGURE_CAPTION_STYLES or len(nxt_plain) <= 300)
                    ):
                        fig_note_text = nxt_raw.strip()
                        fig_caption_num = (cm_next2.group(2) or "").strip()
                        fig_caption_text = (cm_next2.group(3) or "").strip().rstrip(".")
                        idx += 2  # поглощаем подрисуночный текст и подпись
            if not fig_caption_text and pending_caption and pending_caption[0] == "Рисунок":
                fig_caption_num = pending_caption[1]
                fig_caption_text = pending_caption[2]
                pending_caption = None

            for img_info in images:
                fig_counter += 1
                slot_id = f"figure_{fig_counter}"
                saved_path: Path | None = None
                if opts.extract_images and img_info.embed_id in p.part.related_parts:
                    img_part = p.part.related_parts[img_info.embed_id]
                    blob = getattr(img_part, "blob", b"")
                    ctype = getattr(img_part, "content_type", "image/png")
                    if blob:
                        saved_path = _save_image_blob(
                            blob, ctype, images_dir, src_path.stem, fig_counter
                        )
                        if saved_path is not None:
                            image_attachments[slot_id] = [str(saved_path)]

                fig_num_out = (
                    fig_caption_num
                    if fig_caption_num and re.match(r"^[А-ЯЁA-Z]\.\d+$", fig_caption_num)
                    else str(fig_counter)
                )
                cap_label = fig_caption_text or f"Рисунок {fig_num_out}"
                _ensure_blank_line()
                slot_line = _emit_line(f"[ВСТАВИТЬ СКРИНШОТ — Рисунок {fig_num_out}]")
                if fig_note_text:
                    _emit_line(f"Подрисуночный текст: {fig_note_text}")
                _emit_line(f"Рисунок {fig_num_out} – {cap_label}")
                _ensure_blank_line()
                stats["images"] += 1

                if img_info.is_floating:
                    _add_audit(
                        "Рисунки",
                        f"Рисунок №{fig_counter}",
                        cap_label,
                        f"Рисунок №{fig_counter} был оформлен как плавающий объект (обтекание текстом)",
                        "Переведён в обтекание «В тексте» по ГОСТ — проверьте положение рисунка",
                        severity="manual",
                        markdown_line=slot_line,
                    )
                else:
                    _add_audit(
                        "Рисунки",
                        f"Рисунок №{fig_counter}",
                        cap_label,
                        "Встроенное изображение перенесено в слот рисунка",
                        f"По центру, до 16.5×13.5 см, подпись Times New Roman {target_fs} пт по центру",
                        severity="fixed",
                        markdown_line=slot_line,
                    )
            # Если в том же абзаце нет текста кроме картинки — идём дальше
            if not plain_text:
                continue

        # Пропуск пустых абзацев
        if not text:
            continue

        # Формулы OMML -> пометка в ручную проверку
        if formulas:
            stats["formulas"] += len(formulas)
            first_is_block = any(b for _, b in formulas)
            _add_audit(
                "Формулы",
                f"Абзац №{para_counter}",
                formulas[0][0],
                f"Формула OMML в абзаце №{para_counter} преобразована приближённо",
                "Проверьте запись LaTeX вручную после импорта",
                severity="manual",
                markdown_line=_cur_line(),
            )
            if first_is_block and not re.sub(r"\$[^$]*\$", "", text).strip():
                _reset_list_state()
                _ensure_blank_line()
                _emit_line(f"$${formulas[0][0]}$$")
                _ensure_blank_line()
                continue

        # Проверяем подпись таблицы / листинга / рисунка
        cm = _CAPTION_LINE_RE.match(plain_text)
        if cm and (st_low in _CAPTION_STYLES or cm.group(1).lower() in ("таблица", "листинг", "рисунок")):
            cap_kind = cm.group(1).capitalize()
            cap_num = cm.group(2) or ""
            cap_txt = (cm.group(3) or "").strip().rstrip(".")
            # Привязываем к следующему объекту, если это таблица или листинг
            if cap_kind in ("Таблица", "Листинг"):
                pending_caption = (cap_kind, cap_num, cap_txt)
                continue
            if cap_kind == "Рисунок" and idx < len(items) and isinstance(items[idx], Paragraph):
                # Подпись перед рисунком — запоминаем
                pending_caption = (cap_kind, cap_num, cap_txt)
                continue

        pfmt = _effective_paragraph_format(p)
        finfo = _effective_paragraph_fonts(p, default_font, default_size)

        # --- Заголовок приложения (ПРИЛОЖЕНИЕ А + Заголовок приложения) ---
        m_app_only = _APPENDIX_LABEL_ONLY_RE.match(plain_text)
        m_app_one = _APPENDIX_SINGLE_LINE_RE.match(plain_text)
        is_appendix_para = False
        app_label = ""
        app_title = ""
        if m_app_only and (
            st_low in _APPENDIX_STYLES
            or finfo["all_bold"]
            or pfmt["alignment"] == WD_ALIGN_PARAGRAPH.CENTER
            or plain_text.isupper()
        ):
            is_appendix_para = True
            app_label = (m_app_only.group(1) or "").strip().upper()
            # Поглощаем следующую строку-заголовок приложения, если она есть
            if idx < len(items) and isinstance(items[idx], Paragraph):
                nxt_p = items[idx]
                nxt_plain = nxt_p.text.strip()
                nxt_st_low = _style_name_low(nxt_p)
                if (
                    nxt_plain
                    and not _CAPTION_LINE_RE.match(nxt_plain)
                    and not _APPENDIX_LABEL_ONLY_RE.match(nxt_plain)
                    and not _APPENDIX_SINGLE_LINE_RE.match(nxt_plain)
                    and (
                        nxt_st_low in _APPENDIX_STYLES
                        or (
                            len(nxt_plain) <= 180
                            and (
                                _effective_paragraph_fonts(nxt_p, default_font, default_size)["all_bold"]
                                or _effective_paragraph_format(nxt_p)["alignment"] == WD_ALIGN_PARAGRAPH.CENTER
                            )
                        )
                    )
                ):
                    app_title = nxt_plain.rstrip(".").strip()
                    idx += 1
        elif m_app_one and (
            st_low in _APPENDIX_STYLES
            or finfo["all_bold"]
            or pfmt["alignment"] == WD_ALIGN_PARAGRAPH.CENTER
            or plain_text.split()[0].isupper()
        ):
            is_appendix_para = True
            app_label = (m_app_one.group(1) or "").strip().upper()
            app_title = (m_app_one.group(2) or "").strip().rstrip(".")
        elif st_low in _APPENDIX_STYLES and plain_text:
            is_appendix_para = True
            app_title = plain_text.rstrip(".").strip()

        if is_appendix_para:
            in_references = False
            current_special_section = "appendix"
            pending_caption = None
            _reset_list_state()
            _ensure_blank_line()
            if app_label and app_title:
                _emit_line(f"# ПРИЛОЖЕНИЕ {app_label}: {app_title}")
            elif app_title:
                _emit_line(f"# ПРИЛОЖЕНИЕ: {app_title}")
            elif app_label:
                _emit_line(f"# ПРИЛОЖЕНИЕ {app_label}")
            else:
                _emit_line("# ПРИЛОЖЕНИЕ")
            _ensure_blank_line()
            stats["headings"] += 1
            continue

        # --- Проверка спецразделов ---
        norm_title_low = re.sub(r"[.:]+$", "", plain_text).strip().lower()
        if norm_title_low in _SPECIAL_TITLES_MAP and (
            st_low in _SPECIAL_SECTION_STYLES
            or st_low in _HEADING1_STYLES
            or st_id_low in _HEADING1_STYLES
            or finfo["all_bold"]
            or plain_text.isupper()
            or len(plain_text) <= 45
        ):
            sp_kind, canonical_title = _SPECIAL_TITLES_MAP[norm_title_low]
            if sp_kind == "toc" and opts.skip_toc:
                in_toc = True
                continue
            in_references = sp_kind == "references"
            current_special_section = sp_kind
            _reset_list_state()
            _ensure_blank_line()
            heading_prefix = "##" if canonical_title == "Выводы" else "#"
            line_no = _emit_line(f"{heading_prefix} {canonical_title}")
            _ensure_blank_line()
            stats["headings"] += 1

            changes: list[str] = []
            if plain_text != canonical_title:
                changes.append(f"текст «{plain_text}» → «{canonical_title}»")
            if finfo["font"] and finfo["font"].lower() != GOST_FONT_NAME.lower():
                changes.append(f"шрифт {finfo['font']}")
            if finfo["size"] is not None and abs(finfo["size"] - target_fs) > 0.2:
                changes.append(f"кегль {finfo['size']:g} пт")
            if changes:
                _add_audit(
                    "Заголовки",
                    f"Заголовок «{_snippet(plain_text, 40)}»",
                    plain_text,
                    "; ".join(changes),
                    f"Спецраздел «{canonical_title}», Times New Roman {target_fs} пт, полужирный",
                    severity="fixed",
                    markdown_line=line_no,
                )
            continue

        # --- Спецстроки внутри РЕФЕРАТ (автостатистика и ключевые слова) ---
        if current_special_section == "abstract":
            if _has_numpages_field(p) or _ABSTRACT_STATS_RE.match(plain_text):
                _reset_list_state()
                _ensure_blank_line()
                _emit_line("[АВТОСТАТИСТИКА РЕФЕРАТА]")
                _ensure_blank_line()
                stats["paragraphs"] += 1
                continue
            if _looks_like_caps_keywords_line(plain_text):
                _reset_list_state()
                _ensure_blank_line()
                _emit_line(plain_text.rstrip("."))
                _ensure_blank_line()
                stats["paragraphs"] += 1
                continue

        # --- Группа примечаний «Примечания» + «1 Текст.» ---
        if _NOTES_GROUP_HEADER_RE.match(plain_text):
            note_items: list[tuple[str, str]] = []
            scan_idx = idx
            while scan_idx < len(items) and isinstance(items[scan_idx], Paragraph):
                np = items[scan_idx]
                np_raw, _, _, np_imgs, _ = _extract_paragraph_contents(np)
                np_txt = np_raw.strip()
                if not np_txt or np_imgs:
                    break
                nm_item = _NOTES_GROUP_ITEM_RE.match(np_txt)
                if not nm_item:
                    break
                np_st_low = _style_name_low(np)
                np_xml_list = _get_list_info(np, doc)[0]
                if np_st_low in _NOTE_STYLES or not np_xml_list:
                    note_items.append((nm_item.group(1), nm_item.group(2).strip()))
                    scan_idx += 1
                else:
                    break
            if note_items:
                _reset_list_state()
                _ensure_blank_line()
                _emit_line("Примечания")
                for n_num, n_body in note_items:
                    _emit_line(f"{n_num} {n_body}")
                _ensure_blank_line()
                idx = scan_idx
                stats["paragraphs"] += 1
                continue

        # --- Одиночное примечание «Примечание — ...» ---
        m_single_note = _NOTE_SINGLE_LINE_RE.match(text)
        if m_single_note or (st_low in _NOTE_STYLES and plain_text.lower().startswith("примечание")):
            _reset_list_state()
            _ensure_blank_line()
            if m_single_note:
                _emit_line(f"Примечание — {m_single_note.group(1).strip()}")
            else:
                _emit_line(text)
            _ensure_blank_line()
            stats["paragraphs"] += 1
            continue

        # --- Предварительное чтение сведений списка/автонумерации из numbering.xml ---
        (
            xml_is_list,
            xml_is_ordered,
            xml_list_level,
            xml_list_num_id,
            xml_list_start_val,
            xml_lvl_text,
            xml_lvl_left_cm,
        ) = _get_list_info(p, doc)
        xml_num_fmt = (
            _lookup_numbering_level(doc, xml_list_num_id, xml_list_level).num_fmt
            if xml_list_num_id is not None
            else None
        )

        # --- Заголовки 1 / 2 / 3 (явный стиль > автонумерованный заголовок > проверенный outlineLvl > ручной полужирный) ---
        heading_level: int | None = None
        is_structural_heading = False
        auto_num_heading_key: tuple[str, int] | None = None
        auto_num_start_val: int | None = None
        outline_lvl = _effective_outline_level(p)
        is_visual_heading = bool(
            finfo["all_bold"]
            or (finfo["size"] is not None and finfo["size"] >= target_fs + 1.5)
        )
        auto_lvl_from_xml = (
            _heading_level_from_lvl_text(xml_lvl_text, xml_list_level)
            if (xml_is_list and xml_is_ordered and xml_num_fmt in _HEADING_NUM_FMTS)
            else None
        )

        if st_low in _HEADING1_STYLES or st_id_low in _HEADING1_STYLES or st_low in _SPECIAL_SECTION_STYLES:
            heading_level = 1
            is_structural_heading = True
        elif st_low in _HEADING2_STYLES or st_id_low in _HEADING2_STYLES:
            heading_level = 2
            is_structural_heading = True
        elif st_low in _HEADING3_STYLES or st_id_low in _HEADING3_STYLES:
            heading_level = 3
            is_structural_heading = True
        elif auto_lvl_from_xml is not None and (
            (is_visual_heading and _is_heading_candidate_text(plain_text, allow_trailing_dot=True))
            or (
                outline_lvl in (0, 1, 2)
                and _is_heading_candidate_text(plain_text, allow_trailing_dot=False, max_len=120)
            )
        ):
            heading_level = auto_lvl_from_xml
            is_structural_heading = True
            if xml_list_num_id is not None:
                auto_num_heading_key = (xml_list_num_id, xml_list_level)
                auto_num_start_val = xml_list_start_val
        elif (
            outline_lvl in (0, 1, 2)
            and not xml_is_list
            and not _PLAIN_BULLET_RE.match(plain_text)
            and not (
                _PLAIN_NUMBERED_RE.match(plain_text)
                and _PLAIN_NUMBERED_RE.match(plain_text).group(2) == ")"
            )
            and _is_heading_candidate_text(plain_text, allow_trailing_dot=False, max_len=120)
            and (
                is_visual_heading
                or bool(_NUMERIC_H3_RE.match(plain_text))
                or bool(_NUMERIC_H2_RE.match(plain_text))
                or bool(_NUMERIC_H1_RE.match(plain_text))
            )
        ):
            heading_level = outline_lvl + 1
            is_structural_heading = True
        elif is_visual_heading and _is_heading_candidate_text(
            plain_text, allow_trailing_dot=True
        ):
            m3_cand = _NUMERIC_H3_RE.match(plain_text)
            m2_cand = _NUMERIC_H2_RE.match(plain_text)
            m1_cand = _NUMERIC_H1_RE.match(plain_text)
            if m3_cand and m3_cand.group(2) != ")":
                heading_level = 3
            elif m2_cand and m2_cand.group(2) != ")":
                heading_level = 2
            elif m1_cand and m1_cand.group(2) != ")":
                heading_level = 1

        if heading_level is not None:
            in_references = False
            current_special_section = None
            _reset_list_state()
            h_before_notes: list[str] = []
            cleaned = plain_text.strip()
            number = ""
            title_body = cleaned

            mh3 = _NUMERIC_H3_RE.match(cleaned)
            mh2 = _NUMERIC_H2_RE.match(cleaned)
            mh1 = _NUMERIC_H1_RE.match(cleaned)
            if mh3:
                number, punct, title_body = mh3.group(1), mh3.group(2), mh3.group(3)
                if punct:
                    h_before_notes.append(f"точка/скобка после номера ({number}{punct})")
                heading_level = 3
                parts_n = number.split(".")
                if len(parts_n) >= 3:
                    cur_h1, cur_h2, cur_h3 = int(parts_n[0]), int(parts_n[1]), int(parts_n[2])
            elif mh2:
                number, punct, title_body = mh2.group(1), mh2.group(2), mh2.group(3)
                if punct:
                    h_before_notes.append(f"точка/скобка после номера ({number}{punct})")
                heading_level = 2
                parts_n = number.split(".")
                cur_h1, cur_h2, cur_h3 = int(parts_n[0]), int(parts_n[1]), 0
            elif mh1:
                number, punct, title_body = mh1.group(1), mh1.group(2), mh1.group(3)
                if punct:
                    h_before_notes.append(f"точка/скобка после номера ({number}{punct})")
                heading_level = 1
                cur_h1, cur_h2, cur_h3 = int(number), 0, 0
            elif is_structural_heading:
                # Восстанавливаем сквозную нумерацию для автонумерованных заголовков Word (w:numPr без цифр в тексте)
                if heading_level == 1:
                    cur_h1 += 1
                    if (
                        auto_num_heading_key is not None
                        and auto_num_heading_key not in seen_heading_num_keys
                    ):
                        seen_heading_num_keys.add(auto_num_heading_key)
                        if auto_num_start_val is not None and auto_num_start_val > cur_h1:
                            cur_h1 = auto_num_start_val
                    cur_h2 = 0
                    cur_h3 = 0
                    number = str(cur_h1)
                elif heading_level == 2:
                    if cur_h1 == 0:
                        cur_h1 = 1
                    cur_h2 += 1
                    cur_h3 = 0
                    number = f"{cur_h1}.{cur_h2}"
                else:
                    if cur_h1 == 0:
                        cur_h1 = 1
                    if cur_h2 == 0:
                        cur_h2 = 1
                    cur_h3 += 1
                    number = f"{cur_h1}.{cur_h2}.{cur_h3}"

            if title_body.endswith("."):
                h_before_notes.append("точка в конце названия заголовка")
                title_body = title_body.rstrip(".").strip()

            prefix = {1: "##", 2: "###", 3: "####"}.get(heading_level, "###")
            md_heading = f"{prefix} {number} {title_body}".strip() if number else f"{prefix} {title_body}"
            _ensure_blank_line()
            line_no = _emit_line(md_heading)
            _ensure_blank_line()
            stats["headings"] += 1

            if finfo["font"] and finfo["font"].lower() != GOST_FONT_NAME.lower():
                h_before_notes.append(f"шрифт {finfo['font']}")
            if finfo["size"] is not None and abs(finfo["size"] - target_fs) > 0.2:
                h_before_notes.append(f"кегль {finfo['size']:g} пт")
            if pfmt["alignment"] == WD_ALIGN_PARAGRAPH.CENTER and heading_level in (1, 2):
                h_before_notes.append("выравнивание по центру")

            if h_before_notes:
                _add_audit(
                    "Заголовки",
                    f"Заголовок «{_snippet(plain_text, 40)}»",
                    plain_text,
                    "; ".join(h_before_notes),
                    f"Times New Roman {target_fs} пт, полужирный, отступ 1.25 см, "
                    f"интервал 1.5, без точки в конце",
                    severity="fixed",
                    markdown_line=line_no,
                )
            continue

        # --- Элементы списка использованных источников ---
        if in_references:
            bib_counter += 1
            bm = _BIB_ITEM_RE.match(text)
            if bm:
                num_str, punct, body = bm.group(1), bm.group(2), bm.group(3)
                line_no = _emit_line(f"{num_str}. {body}")
                if punct == ")":
                    _add_audit(
                        "Ссылки",
                        f"Источник №{bib_counter}",
                        body,
                        f"Нумерация со скобкой «{num_str})»",
                        f"Нумерация с точкой «{num_str}.» по ГОСТ Р 7.0.100-2018",
                        severity="fixed",
                        markdown_line=line_no,
                    )
            else:
                _emit_line(f"{bib_counter}. {text}")
            stats["references"] += 1
            continue

        # --- Списки (строго по numbering.xml или явному текстовому маркеру) ---
        is_list = xml_is_list
        is_ordered = xml_is_ordered
        list_level = xml_list_level
        list_num_id = xml_list_num_id
        list_start_val = xml_list_start_val
        list_item_text = text
        explicit_text_num: int | None = None
        if not is_list:
            bm_ord = _PLAIN_NUMBERED_RE.match(text)
            bm_bul = _PLAIN_BULLET_RE.match(text)
            if bm_ord and bm_ord.group(2) == ")":
                is_list, is_ordered, list_level = True, True, 0
                list_item_text = bm_ord.group(3)
                explicit_text_num = int(bm_ord.group(1))
                list_num_id = "__text_ordered__"
            elif bm_bul:
                is_list, is_ordered, list_level = True, False, 0
                list_item_text = bm_bul.group(2)
                list_num_id = "__text_bullet__"

        # Отсекаем «хвостовой» повествовательный абзац с остаточным маркером Word сразу после
        # уже закрытого точкой маркированного перечисления на точках с запятой.
        if (
            is_list
            and not is_ordered
            and list_level == 0
            and list_num_id is not None
            and list_num_id == active_list_num_id
            and bullet_semicolon_count >= 2
            and bullet_closed_by_period
        ):
            cand_txt = list_item_text.strip()
            next_continues_semicolon = False
            if idx < len(items) and isinstance(items[idx], Paragraph):
                nxt_info = _get_list_info(items[idx], doc)
                if (
                    nxt_info[0]
                    and not nxt_info[1]
                    and nxt_info[3] == list_num_id
                    and items[idx].text.strip().endswith(";")
                ):
                    next_continues_semicolon = True
            if (
                len(cand_txt) >= 25
                and cand_txt[0].isupper()
                and cand_txt.endswith(".")
                and " = " not in cand_txt
                and not _TERM_PREFIX_RE.match(cand_txt)
                and not next_continues_semicolon
            ):
                is_list = False
                _add_audit(
                    "Списки",
                    f"Абзац №{para_counter}",
                    plain_text,
                    "Остаточный маркер списка после завершённого точкой перечисления",
                    "Оформлен как обычный абзац основного текста",
                    severity="fixed",
                    markdown_line=_cur_line(),
                )

        if is_list:
            eff_left_cm = (
                pfmt["left_indent_cm"]
                if pfmt["left_indent_cm"] is not None
                else (xml_lvl_left_cm if xml_lvl_left_cm is not None else 0.0)
            )
            eff_level = 1 if list_level >= 1 else 0
            if (
                eff_level == 0
                and active_list_num_id is not None
                and active_list_left_cm is not None
                and eff_left_cm >= active_list_left_cm + 0.6
                and (
                    list_num_id != active_list_num_id
                    or list_num_id in ("__text_bullet__", "__text_ordered__")
                )
            ):
                # Вложенный список с отдельным numId или текстовым маркером и смещённым левым отступом (1.25 см)
                eff_level = 1

            indent_prefix = "    " if eff_level >= 1 else ""
            if eff_level == 0 and list_num_id != active_list_num_id:
                list_counters.clear()
                active_list_num_id = list_num_id
                active_list_left_cm = eff_left_cm
                bullet_semicolon_count = 0
                bullet_closed_by_period = False
                if is_ordered and list_start_val is not None and list_start_val > 0:
                    list_counters[0] = list_start_val - 1

            if is_ordered:
                if (
                    eff_level >= 1
                    and list_counters.get(eff_level) is None
                    and list_start_val is not None
                    and list_start_val > 0
                ):
                    list_counters[eff_level] = list_start_val - 1

                if explicit_text_num is not None:
                    item_num = explicit_text_num
                    list_counters[eff_level] = item_num
                else:
                    item_num = list_counters.get(eff_level, 0) + 1
                    list_counters[eff_level] = item_num

                if eff_level == 0:
                    list_counters.pop(1, None)
                marker = f"{item_num}."
            else:
                if eff_level == 0:
                    stxt = list_item_text.strip()
                    if stxt.endswith(";"):
                        bullet_semicolon_count += 1
                        bullet_closed_by_period = False
                    elif stxt.endswith(".") and bullet_semicolon_count >= 1:
                        bullet_closed_by_period = True
                marker = "-"

            line_no = _emit_line(f"{indent_prefix}{marker} {list_item_text}")
            stats["lists"] += 1

            list_issues: list[str] = []
            if finfo["font"] and finfo["font"].lower() != GOST_FONT_NAME.lower():
                list_issues.append(f"шрифт {finfo['font']}")
            if finfo["size"] is not None and abs(finfo["size"] - target_fs) > 0.2:
                list_issues.append(f"кегль {finfo['size']:g} пт")
            if pfmt["line_spacing_mult"] is not None and abs(pfmt["line_spacing_mult"] - GOST_LINE_SPACING) > GOST_LINE_SPACING_TOLERANCE:
                ls_str = f"{pfmt['line_spacing_mult']:.2f}".rstrip("0").rstrip(".")
                list_issues.append(f"интервал {ls_str}")
            if list_issues:
                _add_audit(
                    "Списки",
                    f"Абзац №{para_counter} (пункт списка)",
                    list_item_text,
                    "; ".join(list_issues),
                    f"Times New Roman {target_fs} пт, интервал 1.5, "
                    f"уровень {eff_level + 1} (красная строка {'2.5' if eff_level >= 1 else '1.25'} см)",
                    severity="fixed",
                    markdown_line=line_no,
                )
            continue

        # --- Обычный абзац ---
        _reset_list_state()
        # Если до этого была «осиротевшая» подпись без таблицы/листинга — возвращаем её в текст
        if pending_caption is not None:
            pk, pn, pt = pending_caption
            _ensure_blank_line()
            _emit_line(f"{pk} {pn} – {pt}".strip())
            pending_caption = None

        _ensure_blank_line()
        line_no = _emit_line(text)
        _ensure_blank_line()
        stats["paragraphs"] += 1

        # Аудит гиперссылок
        for disp, url in hyperlinks:
            if not (url.startswith("http://") or url.startswith("https://") or url.startswith("mailto:") or url.startswith("#")):
                _add_audit(
                    "Ссылки",
                    f"Абзац №{para_counter}",
                    disp or url,
                    f"Относительная или нестандартная ссылка: {url}",
                    "Проверьте корректность URL вручную",
                    severity="manual",
                    markdown_line=line_no,
                )

        # Аудит шрифтов и параметров абзаца
        para_issues: list[str] = []
        if finfo["font"] and finfo["font"].lower() != GOST_FONT_NAME.lower():
            para_issues.append(f"шрифт {finfo['font']}")
        if finfo["size"] is not None and abs(finfo["size"] - target_fs) > 0.2:
            para_issues.append(f"кегль {finfo['size']:g} пт")
        if pfmt["line_spacing_mult"] is not None and abs(pfmt["line_spacing_mult"] - GOST_LINE_SPACING) > GOST_LINE_SPACING_TOLERANCE:
            ls_str = f"{pfmt['line_spacing_mult']:.2f}".rstrip("0").rstrip(".")
            para_issues.append(f"интервал {ls_str}")
        elif pfmt["line_spacing_pt"] is not None:
            expected_pt = target_fs * GOST_LINE_SPACING
            if abs(pfmt["line_spacing_pt"] - expected_pt) > 2.5:
                para_issues.append(f"интервал {pfmt['line_spacing_pt']:.1f} пт")
        if pfmt["alignment"] is not None and pfmt["alignment"] != WD_ALIGN_PARAGRAPH.JUSTIFY:
            para_issues.append(f"выравнивание {_ALIGN_LABELS.get(pfmt['alignment'], str(pfmt['alignment']))}")
        if pfmt["first_line_indent_cm"] is None or abs(pfmt["first_line_indent_cm"] - GOST_FIRST_LINE_INDENT_CM) > GOST_INDENT_TOLERANCE_CM:
            if pfmt["first_line_indent_cm"] is None or pfmt["first_line_indent_cm"] < 0.1:
                para_issues.append("без красной строки")
            else:
                para_issues.append(f"красная строка {_fmt_cm(pfmt['first_line_indent_cm'])}")
        if finfo["has_bold"]:
            para_issues.append("жирное выделение в тексте")
        if finfo["has_color"]:
            para_issues.append("цветной текст")

        if para_issues:
            _add_audit(
                "Шрифты и абзацы",
                f"Абзац №{para_counter}",
                plain_text,
                ", ".join(para_issues),
                f"Times New Roman {target_fs} пт, чёрный, интервал 1.5, по ширине, красная строка 1.25 см",
                severity="fixed",
                markdown_line=line_no,
            )

    # Убираем завершающие пустые строки
    while md_lines and md_lines[-1] == "":
        md_lines.pop()

    # Убираем ведущие пустые строки и синхронизируем номера строк в аудите
    if ordered_fn_defs:
        _ensure_blank_line()
        for seq, fn_text in ordered_fn_defs:
            _emit_line(f"[^{seq}]: {fn_text}")
        stats["footnotes"] = len(ordered_fn_defs)

    leading_blanks = 0
    while leading_blanks < len(md_lines) and md_lines[leading_blanks] == "":
        leading_blanks += 1
    if leading_blanks:
        md_lines = md_lines[leading_blanks:]
        for entry in (*audit_entries, *manual_items):
            if entry.markdown_line is not None and entry.markdown_line > 1:
                entry.markdown_line = max(1, entry.markdown_line - leading_blanks)

    # Схлопываем возможные двойные пустые строки (вне блоков кода ```) и корректируем индексы
    compact_lines: list[str] = []
    line_map: dict[int, int] = {}
    in_code_fence = False
    for orig_idx, ln in enumerate(md_lines, start=1):
        if ln.strip().startswith("```"):
            in_code_fence = not in_code_fence
            compact_lines.append(ln)
            line_map[orig_idx] = len(compact_lines)
            continue
        if not in_code_fence and ln == "" and (not compact_lines or compact_lines[-1] == ""):
            line_map[orig_idx] = max(1, len(compact_lines))
            continue
        compact_lines.append(ln)
        line_map[orig_idx] = len(compact_lines)
    if compact_lines:
        max_line = len(compact_lines)
        for entry in (*audit_entries, *manual_items):
            if entry.markdown_line is not None:
                entry.markdown_line = line_map.get(
                    entry.markdown_line, min(entry.markdown_line, max_line)
                )

    markdown = "\n".join(compact_lines)
    stats["fixed_issues"] = len(audit_entries)
    stats["manual_checks"] = len(manual_items)

    return DocxImportResult(
        source_path=str(src_path),
        markdown=markdown,
        image_attachments=image_attachments,
        stats=stats,
        audit_entries=audit_entries,
        manual_review_items=manual_items,
    )


# ---------------------------------------------------------------------------
# Форматирование отчёта аудита
# ---------------------------------------------------------------------------


def _group_by_category(entries: list[AuditEntry]) -> list[tuple[str, list[AuditEntry]]]:
    buckets: dict[str, list[AuditEntry]] = {}
    for entry in entries:
        buckets.setdefault(entry.category, []).append(entry)
    ordered: list[tuple[str, list[AuditEntry]]] = []
    for cat in AUDIT_CATEGORIES:
        if cat in buckets:
            ordered.append((cat, buckets.pop(cat)))
    for cat, items in buckets.items():
        ordered.append((cat, items))
    return ordered


def format_audit_report_markdown(result: DocxImportResult) -> str:
    """Сформировать подробный отчёт ГОСТ-аудита в формате Markdown."""
    src_name = Path(result.source_path).name if result.source_path else "document.docx"
    s = result.stats
    lines: list[str] = [
        f"# Отчёт ГОСТ-аудита: {src_name}",
        "",
        "## Сводка",
        "",
        f"- Разделов/заголовков: **{s.get('headings', 0)}**",
        f"- Абзацев: **{s.get('paragraphs', 0)}**",
        f"- Пунктов списков: **{s.get('lists', 0)}**",
        f"- Таблиц: **{s.get('tables', 0)}**",
        f"- Рисунков: **{s.get('images', 0)}**",
        f"- Листингов кода: **{s.get('code_blocks', 0)}**",
        f"- Формул (OMML): **{s.get('formulas', 0)}**",
        f"- Источников: **{s.get('references', 0)}**",
        f"- Автоматически исправлено по ГОСТ: **{s.get('fixed_issues', len(result.audit_entries))}**",
        f"- Требует ручной проверки: **{s.get('manual_checks', len(result.manual_review_items))}**",
        "",
        "## Что было изменено по ГОСТ",
        "",
    ]

    if not result.audit_entries:
        lines.append("Отклонений от ГОСТ не обнаружено.")
        lines.append("")
    else:
        for cat, items in _group_by_category(result.audit_entries):
            lines.append(f"### {cat} ({len(items)})")
            lines.append("")
            lines.append("| Место | Фрагмент | Было | Стало |")
            lines.append("| --- | --- | --- | --- |")
            for e in items:
                lines.append(
                    f"| {_escape_md_cell(e.location)} | {_escape_md_cell(e.snippet)} "
                    f"| {_escape_md_cell(e.before)} | {_escape_md_cell(e.after)} |"
                )
            lines.append("")

    lines.append("## Требует ручной проверки")
    lines.append("")
    if not result.manual_review_items:
        lines.append("Замечаний для ручной проверки нет.")
    else:
        for e in result.manual_review_items:
            line_hint = f" (строка MD: {e.markdown_line})" if e.markdown_line else ""
            lines.append(
                f"- **{e.category} — {e.location}**{line_hint}: {e.before} → {e.after}"
            )
    lines.append("")
    return "\n".join(lines)


def format_audit_report_text(result: DocxImportResult) -> str:
    """Сформировать подробный отчёт ГОСТ-аудита в формате обычного текста (TXT)."""
    src_name = Path(result.source_path).name if result.source_path else "document.docx"
    s = result.stats
    lines: list[str] = [
        f"ОТЧЁТ ГОСТ-АУДИТА: {src_name}",
        "=" * 60,
        (
            f"Разделов: {s.get('headings', 0)} | Абзацев: {s.get('paragraphs', 0)} | "
            f"Списков: {s.get('lists', 0)} | Таблиц: {s.get('tables', 0)} | "
            f"Рисунков: {s.get('images', 0)} | Листингов: {s.get('code_blocks', 0)} | "
            f"Формул: {s.get('formulas', 0)} | Источников: {s.get('references', 0)}"
        ),
        (
            f"Исправлено по ГОСТ: {s.get('fixed_issues', len(result.audit_entries))} | "
            f"Требует ручной проверки: {s.get('manual_checks', len(result.manual_review_items))}"
        ),
        "",
        "ЧТО БЫЛО ИЗМЕНЕНО ПО ГОСТ:",
        "-" * 60,
    ]

    if not result.audit_entries:
        lines.append("  Отклонений от ГОСТ не обнаружено.")
    else:
        for cat, items in _group_by_category(result.audit_entries):
            lines.append(f"\n[{cat}] ({len(items)})")
            for e in items:
                lines.append(f"  * {e.location} | {e.snippet}")
                lines.append(f"    Было:  {e.before}")
                lines.append(f"    Стало: {e.after}")

    lines.append("")
    lines.append("ТРЕБУЕТ РУЧНОЙ ПРОВЕРКИ:")
    lines.append("-" * 60)
    if not result.manual_review_items:
        lines.append("  Замечаний для ручной проверки нет.")
    else:
        for e in result.manual_review_items:
            line_hint = f" [MD строка {e.markdown_line}]" if e.markdown_line else ""
            lines.append(f"  ! [{e.category}] {e.location}{line_hint}: {e.before} -> {e.after}")
    lines.append("")
    return "\n".join(lines)
