"""Data models for GostGUAP Report."""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from typing import Any


TEACHER_POSITIONS: tuple[str, ...] = (
    "Ассистент",
    "Старший преподаватель",
    "Доцент",
    "Преподаватель",
    "Профессор",
)

WORK_TYPES: tuple[str, ...] = (
    "ЛАБОРАТОРНОЙ",
    "ПРАКТИЧЕСКОЙ",
)

COURSE_LABELS: tuple[str, ...] = (
    "по дисциплине:",
    "по курсу:",
)

TITLE_HEADER_MODES: tuple[tuple[str, str], ...] = (
    ("short", "Краткая (ГУАП)"),
    ("official", "Официальная (Минобрнауки / полное название ГУАП)"),
)

NUMBERING_MODES: tuple[tuple[str, str], ...] = (
    ("continuous", "Сквозная по ГОСТ (Таблица 1, Листинг 1, (1))"),
    ("by_lab", "По номеру работы (Таблица N.1, Листинг N.1, (N.1))"),
    ("by_section", "По разделам (Таблица 1.1, Рисунок 2.1, Листинг 2.1, (3.1))"),
)

BULLET_STYLES: tuple[tuple[str, str], ...] = (
    ("hyphen", "Дефис «-» (по ГОСТ 7.32)"),
    ("en_dash", "Короткое тире «–»"),
    ("dot", "Точка «•»"),
)

EM_DASH_MODES: tuple[tuple[str, str], ...] = (
    ("en_dash", "Заменять «—» на короткое тире «–»"),
    ("em_dash", "Длинное тире «—» (ГОСТ 7.32)"),
    ("hyphen", "Заменять «—» на дефис «-»"),
    ("keep", "Не заменять «—»"),
)

CAPTION_DASHES: tuple[str, ...] = ("–", "—")

REFERENCES_TITLES: tuple[str, ...] = (
    "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
    "БИБЛИОГРАФИЧЕСКИЙ СПИСОК",
)

DEFAULT_PROFILE_ID = "guap_lab_12"

# Обозначения приложений по ГОСТ 7.32-2017 / пп. 7.4–7.6 правил ГУАП:
# 1) 25 прописных букв кириллицы (без Ё, З, Й, О, Ч, Ъ, Ы, Ь);
# 2) 24 прописные буквы латиницы (без I, O);
# 3) арабские цифры (1, 2, 3, ...).
APPENDIX_CYRILLIC_ALPHABET: str = "АБВГДЕЖИКЛМНПРСТУФХЦШЩЭЮЯ"
APPENDIX_LATIN_ALPHABET: str = "ABCDEFGHJKLMNPQRSTUVWXYZ"
APPENDIX_FORBIDDEN_CYRILLIC: frozenset[str] = frozenset("ЁЗЙОЧЪЫЬ")
APPENDIX_FORBIDDEN_LATIN: frozenset[str] = frozenset("IO")
APPENDIX_FORBIDDEN_LABELS: frozenset[str] = (
    APPENDIX_FORBIDDEN_CYRILLIC | APPENDIX_FORBIDDEN_LATIN
)


def appendix_label(index: int) -> str:
    """Вернуть обозначение приложения по 1-based порядковому номеру."""
    if index <= 0:
        raise ValueError(f"Номер приложения должен быть >= 1, получено: {index}")
    cyr_len = len(APPENDIX_CYRILLIC_ALPHABET)
    lat_len = len(APPENDIX_LATIN_ALPHABET)
    if index <= cyr_len:
        return APPENDIX_CYRILLIC_ALPHABET[index - 1]
    if index <= cyr_len + lat_len:
        return APPENDIX_LATIN_ALPHABET[index - cyr_len - 1]
    return str(index - cyr_len - lat_len)


def appendix_label_rank(label: str) -> int | None:
    """Вернуть 1-based ранг допустимого обозначения приложения (или None)."""
    clean = label.strip().upper()
    if not clean:
        return None
    if len(clean) == 1:
        pos = APPENDIX_CYRILLIC_ALPHABET.find(clean)
        if pos >= 0:
            return pos + 1
        pos = APPENDIX_LATIN_ALPHABET.find(clean)
        if pos >= 0:
            return len(APPENDIX_CYRILLIC_ALPHABET) + pos + 1
    if clean.isdigit():
        num = int(clean)
        if num >= 1:
            return len(APPENDIX_CYRILLIC_ALPHABET) + len(APPENDIX_LATIN_ALPHABET) + num
    return None


def expand_appendix_label_range(start: str, end: str) -> set[str]:
    """Развернуть диапазон обозначений приложений вида А–В или A–D."""
    s = start.strip().upper()
    e = end.strip().upper()
    result = {s, e}
    r1 = appendix_label_rank(s)
    r2 = appendix_label_rank(e)
    if r1 is not None and r2 is not None and 0 <= r2 - r1 <= 50:
        result.update(appendix_label(r) for r in range(r1, r2 + 1))
    return result

DEFAULT_STYLE_NAMES: dict[str, str] = {
    "body": "Основной текст",
    "list_numbered": "Список нумерованный",
    "list_bulleted": "Список маркированный",
    "list_numbered_paren": "Список нумерованный со скобкой",
    "note": "Примечание",
    "structural_toc": "Структурный элемент (содержание)",
    "structural_no_toc": "Структурный элемент (без содержания)",
    "heading_section": "Заголовок раздела",
    "heading_subsection": "Заголовок подраздела",
    "heading_item": "Заголовок пункта",
    "heading_appendix": "Заголовок приложения",
    "table_caption": "Название объекта, таблицы",
    "table": "Таблица",
    "figure": "Рисунок",
    "figure_caption": "Подрисуночный текст",
    "toc_1": "toc 1",
    "toc_2": "toc 2",
    "toc_3": "toc 3",
}

PROFILE_OVERRIDE_KEYS: tuple[str, ...] = (
    "margin_top_cm",
    "margin_bottom_cm",
    "margin_left_cm",
    "margin_right_cm",
    "font_name",
    "body_font_size",
    "line_spacing",
    "first_line_indent_cm",
    "em_dash_mode",
    "caption_dash",
    "bullet_style",
    "use_guap_styles",
    "section_page_breaks",
    "suppress_heading_hyphens",
    "conclusion_title",
    "references_title",
    "numbering_mode",
    "table_caption_align",
    "table_continuation",
    "table_continuation_align",
    "code_font_name",
    "code_font_size",
    "auto_move_long_code_to_appendix",
    "code_appendix_line_threshold",
    "custom_title_template",
    "style_names",
)

CONCLUSION_TITLES: tuple[str, ...] = (
    "Выводы",
    "ЗАКЛЮЧЕНИЕ",
)

TABLE_CONTINUATION_ALIGNS: tuple[tuple[str, str], ...] = (
    ("left", "По левому краю (ГОСТ)"),
    ("right", "По правому краю (как подпись)"),
)

TABLE_CAPTION_ALIGNS: tuple[tuple[str, str], ...] = (
    ("right", "Справа (по умолчанию)"),
    ("left", "Слева (ГОСТ 7.32 / ГУАП)"),
)

BODY_FONT_SIZES: tuple[int, ...] = (12, 14)

FLOWCHART_ARROW_STYLES: tuple[tuple[str, str], ...] = (
    ("gost", "Строгий ГОСТ 19.701-90 (стрелки на обратных линиях)"),
    ("minimal", "Минимальные (без стрелок, как в ГУАП / yEd)"),
)

_VALID_TITLE_HEADER_MODES = {k for k, _ in TITLE_HEADER_MODES}
_VALID_NUMBERING_MODES = {k for k, _ in NUMBERING_MODES}
_VALID_BULLET_STYLES = {k for k, _ in BULLET_STYLES}
_VALID_EM_DASH_MODES = {k for k, _ in EM_DASH_MODES}
_VALID_CONCLUSION_TITLES = set(CONCLUSION_TITLES)
_VALID_TABLE_CONTINUATION_ALIGNS = {k for k, _ in TABLE_CONTINUATION_ALIGNS}
_VALID_TABLE_CAPTION_ALIGNS = {k for k, _ in TABLE_CAPTION_ALIGNS}
_VALID_BODY_FONT_SIZES = set(BODY_FONT_SIZES)
_VALID_FLOWCHART_ARROW_STYLES = {k for k, _ in FLOWCHART_ARROW_STYLES}


class BlockType(str, Enum):
    """Supported document AST block types."""

    SECTION = "section"
    SUBSECTION = "subsection"
    ITEM_HEADING = "item_heading"  # 3-й уровень: Заголовок пункта (2.1.1)
    PARAGRAPH = "paragraph"
    LIST_ITEM = "list_item"
    NOTE = "note"  # одиночное примечание или нумерованная группа «Примечания»
    TABLE = "table"
    TERM_TABLE = "term_table"  # 2-колоночная таблица без рамок (термины/сокращения)
    LISTING = "listing"
    FIGURE_GROUP = "figure_group"
    FORMULA_BLOCK = "formula_block"
    PAGE_BREAK_SECTION = "page_break_section"
    APPENDIX = "appendix"  # приложение ГОСТ 7.32 / пп. 7.1–7.7 ГУАП
    FIGURE = "figure"  # слот скриншота (FigureSlot)
    DIAGRAM = "diagram"  # встроенная диаграмма (gost-flow / mermaid)
    EXTERNAL_LISTING = "external_listing"  # слот [ВСТАВИТЬ ТЕКСТ ФАЙЛА ...]
    EXTERNAL_TABLE = "external_table"  # слот [ВСТАВИТЬ ТАБЛИЦУ ...]


@dataclass
class TitleData:
    """Editable fields of the GUAP title page."""

    department: str = "41"
    teacher_position: str = "Старший преподаватель"
    teacher_name: str = ""
    work_type: str = "ЛАБОРАТОРНОЙ"
    work_number: str = "1"
    work_title: str = ""
    course_label: str = "по дисциплине:"
    course_name: str = ""
    student_group: str = "4517"
    student_name: str = "Е. В. Авдошин"
    year: str = "2026"

    def to_dict(self) -> dict[str, Any]:
        return {
            "department": self.department,
            "teacher_position": self.teacher_position,
            "teacher_name": self.teacher_name,
            "work_type": self.work_type,
            "work_number": self.work_number,
            "work_title": self.work_title,
            "course_label": self.course_label,
            "course_name": self.course_name,
            "student_group": self.student_group,
            "student_name": self.student_name,
            "year": self.year,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> TitleData:
        if not data:
            return cls()
        defaults = cls()
        return cls(
            department=str(data.get("department", defaults.department)),
            teacher_position=str(
                data.get("teacher_position", defaults.teacher_position)
            ),
            teacher_name=str(data.get("teacher_name", defaults.teacher_name)),
            work_type=str(data.get("work_type", defaults.work_type)),
            work_number=str(data.get("work_number", defaults.work_number)),
            work_title=str(data.get("work_title", defaults.work_title)),
            course_label=str(data.get("course_label", defaults.course_label)),
            course_name=str(data.get("course_name", defaults.course_name)),
            student_group=str(data.get("student_group", defaults.student_group)),
            student_name=str(data.get("student_name", defaults.student_name)),
            year=str(data.get("year", defaults.year)),
        )


@dataclass
class ReportOptions:
    """Build and formatting switches for report generation."""

    include_toc: bool = False
    include_references: bool = False
    include_title_page: bool = True
    syntax_highlight: bool = True
    title_header_mode: str = "short"  # "short" | "official"
    numbering_mode: str = "continuous"  # "continuous" | "by_lab" | "by_section"
    bullet_style: str = "hyphen"  # "hyphen" | "en_dash" | "dot"
    em_dash_mode: str = "en_dash"  # "en_dash" | "em_dash" | "hyphen" | "keep"
    caption_dash: str = "–"  # "–" | "—"
    conclusion_title: str = "Выводы"  # "Выводы" | "ЗАКЛЮЧЕНИЕ"
    references_title: str = "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
    section_page_breaks: bool = False
    suppress_heading_hyphens: bool = True
    use_guap_styles: bool = True
    table_continuation: bool = False
    table_continuation_align: str = "left"  # "left" | "right"
    table_caption_align: str = "right"  # "right" | "left"
    font_name: str = "Times New Roman"
    body_font_size: int = 12  # 12 | 14
    line_spacing: float = 1.5
    first_line_indent_cm: float = 1.25
    margin_top_cm: float = 2.0
    margin_bottom_cm: float = 2.0
    margin_left_cm: float = 3.0
    margin_right_cm: float = 1.5
    code_font_name: str = "Courier New"
    code_font_size: int = 10
    code_soft_wrap: bool = True
    code_wrap_width: int = 86
    auto_move_long_code_to_appendix: bool = False
    code_appendix_line_threshold: int = 60
    flowchart_arrow_style: str = "gost"  # "gost" | "minimal"
    render_mermaid_online: bool = False
    custom_title_template: str = ""
    style_names: dict[str, str] = field(default_factory=lambda: dict(DEFAULT_STYLE_NAMES))
    profile_id: str = DEFAULT_PROFILE_ID
    profile_overrides: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        merged_styles = dict(DEFAULT_STYLE_NAMES)
        merged_styles.update(self.style_names)
        return {
            "include_toc": self.include_toc,
            "include_references": self.include_references,
            "include_title_page": self.include_title_page,
            "syntax_highlight": self.syntax_highlight,
            "title_header_mode": self.title_header_mode,
            "numbering_mode": self.numbering_mode,
            "bullet_style": self.bullet_style,
            "em_dash_mode": self.em_dash_mode,
            "caption_dash": self.caption_dash,
            "conclusion_title": self.conclusion_title,
            "references_title": self.references_title,
            "section_page_breaks": self.section_page_breaks,
            "suppress_heading_hyphens": self.suppress_heading_hyphens,
            "use_guap_styles": self.use_guap_styles,
            "table_continuation": self.table_continuation,
            "table_continuation_align": self.table_continuation_align,
            "table_caption_align": self.table_caption_align,
            "font_name": self.font_name,
            "body_font_size": self.body_font_size,
            "line_spacing": self.line_spacing,
            "first_line_indent_cm": self.first_line_indent_cm,
            "margin_top_cm": self.margin_top_cm,
            "margin_bottom_cm": self.margin_bottom_cm,
            "margin_left_cm": self.margin_left_cm,
            "margin_right_cm": self.margin_right_cm,
            "code_font_name": self.code_font_name,
            "code_font_size": self.code_font_size,
            "code_soft_wrap": self.code_soft_wrap,
            "code_wrap_width": self.code_wrap_width,
            "auto_move_long_code_to_appendix": self.auto_move_long_code_to_appendix,
            "code_appendix_line_threshold": self.code_appendix_line_threshold,
            "flowchart_arrow_style": self.flowchart_arrow_style,
            "render_mermaid_online": self.render_mermaid_online,
            "custom_title_template": self.custom_title_template,
            "style_names": merged_styles,
            "profile_id": self.profile_id,
            "profile_overrides": dict(self.profile_overrides),
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> ReportOptions:
        if not data:
            return cls()
        defaults = cls()

        def _pick(key: str, valid: set[str], default: str) -> str:
            val = str(data.get(key, default))
            return val if val in valid else default

        def _float_range(key: str, default: float, lo: float, hi: float) -> float:
            raw = data.get(key, default)
            try:
                val = float(raw)
            except (TypeError, ValueError):
                return default
            return val if lo <= val <= hi else default

        def _int_range(key: str, default: int, lo: int, hi: int) -> int:
            raw = data.get(key, default)
            try:
                val = int(raw)
            except (TypeError, ValueError):
                return default
            return val if lo <= val <= hi else default

        wrap_width = _int_range("code_wrap_width", defaults.code_wrap_width, 40, 200)
        body_font_size = _int_range("body_font_size", defaults.body_font_size, 8, 24)
        if body_font_size not in _VALID_BODY_FONT_SIZES:
            body_font_size = defaults.body_font_size

        raw_refs_title = data.get("references_title", defaults.references_title)
        references_title = (
            str(raw_refs_title).strip() if isinstance(raw_refs_title, str) and raw_refs_title.strip()
            else defaults.references_title
        )
        raw_font_name = data.get("font_name", defaults.font_name)
        font_name = (
            str(raw_font_name).strip() if isinstance(raw_font_name, str) and raw_font_name.strip()
            else defaults.font_name
        )
        raw_code_font = data.get("code_font_name", defaults.code_font_name)
        code_font_name = (
            str(raw_code_font).strip() if isinstance(raw_code_font, str) and raw_code_font.strip()
            else defaults.code_font_name
        )
        merged_styles = dict(DEFAULT_STYLE_NAMES)
        raw_styles = data.get("style_names")
        if isinstance(raw_styles, dict):
            for k, v in raw_styles.items():
                if isinstance(v, str) and v.strip():
                    merged_styles[str(k)] = v.strip()

        raw_custom_tpl = data.get("custom_title_template", defaults.custom_title_template)
        custom_title_template = (
            str(raw_custom_tpl).strip() if isinstance(raw_custom_tpl, str) else ""
        )

        raw_profile_id = data.get("profile_id", defaults.profile_id)
        profile_id = (
            str(raw_profile_id).strip()
            if isinstance(raw_profile_id, str) and raw_profile_id.strip()
            else defaults.profile_id
        )
        raw_overrides = data.get("profile_overrides")
        profile_overrides = dict(raw_overrides) if isinstance(raw_overrides, dict) else {}

        return cls(
            include_toc=bool(data.get("include_toc", defaults.include_toc)),
            include_references=bool(
                data.get("include_references", defaults.include_references)
            ),
            include_title_page=bool(
                data.get("include_title_page", defaults.include_title_page)
            ),
            syntax_highlight=bool(
                data.get("syntax_highlight", defaults.syntax_highlight)
            ),
            title_header_mode=_pick(
                "title_header_mode", _VALID_TITLE_HEADER_MODES, defaults.title_header_mode
            ),
            numbering_mode=_pick(
                "numbering_mode", _VALID_NUMBERING_MODES, defaults.numbering_mode
            ),
            bullet_style=_pick(
                "bullet_style", _VALID_BULLET_STYLES, defaults.bullet_style
            ),
            em_dash_mode=_pick(
                "em_dash_mode", _VALID_EM_DASH_MODES, defaults.em_dash_mode
            ),
            caption_dash=_pick(
                "caption_dash", set(CAPTION_DASHES), defaults.caption_dash
            ),
            conclusion_title=_pick(
                "conclusion_title", _VALID_CONCLUSION_TITLES, defaults.conclusion_title
            ),
            references_title=references_title,
            section_page_breaks=bool(
                data.get("section_page_breaks", defaults.section_page_breaks)
            ),
            suppress_heading_hyphens=bool(
                data.get("suppress_heading_hyphens", defaults.suppress_heading_hyphens)
            ),
            use_guap_styles=bool(
                data.get("use_guap_styles", defaults.use_guap_styles)
            ),
            table_continuation=bool(
                data.get("table_continuation", defaults.table_continuation)
            ),
            table_continuation_align=_pick(
                "table_continuation_align",
                _VALID_TABLE_CONTINUATION_ALIGNS,
                defaults.table_continuation_align,
            ),
            table_caption_align=_pick(
                "table_caption_align",
                _VALID_TABLE_CAPTION_ALIGNS,
                defaults.table_caption_align,
            ),
            font_name=font_name,
            body_font_size=body_font_size,
            line_spacing=_float_range("line_spacing", defaults.line_spacing, 1.0, 2.5),
            first_line_indent_cm=_float_range(
                "first_line_indent_cm", defaults.first_line_indent_cm, 0.0, 4.0
            ),
            margin_top_cm=_float_range("margin_top_cm", defaults.margin_top_cm, 0.5, 6.0),
            margin_bottom_cm=_float_range("margin_bottom_cm", defaults.margin_bottom_cm, 0.5, 6.0),
            margin_left_cm=_float_range("margin_left_cm", defaults.margin_left_cm, 0.5, 6.0),
            margin_right_cm=_float_range("margin_right_cm", defaults.margin_right_cm, 0.5, 6.0),
            code_font_name=code_font_name,
            code_font_size=_int_range("code_font_size", defaults.code_font_size, 6, 16),
            code_soft_wrap=bool(
                data.get("code_soft_wrap", defaults.code_soft_wrap)
            ),
            code_wrap_width=wrap_width,
            auto_move_long_code_to_appendix=bool(
                data.get(
                    "auto_move_long_code_to_appendix",
                    defaults.auto_move_long_code_to_appendix,
                )
            ),
            code_appendix_line_threshold=_int_range(
                "code_appendix_line_threshold",
                defaults.code_appendix_line_threshold,
                10,
                1000,
            ),
            flowchart_arrow_style=_pick(
                "flowchart_arrow_style",
                _VALID_FLOWCHART_ARROW_STYLES,
                defaults.flowchart_arrow_style,
            ),
            render_mermaid_online=bool(
                data.get("render_mermaid_online", defaults.render_mermaid_online)
            ),
            custom_title_template=custom_title_template,
            style_names=merged_styles,
            profile_id=profile_id,
            profile_overrides=profile_overrides,
        )


@dataclass
class AssetSlot:
    """Placeholder slot extracted from Markdown for attaching external files."""

    slot_id: str
    kind: str  # "figure" | "listing" | "table"
    label: str
    raw_marker: str = ""
    files: list[str] = field(default_factory=list)
    language: str = ""
    source_line: int | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "slot_id": self.slot_id,
            "kind": self.kind,
            "label": self.label,
            "raw_marker": self.raw_marker,
            "files": list(self.files),
            "language": self.language,
            "source_line": self.source_line,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> AssetSlot:
        raw_line = data.get("source_line")
        return cls(
            slot_id=str(data["slot_id"]),
            kind=str(data.get("kind", "figure")),
            label=str(data.get("label", "")),
            raw_marker=str(data.get("raw_marker", "")),
            files=[str(p) for p in data.get("files", [])],
            language=str(data.get("language", "")),
            source_line=int(raw_line) if raw_line is not None else None,
        )


@dataclass
class DocBlock:
    """Single structured block of a parsed report."""

    block_type: BlockType
    text: str = ""
    number: str = ""
    level: int = 1
    ordered: bool = False
    list_index: int = 0
    caption: str = ""
    rows: list[list[str]] = field(default_factory=list)
    language: str = ""
    slot_id: str = ""
    items: list[dict[str, Any]] = field(default_factory=list)
    meta: dict[str, Any] = field(default_factory=dict)
    source_line: int | None = None
    source_end_line: int | None = None

    def __post_init__(self) -> None:
        if isinstance(self.block_type, str) and not isinstance(
            self.block_type, BlockType
        ):
            self.block_type = BlockType(self.block_type)

    def to_dict(self) -> dict[str, Any]:
        return {
            "block_type": self.block_type.value,
            "text": self.text,
            "number": self.number,
            "level": self.level,
            "ordered": self.ordered,
            "list_index": self.list_index,
            "caption": self.caption,
            "rows": [list(row) for row in self.rows],
            "language": self.language,
            "slot_id": self.slot_id,
            "items": [dict(item) for item in self.items],
            "meta": dict(self.meta),
            "source_line": self.source_line,
            "source_end_line": self.source_end_line,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> DocBlock:
        raw_line = data.get("source_line")
        raw_end_line = data.get("source_end_line")
        return cls(
            block_type=BlockType(data["block_type"]),
            text=str(data.get("text", "")),
            number=str(data.get("number", "")),
            level=int(data.get("level", 1)),
            ordered=bool(data.get("ordered", False)),
            list_index=int(data.get("list_index", 0)),
            caption=str(data.get("caption", "")),
            rows=[[str(cell) for cell in row] for row in data.get("rows", [])],
            language=str(data.get("language", "")),
            slot_id=str(data.get("slot_id", "")),
            items=[dict(item) for item in data.get("items", [])],
            meta=dict(data.get("meta", {})),
            source_line=int(raw_line) if raw_line is not None else None,
            source_end_line=int(raw_end_line) if raw_end_line is not None else None,
        )


@dataclass
class FootnoteDef:
    """Определение сноски ГОСТ (``[^id]: Текст сноски``)."""

    note_id: str
    text: str
    source_line: int | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "note_id": self.note_id,
            "text": self.text,
            "source_line": self.source_line,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> FootnoteDef:
        raw_line = data.get("source_line")
        return cls(
            note_id=str(data.get("note_id", "")),
            text=str(data.get("text", "")),
            source_line=int(raw_line) if raw_line is not None else None,
        )


@dataclass
class ReportDocument:
    """Complete parsed report ready for DOCX generation."""

    title: TitleData = field(default_factory=TitleData)
    options: ReportOptions = field(default_factory=ReportOptions)
    blocks: list[DocBlock] = field(default_factory=list)
    slots: list[AssetSlot] = field(default_factory=list)
    references: list[str] = field(default_factory=list)
    footnotes: list[FootnoteDef] = field(default_factory=list)
    doc_type: str = "lab"
    extra_meta: dict[str, Any] = field(default_factory=dict)
    source_project_dir: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "title": self.title.to_dict(),
            "options": self.options.to_dict(),
            "blocks": [b.to_dict() for b in self.blocks],
            "slots": [s.to_dict() for s in self.slots],
            "references": list(self.references),
            "footnotes": [fn.to_dict() for fn in self.footnotes],
            "doc_type": self.doc_type or "lab",
            "extra_meta": dict(self.extra_meta),
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> ReportDocument:
        if not data:
            return cls()
        raw_doc_type = data.get("doc_type", "lab")
        doc_type = (
            str(raw_doc_type).strip()
            if isinstance(raw_doc_type, str) and raw_doc_type.strip()
            else "lab"
        )
        raw_extra = data.get("extra_meta")
        extra_meta = dict(raw_extra) if isinstance(raw_extra, dict) else {}
        return cls(
            title=TitleData.from_dict(data.get("title")),
            options=ReportOptions.from_dict(data.get("options")),
            blocks=[DocBlock.from_dict(b) for b in data.get("blocks", [])],
            slots=[AssetSlot.from_dict(s) for s in data.get("slots", [])],
            references=[str(r) for r in data.get("references", [])],
            footnotes=[
                FootnoteDef.from_dict(fn)
                for fn in data.get("footnotes", [])
                if isinstance(fn, dict) and fn.get("note_id")
            ],
            doc_type=doc_type,
            extra_meta=extra_meta,
        )


# Alias matching architecture notes in AGENTS.md
ReportAST = ReportDocument


@dataclass
class ProjectDraft:
    """Serializable project draft (.gostrep)."""

    title: TitleData = field(default_factory=TitleData)
    options: ReportOptions = field(default_factory=ReportOptions)
    markdown: str = ""
    assets: dict[str, list[str]] = field(default_factory=dict)
    asset_sources: dict[str, list[str]] = field(default_factory=dict)
    version: int = 1
    profile_id: str = DEFAULT_PROFILE_ID
    profile_overrides: dict[str, Any] = field(default_factory=dict)
    doc_type: str = "lab"
    extra_meta: dict[str, Any] = field(default_factory=dict)
    source_project_dir: str = ""
    snapshots: list[Any] = field(default_factory=list)
    presentation_spec: dict[str, Any] | None = None

    def to_dict(self) -> dict[str, Any]:
        eff_profile_id = self.profile_id or self.options.profile_id or DEFAULT_PROFILE_ID
        eff_overrides = (
            dict(self.profile_overrides)
            if self.profile_overrides
            else dict(self.options.profile_overrides)
        )
        opts_dict = self.options.to_dict()
        opts_dict["profile_id"] = eff_profile_id
        opts_dict["profile_overrides"] = dict(eff_overrides)
        payload: dict[str, Any] = {
            "version": self.version,
            "profile_id": eff_profile_id,
            "profile_overrides": eff_overrides,
            "doc_type": self.doc_type or "lab",
            "extra_meta": dict(self.extra_meta),
            "title": self.title.to_dict(),
            "options": opts_dict,
            "markdown": self.markdown,
            "assets": {k: list(v) for k, v in self.assets.items()},
        }
        if self.asset_sources:
            payload["asset_sources"] = {
                k: list(v) for k, v in self.asset_sources.items()
            }
        if self.source_project_dir:
            payload["source_project_dir"] = self.source_project_dir
        if isinstance(self.presentation_spec, dict) and self.presentation_spec:
            payload["presentation_spec"] = dict(self.presentation_spec)
        return payload

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> ProjectDraft:
        if not data:
            return cls()
        raw_assets = data.get("assets") or {}
        normalized_assets: dict[str, list[str]] = {}
        for key, value in raw_assets.items():
            if isinstance(value, str):
                normalized_assets[str(key)] = [value] if value else []
            elif isinstance(value, list):
                normalized_assets[str(key)] = [str(item) for item in value]
            else:
                normalized_assets[str(key)] = []
        raw_sources = data.get("asset_sources") or {}
        normalized_sources: dict[str, list[str]] = {}
        if isinstance(raw_sources, dict):
            for key, value in raw_sources.items():
                if isinstance(value, str):
                    normalized_sources[str(key)] = [value]
                elif isinstance(value, list):
                    normalized_sources[str(key)] = [str(item) for item in value]

        raw_options = data.get("options")
        options = ReportOptions.from_dict(raw_options if isinstance(raw_options, dict) else None)

        has_explicit_profile_id = "profile_id" in data
        has_explicit_overrides = "profile_overrides" in data
        raw_profile_id = data.get("profile_id", options.profile_id or DEFAULT_PROFILE_ID)
        profile_id = (
            str(raw_profile_id).strip()
            if isinstance(raw_profile_id, str) and raw_profile_id.strip()
            else DEFAULT_PROFILE_ID
        )

        if has_explicit_overrides and isinstance(data.get("profile_overrides"), dict):
            profile_overrides = dict(data["profile_overrides"])
        elif isinstance(raw_options, dict) and not has_explicit_profile_id:
            # Legacy .gostrep (v1/v2 без profile_id): считаем базовым профилем guap_lab_12
            # и переносим отличающиеся старые параметры оформления в profile_overrides.
            default_opts_dict = ReportOptions().to_dict()
            opt_dict = options.to_dict()
            profile_overrides = {}
            for key in PROFILE_OVERRIDE_KEYS:
                if key not in raw_options:
                    continue
                cur = opt_dict.get(key)
                base = default_opts_dict.get(key)
                if cur != base:
                    profile_overrides[key] = cur
        else:
            profile_overrides = dict(options.profile_overrides)

        options.profile_id = profile_id
        options.profile_overrides = dict(profile_overrides)

        raw_doc_type = data.get("doc_type", "lab")
        doc_type = (
            str(raw_doc_type).strip()
            if isinstance(raw_doc_type, str) and raw_doc_type.strip()
            else "lab"
        )
        raw_extra = data.get("extra_meta")
        extra_meta = dict(raw_extra) if isinstance(raw_extra, dict) else {}
        raw_src_dir = data.get("source_project_dir")
        source_project_dir = raw_src_dir.strip() if isinstance(raw_src_dir, str) else ""
        raw_pres = data.get("presentation_spec")
        presentation_spec = dict(raw_pres) if isinstance(raw_pres, dict) and raw_pres else None

        return cls(
            version=int(data.get("version", 1)),
            title=TitleData.from_dict(data.get("title")),
            options=options,
            markdown=str(data.get("markdown", "")),
            assets=normalized_assets,
            asset_sources=normalized_sources,
            profile_id=profile_id,
            profile_overrides=profile_overrides,
            doc_type=doc_type,
            extra_meta=extra_meta,
            source_project_dir=source_project_dir,
            presentation_spec=presentation_spec,
        )
