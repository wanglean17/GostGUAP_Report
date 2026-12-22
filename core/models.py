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
)

BULLET_STYLES: tuple[tuple[str, str], ...] = (
    ("hyphen", "Дефис «-» (по ГОСТ 7.32)"),
    ("en_dash", "Короткое тире «–»"),
    ("dot", "Точка «•»"),
)

EM_DASH_MODES: tuple[tuple[str, str], ...] = (
    ("en_dash", "Заменять «—» на короткое тире «–»"),
    ("hyphen", "Заменять «—» на дефис «-»"),
    ("keep", "Не заменять «—»"),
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
    PARAGRAPH = "paragraph"
    LIST_ITEM = "list_item"
    TABLE = "table"
    LISTING = "listing"
    FIGURE_GROUP = "figure_group"
    FORMULA_BLOCK = "formula_block"
    PAGE_BREAK_SECTION = "page_break_section"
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
    numbering_mode: str = "continuous"  # "continuous" | "by_lab"
    bullet_style: str = "hyphen"  # "hyphen" | "en_dash" | "dot"
    em_dash_mode: str = "en_dash"  # "en_dash" | "hyphen" | "keep"
    conclusion_title: str = "Выводы"  # "Выводы" | "ЗАКЛЮЧЕНИЕ"
    section_page_breaks: bool = False
    table_continuation: bool = False
    table_continuation_align: str = "left"  # "left" | "right"
    table_caption_align: str = "right"  # "right" | "left"
    body_font_size: int = 12  # 12 | 14
    code_soft_wrap: bool = True
    code_wrap_width: int = 86
    flowchart_arrow_style: str = "gost"  # "gost" | "minimal"
    render_mermaid_online: bool = False

    def to_dict(self) -> dict[str, Any]:
        return {
            "include_toc": self.include_toc,
            "include_references": self.include_references,
            "include_title_page": self.include_title_page,
            "syntax_highlight": self.syntax_highlight,
            "title_header_mode": self.title_header_mode,
            "numbering_mode": self.numbering_mode,
            "bullet_style": self.bullet_style,
            "em_dash_mode": self.em_dash_mode,
            "conclusion_title": self.conclusion_title,
            "section_page_breaks": self.section_page_breaks,
            "table_continuation": self.table_continuation,
            "table_continuation_align": self.table_continuation_align,
            "table_caption_align": self.table_caption_align,
            "body_font_size": self.body_font_size,
            "code_soft_wrap": self.code_soft_wrap,
            "code_wrap_width": self.code_wrap_width,
            "flowchart_arrow_style": self.flowchart_arrow_style,
            "render_mermaid_online": self.render_mermaid_online,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> ReportOptions:
        if not data:
            return cls()
        defaults = cls()

        def _pick(key: str, valid: set[str], default: str) -> str:
            val = str(data.get(key, default))
            return val if val in valid else default

        raw_wrap_width = data.get("code_wrap_width", defaults.code_wrap_width)
        try:
            wrap_width = int(raw_wrap_width)
        except (TypeError, ValueError):
            wrap_width = defaults.code_wrap_width
        if not (40 <= wrap_width <= 200):
            wrap_width = defaults.code_wrap_width

        raw_body_font_size = data.get("body_font_size", defaults.body_font_size)
        try:
            body_font_size = int(raw_body_font_size)
        except (TypeError, ValueError):
            body_font_size = defaults.body_font_size
        if body_font_size not in _VALID_BODY_FONT_SIZES:
            body_font_size = defaults.body_font_size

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
            conclusion_title=_pick(
                "conclusion_title", _VALID_CONCLUSION_TITLES, defaults.conclusion_title
            ),
            section_page_breaks=bool(
                data.get("section_page_breaks", defaults.section_page_breaks)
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
            body_font_size=body_font_size,
            code_soft_wrap=bool(
                data.get("code_soft_wrap", defaults.code_soft_wrap)
            ),
            code_wrap_width=wrap_width,
            flowchart_arrow_style=_pick(
                "flowchart_arrow_style",
                _VALID_FLOWCHART_ARROW_STYLES,
                defaults.flowchart_arrow_style,
            ),
            render_mermaid_online=bool(
                data.get("render_mermaid_online", defaults.render_mermaid_online)
            ),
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
class ReportDocument:
    """Complete parsed report ready for DOCX generation."""

    title: TitleData = field(default_factory=TitleData)
    options: ReportOptions = field(default_factory=ReportOptions)
    blocks: list[DocBlock] = field(default_factory=list)
    slots: list[AssetSlot] = field(default_factory=list)
    references: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "title": self.title.to_dict(),
            "options": self.options.to_dict(),
            "blocks": [b.to_dict() for b in self.blocks],
            "slots": [s.to_dict() for s in self.slots],
            "references": list(self.references),
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> ReportDocument:
        if not data:
            return cls()
        return cls(
            title=TitleData.from_dict(data.get("title")),
            options=ReportOptions.from_dict(data.get("options")),
            blocks=[DocBlock.from_dict(b) for b in data.get("blocks", [])],
            slots=[AssetSlot.from_dict(s) for s in data.get("slots", [])],
            references=[str(r) for r in data.get("references", [])],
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

    def to_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {
            "version": self.version,
            "title": self.title.to_dict(),
            "options": self.options.to_dict(),
            "markdown": self.markdown,
            "assets": {k: list(v) for k, v in self.assets.items()},
        }
        if self.asset_sources:
            payload["asset_sources"] = {
                k: list(v) for k, v in self.asset_sources.items()
            }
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
        return cls(
            version=int(data.get("version", 1)),
            title=TitleData.from_dict(data.get("title")),
            options=ReportOptions.from_dict(data.get("options")),
            markdown=str(data.get("markdown", "")),
            assets=normalized_assets,
            asset_sources=normalized_sources,
        )
