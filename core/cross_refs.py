"""Именованные метки ``{#id}`` и кросс-ссылки ``[тип:id]`` (только stdlib, без PySide6)."""

from __future__ import annotations

import re
from typing import Iterator, Mapping

from core.models import BlockType, DocBlock

# Разрешённые префиксы кросс-ссылок и соответствующие канонические типы целей.
PREFIX_TO_KIND: dict[str, str] = {
    "рис": "figure",
    "табл": "table",
    "лист": "listing",
    "форм": "formula",
    "прил": "appendix",
    "разд": "section",
}

KIND_TO_PREFIX: dict[str, str] = {v: k for k, v in PREFIX_TO_KIND.items()}

KIND_RU_NOM: dict[str, str] = {
    "figure": "рисунок",
    "table": "таблица",
    "listing": "листинг",
    "formula": "формула",
    "appendix": "приложение",
    "section": "раздел",
}

KIND_RU_GEN: dict[str, str] = {
    "figure": "рисунка",
    "table": "таблицы",
    "listing": "листинга",
    "formula": "формулы",
    "appendix": "приложения",
    "section": "раздела",
}

ANCHOR_ID_PATTERN = r"[A-Za-z0-9_-]+"

# Метка {#id} в конце строки/подписи/заголовка/хвоста формулы.
TRAILING_ANCHOR_RE = re.compile(
    rf"(?P<sep>\s*)\{{(?P<hash>#)(?P<id>{ANCHOR_ID_PATTERN})\}}\s*\.?\s*$"
)

# Кросс-ссылка [рис:id], [табл:id], [лист:id], [форм:id], [прил:id], [разд:id].
# Негативный lookahead (?!\() защищает от конфликта с Markdown-ссылками [text](url).
_PREFIX_ALT = "|".join(PREFIX_TO_KIND.keys())
XREF_RE = re.compile(
    rf"\[(?P<prefix>{_PREFIX_ALT}):(?P<id>{ANCHOR_ID_PATTERN})\](?!\()",
    re.IGNORECASE,
)


def extract_anchor_id(text: str) -> tuple[str, str]:
    """Извлечь завершающую метку ``{#id}`` из строки.

    Возвращает ``(cleaned_text, anchor_id)``. Если метки нет, возвращает
    ``(text, "")``.
    """
    if not text or "{#" not in text:
        return text, ""
    m = TRAILING_ANCHOR_RE.search(text)
    if not m:
        return text, ""
    cleaned = text[: m.start()].rstrip()
    return cleaned, m.group("id")


def block_anchor_kind(block: DocBlock) -> str | None:
    """Вернуть канонический тип якоря для блока ``DocBlock`` или ``None``."""
    bt = block.block_type
    if bt in (BlockType.FIGURE, BlockType.FIGURE_GROUP, BlockType.DIAGRAM):
        return "figure"
    if bt in (BlockType.TABLE, BlockType.EXTERNAL_TABLE):
        return "table"
    if bt in (BlockType.LISTING, BlockType.EXTERNAL_LISTING):
        return "listing"
    if bt == BlockType.FORMULA_BLOCK:
        return "formula"
    if bt == BlockType.APPENDIX:
        return "appendix"
    if bt in (
        BlockType.SECTION,
        BlockType.SUBSECTION,
        BlockType.ITEM_HEADING,
        BlockType.PAGE_BREAK_SECTION,
    ):
        return "section"
    return None


def get_block_anchor_id(block: DocBlock) -> str:
    """Вернуть ``anchor_id`` блока (или пустую строку)."""
    raw = block.meta.get("anchor_id") if isinstance(block.meta, dict) else ""
    return raw.strip() if isinstance(raw, str) else ""


def iter_xrefs(text: str) -> Iterator[tuple[str, str, int, int]]:
    """Перебрать все кросс-ссылки в тексте: ``(prefix_lower, anchor_id, start, end)``."""
    if not text or ":" not in text or "[" not in text:
        return
    for m in XREF_RE.finditer(text):
        yield m.group("prefix").lower(), m.group("id"), m.start(), m.end()


def resolve_xrefs(
    text: str,
    anchor_targets: Mapping[str, tuple[str, str]],
) -> str:
    """Подставить финальные номера/буквы вместо кросс-ссылок ``[тип:id]``.

    ``anchor_targets`` отображает ``anchor_id -> (actual_kind, resolved_value)``.
    Если метка отсутствует, её тип не совпадает с префиксом или значение пусто,
    исходный текст ``[тип:id]`` оставляется без изменений.
    """
    if not text or not anchor_targets or ":" not in text or "[" not in text:
        return text

    def _repl(match: re.Match[str]) -> str:
        prefix = match.group("prefix").lower()
        anchor_id = match.group("id")
        expected_kind = PREFIX_TO_KIND.get(prefix)
        target = anchor_targets.get(anchor_id)
        if expected_kind is None or target is None:
            return match.group(0)
        actual_kind, value = target
        if actual_kind != expected_kind or not value:
            return match.group(0)
        return value

    return XREF_RE.sub(_repl, text)
