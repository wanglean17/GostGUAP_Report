"""Headless парсинг и сериализация Markdown-таблиц для визуального редактора (без PySide6)."""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from core.cross_refs import extract_anchor_id

_TABLE_LINE_RE = re.compile(r"^\s*\|.+\|\s*$")
_TABLE_SEP_RE = re.compile(r"^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)+\|?\s*$")
_CAPTION_RE = re.compile(
    r"^\s*Таблица(?:\s+[\dА-ЯЁA-Z.]+)?\s*[–—-]\s*(.+?)\s*$",
    re.IGNORECASE,
)
_SOURCE_RE = re.compile(r"^\s*Источник\s*[:：]\s*(.+?)\s*$", re.IGNORECASE)


@dataclass
class MarkdownTableModel:
    headers: list[str]
    rows: list[list[str]] = field(default_factory=list)
    caption: str = ""
    anchor_id: str = ""
    source: str = ""
    start_line: int | None = None  # 0-based включительно
    end_line: int | None = None  # 0-based включительно


def _split_row(line: str) -> list[str]:
    stripped = line.strip()
    if stripped.startswith("|"):
        stripped = stripped[1:]
    if stripped.endswith("|"):
        stripped = stripped[:-1]
    cells: list[str] = []
    cur: list[str] = []
    escaped = False
    for ch in stripped:
        if escaped:
            cur.append(ch)
            escaped = False
        elif ch == "\\":
            escaped = True
        elif ch == "|":
            cells.append("".join(cur).strip())
            cur = []
        else:
            cur.append(ch)
    cells.append("".join(cur).strip())
    return cells


def _escape_cell(value: str) -> str:
    return (value or "").replace("\r", " ").replace("\n", " ").replace("|", "\\|").strip()


def find_table_at_line(markdown_text: str, cursor_line_0: int) -> MarkdownTableModel | None:
    """Найти и распарсить Markdown-таблицу, содержащую строку ``cursor_line_0`` (0-based)."""
    lines = (markdown_text or "").splitlines()
    if not lines or cursor_line_0 < 0 or cursor_line_0 >= len(lines):
        return None
    if not _TABLE_LINE_RE.match(lines[cursor_line_0]):
        return None

    start = cursor_line_0
    while start > 0 and _TABLE_LINE_RE.match(lines[start - 1]):
        start -= 1
    end = cursor_line_0
    while end + 1 < len(lines) and _TABLE_LINE_RE.match(lines[end + 1]):
        end += 1

    table_lines = lines[start : end + 1]
    if len(table_lines) < 2 or not _TABLE_SEP_RE.match(table_lines[1]):
        return None

    headers = _split_row(table_lines[0])
    col_count = len(headers)
    if col_count == 0:
        return None

    rows: list[list[str]] = []
    for raw in table_lines[2:]:
        cells = _split_row(raw)
        if len(cells) < col_count:
            cells.extend([""] * (col_count - len(cells)))
        elif len(cells) > col_count:
            cells = cells[:col_count]
        rows.append(cells)

    caption = ""
    anchor_id = ""
    cap_start = start
    if start > 0:
        probe = start - 1
        if probe >= 0 and not lines[probe].strip():
            probe -= 1
        if probe >= 0:
            m_cap = _CAPTION_RE.match(lines[probe])
            if m_cap:
                raw_cap = m_cap.group(1).strip()
                caption, anchor_id = extract_anchor_id(raw_cap)
                cap_start = probe

    source = ""
    src_end = end
    probe_after = end + 1
    if probe_after < len(lines) and not lines[probe_after].strip():
        probe_after += 1
    if probe_after < len(lines):
        m_src = _SOURCE_RE.match(lines[probe_after])
        if m_src:
            source = m_src.group(1).strip()
            src_end = probe_after

    return MarkdownTableModel(
        headers=headers,
        rows=rows,
        caption=caption,
        anchor_id=anchor_id,
        source=source,
        start_line=cap_start,
        end_line=src_end,
    )


def serialize_markdown_table(model: MarkdownTableModel) -> str:
    """Собрать Markdown-таблицу с опциональной подписью, меткой ``{#id}`` и ``Источник:``."""
    headers = [_escape_cell(h) or f"Столбец {i + 1}" for i, h in enumerate(model.headers)]
    if not headers:
        headers = ["Параметр", "Значение"]
    col_count = len(headers)

    lines: list[str] = []
    caption = (model.caption or "").strip()
    anchor = re.sub(r"[^A-Za-z0-9_-]+", "_", (model.anchor_id or "").strip()).strip("_")
    if caption or anchor:
        cap_line = f"Таблица – {caption}" if caption else "Таблица – Название таблицы"
        if anchor:
            cap_line += f" {{#{anchor}}}"
        lines.append(cap_line)
        lines.append("")

    lines.append("| " + " | ".join(headers) + " |")
    lines.append("| " + " | ".join(["---"] * col_count) + " |")
    for row in model.rows:
        padded = list(row) + [""] * max(0, col_count - len(row))
        lines.append("| " + " | ".join(_escape_cell(c) for c in padded[:col_count]) + " |")

    source = (model.source or "").strip()
    if source:
        lines.append("")
        lines.append(f"Источник: {source}")

    return "\n".join(lines)
