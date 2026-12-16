"""Pre-flight проверка отчёта перед сборкой DOCX."""

from __future__ import annotations

import re
from dataclasses import dataclass
from enum import Enum
from pathlib import Path
from typing import Mapping, Sequence

from core.models import BlockType, DocBlock, ReportDocument, ReportOptions


class IssueLevel(str, Enum):
    ERROR = "ERROR"
    WARNING = "WARNING"


@dataclass
class ValidationIssue:
    level: IssueLevel
    message: str
    block_index: int = -1
    slot_id: str | None = None
    target_tab: str | None = None
    source_line: int | None = None

    def __str__(self) -> str:
        return f"[{self.level.value}] {self.message}"


_SLOT_TYPES = {
    BlockType.FIGURE: "рисунка",
    BlockType.EXTERNAL_LISTING: "листинга",
    BlockType.EXTERNAL_TABLE: "таблицы",
}
_STEMS = {
    BlockType.FIGURE: r"(?:рисунк\w*|рис\.)",
    BlockType.TABLE: r"таблиц\w*",
    BlockType.EXTERNAL_TABLE: r"таблиц\w*",
    BlockType.LISTING: r"листинг\w*",
    BlockType.EXTERNAL_LISTING: r"листинг\w*",
}
_NAMES = {
    BlockType.FIGURE: "Рисунок",
    BlockType.TABLE: "Таблица",
    BlockType.EXTERNAL_TABLE: "Таблица",
    BlockType.LISTING: "Листинг",
    BlockType.EXTERNAL_LISTING: "Листинг",
}
_TEXT_TYPES = (BlockType.PARAGRAPH, BlockType.LIST_ITEM)
_HEADINGS = (BlockType.SECTION, BlockType.SUBSECTION, BlockType.PAGE_BREAK_SECTION)


def _block_texts(b: DocBlock) -> list[str]:
    texts = [b.text, b.caption]
    texts.extend(cell for row in b.rows for cell in row)
    return texts


def _has_mention(blocks: Sequence[DocBlock], idx: int) -> bool:
    block = blocks[idx]
    stem = _STEMS[block.block_type]
    num = re.escape(block.number) if block.number else ""
    pattern = re.compile(
        rf"{stem}\s*{num}(?![\d])" if num else stem, re.IGNORECASE
    )
    for k in range(idx - 1, -1, -1):
        prev = blocks[k]
        if prev.block_type in _HEADINGS:
            break
        if prev.block_type in _TEXT_TYPES and pattern.search(prev.text):
            return True
    return False


def validate_report(
    doc: ReportDocument,
    assets: Mapping[str, Sequence[str]] | None = None,
    options: ReportOptions | None = None,
) -> list[ValidationIssue]:
    """Проверить документ. ``assets``: ``slot_id -> [пути файлов]``."""
    assets = assets or {}
    options = options or doc.options
    issues: list[ValidationIssue] = []

    for idx, b in enumerate(doc.blocks):
        # 1. незаполненные слоты
        if b.block_type in _SLOT_TYPES:
            what = _SLOT_TYPES[b.block_type]
            files = list(assets.get(b.slot_id, []))
            label = f"{_NAMES[b.block_type]} {b.number}".strip()
            if not files:
                issues.append(
                    ValidationIssue(
                        IssueLevel.ERROR,
                        f"Не заполнен слот {what}: {label}",
                        idx,
                        b.slot_id,
                        target_tab="assets",
                        source_line=b.source_line,
                    )
                )
            else:
                for f in files:
                    if not Path(f).is_file():
                        issues.append(
                            ValidationIssue(
                                IssueLevel.ERROR,
                                f"Файл слота {what} {label} не найден: {f}",
                                idx,
                                b.slot_id,
                                target_tab="assets",
                                source_line=b.source_line,
                            )
                        )
        # 2. остатки меток
        for t in _block_texts(b):
            if "[ВСТАВИТЬ" in t.upper():
                issues.append(
                    ValidationIssue(
                        IssueLevel.ERROR,
                        f"Нераспознанная метка вставки в тексте: «{t.strip()[:80]}»",
                        idx,
                        target_tab="text",
                        source_line=b.source_line,
                    )
                )
                break
        # 3. упоминание в тексте
        if b.block_type in _STEMS and not _has_mention(doc.blocks, idx):
            label = f"{_NAMES[b.block_type]} {b.number}".strip()
            issues.append(
                ValidationIssue(
                    IssueLevel.WARNING,
                    f"Перед «{label}» нет упоминания в тексте ({_NAMES[b.block_type].lower()[:5]}...)",
                    idx,
                    b.slot_id or None,
                    target_tab="text",
                    source_line=b.source_line,
                )
            )

    if options.include_references and not doc.references:
        issues.append(
            ValidationIssue(
                IssueLevel.WARNING,
                "Включён список использованных источников, но источники не найдены в тексте",
                target_tab="title",
            )
        )
    return issues


def has_errors(issues: Sequence[ValidationIssue]) -> bool:
    return any(i.level == IssueLevel.ERROR for i in issues)
