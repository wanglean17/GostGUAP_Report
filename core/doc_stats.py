"""Офлайн-оценка объёма отчёта в страницах А4 и доли текста/кода (без PySide6)."""

from __future__ import annotations

import math
import re
from dataclasses import dataclass

_FENCE_RE = re.compile(r"^\s*(?P<fence>`{3,}|~{3,})")
_WORD_RE = re.compile(r"[A-Za-zА-ЯЁа-яё0-9]+(?:[-'][A-Za-zА-ЯЁа-яё0-9]+)?")
_TABLE_ROW_RE = re.compile(r"^\s*\|.+\|\s*$")
_TABLE_SEP_RE = re.compile(r"^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)+\|?\s*$")
_FIG_SLOT_RE = re.compile(r"\[ВСТАВИТЬ\s+(?:СКРИНШОТ|РИСУНОК|ГРАФИК|СХЕМУ|ДИАГРАММУ)", re.IGNORECASE)
_FORMULA_BLOCK_RE = re.compile(r"^\s*\$\$.*\$\$\s*$")
_HEADING_RE = re.compile(r"^\s*#{1,4}\s+")


@dataclass(frozen=True)
class DocVolumeStats:
    estimated_pages: int
    text_pct: int
    code_pct: int
    word_count: int
    char_count_no_spaces: int
    code_lines: int
    table_rows: int
    figure_slots: int
    formula_blocks: int

    def format_summary(self) -> str:
        return f"≈ {self.estimated_pages} стр. А4 | {self.text_pct}% текст / {self.code_pct}% код"


def compute_doc_stats(
    markdown_text: str,
    *,
    body_font_size: int = 12,
    include_title_page: bool = True,
) -> DocVolumeStats:
    """Рассчитать приблизительный объём отчёта по ГОСТ 7.32 / ГУАП.

    Учитывает кегль основного текста (12 пт ≈ 2150 зн./стр., 14 пт ≈ 1650 зн./стр.),
    блоки кода (≈ 46 строк/стр.), строки таблиц, формулы и слоты рисунков (≈ 0.45 стр.).
    """
    text = markdown_text or ""
    if not text.strip():
        return DocVolumeStats(
            estimated_pages=1 if include_title_page else 0,
            text_pct=100,
            code_pct=0,
            word_count=0,
            char_count_no_spaces=0,
            code_lines=0,
            table_rows=0,
            figure_slots=0,
            formula_blocks=0,
        )

    in_fence = False
    fence_char = ""
    fence_len = 0
    in_display_math = False

    prose_chars = 0
    code_chars = 0
    code_lines = 0
    table_rows = 0
    figure_slots = 0
    formula_blocks = 0
    heading_count = 0
    word_count = 0

    for raw_line in text.splitlines():
        stripped = raw_line.strip()

        if in_fence:
            if stripped.startswith(fence_char * fence_len) and stripped.strip(fence_char) == "":
                in_fence = False
            else:
                code_lines += 1
                code_chars += len(re.sub(r"\s+", "", raw_line))
            continue

        fm = _FENCE_RE.match(raw_line)
        if fm:
            marker = fm.group("fence")
            fence_char = marker[0]
            fence_len = len(marker)
            in_fence = True
            continue

        if stripped == "$$":
            if in_display_math:
                in_display_math = False
            else:
                in_display_math = True
                formula_blocks += 1
            continue
        if in_display_math:
            prose_chars += len(re.sub(r"\s+", "", stripped))
            continue
        if _FORMULA_BLOCK_RE.match(raw_line):
            formula_blocks += 1
            prose_chars += len(re.sub(r"\s+", "", stripped))
            continue

        if _FIG_SLOT_RE.search(raw_line):
            figure_slots += 1
            continue

        if _TABLE_ROW_RE.match(raw_line):
            if not _TABLE_SEP_RE.match(raw_line):
                table_rows += 1
                prose_chars += len(re.sub(r"[\s|]+", "", raw_line))
                word_count += len(_WORD_RE.findall(raw_line))
            continue

        if _HEADING_RE.match(raw_line):
            heading_count += 1

        no_ws = re.sub(r"\s+", "", raw_line)
        prose_chars += len(no_ws)
        word_count += len(_WORD_RE.findall(raw_line))

    total_chars = prose_chars + code_chars
    if total_chars > 0:
        code_pct = round(code_chars * 100 / total_chars)
        text_pct = max(0, 100 - code_pct)
    else:
        text_pct, code_pct = 100, 0

    chars_per_page = 1650.0 if int(body_font_size) >= 14 else 2150.0
    pages_float = (
        (prose_chars / chars_per_page)
        + (code_lines / 46.0)
        + (table_rows / 22.0)
        + (figure_slots * 0.45)
        + (formula_blocks * 0.08)
        + (heading_count * 0.05)
    )
    body_pages = max(1, math.ceil(pages_float)) if total_chars or figure_slots else 0
    total_pages = body_pages + (1 if include_title_page else 0)

    return DocVolumeStats(
        estimated_pages=total_pages,
        text_pct=text_pct,
        code_pct=code_pct,
        word_count=word_count,
        char_count_no_spaces=total_chars,
        code_lines=code_lines,
        table_rows=table_rows,
        figure_slots=figure_slots,
        formula_blocks=formula_blocks,
    )
