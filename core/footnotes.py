"""Утилиты для разбора и нумерации Markdown-сносок ГОСТ (``[^1]``, ``[^note_id]``).

Headless-модуль: строго без импортов PySide6.
Не конфликтует с библиографией ``[1]`` и кросс-ссылками ``[рис:id]``.
"""

from __future__ import annotations

import re
from typing import Iterator

from core.models import BlockType, DocBlock, FootnoteDef, ReportDocument

# Символы, допустимые в идентификаторе сноски: латиница, кириллица, цифры, _ и -.
FOOTNOTE_ID_PATTERN = r"[A-Za-zА-ЯЁа-яё0-9_-]+"

# Маркер ссылки в тексте: [^1] или [^note_id] (не совпадает с началом определения [^1]:).
FOOTNOTE_REF_RE = re.compile(rf"\[\^(?P<id>{FOOTNOTE_ID_PATTERN})\](?!:)")

# Начало определения сноски: [^1]: Текст сноски
FOOTNOTE_DEF_START_RE = re.compile(
    rf"^\[\^(?P<id>{FOOTNOTE_ID_PATTERN})\]:[ \t]*(?P<text>.*)$"
)

# Открытие/закрытие fence-блока кода
_FENCE_OPEN_RE = re.compile(r"^\s*(?P<fence>`{3,}|~{3,})")

# Защищённые инлайн-зоны (внутри них [^id] не является сноской).
_PROTECTED_INLINE_RE = re.compile(
    r"""
    (?P<block_math>\$\$[^$\n]*\$\$)
  | (?P<inline_math>(?<![\\$])\$(?!\$)[^$\n]+?(?<!\\)\$(?!\$))
  | (?P<code>`[^`\n]+`)
  | (?P<mdlink>\[[^\]\n]+\]\([^)\s]+\))
  | (?P<url>https?://[^\s<>\]]+)
  | (?P<marker>\[ВСТАВИТЬ\s+[^\]\n]+\])
    """,
    re.VERBOSE | re.IGNORECASE,
)

# Продолжение многострочного определения сноски (отступ минимум 2 пробела или таб).
_CONTINUATION_RE = re.compile(r"^(?:[ ]{2,}|\t)(?P<text>.*)$")


def extract_footnote_definitions(
    numbered_lines: list[tuple[int, str]],
) -> tuple[list[tuple[int, str]], list[FootnoteDef], list[tuple[str, int]]]:
    """Вырезать определения ``[^id]: ...`` из потока строк с сохранением ``source_line``.

    Возвращает кортеж:
    - ``remaining_lines``: строки без определений сносок (с исходными номерами строк);
    - ``footnotes``: список ``FootnoteDef``;
    - ``warnings``: список ``(сообщение, source_line)``.
    """
    remaining: list[tuple[int, str]] = []
    footnotes: list[FootnoteDef] = []
    seen_ids: dict[str, int] = {}
    warnings: list[tuple[str, int]] = []

    in_fence = False
    fence_char = ""
    fence_len = 0

    i = 0
    n = len(numbered_lines)
    while i < n:
        line_no, raw = numbered_lines[i]
        stripped = raw.strip()

        # Отслеживаем ограждённые блоки кода, чтобы не трогать примеры сносок в коде.
        if in_fence:
            remaining.append((line_no, raw))
            if (
                stripped
                and stripped[0] == fence_char
                and len(stripped) >= fence_len
                and set(stripped) == {fence_char}
            ):
                in_fence = False
            i += 1
            continue

        fm = _FENCE_OPEN_RE.match(raw)
        if fm:
            f = fm.group("fence")
            in_fence = True
            fence_char = f[0]
            fence_len = len(f)
            remaining.append((line_no, raw))
            i += 1
            continue

        dm = FOOTNOTE_DEF_START_RE.match(raw.rstrip())
        if not dm:
            remaining.append((line_no, raw))
            i += 1
            continue

        note_id = dm.group("id")
        first_text = dm.group("text").strip()
        parts: list[str] = [first_text] if first_text else []

        j = i + 1
        while j < n:
            _, next_raw = numbered_lines[j]
            cm = _CONTINUATION_RE.match(next_raw)
            if cm:
                cont_text = cm.group("text").strip()
                if cont_text:
                    parts.append(cont_text)
                j += 1
                continue
            # Допускаем одиночную пустую строку, если за ней снова идёт строка с отступом.
            if next_raw.strip() == "" and j + 1 < n and _CONTINUATION_RE.match(numbered_lines[j + 1][1]):
                j += 1
                continue
            break

        full_text = " ".join(parts).strip()
        if note_id in seen_ids:
            warnings.append(
                (
                    f"Повторное определение сноски [^{note_id}] (предыдущее на стр. {seen_ids[note_id]})",
                    line_no,
                )
            )
        else:
            seen_ids[note_id] = line_no
            footnotes.append(FootnoteDef(note_id=note_id, text=full_text, source_line=line_no))

        i = j

    return remaining, footnotes, warnings


def _protected_spans(text: str) -> list[tuple[int, int]]:
    return [(m.start(), m.end()) for m in _PROTECTED_INLINE_RE.finditer(text)]


def _overlaps(start: int, end: int, spans: list[tuple[int, int]]) -> bool:
    for s, e in spans:
        if start < e and end > s:
            return True
    return False


def iter_footnote_refs(text: str) -> Iterator[re.Match[str]]:
    """Найти все маркеры сносок ``[^id]`` вне кода, формул, URL и меток вставки."""
    if not text or "[^" not in text:
        return
    spans = _protected_spans(text)
    for m in FOOTNOTE_REF_RE.finditer(text):
        if not _overlaps(m.start(), m.end(), spans):
            yield m


def extract_footnote_ref_ids(text: str) -> list[str]:
    """Вернуть упорядоченный список идентификаторов сносок в тексте (с возможными повторами)."""
    return [m.group("id") for m in iter_footnote_refs(text)]


def split_text_and_footnotes(text: str) -> list[tuple[str, str]]:
    """Разбить текст на сегменты ``("text", s)`` и ``("footnote", note_id)``.

    Соблюдает защищённые зоны (инлайн-код, LaTeX, URL, маркеры вставки).
    """
    if not text or "[^" not in text:
        return [("text", text)] if text else []
    matches = list(iter_footnote_refs(text))
    if not matches:
        return [("text", text)]
    out: list[tuple[str, str]] = []
    pos = 0
    for m in matches:
        if m.start() > pos:
            out.append(("text", text[pos : m.start()]))
        out.append(("footnote", m.group("id")))
        pos = m.end()
    if pos < len(text):
        out.append(("text", text[pos:]))
    return out


def _iter_block_inline_texts(block: DocBlock) -> Iterator[str]:
    """Выдать все текстовые поля блока, в которых могут встречаться сноски."""
    bt = block.block_type
    if bt in (BlockType.LISTING, BlockType.EXTERNAL_LISTING, BlockType.DIAGRAM, BlockType.FORMULA_BLOCK):
        return
    if bt in (BlockType.TABLE, BlockType.TERM_TABLE):
        if block.caption:
            yield block.caption
        for row in block.rows:
            for cell in row:
                if cell:
                    yield cell
        return
    if bt in (BlockType.FIGURE, BlockType.FIGURE_GROUP, BlockType.EXTERNAL_TABLE):
        if block.caption:
            yield block.caption
        note = block.meta.get("figure_note") if isinstance(block.meta, dict) else ""
        if note:
            yield str(note)
        return
    tokens = block.meta.get("inlines") if isinstance(block.meta, dict) else None
    if tokens:
        for tok in tokens:
            if tok.get("type") == "text" and not tok.get("code"):
                t = tok.get("text", "")
                if t:
                    yield t
    elif block.text:
        yield block.text


def collect_document_footnote_refs(doc: ReportDocument) -> list[tuple[str, int | None]]:
    """Собрать все упоминания ``[^id]`` в блоках документа в порядке появления."""
    found: list[tuple[str, int | None]] = []
    for block in doc.blocks:
        for txt in _iter_block_inline_texts(block):
            for note_id in extract_footnote_ref_ids(txt):
                found.append((note_id, block.source_line))
    return found


def assign_footnote_numbers(doc: ReportDocument) -> tuple[dict[str, int], list[FootnoteDef]]:
    """Присвоить сквозную нумерацию ``1, 2, 3...`` сноскам по порядку появления в тексте.

    Включает только сноски, имеющие определение в ``doc.footnotes``.
    """
    defs_by_id: dict[str, FootnoteDef] = {
        fn.note_id: fn for fn in (getattr(doc, "footnotes", None) or [])
    }
    id_to_num: dict[str, int] = {}
    ordered_defs: list[FootnoteDef] = []
    if not defs_by_id:
        return id_to_num, ordered_defs

    for note_id, _line in collect_document_footnote_refs(doc):
        if note_id in defs_by_id and note_id not in id_to_num:
            num = len(ordered_defs) + 1
            id_to_num[note_id] = num
            ordered_defs.append(defs_by_id[note_id])
    return id_to_num, ordered_defs
