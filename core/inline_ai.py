"""Headless-движок точечных правок текста через ИИ (без PySide6).

Поддерживает 4 быстрых действия на вкладке 2:
1. ``remove_first_person`` — перевод из 1-го лица в безличный академический стиль;
2. ``fix_tautology`` — устранение повторов и тавтологии;
3. ``table_conclusion`` — формулировка вывода по ближайшей таблице выше курсора;
4. ``expand_academic`` — аккуратное расширение фрагмента в научном стиле.

Дополнительно поддерживает запуск по конкретному замечанию линтера (``lint_fix``).
"""

from __future__ import annotations

from dataclasses import dataclass
import re
import threading

from core.ai_client import (
    AIConfig,
    generate_report_markdown,
    strip_outer_markdown_fence,
)


@dataclass(frozen=True)
class InlineAIAction:
    """Описание одного точечного действия ИИ-помощника."""

    key: str
    label: str
    description: str
    inserts_after_table: bool = False


INLINE_AI_ACTIONS: tuple[InlineAIAction, ...] = (
    InlineAIAction(
        key="remove_first_person",
        label="Убрать 1-е лицо",
        description="Перевести «я/мы сделали» в безличный академический стиль ГОСТ",
    ),
    InlineAIAction(
        key="fix_tautology",
        label="Исправить тавтологию",
        description="Убрать смысловые и лексические повторы, сохранив смысл и термины",
    ),
    InlineAIAction(
        key="table_conclusion",
        label="Сформулировать вывод по таблице выше",
        description="Проанализировать ближайшую Markdown-таблицу выше курсора и написать вывод",
        inserts_after_table=True,
    ),
    InlineAIAction(
        key="expand_academic",
        label="Расширить в научном стиле",
        description="Аккуратно раскрыть тезис в строгом академическом стиле без воды",
    ),
)

INLINE_AI_ACTIONS_BY_KEY: dict[str, InlineAIAction] = {
    a.key: a for a in INLINE_AI_ACTIONS
}

_COMMON_SYSTEM_RULES = (
    "Ты редактор академических отчётов ГУАП по ГОСТ 7.32-2017. "
    "Строго соблюдай правила:\n"
    "1. Отвечай ТОЛЬКО готовым исправленным текстом (или абзацем вывода) — "
    "без приветствий, пояснений, кавычек вокруг ответа и без блоков ```markdown.\n"
    "2. Обязательно сохраняй все технические термины, числа, единицы измерения, "
    "ссылки на источники [1], кросс-ссылки [рис:id]/[табл:id]/[лист:id]/[форм:id]/[прил:id]/[разд:id], "
    "метки {#id}, сноски [^1] и формулы LaTeX ($...$, $$...$$).\n"
    "3. Используй безличный научный стиль (без «я», «мы», «наш»).\n"
    "4. Не добавляй жирный шрифт **...** и обратные кавычки внутри обычной прозы."
)

_TABLE_ROW_RE = re.compile(r"^\s*\|.*\|\s*$")
_TABLE_SEP_RE = re.compile(r"^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)+\|?\s*$")
_TABLE_CAPTION_RE = re.compile(r"^\s*(?:Таблица|Табл\.)\b", re.IGNORECASE)
_HEADING_RE = re.compile(r"^\s{0,3}#{1,6}\s+")


@dataclass(frozen=True)
class InlinePromptSpec:
    """Подготовленный запрос для онлайн-вызова или копирования в офлайн-режиме."""

    action_key: str
    action_label: str
    system_prompt: str
    user_message: str
    original_text: str
    replace_start: int
    replace_end: int
    insert_mode: str = "replace"  # "replace" | "insert_after"
    context_table: str = ""


def _clamp_cursor(text: str, cursor_pos: int) -> int:
    return max(0, min(len(text), int(cursor_pos)))


def extract_target_paragraph(markdown_text: str, cursor_pos: int) -> tuple[int, int, str]:
    """Вернуть ``(start_offset, end_offset, text)`` текущего абзаца под курсором.

    Абзац ограничен пустыми строками или строками заголовков.
    """
    if not markdown_text:
        return 0, 0, ""
    pos = _clamp_cursor(markdown_text, cursor_pos)
    lines = markdown_text.splitlines(keepends=True)
    if not lines:
        return 0, 0, ""

    # Определить индекс строки с курсором.
    offsets: list[int] = []
    acc = 0
    for ln in lines:
        offsets.append(acc)
        acc += len(ln)

    line_idx = 0
    for idx, start in enumerate(offsets):
        end = start + len(lines[idx])
        if start <= pos <= end:
            line_idx = idx
            break
    else:
        line_idx = len(lines) - 1

    def _is_boundary(idx: int) -> bool:
        s = lines[idx].strip()
        return not s or bool(_HEADING_RE.match(s))

    if _is_boundary(line_idx):
        # Если курсор стоит на пустой строке, пробуем зацепить ближайшую непустую строку выше.
        if line_idx > 0 and not _is_boundary(line_idx - 1):
            line_idx -= 1
        elif line_idx + 1 < len(lines) and not _is_boundary(line_idx + 1):
            line_idx += 1
        else:
            start = offsets[line_idx]
            raw = lines[line_idx].rstrip("\r\n")
            return start, start + len(raw), raw

    start_idx = line_idx
    while start_idx > 0 and not _is_boundary(start_idx - 1):
        start_idx -= 1

    end_idx = line_idx
    while end_idx + 1 < len(lines) and not _is_boundary(end_idx + 1):
        end_idx += 1

    start_offset = offsets[start_idx]
    end_raw = offsets[end_idx] + len(lines[end_idx].rstrip("\r\n"))
    return start_offset, end_raw, markdown_text[start_offset:end_raw]


def extract_preceding_table(markdown_text: str, cursor_pos: int) -> str:
    """Найти ближайшую Markdown-таблицу выше позиции курсора (вместе с подписью)."""
    if not markdown_text:
        return ""
    pos = _clamp_cursor(markdown_text, cursor_pos)
    prefix = markdown_text[:pos]
    lines = prefix.splitlines()
    if not lines:
        return ""

    # Идём снизу вверх, пропуская fence-блоки кода.
    in_fence = False
    table_end = -1
    for idx in range(len(lines) - 1, -1, -1):
        s = lines[idx].strip()
        if s.startswith("```") or s.startswith("~~~"):
            in_fence = not in_fence
            continue
        if in_fence:
            continue
        if _TABLE_ROW_RE.match(lines[idx]):
            table_end = idx
            break

    if table_end < 0:
        return ""

    table_start = table_end
    while table_start > 0 and _TABLE_ROW_RE.match(lines[table_start - 1]):
        table_start -= 1

    table_lines = lines[table_start : table_end + 1]
    # Должно быть минимум 2 строки, включая разделитель шапки `| --- |`.
    has_sep = any(_TABLE_SEP_RE.match(ln) for ln in table_lines)
    if len(table_lines) < 2 or not has_sep:
        return ""

    # Попробуем захватить подпись «Таблица ...» сразу перед таблицей (через 0–1 пустую строку).
    cap_idx = table_start - 1
    if cap_idx >= 0 and not lines[cap_idx].strip():
        cap_idx -= 1
    if cap_idx >= 0 and _TABLE_CAPTION_RE.match(lines[cap_idx]):
        table_lines = [lines[cap_idx], ""] + table_lines

    return "\n".join(table_lines).strip()


def _find_table_insert_offset(markdown_text: str, cursor_pos: int) -> int:
    """Вернуть позицию вставки сразу после ближайшей таблицы выше курсора."""
    pos = _clamp_cursor(markdown_text, cursor_pos)
    # Если курсор уже находится после таблицы (на пустой строке или следующем абзаце) —
    # вставляем в конец текущей строки / в позицию курсора.
    line_end = markdown_text.find("\n", pos)
    return len(markdown_text) if line_end < 0 else line_end


def build_inline_prompt(
    action_key: str,
    *,
    markdown_text: str,
    cursor_pos: int,
    selected_text: str = "",
    selection_start: int | None = None,
    selection_end: int | None = None,
    lint_message: str = "",
) -> InlinePromptSpec:
    """Собрать короткий специализированный промт для точечной правки или офлайн-буфера."""
    has_selection = bool(selected_text and selected_text.strip())

    if action_key == "table_conclusion":
        table_md = extract_preceding_table(markdown_text, selection_end if selection_end is not None else cursor_pos)
        if not table_md:
            # Fallback: если курсор внутри самой таблицы, расширим поиск до конца абзаца.
            _, p_end, _ = extract_target_paragraph(markdown_text, cursor_pos)
            table_md = extract_preceding_table(markdown_text, p_end)
        if not table_md:
            raise ValueError("Выше курсора не найдена Markdown-таблица для формулировки вывода.")

        if has_selection and selection_start is not None and selection_end is not None:
            orig = selected_text
            r_start, r_end = selection_start, selection_end
            mode = "replace"
            extra_note = f"\n\nТекущий черновик вывода (улучши его):\n{selected_text.strip()}"
        else:
            ins_pos = _find_table_insert_offset(markdown_text, cursor_pos)
            orig = ""
            r_start = r_end = ins_pos
            mode = "insert_after"
            extra_note = ""

        user_msg = (
            "Проанализируй приведённую таблицу с данными и сформулируй лаконичный, "
            "содержательный академический вывод (2–4 предложения, с конкретными числами и сравнениями, "
            "в безличном стиле).\n\n"
            f"Таблица:\n{table_md}{extra_note}"
        )
        return InlinePromptSpec(
            action_key="table_conclusion",
            action_label=INLINE_AI_ACTIONS_BY_KEY["table_conclusion"].label,
            system_prompt=_COMMON_SYSTEM_RULES,
            user_message=user_msg,
            original_text=orig,
            replace_start=r_start,
            replace_end=r_end,
            insert_mode=mode,
            context_table=table_md,
        )

    if has_selection and selection_start is not None and selection_end is not None:
        target_text = selected_text
        r_start, r_end = selection_start, selection_end
    else:
        r_start, r_end, target_text = extract_target_paragraph(markdown_text, cursor_pos)

    if not target_text.strip():
        raise ValueError("Выделите фрагмент текста или поставьте курсор внутри непустого абзаца.")

    if action_key == "remove_first_person":
        label = INLINE_AI_ACTIONS_BY_KEY["remove_first_person"].label
        task = (
            "Перепиши фрагмент в безличном академическом стиле (убери формы 1-го лица: "
            "«я», «мы», «наш», «мною», «сделали», «провели», заменив их на «было выполнено», "
            "«проанализировано», «разработано», «получено» и т. п.). Не меняй факты и смысл."
        )
    elif action_key == "fix_tautology":
        label = INLINE_AI_ACTIONS_BY_KEY["fix_tautology"].label
        task = (
            "Устрани тавтологию, однокоренные повторы и неуклюжие повторения слов в соседних "
            "предложениях. Сохрани точный смысл, структуру и технические термины."
        )
    elif action_key == "expand_academic":
        label = INLINE_AI_ACTIONS_BY_KEY["expand_academic"].label
        task = (
            "Расширь фрагмент в строгом научном стиле (примерно на 40–80 %): добавь логические "
            "связки, уточнения причинно-следственных связей и аккуратную аргументацию без воды "
            "и выдуманных числовых фактов."
        )
    elif action_key == "lint_fix":
        label = "Исправить замечание линтера"
        lint_hint = lint_message.strip() or "Улучши академический стиль и грамотность фрагмента."
        task = f"Исправь указанное замечание линтера, сохранив смысл и разметку:\nЗамечание: {lint_hint}"
    else:
        raise ValueError(f"Неизвестное действие ИИ-помощника: {action_key}")

    user_msg = f"{task}\n\nИсходный фрагмент:\n{target_text}"
    return InlinePromptSpec(
        action_key=action_key,
        action_label=label,
        system_prompt=_COMMON_SYSTEM_RULES,
        user_message=user_msg,
        original_text=target_text,
        replace_start=r_start,
        replace_end=r_end,
        insert_mode="replace",
    )


def format_prompt_for_clipboard(spec: InlinePromptSpec) -> str:
    """Сформировать самодостаточный промт для офлайн-вставки в любой веб-чат ИИ."""
    return f"{spec.system_prompt}\n\n---\n\n{spec.user_message}"


def run_inline_ai_action(
    config: AIConfig,
    spec: InlinePromptSpec,
    cancel_event: threading.Event | None = None,
) -> str:
    """Выполнить точечный запрос к ИИ и вернуть очищенный итоговый фрагмент."""
    res = generate_report_markdown(
        config,
        system_prompt=spec.system_prompt,
        user_message=spec.user_message,
        cancel_event=cancel_event,
        max_tokens=1536,
    )
    cleaned, _stripped = strip_outer_markdown_fence(res.markdown)
    cleaned = cleaned.strip()
    if not cleaned:
        raise RuntimeError("Нейросеть вернула пустой ответ.")
    return cleaned
