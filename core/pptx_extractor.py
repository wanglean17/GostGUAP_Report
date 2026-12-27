"""Автосборка редактируемой спецификации презентации ГУАП из отчёта (без PySide6).

Преобразует ``ProjectDraft`` или Markdown + метаданные в компактный
``PresentationSpec`` (обычно 8–14 слайдов), пригодный как для прямой сборки
через ``core.pptx_builder.build_presentation()``, так и для редактирования в
UI-мастере презентаций.
"""

from __future__ import annotations

from pathlib import Path
import re
from typing import Any, Iterable, Mapping

from core.doc_types import DocExtraMeta, get_doc_type_spec, parse_extra_meta
from core.models import BlockType, DocBlock, ProjectDraft, ReportDocument, TitleData
from core.parser import parse_markdown, strip_inline_markup
from core.pptx_builder import (
    GUAP_INSTITUTES,
    PresentationConfig,
    PresentationSpec,
    SlideSpec,
    _clean_slide_text,
    resolve_institute_code,
)

MIN_TARGET_SLIDES = 8
MAX_TARGET_SLIDES = 14
DEFAULT_TARGET_SLIDES = 12
DEFAULT_MAX_TABLE_ROWS = 6
DEFAULT_MAX_TABLE_COLS = 5
MAX_BULLETS_PER_SLIDE = 6
MAX_BULLET_CHARS = 165

_IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}

_DIAGRAM_KEYWORDS = (
    "блок-схем",
    "алгоритм",
    "flowchart",
    "gost-flow",
    "mermaid",
    "uml",
    "диаграмм",
    "er-",
    "er ",
    "сущност",
    "класс",
    "архитектур",
    "структурн",
    "последовательност",
    "sequence",
    "state",
    "активност",
    "component",
    "компонент",
    "dataflow",
    "dfd",
)

_SKIP_SECTION_KEYWORDS = (
    "содержание",
    "оглавление",
    "список использованных источников",
    "список литературы",
    "библиографи",
    "термины и определения",
    "перечень сокращений",
    "обозначения и сокращения",
    "реферат",
    "приложение",
)

_INTRO_KEYWORDS = ("введение",)
_CONCLUSION_KEYWORDS = ("заключение", "выводы", "вывод", "итоги")
_GOAL_SECTION_KEYWORDS = ("цель работы", "цель и задачи")
_TASK_SECTION_KEYWORDS = ("постановка задачи", "задачи работы", "задания")

_DEPT_DIGIT_TO_INSTITUTE = {
    "1": "i01",
    "2": "i02",
    "3": "i03",
    "4": "i04",
    "8": "i08",
}

_SENTENCE_SPLIT_RE = re.compile(r"(?<=[.!?])\s+(?=[А-ЯЁA-Z0-9«\"(])")
_WHITESPACE_RE = re.compile(r"\s+")
_GOAL_PREFIX_RE = re.compile(
    r"^(?:целью\s+(?:данной\s+)?(?:работы|исследования|проекта|вкр|курсовой\s+работы)\s+(?:является|служит)\s*[:–—-]?\s*"
    r"|цель\s+(?:работы|исследования|проекта)\s*[:–—-]\s*)",
    re.IGNORECASE,
)
_TASKS_INTRO_RE = re.compile(
    r"(?:для\s+достижения\s+(?:поставленной\s+)?цели|задачи\s+(?:работы|исследования|проекта)|"
    r"поставлен[ыа]\s+(?:следующие\s+)?задачи|необходимо\s+решить\s+(?:следующие\s+)?задачи|"
    r"основные\s+задачи)",
    re.IGNORECASE,
)
_LEADING_NUM_RE = re.compile(r"^(?:\d+[.)]\s*|[-–—•*]\s+)")
_REPORT_CONNECTOR_RE = re.compile(
    r"^(?:на\s+рисунк[еа]\s+\d+|рис\.\s*\d+|в\s+таблиц[еы]\s+\d+|табл\.\s*\d+|"
    r"в\s+листинг[еа]\s+\d+|на\s+схем[еа]\s+\d+|ниже\s+приведен[оаы]?|выше\s+приведен[оаы]?|"
    r"далее\s+рассмотр|в\s+данном\s+разделе\s+(?:приведен|рассмотрен|представлен))"
    r"|(?:привед[её]н[аоы]?|представлен[аоы]?|расположен[аоы]?|вынесен[аоы]?)\s+в\s+(?:листинг[еа]|приложени[ия])",
    re.IGNORECASE,
)
_TASK_VERB_RE = re.compile(
    r"\b(?:разработ(?:ать|ка)|реализова(?:ть|ция)|провести|исследова(?:ть|ние)|"
    r"спроектирова(?:ть|ние)|проанализирова(?:ть|ние)|выполнить|оценить|сравнить|"
    r"построить|изучить|внедрить|протестирова(?:ть|ние)|настроить|оформить|определить)\b",
    re.IGNORECASE,
)


def _clean_text(text: str) -> str:
    if not text:
        return ""
    plain = strip_inline_markup(str(text))
    plain = plain.replace("\u00a0", " ").replace("\r", " ").replace("\n", " ")
    plain = re.sub(r"\[(?:рис|табл|лист|форм|прил|разд):[^\]]+\]", "", plain, flags=re.IGNORECASE)
    plain = re.sub(r"\[\^[^\]]+\]", "", plain)
    plain = re.sub(r"\{#[^}]+\}", "", plain)
    plain = _clean_slide_text(plain)
    return _WHITESPACE_RE.sub(" ", plain).strip()


def _is_report_connector(text: str) -> bool:
    t = _clean_text(text)
    if not t:
        return True
    return bool(_REPORT_CONNECTOR_RE.search(t))


def _norm_overlap_key(text: str) -> str:
    return re.sub(r"[^a-zа-яё0-9]+", " ", _clean_text(text).lower().replace("ё", "е")).strip()


def _is_similar_to_goal(candidate: str, goal: str) -> bool:
    if not candidate or not goal:
        return False
    nc = _norm_overlap_key(candidate)
    ng = _norm_overlap_key(goal)
    if not nc or not ng:
        return False
    if nc == ng or nc in ng or ng in nc:
        return True
    c_words = {w for w in nc.split() if len(w) > 3}
    g_words = {w for w in ng.split() if len(w) > 3}
    if not c_words or not g_words:
        return False
    overlap = len(c_words & g_words) / min(len(c_words), len(g_words))
    return overlap >= 0.72


def _trim_unclosed_parens(fragment: str) -> str:
    """Если после обрезки осталась незакрытая '(', обрезать до неё."""
    depth = 0
    unclosed_pos = -1
    for idx, ch in enumerate(fragment):
        if ch == "(":
            if depth == 0:
                unclosed_pos = idx
            depth += 1
        elif ch == ")":
            if depth > 0:
                depth -= 1
                if depth == 0:
                    unclosed_pos = -1
    if depth > 0 and unclosed_pos > 0:
        trimmed = fragment[:unclosed_pos].rstrip(" ,;:-–—")
        if trimmed:
            return trimmed
    return fragment


def _shorten(text: str, max_len: int = MAX_BULLET_CHARS) -> str:
    t = _clean_text(text)
    if len(t) <= max_len:
        return t
    # 1. Предпочитаем границу законченного предложения
    sents = _split_sentences(t)
    if sents and len(sents[0]) <= max_len:
        acc = sents[0]
        for s in sents[1:]:
            if len(acc) + 1 + len(s) <= max_len:
                acc = f"{acc} {s}"
            else:
                break
        cleaned_acc = _trim_unclosed_parens(acc)
        if cleaned_acc != acc:
            return cleaned_acc if cleaned_acc.endswith((".", "!", "?")) else f"{cleaned_acc}."
        return acc
    # 2. Иначе режем по границе смысловой части (; , — :) не раньше половины лимита
    head = t[:max_len]
    for sep in ("; ", ": ", " — ", " – ", ", "):
        pos = head.rfind(sep)
        if pos >= int(max_len * 0.55):
            raw_cut = head[:pos].rstrip(" ,;:-–—")
            trimmed = _trim_unclosed_parens(raw_cut)
            return trimmed if trimmed.endswith((".", "!", "?")) else f"{trimmed}."
    # 3. Мягкий срез строго по пробелу между словами
    cut = t[: max_len - 1].rsplit(" ", 1)[0].rstrip(" ,;:-–—")
    if len(cut) < max_len // 2:
        cut = t[: max_len - 1].rstrip()
    trimmed = _trim_unclosed_parens(cut)
    if trimmed != cut:
        return trimmed if trimmed.endswith((".", "!", "?")) else f"{trimmed}."
    return f"{trimmed}…"


def _split_sentences(text: str) -> list[str]:
    clean = _clean_text(text)
    if not clean:
        return []
    parts = [p.strip() for p in _SENTENCE_SPLIT_RE.split(clean) if p.strip()]
    return parts


def _compress_to_bullets(texts: Iterable[str], max_items: int = MAX_BULLETS_PER_SLIDE) -> list[str]:
    bullets: list[str] = []
    seen: set[str] = set()
    for raw in texts:
        cleaned = _clean_text(raw)
        if not cleaned:
            continue
        cleaned = _LEADING_NUM_RE.sub("", cleaned).strip()
        if not cleaned or len(cleaned) < 4:
            continue
        # Для очень длинных абзацев берём первое содержательное предложение
        if len(cleaned) > MAX_BULLET_CHARS:
            sents = _split_sentences(cleaned)
            candidate = sents[0] if sents else cleaned
        else:
            candidate = cleaned
        candidate = _shorten(candidate, MAX_BULLET_CHARS)
        key = candidate.lower()
        if key in seen:
            continue
        seen.add(key)
        bullets.append(candidate)
        if len(bullets) >= max_items:
            break
    return bullets


def _is_diagram_caption(caption: str, file_path: str = "", extra_hint: str = "") -> bool:
    hay = f"{caption} {Path(file_path).stem if file_path else ''} {extra_hint}".lower().replace("ё", "е")
    return any(kw in hay for kw in _DIAGRAM_KEYWORDS)


def _heading_key(title: str) -> str:
    clean = _clean_text(title).lower().replace("ё", "е")
    clean = re.sub(r"^\d+(?:\.\d+)*\.?\s*", "", clean)
    return clean.strip(" .:")


def _is_skipped_section(title: str) -> bool:
    key = _heading_key(title)
    if not key:
        return True
    return any(key.startswith(kw) or kw in key for kw in _SKIP_SECTION_KEYWORDS)


def _is_intro_section(title: str) -> bool:
    key = _heading_key(title)
    return any(key == kw or key.startswith(kw + " ") for kw in _INTRO_KEYWORDS)


def _is_conclusion_section(title: str) -> bool:
    key = _heading_key(title)
    return any(key == kw or key.startswith(kw + " ") for kw in _CONCLUSION_KEYWORDS)


def _is_goal_section(title: str) -> bool:
    key = _heading_key(title)
    return any(kw in key for kw in _GOAL_SECTION_KEYWORDS)


def _is_task_section(title: str) -> bool:
    key = _heading_key(title)
    return any(kw in key for kw in _TASK_SECTION_KEYWORDS)


def infer_institute_code(
    title_data: TitleData | None = None,
    extra_meta: DocExtraMeta | Mapping[str, Any] | None = None,
    *,
    explicit_code: str = "",
) -> str:
    """Автоматически определить код подразделения ГУАП по метаданным проекта."""
    exp = (explicit_code or "").strip().lower()
    if exp in GUAP_INSTITUTES:
        return exp
    if exp:
        resolved = resolve_institute_code(exp)
        if resolved:
            return resolved

    extra = parse_extra_meta(extra_meta)
    candidates: list[str] = []
    if title_data is not None:
        raw_inst = getattr(title_data, "institute", "") or ""
        if raw_inst:
            candidates.append(str(raw_inst))
    if extra.department_name:
        candidates.append(extra.department_name)
    if extra.direction_name:
        candidates.append(extra.direction_name)
    if title_data is not None:
        if title_data.department:
            candidates.append(str(title_data.department))
        if title_data.course_name:
            candidates.append(title_data.course_name)

    for text in candidates:
        code = resolve_institute_code(text)
        if code:
            return code

    # Фоллбек по номеру кафедры ГУАП: 41/42/43/44 -> i04, 11/14 -> i01 и т.д.
    if title_data is not None:
        dept = str(title_data.department or "").strip()
        m = re.match(r"^(?:каф(?:едра)?\.?\s*)?(\d)(\d)$", dept.lower())
        if m:
            mapped = _DEPT_DIGIT_TO_INSTITUTE.get(m.group(1), "")
            if mapped:
                return mapped
    return ""


def _resolve_asset_image_path(
    slot_id: str,
    assets: Mapping[str, Iterable[str]] | None,
    base_dir: Path | None,
) -> Path | None:
    if not slot_id or not assets:
        return None
    raw_list = assets.get(slot_id)
    if not raw_list:
        return None
    for raw in raw_list:
        raw_s = str(raw or "").strip()
        if not raw_s:
            continue
        p = Path(raw_s)
        candidates = [p]
        if not p.is_absolute() and base_dir is not None:
            candidates.append(base_dir / p)
        for cand in candidates:
            if cand.is_file() and cand.suffix.lower() in _IMAGE_EXTENSIONS:
                return cand.resolve()
    return None


def _build_subtitle_line(
    title_data: TitleData,
    doc_type: str,
    extra: DocExtraMeta,
    language: str,
) -> str:
    spec = get_doc_type_spec(doc_type)
    if doc_type == "lab":
        num = (title_data.work_number or "").strip()
        label = (
            f"Lab Work #{num}" if language == "en" else f"Лабораторная работа № {num or '1'}"
        )
    elif doc_type == "practice_work":
        num = (title_data.work_number or "").strip()
        label = (
            f"Practice Work #{num}" if language == "en" else f"Практическая работа № {num or '1'}"
        )
    elif doc_type == "coursework":
        if language == "en":
            label = "Course Project" if extra.coursework_kind == "project" else "Coursework"
        else:
            label = "Курсовой проект" if extra.coursework_kind == "project" else "Курсовая работа"
    elif doc_type == "vkr" or spec.is_vkr:
        label = "Graduation Thesis" if language == "en" else spec.name
    else:
        label = spec.name

    course = (title_data.course_name or "").strip()
    if course:
        return f"{label} · {course}"
    return label


def _build_author_line(title_data: TitleData, language: str) -> str:
    parts: list[str] = []
    name = (title_data.student_name or "").strip()
    grp = (title_data.student_group or "").strip()
    if name:
        parts.append(name)
    if grp:
        parts.append(f"Group {grp}" if language == "en" else f"гр. {grp}")
    return ", ".join(parts)


def _build_supervisor_line(title_data: TitleData, language: str) -> str:
    t_name = (title_data.teacher_name or "").strip()
    if not t_name:
        return ""
    pos = (title_data.teacher_position or "").strip()
    prefix = "Supervisor" if language == "en" else "Руководитель"
    if pos:
        return f"{prefix}: {pos.lower()} {t_name}" if language == "ru" else f"{prefix}: {pos} {t_name}"
    return f"{prefix}: {t_name}"


def _build_contacts(
    title_data: TitleData,
    institute_code: str,
    language: str,
) -> list[str]:
    lines: list[str] = []
    author = _build_author_line(title_data, language)
    if author:
        lines.append(author)
    if institute_code and institute_code in GUAP_INSTITUTES:
        lines.append(GUAP_INSTITUTES[institute_code].display_name(language))
    dept = (title_data.department or "").strip()
    if dept and dept.isdigit():
        lines.append(f"Department {dept}" if language == "en" else f"Кафедра {dept}")
    year = (title_data.year or "").strip()
    city = "Saint Petersburg" if language == "en" else "Санкт-Петербург"
    lines.append(f"{city}, {year}" if year else city)
    return lines


def _extract_goal_and_tasks(
    sections: list[tuple[str, list[DocBlock]]],
    extra: DocExtraMeta,
) -> tuple[str, list[str]]:
    goal = _clean_text(extra.vkr_goal)
    tasks: list[str] = []
    if extra.vkr_tasks and extra.vkr_tasks.strip():
        raw_lines = [ln.strip() for ln in extra.vkr_tasks.splitlines() if ln.strip()]
        tasks = _compress_to_bullets(raw_lines, max_items=6)

    if goal and tasks:
        return _shorten(goal, 260), tasks

    # Ищем в разделах ВВЕДЕНИЕ / Цель работы / Постановка задачи
    intro_blocks: list[DocBlock] = []
    goal_blocks: list[DocBlock] = []
    task_blocks: list[DocBlock] = []
    for title, blocks in sections:
        if _is_intro_section(title):
            intro_blocks.extend(blocks)
        elif _is_goal_section(title):
            goal_blocks.extend(blocks)
        elif _is_task_section(title):
            task_blocks.extend(blocks)

    if not goal:
        for blk in intro_blocks + goal_blocks:
            if blk.block_type != BlockType.PARAGRAPH:
                continue
            txt = _clean_text(blk.text)
            if not txt:
                continue
            if _GOAL_PREFIX_RE.search(txt) or "цель " in txt.lower() or "целью " in txt.lower():
                # Если в абзаце несколько предложений, возьмём то, что содержит цель
                sents = _split_sentences(txt)
                chosen = next(
                    (s for s in sents if "цель" in s.lower() or "целью" in s.lower()),
                    txt,
                )
                cleaned = _GOAL_PREFIX_RE.sub("", chosen).strip()
                if cleaned:
                    # Заглавная первая буква
                    cleaned = cleaned[0].upper() + cleaned[1:]
                goal = _shorten(cleaned or chosen, 260)
                break
        if not goal and goal_blocks:
            first_para = next((b.text for b in goal_blocks if b.block_type == BlockType.PARAGRAPH and _clean_text(b.text)), "")
            if first_para:
                goal = _shorten(_split_sentences(first_para)[0], 260)

    if not tasks:
        # Ищем списки после упоминания задач в intro_blocks
        capturing = False
        candidate_items: list[str] = []
        for blk in intro_blocks:
            if blk.block_type == BlockType.PARAGRAPH:
                t = _clean_text(blk.text)
                if _TASKS_INTRO_RE.search(t):
                    capturing = True
                    continue
                if capturing and candidate_items:
                    break
            elif blk.block_type == BlockType.LIST_ITEM:
                if capturing or not candidate_items:
                    candidate_items.append(blk.text)
            elif capturing and candidate_items:
                break

        if not candidate_items and task_blocks:
            list_items = [b.text for b in task_blocks if b.block_type == BlockType.LIST_ITEM]
            if list_items:
                candidate_items = list_items
            else:
                paras = [b.text for b in task_blocks if b.block_type == BlockType.PARAGRAPH]
                candidate_items = paras

        if not candidate_items and intro_blocks:
            # Ищем предложения с глаголами задач (исключая саму цель)
            verb_hits: list[str] = []
            for blk in intro_blocks:
                if blk.block_type == BlockType.LIST_ITEM:
                    if not _is_similar_to_goal(blk.text, goal):
                        verb_hits.append(blk.text)
                elif blk.block_type == BlockType.PARAGRAPH:
                    for sent in _split_sentences(blk.text):
                        cs = _clean_text(sent)
                        if len(cs) < 20 or _is_report_connector(cs):
                            continue
                        if _is_similar_to_goal(cs, goal):
                            continue
                        if _TASK_VERB_RE.search(cs):
                            verb_hits.append(cs)
            candidate_items = verb_hits[:5]

        # Если явного списка задач нет — формируем их из названий основных разделов работы
        if not candidate_items:
            sec_tasks: list[str] = []
            for sec_title, _ in sections:
                if (
                    not sec_title
                    or _is_skipped_section(sec_title)
                    or _is_intro_section(sec_title)
                    or _is_conclusion_section(sec_title)
                    or _is_goal_section(sec_title)
                    or _is_task_section(sec_title)
                ):
                    continue
                clean_st = re.sub(r"^\d+(?:\.\d+)*\.?\s*", "", _clean_text(sec_title)).strip(" .:")
                if clean_st and not _is_similar_to_goal(clean_st, goal):
                    sec_tasks.append(clean_st)
            candidate_items = sec_tasks[:5]

        # Строго убираем дублирование формулировки цели из списка задач
        filtered_candidates = [
            it for it in candidate_items
            if _clean_text(it) and not _is_similar_to_goal(it, goal)
        ]
        tasks = _compress_to_bullets(filtered_candidates, max_items=6)

    if not goal and intro_blocks:
        first_para = next((b.text for b in intro_blocks if b.block_type == BlockType.PARAGRAPH and _clean_text(b.text)), "")
        if first_para:
            goal = _shorten(_split_sentences(first_para)[0], 260)

    return goal, tasks


def _truncate_table(
    rows: list[list[str]],
    caption: str,
    *,
    max_rows: int = DEFAULT_MAX_TABLE_ROWS,
    max_cols: int = DEFAULT_MAX_TABLE_COLS,
) -> tuple[list[str], list[list[str]], str]:
    clean_rows = [[_clean_text(c) for c in r] for r in rows if any(_clean_text(c) for c in r)]
    if not clean_rows:
        return [], [], _clean_text(caption)

    total_cols = max(len(r) for r in clean_rows)
    col_truncated = total_cols > max_cols
    eff_cols = min(total_cols, max_cols)

    norm_rows: list[list[str]] = []
    for r in clean_rows:
        padded = r + [""] * (total_cols - len(r))
        norm_rows.append([_shorten(c, 70) for c in padded[:eff_cols]])

    headers = norm_rows[0]
    data_rows = norm_rows[1:]
    row_truncated = len(data_rows) > max_rows
    if row_truncated:
        shown_rows = data_rows[:max_rows]
    else:
        shown_rows = data_rows

    cap = _clean_text(caption)
    notes: list[str] = []
    if row_truncated:
        notes.append(f"показаны первые {max_rows} из {len(data_rows)} строк")
    if col_truncated:
        notes.append(f"первые {eff_cols} из {total_cols} столбцов")
    if notes:
        suffix = f" ({'; '.join(notes)})"
        cap = f"{cap}{suffix}" if cap else suffix.strip()
    return headers, shown_rows, cap


def _group_blocks_by_section(blocks: list[DocBlock]) -> list[tuple[str, list[DocBlock]]]:
    sections: list[tuple[str, list[DocBlock]]] = []
    cur_title = ""
    cur_blocks: list[DocBlock] = []
    for blk in blocks:
        if blk.block_type in (BlockType.SECTION, BlockType.PAGE_BREAK_SECTION):
            if cur_title or cur_blocks:
                sections.append((cur_title, cur_blocks))
            cur_title = _clean_text(blk.text)
            cur_blocks = []
        elif blk.block_type == BlockType.APPENDIX:
            if cur_title or cur_blocks:
                sections.append((cur_title, cur_blocks))
            cur_title = _clean_text(blk.caption or blk.text or "ПРИЛОЖЕНИЕ")
            cur_blocks = []
        else:
            cur_blocks.append(blk)
    if cur_title or cur_blocks:
        sections.append((cur_title, cur_blocks))
    return sections


def _build_section_text_slides(
    title: str,
    blocks: list[DocBlock],
) -> list[SlideSpec]:
    """Сформировать 0–2 контентных слайда для раздела основной части."""
    subsections: list[tuple[str, list[str]]] = []
    cur_sub_title = ""
    cur_texts: list[str] = []

    for blk in blocks:
        if blk.block_type in (BlockType.SUBSECTION, BlockType.ITEM_HEADING):
            if cur_texts:
                subsections.append((cur_sub_title, cur_texts))
            cur_sub_title = _clean_text(blk.text)
            cur_texts = []
        elif blk.block_type in (BlockType.PARAGRAPH, BlockType.LIST_ITEM, BlockType.NOTE):
            txt = _clean_text(blk.text)
            if not txt:
                continue
            # Отфильтровываем служебные отчётные связки («На рисунке 1 показаны…», «В таблице 2 приведены…»)
            sents = _split_sentences(txt)
            if sents:
                kept = [s for s in sents if not _is_report_connector(s)]
                for k in kept:
                    cur_texts.append(k)
            elif not _is_report_connector(txt):
                cur_texts.append(txt)

    if cur_texts:
        subsections.append((cur_sub_title, cur_texts))

    if not subsections:
        return []

    slide_title = _shorten(title or "Основные положения", 90)
    if len(subsections) >= 2:
        left_h, left_raw = subsections[0]
        right_h, right_raw = subsections[1]
        left_b = _compress_to_bullets(left_raw, max_items=4)
        right_b = _compress_to_bullets(right_raw, max_items=4)
        if left_b and right_b:
            return [
                SlideSpec(
                    kind="text_2col",
                    title=slide_title,
                    left_heading=_shorten(left_h or "Часть 1", 60),
                    right_heading=_shorten(right_h or "Часть 2", 60),
                    bullets=left_b,
                    right_bullets=right_b,
                )
            ]

    all_raw = [t for _, lst in subsections for t in lst]
    bullets = _compress_to_bullets(all_raw, max_items=MAX_BULLETS_PER_SLIDE)
    if not bullets:
        return []
    sub_hint = subsections[0][0] if subsections[0][0] and subsections[0][0] != slide_title else ""
    return [
        SlideSpec(
            kind="text_1col",
            title=slide_title,
            subtitle=_shorten(sub_hint, 110),
            bullets=bullets,
        )
    ]


def _select_even(items: list[SlideSpec], limit: int) -> list[SlideSpec]:
    if limit <= 0 or not items:
        return []
    if len(items) <= limit:
        return list(items)
    if limit == 1:
        return [items[0]]
    # Равномерный отбор индексов с сохранением первого и последнего элемента
    chosen: list[SlideSpec] = []
    used: set[int] = set()
    for i in range(limit):
        idx = round(i * (len(items) - 1) / (limit - 1))
        if idx in used:
            continue
        used.add(idx)
        chosen.append(items[idx])
    return chosen


def suggest_presentation_filename(
    title_data: TitleData | Mapping[str, Any] | None,
    *,
    extension: str = ".pptx",
) -> str:
    """Сформировать имя файла презентации в формате ``Фамилия_Группа_Презентация.pptx``."""
    from core.submission_packer import _extract_surname

    if isinstance(title_data, Mapping):
        student = str(title_data.get("student_name", "") or "")
        group = str(title_data.get("student_group", "") or "")
    elif title_data is not None:
        student = str(getattr(title_data, "student_name", "") or "")
        group = str(getattr(title_data, "student_group", "") or "")
    else:
        student = ""
        group = ""

    surname = _extract_surname(student)
    grp_clean = re.sub(r'[<>:"/\\|?*\s]+', "_", group.strip()).strip("_.")
    parts = [p for p in (surname, grp_clean, "Презентация") if p]
    stem = "_".join(parts) if parts else "Презентация_ГУАП"
    ext = extension if extension.startswith(".") else f".{extension}"
    return f"{stem}{ext}"


def extract_presentation_from_markdown(
    markdown: str,
    *,
    title_data: TitleData | None = None,
    extra_meta: DocExtraMeta | Mapping[str, Any] | None = None,
    doc_type: str = "lab",
    assets: Mapping[str, Iterable[str]] | None = None,
    base_dir: Path | str | None = None,
    target_slides: int = DEFAULT_TARGET_SLIDES,
    language: str = "ru",
    font_family: str = "Arial",
    title_theme: str = "white",
    round_image_corner: bool = True,
    institute_code: str = "",
) -> PresentationSpec:
    """Сформировать ``PresentationSpec`` (8–14 слайдов) из Markdown и метаданных отчёта."""
    td = title_data or TitleData()
    extra = parse_extra_meta(extra_meta)
    resolved_base = Path(base_dir).resolve() if base_dir is not None else None
    eff_target = max(MIN_TARGET_SLIDES, min(MAX_TARGET_SLIDES, int(target_slides)))
    lang = "en" if str(language).strip().lower() == "en" else "ru"

    eff_inst = infer_institute_code(td, extra, explicit_code=institute_code)
    parse_res = parse_markdown(markdown or "", work_num=td.work_number or "1")
    blocks = parse_res.document.blocks
    sections = _group_blocks_by_section(blocks)

    title_text = (td.work_title or "").strip()
    if not title_text:
        title_text = parse_res.title_hints.get("work_title", "").strip()
    if not title_text:
        title_text = (
            "Presentation" if lang == "en" else "Презентация к учебной работе"
        )

    subtitle_line = _build_subtitle_line(td, doc_type, extra, lang)
    author_line = _build_author_line(td, lang)
    supervisor_line = _build_supervisor_line(td, lang)
    city = "Saint Petersburg" if lang == "en" else "Санкт-Петербург"
    year = (td.year or "").strip()
    date_text = f"{city}, {year}" if year else city

    cfg = PresentationConfig(
        title=title_text,
        subtitle=subtitle_line,
        author=author_line,
        supervisor=supervisor_line,
        date_text=date_text,
        institute_code=eff_inst,
        language=lang,
        font_family=font_family if font_family in ("Arial", "Roboto") else "Arial",
        title_theme=title_theme if title_theme in ("white", "arcs", "blue") else "white",
        round_image_corner=bool(round_image_corner),
        footer_text=f"{'SUAI' if lang == 'en' else 'ГУАП'} · {_shorten(title_text, 48)}",
    )

    # 1. Титульный слайд
    title_slide = SlideSpec(
        kind="title",
        title=title_text,
        subtitle=subtitle_line,
    )

    # 2. Цель и задачи
    goal_text, task_list = _extract_goal_and_tasks(sections, extra)
    goal_slide: SlideSpec | None = None
    if goal_text or task_list:
        goal_slide = SlideSpec(
            kind="goal_tasks",
            title="Goal and Objectives" if lang == "en" else "Цель и задачи работы",
            goal_text=goal_text or title_text,
            tasks=task_list,
        )

    # 3. Основная часть: текст, таблицы, рисунки/диаграммы, заключение
    text_slides: list[SlideSpec] = []
    table_slides: list[SlideSpec] = []
    media_slides: list[SlideSpec] = []
    conclusion_bullets: list[str] = []

    seen_slots: set[str] = set()
    used_img_paths: set[str] = set()
    current_section_title = ""

    for sec_title, sec_blocks in sections:
        if _is_skipped_section(sec_title):
            continue
        if _is_conclusion_section(sec_title):
            raw_conc = [
                b.text
                for b in sec_blocks
                if b.block_type in (BlockType.PARAGRAPH, BlockType.LIST_ITEM)
            ]
            conclusion_bullets.extend(_compress_to_bullets(raw_conc, max_items=6))
            continue

        current_section_title = _shorten(sec_title or ("Results" if lang == "en" else "Основные результаты"), 85)
        # Не создаём дублирующий текстовый слайд «Цель работы» / «Постановка задачи»,
        # если цель и задачи уже извлечены в слайд goal_tasks
        skip_dup_text = (
            _is_intro_section(sec_title)
            or (goal_slide is not None and _is_goal_section(sec_title))
            or (goal_slide is not None and _is_task_section(sec_title) and bool(task_list))
        )
        if not skip_dup_text:
            built = _build_section_text_slides(sec_title, sec_blocks)
            text_slides.extend(built)

        for blk in sec_blocks:
            if blk.block_type == BlockType.TABLE and blk.rows:
                headers, data_rows, cap = _truncate_table(blk.rows, blk.caption or blk.text)
                if headers and data_rows:
                    table_title = _shorten(blk.caption or f"Таблица — {current_section_title}", 85)
                    table_slides.append(
                        SlideSpec(
                            kind="table",
                            title=table_title,
                            table_headers=headers,
                            table_rows=data_rows,
                            table_caption=cap or table_title,
                        )
                    )
            elif blk.block_type in (BlockType.FIGURE, BlockType.FIGURE_GROUP):
                slots_to_check: list[tuple[str, str]] = []
                if blk.block_type == BlockType.FIGURE_GROUP and blk.items:
                    for it in blk.items:
                        sid = str(it.get("slot_id", "") or "")
                        cap = str(it.get("caption", "") or blk.caption or "")
                        if sid:
                            slots_to_check.append((sid, cap))
                elif blk.slot_id:
                    slots_to_check.append((blk.slot_id, blk.caption or ""))

                for sid, cap in slots_to_check:
                    if sid in seen_slots:
                        continue
                    seen_slots.add(sid)
                    img_path = _resolve_asset_image_path(sid, assets, resolved_base)
                    if img_path is None:
                        continue
                    if str(img_path) in used_img_paths:
                        continue
                    used_img_paths.add(str(img_path))
                    clean_cap = _clean_text(cap) or sid
                    is_diag = _is_diagram_caption(clean_cap, str(img_path))
                    media_slides.append(
                        SlideSpec(
                            kind="diagram" if is_diag else "figure",
                            title=_shorten(re.sub(r"^(?:Рисунок|Figure)\s+[\dA-Za-zА-Яа-я.]+\s*[–—-]\s*", "", clean_cap, flags=re.IGNORECASE) or clean_cap, 85),
                            image_path=str(img_path),
                            image_caption=clean_cap,
                            round_top_left=False if is_diag else None,
                        )
                    )
            elif blk.block_type == BlockType.DIAGRAM:
                clean_cap = _clean_text(blk.caption) or ("Схема алгоритма" if lang == "ru" else "Diagram")
                img_path = _resolve_asset_image_path(blk.slot_id, assets, resolved_base)
                img_str = str(img_path) if img_path is not None else ""
                if img_str:
                    used_img_paths.add(img_str)
                if img_str or len(media_slides) < 3:
                    media_slides.append(
                        SlideSpec(
                            kind="diagram",
                            title=_shorten(re.sub(r"^(?:Рисунок|Figure)\s+[\dA-Za-zА-Яа-я.]+\s*[–—-]\s*", "", clean_cap, flags=re.IGNORECASE) or clean_cap, 85),
                            image_path=img_str,
                            image_caption=clean_cap,
                            subtitle="" if img_str else (
                                "Изображение схемы можно прикрепить в редакторе слайдов"
                                if lang == "ru"
                                else "Attach diagram image in the slide editor"
                            ),
                            round_top_left=False,
                        )
                    )

    # Также подбираем изображения из assets, если слоты не были связаны через AST
    if assets:
        for sid, raw_list in assets.items():
            if sid in seen_slots:
                continue
            img_path = _resolve_asset_image_path(sid, assets, resolved_base)
            if img_path is None or str(img_path) in used_img_paths:
                continue
            used_img_paths.add(str(img_path))
            is_diag = _is_diagram_caption(sid, str(img_path))
            media_slides.append(
                SlideSpec(
                    kind="diagram" if is_diag else "figure",
                    title=_shorten(img_path.stem.replace("_", " "), 85),
                    image_path=str(img_path),
                    image_caption=sid,
                    round_top_left=False if is_diag else None,
                )
            )

    # 4. Заключение
    conclusion_slide: SlideSpec | None = None
    if conclusion_bullets:
        conclusion_slide = SlideSpec(
            kind="text_1col",
            title="Conclusion and Results" if lang == "en" else "Заключение и результаты",
            bullets=conclusion_bullets[:6],
        )

    # 5. Финальный слайд
    closing_slide = SlideSpec(
        kind="closing",
        title="Thank you for your attention!" if lang == "en" else "Спасибо за внимание!",
        subtitle="Questions are welcome" if lang == "en" else "Готов ответить на ваши вопросы",
        contacts=_build_contacts(td, eff_inst, lang),
    )

    # Бюджет средних слайдов под коридор target_slides (8–14)
    fixed_count = 1 + (1 if goal_slide else 0) + (1 if conclusion_slide else 0) + 1
    body_budget = max(0, eff_target - fixed_count)

    # Справедливо распределяем слоты между текстом, таблицами и рисунками/диаграммами
    picked_text: list[SlideSpec] = []
    picked_tables: list[SlideSpec] = []
    picked_media: list[SlideSpec] = []

    remaining = body_budget
    if table_slides and remaining > 0:
        t_quota = min(len(table_slides), max(1, min(2, remaining // 3 or 1)))
        picked_tables = _select_even(table_slides, t_quota)
        remaining -= len(picked_tables)

    if media_slides and remaining > 0:
        m_quota = min(len(media_slides), max(1, min(4, (remaining + 1) // 2)))
        picked_media = _select_even(media_slides, m_quota)
        remaining -= len(picked_media)

    if text_slides and remaining > 0:
        picked_text = _select_even(text_slides, min(len(text_slides), remaining))
        remaining -= len(picked_text)

    # Если ещё остался запас — добираем из оставшихся media/table/text
    for pool, picked in (
        (media_slides, picked_media),
        (text_slides, picked_text),
        (table_slides, picked_tables),
    ):
        if remaining <= 0:
            break
        for sl in pool:
            if remaining <= 0:
                break
            if sl not in picked:
                picked.append(sl)
                remaining -= 1

    # Итоговая сборка в логическом порядке доклада
    slides: list[SlideSpec] = [title_slide]
    if goal_slide is not None:
        slides.append(goal_slide)
    slides.extend(picked_text)
    slides.extend(picked_tables)
    slides.extend(picked_media)
    if conclusion_slide is not None:
        slides.append(conclusion_slide)
    slides.append(closing_slide)

    # Строгая защита от превышения MAX_TARGET_SLIDES (14)
    if len(slides) > MAX_TARGET_SLIDES:
        head = slides[: (2 if goal_slide else 1)]
        tail = slides[-(2 if conclusion_slide else 1) :]
        mid = slides[len(head) : len(slides) - len(tail)]
        mid = _select_even(mid, MAX_TARGET_SLIDES - len(head) - len(tail))
        slides = head + mid + tail

    spec = PresentationSpec(config=cfg, slides=slides)
    spec.validate()
    return spec


def extract_presentation_from_project(
    draft: ProjectDraft,
    *,
    base_dir: Path | str | None = None,
    target_slides: int = DEFAULT_TARGET_SLIDES,
    language: str = "ru",
    font_family: str = "Arial",
    title_theme: str = "white",
    round_image_corner: bool = True,
    institute_code: str = "",
) -> PresentationSpec:
    """Сформировать ``PresentationSpec`` из объекта ``ProjectDraft``."""
    return extract_presentation_from_markdown(
        draft.markdown,
        title_data=draft.title,
        extra_meta=draft.extra_meta,
        doc_type=draft.doc_type,
        assets=draft.assets,
        base_dir=base_dir,
        target_slides=target_slides,
        language=language,
        font_family=font_family,
        title_theme=title_theme,
        round_image_corner=round_image_corner,
        institute_code=institute_code,
    )


def spec_from_project_or_extract(
    *,
    presentation_spec: dict[str, Any] | PresentationSpec | None = None,
    markdown: str = "",
    title_data: TitleData | None = None,
    extra_meta: DocExtraMeta | Mapping[str, Any] | None = None,
    doc_type: str = "lab",
    assets: Mapping[str, Iterable[str]] | None = None,
    base_dir: Path | str | None = None,
    target_slides: int = DEFAULT_TARGET_SLIDES,
) -> PresentationSpec:
    """Вернуть сохранённый план презентации (если валиден) или автоматически собрать из отчёта."""
    if isinstance(presentation_spec, PresentationSpec):
        presentation_spec.validate()
        return presentation_spec
    if isinstance(presentation_spec, dict) and presentation_spec.get("slides"):
        return PresentationSpec.from_dict(presentation_spec)
    return extract_presentation_from_markdown(
        markdown,
        title_data=title_data,
        extra_meta=extra_meta,
        doc_type=doc_type,
        assets=assets,
        base_dir=base_dir,
        target_slides=target_slides,
    )


def extract_markdown_from_report_document(report: ReportDocument) -> str:
    """Восстановить краткое текстовое представление отчёта из ``ReportDocument`` (для defense_prep / vkr bundle)."""
    lines: list[str] = []
    for blk in report.blocks:
        bt = blk.block_type
        if bt in (BlockType.SECTION, BlockType.PAGE_BREAK_SECTION):
            lines.append(f"## {blk.text}")
        elif bt == BlockType.SUBSECTION:
            lines.append(f"### {blk.text}")
        elif bt == BlockType.ITEM_HEADING:
            lines.append(f"#### {blk.text}")
        elif bt == BlockType.PARAGRAPH:
            if blk.text.strip():
                lines.append(blk.text.strip())
        elif bt == BlockType.LIST_ITEM:
            if blk.text.strip():
                lines.append(f"- {blk.text.strip()}")
        elif bt == BlockType.TABLE and blk.rows:
            if blk.caption:
                lines.append(blk.caption)
            for idx, row in enumerate(blk.rows):
                lines.append("| " + " | ".join(str(c) for c in row) + " |")
                if idx == 0:
                    lines.append("|" + "|".join(["---"] * len(row)) + "|")
        elif bt in (BlockType.FIGURE, BlockType.DIAGRAM) and blk.caption:
            lines.append(blk.caption)
    return "\n\n".join(lines)
