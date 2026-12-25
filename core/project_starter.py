"""Мастер старта проекта «С чего начать ОПД / курсовую / ВКР» (U6, без PySide6)."""

from __future__ import annotations

from dataclasses import dataclass, field
import re

from core.doc_types import get_doc_type_spec
from core.prompt_builder import _guap_brand_rule


STARTER_LEVELS: tuple[tuple[str, str], ...] = (
    ("basic", "Базовый"),
    ("medium", "Средний"),
    ("advanced", "Продвинутый"),
)

_LEVEL_LABELS: dict[str, str] = dict(STARTER_LEVELS)


@dataclass
class ProjectStarterParams:
    """Входные параметры для генерации промта «Мастера старта проекта» (U6)."""

    doc_type: str = "coursework"
    discipline: str = ""
    stack_and_skills: str = ""
    difficulty_level: str = "medium"  # "basic" | "medium" | "advanced"
    wishes: str = ""


@dataclass
class ProjectStarterTopic:
    """Одна из предложенных тем с оценкой трудоёмкости и стеком."""

    title: str
    effort: str = ""
    stack: str = ""


@dataclass
class ProjectStarterResult:
    """Распознанный структурированный результат ответа ИИ в Мастере старта."""

    topic: str = ""
    goal: str = ""
    tasks: list[str] = field(default_factory=list)
    research_object: str = ""
    research_subject: str = ""
    suggested_topics: list[ProjectStarterTopic] = field(default_factory=list)
    dev_plan: list[str] = field(default_factory=list)

    @property
    def has_core_fields(self) -> bool:
        return bool(
            self.topic
            or self.goal
            or self.tasks
            or self.research_object
            or self.research_subject
        )


def build_project_starter_prompt(params: ProjectStarterParams) -> str:
    """Сформировать системный промт для подбора темы, цели, задач, объекта и предмета."""
    spec = get_doc_type_spec(params.doc_type)
    level_label = _LEVEL_LABELS.get(params.difficulty_level, "Средний")

    head = [
        "Ты помогаешь студенту ГУАП спланировать старт учебного/инженерного проекта и "
        f"подготовить академически грамотную формулировку для работы типа «{spec.name}».",
    ]
    if params.discipline.strip():
        head.append(f"Дисциплина / предметная область: «{params.discipline.strip()}».")
    if params.stack_and_skills.strip():
        head.append(f"Стек технологий и навыки студента: {params.stack_and_skills.strip()}.")
    head.append(f"Желаемый уровень сложности: {level_label}.")
    if params.wishes.strip():
        head.append(f"Пожелания и ограничения студента: {params.wishes.strip()}.")

    out = [
        "\n".join(head),
        "",
        "ВЫДАЙ ОТВЕТ СТРОГО В СЛЕДУЮЩЕЙ СТРУКТУРЕ (чтобы приложение могло автоматически перенести поля в проект):",
        "",
        "## Предлагаемые темы (5–7 вариантов)",
        "1. **Название темы** — трудоёмкость: ~N ч; стек: ...",
        "2. ... (всего 5–7 конкретных реализуемых тем с реальной практической ценностью)",
        "",
        "## Рекомендуемая формулировка для титульного листа и введения",
        "Выбери наиболее сбалансированную тему из списка выше (№ 1) и сформулируй строго по ГОСТ в научном стиле (от 3-го лица):",
        "- **Тема:** <точная формулировка темы без кавычек и без точки в конце>",
        "- **Цель:** <одно законченное предложение: разработка / исследование ... для ...>",
        "- **Объект исследования:** <процесс, система или предметная область>",
        "- **Предмет исследования:** <методы, алгоритмы, архитектура или конкретный аспект объекта>",
        "- **Задачи:**",
        "  1. <Задача 1 (анализ предметной области и аналогов)>",
        "  2. <Задача 2 (проектирование архитектуры / математической модели)>",
        "  3. <Задача 3 (программная реализация ключевых модулей)>",
        "  4. <Задача 4 (тестирование и оценка эффективности)>",
        "  (всего 3–5 конкретных проверяемых задач)",
        "",
        "## Пошаговый план разработки и состав отчёта",
        "1. Краткий план реализации (этапы разработки, прототип, тестирование).",
        f"2. Рекомендуемый состав разделов отчёта для типа работы «{spec.name}».",
        "",
        f"Дополнительное правило: {_guap_brand_rule()}",
    ]
    return "\n".join(out)


def _strip_md_inline(text: str) -> str:
    """Снять Markdown-выделение (**, __, *, `) и внешние кавычки/пробелы."""
    s = (text or "").strip()
    s = re.sub(r"^#{1,6}\s+", "", s)
    s = re.sub(r"^\s*[-–—•*]\s+", "", s)
    s = re.sub(r"\*\*([^*]+)\*\*", r"\1", s)
    s = re.sub(r"__([^_]+)__", r"\1", s)
    s = re.sub(r"`([^`]+)`", r"\1", s)
    s = s.replace("**", "").strip()
    if len(s) >= 2 and (
        (s[0] == "«" and s[-1] == "»")
        or (s[0] == '"' and s[-1] == '"')
    ):
        s = s[1:-1].strip()
    return s


# Паттерны распознавания заголовков/меток полей (устойчивые к Markdown)
_FIELD_PATTERNS: tuple[tuple[str, re.Pattern[str]], ...] = (
    (
        "topic",
        re.compile(
            r"^(?:рекомендуемая\s+тема|выбранная\s+тема|тема(?:\s+(?:работы|проекта|вкр|исследования))?)\s*[:：\-–—]?\s*(.*)$",
            re.IGNORECASE,
        ),
    ),
    (
        "goal",
        re.compile(
            r"^(?:цель(?:\s+(?:работы|проекта|исследования|вкр))?)\s*[:：\-–—]?\s*(.*)$",
            re.IGNORECASE,
        ),
    ),
    (
        "research_object",
        re.compile(
            r"^(?:объект(?:\s+(?:исследования|разработки|проектирования))?)\s*[:：\-–—]?\s*(.*)$",
            re.IGNORECASE,
        ),
    ),
    (
        "research_subject",
        re.compile(
            r"^(?:предмет(?:\s+(?:исследования|разработки|проектирования))?)\s*[:：\-–—]?\s*(.*)$",
            re.IGNORECASE,
        ),
    ),
    (
        "tasks",
        re.compile(
            r"^(?:задачи(?:\s+(?:работы|проекта|исследования|вкр))?|основные\s+задачи)\s*[:：\-–—]?\s*(.*)$",
            re.IGNORECASE,
        ),
    ),
)

_TOPICS_SECTION_RE = re.compile(
    r"^(?:предлагаемые\s+темы|варианты\s+тем|идеи\s+тем|список\s+тем)\b",
    re.IGNORECASE,
)
_PLAN_SECTION_RE = re.compile(
    r"^(?:пошаговый\s+план|план\s+разработки|этапы\s+разработки|состав\s+отч[её]та)\b",
    re.IGNORECASE,
)
_FORMULA_SECTION_RE = re.compile(
    r"^(?:рекомендуемая\s+формулировка|формулировка|паспорт\s+проекта|ключевые\s+формулировки"
    r"|объект\s+и\s+предмет|цель\s+и\s+задачи)\b",
    re.IGNORECASE,
)
_LIST_ITEM_RE = re.compile(r"^\s*(?:(\d+)[.)]|[-–—•*])\s+(.+)$")


def _clean_field_prefix(raw_line: str) -> str:
    """Убрать ведущие маркеры заголовка/списка, нумерацию разделов и жирный шрифт вокруг ключа."""
    s = raw_line.strip()
    s = re.sub(r"^#{1,6}\s+", "", s)
    s = re.sub(r"^\s*[-–—•*]\s+", "", s)
    # Убрать парные ** / __ вокруг всего токена или ключа
    s = re.sub(r"\*\*([^*]+)\*\*", r"\1", s)
    s = re.sub(r"__([^_]+)__", r"\1", s)
    # Снять ведущую нумерацию заголовков/пунктов (например «### 1. Варианты тем» или «1. **Тема:** ...»)
    s = re.sub(r"^\d+(?:\.\d+)*[.)]\s+", "", s.strip())
    return s.strip()


def _match_field(raw_line: str) -> tuple[str, str] | None:
    """Проверить, начинается ли строка с одного из ключевых полей (Тема/Цель/Объект/Предмет/Задачи)."""
    stripped = raw_line.strip()
    if not stripped:
        return None
    is_heading = stripped.startswith("#")
    cleaned = _clean_field_prefix(stripped)
    if not cleaned:
        return None

    for key, rx in _FIELD_PATTERNS:
        m = rx.match(cleaned)
        if not m:
            continue
        # Если это не Markdown-заголовок и нет явного разделителя (`:` / `—` / `–`),
        # требуем чтобы строка была именно названием поля (без длинного произвольного текста),
        # чтобы не спутать обычное предложение «Объект передает данные...» с полем.
        rest = m.group(1).strip()
        has_delim = bool(
            re.match(
                r"^(?:рекомендуемая\s+тема|выбранная\s+тема|тема|цель|объект|предмет|задачи|основные\s+задачи)"
                r"(?:\s+(?:работы|проекта|вкр|исследования|разработки|проектирования))?\s*[:：–—]",
                cleaned,
                re.IGNORECASE,
            )
        )
        if is_heading or has_delim or not rest:
            return key, _strip_md_inline(rest)
    return None


def _parse_topic_item(item_text: str) -> ProjectStarterTopic:
    clean = _strip_md_inline(item_text)
    effort = ""
    stack = ""
    title = clean

    m_split = re.split(r"\s+[—–]\s+|\s+-\s+", clean, maxsplit=1)
    if len(m_split) == 2:
        title = m_split[0].strip(" .«»\"")
        details = m_split[1]
        m_eff = re.search(r"трудо[её]мкость\s*[:：]?\s*([^;.\n]+)", details, re.IGNORECASE)
        if m_eff:
            effort = m_eff.group(1).strip()
        m_stk = re.search(r"стек\s*[:：]?\s*([^;\n]+)", details, re.IGNORECASE)
        if m_stk:
            stack = m_stk.group(1).strip().rstrip(".")
    return ProjectStarterTopic(title=title, effort=effort, stack=stack)


def parse_project_starter_response(text: str) -> ProjectStarterResult:
    """Детерминированно распарсить ответ ИИ из Мастера старта проекта.

    Устойчив к Markdown-оформлению (`**...**`, `### ...`, спискам `-`/`1.`,
    вариантам названий «Объект»/«Объект исследования», «Предмет»/«Предмет исследования»).
    """
    result = ProjectStarterResult()
    if not (text or "").strip():
        return result

    active_field: str | None = None
    active_section: str | None = None  # "topics" | "plan" | "formula" | None

    for raw_line in text.splitlines():
        stripped = raw_line.strip()
        if not stripped:
            # Пустая строка завершает однострочный захват скалярного поля, но не список задач
            if active_field in ("topic", "goal", "research_object", "research_subject"):
                active_field = None
            continue

        # 1. Проверяем секционные заголовки
        if stripped.startswith("#") or stripped.startswith("**"):
            hdr_clean = _clean_field_prefix(stripped).rstrip(":：.")
            if _TOPICS_SECTION_RE.match(hdr_clean):
                active_section = "topics"
                active_field = None
                continue
            if _PLAN_SECTION_RE.match(hdr_clean):
                active_section = "plan"
                active_field = None
                continue
            if _FORMULA_SECTION_RE.match(hdr_clean):
                active_section = "formula"
                active_field = None
                continue

        # 2. Проверяем ключевые поля (Тема / Цель / Объект / Предмет / Задачи)
        matched = _match_field(stripped)
        if matched is not None:
            key, val = matched
            active_field = key
            if key == "topic" and val and not result.topic:
                result.topic = val.rstrip(".")
            elif key == "goal" and val and not result.goal:
                result.goal = val
            elif key == "research_object" and val and not result.research_object:
                result.research_object = val
            elif key == "research_subject" and val and not result.research_subject:
                result.research_subject = val
            elif key == "tasks" and val:
                # Если задачи записаны в одну строку через «;»
                for part in re.split(r"\s*;\s*", val):
                    item = _strip_md_inline(part).strip(" .;")
                    if item:
                        result.tasks.append(item)
            continue

        # 3. Если строка — Markdown-заголовок другого раздела, сбрасываем active_field
        if stripped.startswith("#"):
            active_field = None
            active_section = None
            continue

        # 4. Продолжение активного поля
        if active_field == "tasks":
            m_item = _LIST_ITEM_RE.match(stripped)
            if m_item:
                task_txt = _strip_md_inline(m_item.group(2)).strip(" ;")
                if task_txt:
                    result.tasks.append(task_txt)
                continue
            # Не список — возможно обычное предложение-задача, если не похоже на заголовок
            if len(stripped) <= 220:
                task_txt = _strip_md_inline(stripped).strip(" ;")
                if task_txt:
                    result.tasks.append(task_txt)
                continue
        elif active_field in ("topic", "goal", "research_object", "research_subject"):
            val = _strip_md_inline(stripped)
            if val:
                cur = getattr(result, active_field)
                if not cur:
                    setattr(
                        result,
                        active_field,
                        val.rstrip(".") if active_field == "topic" else val,
                    )
                else:
                    setattr(result, active_field, f"{cur} {val}")
            continue

        # 5. Элементы списков в секции предлагаемых тем или плана разработки
        m_list = _LIST_ITEM_RE.match(stripped)
        if m_list:
            item_body = m_list.group(2).strip()
            if active_section == "topics":
                result.suggested_topics.append(_parse_topic_item(item_body))
            elif active_section == "plan":
                plan_item = _strip_md_inline(item_body)
                if plan_item:
                    result.dev_plan.append(plan_item)

    # Fallback: если поле «Тема» не было выделено отдельно, но есть список предложенных тем
    if not result.topic and result.suggested_topics:
        result.topic = result.suggested_topics[0].title

    return result


def build_intro_markdown_block(result: ProjectStarterResult) -> str:
    """Сформировать академически оформленный фрагмент раздела ВВЕДЕНИЕ."""
    lines: list[str] = []
    if result.research_object:
        obj = result.research_object.rstrip(".")
        lines.append(f"Объектом исследования является {obj[0].lower() + obj[1:] if len(obj) > 1 and not obj[:2].isupper() else obj}.")
    if result.research_subject:
        subj = result.research_subject.rstrip(".")
        lines.append(f"Предметом исследования являются {subj[0].lower() + subj[1:] if len(subj) > 1 and not subj[:2].isupper() else subj}.")
    if result.goal:
        goal = result.goal.rstrip(".")
        lines.append(f"Целью работы является {goal[0].lower() + goal[1:] if len(goal) > 1 and not goal[:2].isupper() else goal}.")
    if result.tasks:
        lines.append("Для достижения поставленной цели необходимо решить следующие задачи:")
        for idx, task in enumerate(result.tasks, 1):
            clean = task.rstrip(".;")
            ending = "." if idx == len(result.tasks) else ";"
            lines.append(f"{idx}. {clean}{ending}")
    return "\n\n".join(lines[:3]) + (
        ("\n\n" + "\n".join(lines[3:])) if len(lines) > 3 else ""
    ) if lines else ""


def merge_starter_into_markdown(
    markdown_text: str,
    result: ProjectStarterResult,
) -> str:
    """Вставить или дополнить каркас `# ВВЕДЕНИЕ` / `## ВВЕДЕНИЕ` блоком из Мастера старта."""
    intro_body = build_intro_markdown_block(result).strip()
    if not intro_body:
        return markdown_text

    existing = markdown_text or ""
    if not existing.strip():
        return f"## ВВЕДЕНИЕ\n\n{intro_body}\n"

    lines = existing.splitlines()
    intro_idx: int | None = None
    intro_level = 2
    in_fence = False
    for idx, ln in enumerate(lines):
        s = ln.strip()
        if s.startswith("```"):
            in_fence = not in_fence
            continue
        if in_fence:
            continue
        m = re.match(r"^(#{1,2})\s+введение(?:\s*\{#[^}]+\})?\s*$", s, re.IGNORECASE)
        if m:
            intro_idx = idx
            intro_level = len(m.group(1))
            break

    if intro_idx is None:
        return f"## ВВЕДЕНИЕ\n\n{intro_body}\n\n{existing.lstrip()}"

    # Найдём конец раздела ВВЕДЕНИЕ (до следующего заголовка уровня <= intro_level)
    end_idx = len(lines)
    in_fence = False
    for idx in range(intro_idx + 1, len(lines)):
        s = lines[idx].strip()
        if s.startswith("```"):
            in_fence = not in_fence
            continue
        if in_fence:
            continue
        m = re.match(r"^(#{1,2})\s+\S+", s)
        if m and len(m.group(1)) <= intro_level:
            end_idx = idx
            break

    sec_existing = "\n".join(lines[intro_idx + 1 : end_idx]).strip()
    # Если раздел содержит только заглушку из стартового скелета — заменяем, иначе дописываем
    is_placeholder = (
        not sec_existing
        or "Обоснуйте актуальность темы, сформулируйте цель и задачи" in sec_existing
    )
    new_sec = intro_body if is_placeholder else f"{sec_existing}\n\n{intro_body}"

    before = "\n".join(lines[: intro_idx + 1]).rstrip()
    after = "\n".join(lines[end_idx:]).lstrip("\n")
    if after:
        return f"{before}\n\n{new_sec}\n\n{after}\n"
    return f"{before}\n\n{new_sec}\n"
