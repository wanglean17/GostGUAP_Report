"""Поэтапный пайплайн промтов (U5) и авто-сводка Handoff (только stdlib + core, без PySide6)."""

from __future__ import annotations

from dataclasses import dataclass, field
import re
from typing import Sequence

from core.cross_refs import (
    KIND_TO_PREFIX,
    block_anchor_kind,
    get_block_anchor_id,
)
from core.doc_types import get_doc_type_spec
from core.linter import LintIssue, lint_markdown_report
from core.models import BlockType, ReportOptions
from core.parser import parse_markdown
from core.prompt_builder import (
    PromptParams,
    _clip_on_word_boundary,
    _cross_ref_rule,
    _diagram_rule,
    _display_refs_title,
    _doc_role_phrase,
    _guap_brand_rule,
    _numbering_tokens,
)
from core.validator import IssueLevel, ValidationIssue, validate_report


PIPELINE_STEPS: tuple[tuple[int, str, str], ...] = (
    (1, "Шаг 1. Вопросы", "Уточнение требований перед генерацией"),
    (2, "Шаг 2. План", "Утверждение структуры и меток {#id}"),
    (3, "Шаг 3. Глава + Handoff", "Генерация главы с контекстом написанного"),
    (4, "Шаг 4. Самопроверка", "Вычитка по замечаниям линтера и валидатора ГОСТ"),
)


@dataclass
class HandoffSummary:
    """Компактная контекстная сводка уже написанной части отчёта (Handoff)."""

    headings: list[str] = field(default_factory=list)
    anchors: list[tuple[str, str, str]] = field(default_factory=list)  # (prefix, id, label)
    terms: list[str] = field(default_factory=list)
    figures: list[str] = field(default_factory=list)
    tables: list[str] = field(default_factory=list)
    listings: list[str] = field(default_factory=list)
    formulas: list[str] = field(default_factory=list)
    last_chapter_title: str = ""
    last_chapter_digest: str = ""
    references_count: int = 0
    total_blocks: int = 0

    @property
    def is_empty(self) -> bool:
        return (
            not self.headings
            and not self.anchors
            and not self.terms
            and not self.figures
            and not self.tables
            and not self.listings
            and not self.last_chapter_digest
        )

    def to_prompt_text(self, *, max_chars: int = 2400) -> str:
        """Собрать компактный текст сводки с жёстким контролем лимита символов."""
        if self.is_empty:
            return "В редакторе пока нет написанных разделов (начинаем с чистого листа)."

        limit = max(200, int(max_chars))
        parts: list[str] = []

        if self.headings:
            lines = ["Уже написанные разделы:"]
            for h in self.headings[:20]:
                lines.append(f"- {h}")
            if len(self.headings) > 20:
                lines.append(f"- … (ещё {len(self.headings) - 20})")
            parts.append("\n".join(lines))

        if self.anchors:
            anchor_tokens = [
                f"[{prefix}:{aid}]" + (f" ({lbl})" if lbl else "")
                for prefix, aid, lbl in self.anchors[:24]
            ]
            parts.append("Использованные метки {#id}: " + ", ".join(anchor_tokens))

        if self.terms:
            parts.append("Введённые термины и сокращения: " + "; ".join(self.terms[:20]))

        obj_lines: list[str] = []
        if self.figures:
            obj_lines.append("Рисунки: " + "; ".join(self.figures[:10]))
        if self.tables:
            obj_lines.append("Таблицы: " + "; ".join(self.tables[:10]))
        if self.listings:
            obj_lines.append("Листинги: " + "; ".join(self.listings[:10]))
        if self.formulas:
            obj_lines.append("Формулы: " + "; ".join(self.formulas[:8]))
        if self.references_count:
            obj_lines.append(f"Источники в списке литературы: {self.references_count} шт.")
        if obj_lines:
            parts.append("Уже описанные объекты:\n- " + "\n- ".join(obj_lines))

        if self.last_chapter_digest:
            hdr = (
                f"Краткий итог последнего раздела («{self.last_chapter_title}»):"
                if self.last_chapter_title
                else "Краткий итог последнего фрагмента:"
            )
            parts.append(f"{hdr} {self.last_chapter_digest}")

        joined = "\n\n".join(parts)
        if len(joined) <= limit:
            return joined

        # Сначала поджимаем итог последней главы, затем целиком обрезаем по границе слова
        if self.last_chapter_digest and len(parts) >= 2:
            head = "\n\n".join(parts[:-1])
            remain = limit - len(head) - 6
            if remain >= 80:
                clipped_tail = _clip_on_word_boundary(parts[-1], remain)
                candidate = f"{head}\n\n{clipped_tail}"
                if len(candidate) <= limit:
                    return candidate

        return _clip_on_word_boundary(joined, limit)


@dataclass
class PipelineIssuesSummary:
    """Агрегированная сводка замечаний линтера и валидатора для Шага 4."""

    lint_issues: list[LintIssue] = field(default_factory=list)
    validation_issues: list[ValidationIssue] = field(default_factory=list)

    @property
    def total_count(self) -> int:
        return len(self.lint_issues) + len(self.validation_issues)

    def to_prompt_text(self, *, max_items: int = 35) -> str:
        """Отформатировать реальные замечания для промта самопроверки."""
        if self.total_count == 0:
            return (
                "Автоматический линтер и валидатор ГОСТ замечаний не обнаружили. "
                "Проведи контрольную смысловую вычитку на связность, полноту выводов и научный стиль."
            )

        lines: list[str] = []
        errors = [v for v in self.validation_issues if v.level == IssueLevel.ERROR]
        warnings = [v for v in self.validation_issues if v.level == IssueLevel.WARNING]

        if errors:
            lines.append("Критические ошибки валидатора ГОСТ:")
            for item in errors[: max(5, max_items // 2)]:
                loc = f"строка {item.source_line}: " if item.source_line else ""
                lines.append(f"- [ERROR] {loc}{item.message}")

        if warnings:
            lines.append("Предупреждения валидатора ГОСТ:")
            for item in warnings[: max(5, max_items // 2)]:
                loc = f"строка {item.source_line}: " if item.source_line else ""
                lines.append(f"- [WARN] {loc}{item.message}")

        if self.lint_issues:
            lines.append("Замечания академического линтера:")
            for issue in self.lint_issues[:max_items]:
                lines.append(
                    f"- [{issue.rule_id}] строка {issue.source_line}: {issue.message}"
                    + (f" (фрагмент: «{issue.snippet}»)" if issue.snippet else "")
                )

        return "\n".join(lines)


@dataclass
class PipelineParams:
    """Параметры 4-шагового пайплайна промтов (U5)."""

    prompt_params: PromptParams = field(default_factory=PromptParams)
    profile_name: str = ""
    step1_answers: str = ""  # ответы пользователя на вопросы шага 1
    approved_plan: str = ""  # утверждённый план структуры из шага 2
    target_chapter: str = ""  # текущая глава для шага 3
    handoff_max_chars: int = 2400
    extra_instructions: str = ""


def _short_label(text: str, max_len: int = 56) -> str:
    clean = " ".join((text or "").split())
    if not clean:
        return ""
    return _clip_on_word_boundary(clean, max_len)


def extract_handoff_summary(
    markdown_text: str,
    *,
    max_chars: int = 2400,
) -> HandoffSummary:
    """Автоматически извлечь компактную сводку Handoff из Markdown-текста редактора."""
    raw = (markdown_text or "").strip()
    summary = HandoffSummary()
    if not raw:
        return summary

    parsed = parse_markdown(raw)
    doc = parsed.document
    summary.total_blocks = len(doc.blocks)
    summary.references_count = len(doc.references)

    seen_anchors: set[str] = set()
    seen_terms: set[str] = set()
    in_terms_section = False
    last_heading_title = ""
    last_chapter_paragraphs: list[str] = []

    for b in doc.blocks:
        bt = b.block_type
        txt = (b.text or "").strip()
        cap = (b.caption or "").strip()

        # Заголовки и отслеживание последнего раздела
        if bt in (BlockType.SECTION, BlockType.SUBSECTION, BlockType.ITEM_HEADING):
            num = (b.number or "").strip()
            heading_display = f"{num} {txt}".strip() if num and not txt.startswith(num) else txt
            if heading_display:
                summary.headings.append(heading_display)
            low = heading_display.lower()
            in_terms_section = any(
                key in low for key in ("термин", "сокращен", "обозначен")
            )
            if bt == BlockType.SECTION and heading_display:
                last_heading_title = heading_display
                last_chapter_paragraphs = []
            elif not last_heading_title and heading_display:
                last_heading_title = heading_display
        elif bt == BlockType.PAGE_BREAK_SECTION:
            kind = str(b.meta.get("kind") or "")
            label = txt or kind.upper()
            if label:
                summary.headings.append(label)
            in_terms_section = kind in ("terms", "abbreviations")
            if kind not in ("references", "toc") and label:
                last_heading_title = label
                last_chapter_paragraphs = []
        elif bt == BlockType.APPENDIX:
            in_terms_section = False
            lbl = str(b.meta.get("appendix_label") or b.number or b.meta.get("raw_label") or "").strip()
            app_title = f"ПРИЛОЖЕНИЕ {lbl}".strip()
            if txt:
                app_title = f"{app_title}: {txt}"
            summary.headings.append(app_title)
            last_heading_title = app_title
            last_chapter_paragraphs = []

        # Метки {#id}
        aid = get_block_anchor_id(b)
        if aid and aid not in seen_anchors:
            kind = block_anchor_kind(b)
            prefix = KIND_TO_PREFIX.get(kind or "", "")
            if prefix:
                seen_anchors.add(aid)
                lbl = _short_label(cap or txt, 42)
                summary.anchors.append((prefix, aid, lbl))

        # Термины и сокращения
        if bt == BlockType.TERM_TABLE:
            for row in b.rows:
                if row and row[0].strip():
                    term = _short_label(row[0].strip(), 40)
                    if term and term.lower() not in seen_terms:
                        seen_terms.add(term.lower())
                        summary.terms.append(term)
        elif in_terms_section and bt in (BlockType.LIST_ITEM, BlockType.PARAGRAPH) and txt:
            m_term = re.match(r"^\s*([^–—\-:]{2,40}?)\s*[–—\-:]\s+\S+", txt)
            if m_term:
                term = m_term.group(1).strip()
                if term and term.lower() not in seen_terms:
                    seen_terms.add(term.lower())
                    summary.terms.append(term)

        # Объекты: рисунки, таблицы, листинги, формулы
        if bt in (BlockType.FIGURE, BlockType.DIAGRAM):
            lbl = _short_label(cap or txt or b.slot_id or "рисунок")
            summary.figures.append(lbl)
        elif bt == BlockType.FIGURE_GROUP:
            for ch in b.children:
                lbl = _short_label(ch.caption or ch.text or ch.slot_id or "рисунок")
                summary.figures.append(lbl)
        elif bt in (BlockType.TABLE, BlockType.EXTERNAL_TABLE):
            lbl = _short_label(cap or txt or b.slot_id or "таблица")
            summary.tables.append(lbl)
        elif bt in (BlockType.LISTING, BlockType.EXTERNAL_LISTING):
            lbl = _short_label(cap or txt or b.slot_id or "листинг")
            summary.listings.append(lbl)
        elif bt == BlockType.FORMULA_BLOCK:
            num = (b.number or "").strip()
            f_lbl = f"({num})" if num else _short_label(txt, 30)
            if f_lbl:
                summary.formulas.append(f_lbl)

        # Абзацы последнего раздела для краткого итога
        if bt == BlockType.PARAGRAPH and txt and not in_terms_section:
            last_chapter_paragraphs.append(txt)

    summary.last_chapter_title = last_heading_title
    if last_chapter_paragraphs:
        # Берём последние 2 абзаца последней главы (итоги обычно в конце), ограничивая длину
        tail_budget = max(180, min(550, max_chars // 4))
        tail_source = " ".join(last_chapter_paragraphs[-2:])
        summary.last_chapter_digest = _clip_on_word_boundary(tail_source, tail_budget)

    return summary


def collect_pipeline_issues(
    markdown_text: str,
    *,
    doc_type: str = "lab",
    options: ReportOptions | None = None,
    ignore_empty_slots: bool = True,
) -> PipelineIssuesSummary:
    """Собрать реальные замечания ``core.linter`` и ``core.validator`` для Шага 4."""
    raw = (markdown_text or "").strip()
    if not raw:
        return PipelineIssuesSummary()

    lint_issues = lint_markdown_report(raw)
    parsed = parse_markdown(raw)
    doc = parsed.document
    if options is not None:
        doc.options = options
    val_issues = validate_report(
        doc,
        assets={},
        options=options or doc.options,
        raw_markdown=raw,
        doc_type=doc_type,
    )
    if ignore_empty_slots:
        val_issues = [
            v
            for v in val_issues
            if not v.message.startswith("Не заполнен слот ")
        ]
    return PipelineIssuesSummary(
        lint_issues=lint_issues,
        validation_issues=val_issues,
    )


def extract_chapters_from_plan(plan_text: str) -> list[str]:
    """Извлечь список разделов/глав из утверждённого плана Шага 2 для комбобокса Шага 3."""
    if not (plan_text or "").strip():
        return []
    chapters: list[str] = []
    seen: set[str] = set()
    for raw_line in plan_text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        # Markdown-заголовки: ## 1 ..., ## ВВЕДЕНИЕ, ### 1.1 ...
        m_md = re.match(r"^#{1,3}\s+(.+?)\s*$", line)
        if m_md:
            cand = re.sub(r"\s*\{#[A-Za-z0-9_-]+\}\s*$", "", m_md.group(1)).strip()
            if cand and cand.lower() not in seen:
                seen.add(cand.lower())
                chapters.append(cand)
            continue
        # Нумерованные верхние пункты плана: "1. Введение", "2. Глава 1 ...", "- ВВЕДЕНИЕ"
        m_num = re.match(r"^(?:\d+[.)]|[-–—•*])\s+(?:\*\*)?([^*\n]{3,90}?)(?:\*\*)?(?:\s*\{#[^}]+\})?(?:\s*[—–-]\s+.*)?$", line)
        if m_num:
            cand = m_num.group(1).strip(" .:;*")
            # Отсеиваем слишком глубокие подпункты (1.1.1) и служебные маркеры рисунков/таблиц
            if (
                cand
                and not re.match(r"^(?:Рисунок|Таблица|Листинг|Формула|Метка)\b", cand, re.IGNORECASE)
                and cand.lower() not in seen
            ):
                seen.add(cand.lower())
                chapters.append(cand)
    return chapters[:24]


def _normalize_heading_key(heading_line: str) -> str:
    clean = re.sub(r"^#{1,6}\s+", "", heading_line.strip())
    clean = re.sub(r"\s*\{#[A-Za-z0-9_-]+\}\s*$", "", clean)
    clean = re.sub(r"^\d+(?:\.\d+)*\.?\s+", "", clean)
    return " ".join(clean.lower().split())


def replace_section_in_markdown(
    markdown_text: str,
    new_section_md: str,
) -> tuple[str, bool]:
    """Заменить совпадающий раздел в тексте отчёта либо добавить в конец.

    Возвращает ``(updated_markdown, was_replaced)``.
    """
    new_clean = (new_section_md or "").strip()
    if not new_clean:
        return markdown_text, False

    existing = markdown_text or ""
    if not existing.strip():
        return new_clean + "\n", False

    new_lines = new_clean.splitlines()
    first_heading_idx = next(
        (i for i, ln in enumerate(new_lines) if re.match(r"^#{1,4}\s+\S+", ln.strip())),
        None,
    )
    if first_heading_idx is None:
        return f"{existing.rstrip()}\n\n{new_clean}\n", False

    target_hdr = new_lines[first_heading_idx].strip()
    target_level = len(target_hdr) - len(target_hdr.lstrip("#"))
    target_key = _normalize_heading_key(target_hdr)
    if not target_key:
        return f"{existing.rstrip()}\n\n{new_clean}\n", False

    lines = existing.splitlines()
    match_start: int | None = None
    in_fence = False
    for idx, ln in enumerate(lines):
        stripped = ln.strip()
        if stripped.startswith("```"):
            in_fence = not in_fence
            continue
        if in_fence:
            continue
        m = re.match(r"^(#{1,4})\s+\S+", stripped)
        if m and _normalize_heading_key(stripped) == target_key:
            match_start = idx
            target_level = len(m.group(1))
            break

    if match_start is None:
        return f"{existing.rstrip()}\n\n{new_clean}\n", False

    match_end = len(lines)
    in_fence = False
    for idx in range(match_start + 1, len(lines)):
        stripped = lines[idx].strip()
        if stripped.startswith("```"):
            in_fence = not in_fence
            continue
        if in_fence:
            continue
        m = re.match(r"^(#{1,4})\s+\S+", stripped)
        if m and len(m.group(1)) <= target_level:
            match_end = idx
            break

    before = "\n".join(lines[:match_start]).rstrip()
    after = "\n".join(lines[match_end:]).lstrip("\n")
    chunks = [c for c in (before, new_clean, after) if c]
    return "\n\n".join(chunks).rstrip() + "\n", True


def _work_header_lines(params: PipelineParams) -> list[str]:
    p = params.prompt_params
    spec = get_doc_type_spec(p.doc_type)
    role_phrase = _doc_role_phrase(p)
    lines = [
        f"Тип работы: {spec.name} ({role_phrase}).",
    ]
    if params.profile_name.strip():
        lines.append(f"Профиль оформления: {params.profile_name.strip()}.")
    if p.discipline.strip():
        lines.append(f"Дисциплина: «{p.discipline.strip()}».")
    if p.topic.strip():
        lines.append(f"Тема работы: «{p.topic.strip()}».")
    if p.variant.strip():
        lines.append(f"Вариант: {p.variant.strip()}.")
    if spec.show_work_number and p.work_number.strip():
        lines.append(f"Номер работы: {p.work_number.strip()}.")
    return lines


def build_pipeline_step_prompt(
    step: int,
    params: PipelineParams,
    *,
    markdown_text: str = "",
    options: ReportOptions | None = None,
) -> str:
    """Сформировать системный промт для шага 1..4 пошагового мастера (U5)."""
    if step not in (1, 2, 3, 4):
        raise ValueError(f"Шаг пайплайна должен быть 1..4, получено: {step}")

    p = params.prompt_params
    spec = get_doc_type_spec(p.doc_type)
    dash = p.caption_dash if p.caption_dash in ("–", "—") else "–"
    refs_title = _display_refs_title(p.references_title)
    (tbl_1, _tbl_next, _tbl_k, lst_1, _lst_next, _lst_k, fig_1, fig_note, frm_fmt, _frm_1) = (
        _numbering_tokens(p.numbering_mode, p.work_number or "1")
    )

    header = _work_header_lines(params)

    # --- ШАГ 1: Уточнение требований ---
    if step == 1:
        out = [
            "Ты работаешь как научный редактор и инженер-наставник ГУАП в пошаговом режиме (Шаг 1 из 4: Уточнение требований).",
            *header,
            "",
            "СТРОГОЕ ОГРАНИЧЕНИЕ ШАГА 1:",
            "1. НЕ пиши сейчас текст отчёта, разделы или черновик целиком.",
            "2. Проанализируй тему, тип работы, требования методички и приложенные исходники (если они переданы).",
            "3. Задай студенту 5–8 конкретных, коротких и пронумерованных уточняющих вопросов, которые критически важны для точного написания работы:",
            "   - архитектура / стек / алгоритмы / исходные файлы (какие реальные модули и результаты экспериментов есть);",
            "   - обязательные разделы методички, состав таблиц, графиков, скриншотов и приложений;",
            "   - глубина теоретической части, требования к списку источников (ГОСТ Р 7.0.100-2018) и выводам.",
            "4. Если какие-то требования из задания противоречивы или неполны — явно укажи на это в вопросах.",
            f"5. {_guap_brand_rule()}",
        ]
        if p.requirements.strip():
            out += ["", "ТРЕБОВАНИЯ МЕТОДИЧКИ / ЗАДАНИЕ:", p.requirements.strip()]
        if params.extra_instructions.strip():
            out += ["", "ДОПОЛНИТЕЛЬНЫЕ ПОЖЕЛАНИЯ:", params.extra_instructions.strip()]
        out += [
            "",
            "Выдай ТОЛЬКО нумерованный список из 5–8 уточняющих вопросов (без написания самого отчёта).",
        ]
        return "\n".join(out)

    # --- ШАГ 2: Утверждение плана структуры ---
    if step == 2:
        default_sections = (
            ", ".join(spec.prompt_sections)
            if spec.prompt_sections
            else "Введение, основные разделы, Заключение / Выводы"
        )
        out = [
            "Ты работаешь в пошаговом режиме подготовки отчёта ГУАП (Шаг 2 из 4: Утверждение плана структуры).",
            *header,
            "",
            "ЗАДАЧА ШАГА 2 (НЕ пиши полный текст разделов!):",
            f"1. Составь детальный план структуры документа с учётом типа работы «{spec.name}» (ориентир разделов: {default_sections}).",
            "2. Для каждого раздела и подраздела укажи:",
            "   - точный заголовок формата `## N Название`, `### N.M Название`, `#### N.M.K Название` (без точки в конце) и предложенную метку `{#id}`;",
            "   - 2–3 тезиса о том, что войдёт в раздел (без написания полного текста);",
            "   - список планируемых таблиц, рисунков/блок-схем, листингов (включая срезы файлов `:start-end`), формул и приложений с их именованными метками `{#id}`.",
            f"3. {_cross_ref_rule()}",
            f"4. {_guap_brand_rule()}",
        ]
        if spec.min_references > 0:
            out.append(
                f"5. Предусмотри раздел `## {refs_title}` (не менее {spec.min_references} источников по ГОСТ Р 7.0.100-2018)."
            )
        if params.step1_answers.strip():
            out += ["", "ОТВЕТЫ СТУДЕНТА НА ВОПРОСЫ ШАГА 1:", params.step1_answers.strip()]
        if p.requirements.strip():
            out += ["", "ТРЕБОВАНИЯ МЕТОДИЧКИ / ЗАДАНИЕ:", p.requirements.strip()]
        out += [
            "",
            "Выдай ТОЛЬКО структурированный план с метками `{#id}` и списком планируемых объектов — без полного текста глав.",
        ]
        return "\n".join(out)

    # --- ШАГ 3: Генерация по главам + авто-сводка Handoff ---
    if step == 3:
        target = params.target_chapter.strip() or p.target_section.strip() or (
            spec.prompt_sections[0] if spec.prompt_sections else "Раздел 1"
        )
        handoff = extract_handoff_summary(
            markdown_text, max_chars=params.handoff_max_chars
        )
        handoff_text = handoff.to_prompt_text(max_chars=params.handoff_max_chars)

        rules = [
            f"Выдай ТОЛЬКО готовый Markdown для раздела «{target}» (без вступительных реплик и без переписывания уже готовых глав).",
            "Строго согласуй терминологию, обозначения и стиль с контекстом уже написанного текста (Handoff ниже); НЕ повторяй уже описанные фрагменты.",
            "Заголовки без точки в конце: `## N Название`, `### N.M Название`, `#### N.M.K Название`. Структурные элементы (`## РЕФЕРАТ`, `## ВВЕДЕНИЕ`, `## ЗАКЛЮЧЕНИЕ`, `## ПРИЛОЖЕНИЕ А`) — прописными.",
            "Научный стиль строго от 3-го лица (без «я», «мы»), без жирного `**` и обратных кавычек для обычных слов в абзацах, без `---` и эмодзи.",
            f"Таблицы: `Таблица {tbl_1} {dash} Название {{#tbl_...}}` над таблицей, ссылка `[табл:...]` до таблицы; снизу при необходимости `Источник: ...` или `Примечание {dash} Текст.`.",
            f"Листинги: `Листинг {lst_1} {dash} Название {{#lst_...}}` над блоком кода или срезом `[ВСТАВИТЬ ТЕКСТ ФАЙЛА путь:start-end]`, ссылка `[лист:...]` до листинга.",
            f"Рисунки: `[ВСТАВИТЬ СКРИНШОТ — Рисунок {fig_1}]`, `*Что должно быть на скриншоте:* ...`, опционально `Подрисуночный текст: 1 {dash} ...`, `Рисунок {fig_1} {dash} Название {{#fig_...}}`. {fig_note}",
            f"Формулы LaTeX: инлайн `$...$`, выносные `$$...$$ {{#eq_...}}` (или с номером `{frm_fmt}`).",
            _cross_ref_rule(),
            _guap_brand_rule(),
        ]
        if p.include_diagrams:
            rules.append(_diagram_rule(dash))

        out = [
            "Ты работаешь в пошаговом режиме подготовки отчёта ГУАП (Шаг 3 из 4: Генерация главы с контекстом Handoff).",
            *header,
            f"ЦЕЛЕВАЯ ГЛАВА / РАЗДЕЛ (пиши ТОЛЬКО его): «{target}».",
        ]
        if params.approved_plan.strip():
            out += ["", "УТВЕРЖДЁННЫЙ ПЛАН СТРУКТУРЫ (ИЗ ШАГА 2):", params.approved_plan.strip()]
        out += ["", "КОНТЕКСТ УЖЕ НАПИСАННОГО ТЕКСТА (АВТО-СВОДКА HANDOFF):", handoff_text]
        out += ["", "ПРАВИЛА РАЗМЕТКИ GostGUAP Report v2.1:"]
        out += [f"{i}. {r}" for i, r in enumerate(rules, 1)]
        if p.requirements.strip():
            out += ["", "ТРЕБОВАНИЯ МЕТОДИЧКИ / ЗАДАНИЕ:", p.requirements.strip()]
        out += ["", f"Выдай сразу чистый Markdown-текст раздела «{target}»."]
        return "\n".join(out)

    # --- ШАГ 4: Самопроверка по чеклисту линтера ГОСТ ---
    issues_summary = collect_pipeline_issues(
        markdown_text,
        doc_type=p.doc_type,
        options=options,
    )
    issues_block = issues_summary.to_prompt_text()

    out = [
        "Ты работаешь как строгий ГОСТ-корректор ГУАП (Шаг 4 из 4: Самопроверка и точечная вычитка отчёта).",
        *header,
        "",
        f"РЕЗУЛЬТАТЫ АВТОМАТИЧЕСКОЙ ПРОВЕРКИ ТЕКУЩЕГО ТЕКСТА (замечаний: {issues_summary.total_count}):",
        issues_block,
        "",
        "ПРАВИЛА ТОЧЕЧНОЙ ВЫЧИТКИ И ИСПРАВЛЕНИЯ:",
        "1. Исправь ВСЕ перечисленные выше замечания линтера и валидатора ГОСТ.",
        "2. Обязательно проверь: отсутствие 1-го лица («я», «мы», «мной», «нами»), тавтологий, битых/несовпадающих кросс-ссылок `[рис:id]` / `[табл:id]` / `[лист:id]` / `[форм:id]` / `[прил:id]` / `[разд:id]`, висячих предлогов и типографики.",
        f"3. {_guap_brand_rule()}",
        "4. КРИТИЧНО: НЕ удаляй и НЕ переименовывай существующие слоты `[ВСТАВИТЬ СКРИНШОТ ...]`, `[ВСТАВИТЬ ТЕКСТ ФАЙЛА ...]`, `[ВСТАВИТЬ ТАБЛИЦУ ...]`, блоки ```` ```gost-flow ````, ```` ```mermaid ````, токен `[АВТОСТАТИСТИКА РЕФЕРАТА]`, метки `{#id}` и кодовые блоки (кроме починки явно битых ссылок).",
        "5. Сохрани общую структуру заголовков и нумерацию. Не добавляй лишних вступлений и пояснений вне текста отчёта.",
        "",
        "Выдай исправленный чистый Markdown-текст (или, если исправляется отдельный фрагмент, весь актуальный документ без порчи слотов).",
    ]
    return "\n".join(out)
