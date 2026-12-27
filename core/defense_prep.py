"""Модуль подготовки к защите (N1): речь по слайдам и вопросы комиссии (без PySide6).

Работает 100% офлайн:
- формирует структурированный промт для любого внешнего чата;
- детерминированно разбирает ответ с маркерами ``[Слайд N]`` и блоком вопросов;
- переносит реплики речи прямо в ``SlideSpec.speaker_notes``;
- строит мгновенный офлайн-каркас речи и вопросов без ИИ.

При настроенном BYOK API (включая локальные Ollama / LM Studio) позволяет
вызвать модель через ``core.ai_client.generate_report_markdown``.
"""

from __future__ import annotations

from dataclasses import dataclass, field
import re
import threading
from typing import Any, Mapping

from core.ai_client import AIConfig, AIError, generate_report_markdown
from core.doc_types import DocExtraMeta, get_doc_type_spec, parse_extra_meta
from core.models import ReportDocument, TitleData
from core.pptx_builder import PresentationSpec
from core.pptx_extractor import extract_markdown_from_report_document

ALLOWED_DURATIONS: tuple[int, ...] = (3, 5, 7)
MIN_QUESTIONS = 10
MAX_QUESTIONS = 15
DEFAULT_DURATION_MIN = 5
DEFAULT_QUESTION_COUNT = 12

_WORDS_PER_MINUTE = 130
_DURATION_WORD_RANGES: dict[int, str] = {
    3: "360–420 слов",
    5: "600–750 слов",
    7: "850–1000 слов",
}

_SLIDE_MARKER_RE = re.compile(
    r"(?:^|\n)\s*(?:#{1,4}\s*)?(?:\*{1,2})?\[?\s*(?:Слайд|Slide)\s+(\d+)\s*\]?(?:\*{1,2})?"
    r"(?:\s*\(([^)\n]{1,40})\))?\s*[:–—-]?\s*",
    re.IGNORECASE,
)

_QUESTIONS_SECTION_RE = re.compile(
    r"(?:^|\n)\s*(?:#{1,4}\s*)?(?:\*{1,2})?\s*(?:БЛОК\s*2[.:\s-]*)?"
    r"(?:ВОПРОСЫ\s+КОМИССИИ(?:\s+И\s+ОТВЕТЫ)?|ПРЕДПОЛАГАЕМЫЕ\s+ВОПРОСЫ(?:\s+И\s+ОТВЕТЫ)?|"
    r"ВОЗМОЖНЫЕ\s+ВОПРОСЫ(?:\s+И\s+ОТВЕТЫ)?|КОНТРОЛЬНЫЕ\s+ВОПРОСЫ(?:\s+И\s+ОТВЕТЫ)?|"
    r"COMMISSION\s+QUESTIONS(?:\s+AND\s+ANSWERS)?)\s*(?:\*{1,2})?\s*[:.]?\s*",
    re.IGNORECASE,
)

_SPEECH_SECTION_RE = re.compile(
    r"(?:^|\n)\s*(?:#{1,4}\s*)?(?:\*{1,2})?\s*(?:БЛОК\s*1[.:\s-]*)?"
    r"(?:ЗАЩИТНАЯ\s+РЕЧЬ(?:\s+С\s+ПРИВЯЗКОЙ\s+К\s+СЛАЙДАМ)?|ТЕКСТ\s+ВЫСТУПЛЕНИЯ|РЕЧЬ\s+ДОКЛАДЧИКА)\s*(?:\*{1,2})?\s*[:.]?\s*",
    re.IGNORECASE,
)

_QA_BLOCK_RE = re.compile(
    r"(?:^|\n)\s*(?:[-*•]\s*)?(?:\*{1,2})?(?:(?:Вопрос|Q)\s*)?(\d{1,2})\s*[.)]\s*"
    r"(?:\*{0,2})\s*(?:Вопрос\s*[:–—-]\s*|Q\s*[:–—-]\s*)?",
    re.IGNORECASE,
)

_ANSWER_SPLIT_RE = re.compile(
    r"(?:\n|\s+)(?:\*{1,2})?(?:Ответ|A)(?:\*{1,2})?\s*[:–—-]\s*",
    re.IGNORECASE,
)


@dataclass
class DefenseQA:
    """Один вопрос комиссии и краткий уверенный ответ."""

    question: str
    answer: str


@dataclass
class DefensePrepResult:
    """Результат разбора или офлайн-генерации материалов к защите."""

    raw_text: str
    full_speech: str = ""
    speech_by_slide: dict[int, str] = field(default_factory=dict)
    qa_list: list[DefenseQA] = field(default_factory=list)


def _normalize_duration(duration_min: int) -> int:
    val = int(duration_min)
    if val in ALLOWED_DURATIONS:
        return val
    return min(ALLOWED_DURATIONS, key=lambda d: abs(d - val))


def _normalize_question_count(question_count: int) -> int:
    return max(MIN_QUESTIONS, min(MAX_QUESTIONS, int(question_count)))


def _resolve_defense_tone(doc_type: str, defense_tone: str) -> str:
    raw = (defense_tone or "auto").strip().lower()
    if raw and raw != "auto":
        return raw
    if doc_type == "vkr":
        return "выпускной квалификационной работы (ВКР, государственная экзаменационная комиссия)"
    if doc_type == "coursework":
        return "курсовой работы / проекта"
    if doc_type == "practice_work":
        return "практической работы"
    return "лабораторной работы"


def _slide_summary_lines(spec: PresentationSpec) -> str:
    lines: list[str] = []
    for idx, slide in enumerate(spec.slides, start=1):
        title = (slide.title or spec.config.title or slide.kind).strip()
        details: list[str] = []
        if slide.goal_text.strip():
            details.append(f"цель: {slide.goal_text.strip()[:140]}")
        if slide.tasks:
            details.append("задачи: " + "; ".join(t.strip()[:70] for t in slide.tasks[:4] if t.strip()))
        if slide.bullets:
            details.append("тезисы: " + "; ".join(b.strip()[:70] for b in slide.bullets[:4] if b.strip()))
        if slide.table_caption.strip():
            details.append(f"таблица: {slide.table_caption.strip()[:90]}")
        if slide.image_caption.strip():
            details.append(f"иллюстрация: {slide.image_caption.strip()[:90]}")
        detail_str = f" — {' | '.join(details)}" if details else ""
        lines.append(f"{idx}. [{slide.kind}] {title}{detail_str}")
    return "\n".join(lines)


def build_defense_prep_prompt(
    source: ReportDocument | str,
    title_data: TitleData | None = None,
    extra_meta: DocExtraMeta | Mapping[str, Any] | None = None,
    spec: PresentationSpec | None = None,
    *,
    doc_type: str = "lab",
    duration_min: int = DEFAULT_DURATION_MIN,
    question_count: int = DEFAULT_QUESTION_COUNT,
    defense_tone: str = "auto",
    max_source_chars: int = 14000,
) -> str:
    """Сформировать системный/пользовательский промт для подготовки речи и вопросов комиссии."""
    td = title_data or TitleData()
    extra = parse_extra_meta(extra_meta)
    eff_doc_type = source.doc_type if isinstance(source, ReportDocument) else doc_type
    eff_duration = _normalize_duration(duration_min)
    eff_questions = _normalize_question_count(question_count)
    word_range = _DURATION_WORD_RANGES[eff_duration]
    tone_label = _resolve_defense_tone(eff_doc_type, defense_tone)
    doc_label = get_doc_type_spec(eff_doc_type).name

    if isinstance(source, ReportDocument):
        report_text = extract_markdown_from_report_document(source)
    else:
        report_text = str(source or "")
    report_text = report_text.strip()
    if len(report_text) > max_source_chars:
        report_text = report_text[:max_source_chars].rstrip() + "\n\n[...текст отчёта сокращён по лимиту промта...]"

    slide_count = len(spec.slides) if spec and spec.slides else 0
    slides_block = _slide_summary_lines(spec) if spec and spec.slides else "Слайды ещё не сформированы."
    per_slide_sec = max(15, round((eff_duration * 60) / max(1, slide_count))) if slide_count else 30

    meta_lines = [
        f"- Тип работы: {doc_label}",
        f"- Тема: {td.work_title or 'не указана'}",
        f"- Автор: {td.student_name or 'студент'}, группа: {td.student_group or '—'}",
        f"- Дисциплина: {td.course_name or '—'}",
        f"- Руководитель: {td.teacher_name or '—'}",
    ]
    if extra.vkr_goal.strip():
        meta_lines.append(f"- Цель (из бланка): {extra.vkr_goal.strip()}")
    if extra.vkr_tasks.strip():
        meta_lines.append(f"- Задачи (из бланка): {extra.vkr_tasks.strip()}")

    prompt = f"""Ты — опытный академический консультант ГУАП. Помоги студенту подготовиться к защите {tone_label}.

### Входные данные о работе
{chr(10).join(meta_lines)}

### Структура презентации ({slide_count} слайдов, ~{per_slide_sec} сек. на слайд)
{slides_block}

### Требования к ответу
Сформируй строго **2 структурированных блока** на русском языке в академическом, но живом устном стиле (без воды, канцелярита и выдуманных фактов).

#### БЛОК 1. ЗАЩИТНАЯ РЕЧЬ С ПРИВЯЗКОЙ К СЛАЙДАМ
- Целевая длительность выступления: **{eff_duration} мин** (примерно **{word_range}**).
- Для каждого слайда презентации используй точный маркер в начале абзаца:
  `[Слайд 1] (0:00–0:25)`
  `[Слайд 2] (0:25–0:55)`
  ... и так далее до `[Слайд {max(1, slide_count)}]`.
- Речь должна связно перетекать между слайдами, опираться на реальные цифры, методы, таблицы и рисунки из отчёта и соответствовать культуре выступлений ГУАП.

#### БЛОК 2. ВОПРОСЫ КОМИССИИ И ОТВЕТЫ
- Составь ровно **{eff_questions}** конкретных технических, методических и практических вопросов именно по этой работе (без шаблонных общих фраз).
- Формат каждого пункта строго:
  1. Вопрос: <формулировка вопроса>
     Ответ: <краткий уверенный ответ с опорой на факты и цифры из отчёта>

### Текст отчёта (фрагмент)
{report_text or "(текст отчёта пуст — опирайся на структуру слайдов и метаданные)"}
"""
    return prompt.strip()


def _parse_qa_block(text: str) -> list[DefenseQA]:
    if not text or not text.strip():
        return []
    matches = list(_QA_BLOCK_RE.finditer(text))
    items: list[DefenseQA] = []

    if matches:
        for i, m in enumerate(matches):
            start = m.end()
            end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
            chunk = text[start:end].strip()
            if not chunk:
                continue
            parts = _ANSWER_SPLIT_RE.split(chunk, maxsplit=1)
            q = re.sub(r"\*{1,2}", "", parts[0]).strip().strip("–—- ")
            a = re.sub(r"\*{1,2}", "", parts[1]).strip() if len(parts) > 1 else ""
            if q:
                items.append(DefenseQA(question=q, answer=a))
        return items

    # Резервный разбор пар строк «Вопрос: ... / Ответ: ...»
    for block in re.split(r"\n\s*\n", text.strip()):
        if re.search(r"(?:Вопрос|Q)\s*:", block, re.IGNORECASE):
            parts = _ANSWER_SPLIT_RE.split(block, maxsplit=1)
            q = re.sub(r"^\s*(?:[-*•]\s*)?(?:\*{1,2})?(?:Вопрос|Q)\s*:\s*", "", parts[0], flags=re.IGNORECASE).strip()
            a = re.sub(r"\*{1,2}", "", parts[1]).strip() if len(parts) > 1 else ""
            if q:
                items.append(DefenseQA(question=q, answer=a))
    return items


def parse_defense_prep_response(text: str) -> DefensePrepResult:
    """Детерминированно разобрать ответ (от BYOK API или из внешнего чата)."""
    raw = (text or "").replace("\r\n", "\n").strip()
    if not raw:
        return DefensePrepResult(raw_text="")

    # Делим ответ на блок речи и блок вопросов комиссии
    q_match = _QUESTIONS_SECTION_RE.search(raw)
    if q_match is not None:
        speech_raw = raw[: q_match.start()].strip()
        qa_raw = raw[q_match.end() :].strip()
    else:
        speech_raw = raw
        qa_raw = ""

    speech_raw = _SPEECH_SECTION_RE.sub("\n", speech_raw, count=1).strip()

    speech_by_slide: dict[int, str] = {}
    markers = list(_SLIDE_MARKER_RE.finditer(speech_raw))
    if markers:
        for i, m in enumerate(markers):
            idx = int(m.group(1))
            timing = (m.group(2) or "").strip()
            start = m.end()
            end = markers[i + 1].start() if i + 1 < len(markers) else len(speech_raw)
            body = speech_raw[start:end].strip()
            if not body:
                continue
            fragment = f"({timing}) {body}" if timing else body
            if idx in speech_by_slide:
                speech_by_slide[idx] = f"{speech_by_slide[idx]}\n\n{fragment}"
            else:
                speech_by_slide[idx] = fragment
        full_speech = "\n\n".join(
            f"[Слайд {k}] {speech_by_slide[k]}" for k in sorted(speech_by_slide)
        )
    else:
        full_speech = speech_raw

    qa_list = _parse_qa_block(qa_raw)
    return DefensePrepResult(
        raw_text=raw,
        full_speech=full_speech,
        speech_by_slide=speech_by_slide,
        qa_list=qa_list,
    )


def apply_speech_to_speaker_notes(
    spec: PresentationSpec,
    speech_by_slide: Mapping[int, str],
) -> int:
    """Записать реплики речи по номерам слайдов (1-based) в ``SlideSpec.speaker_notes``."""
    updated = 0
    total = len(spec.slides)
    for raw_idx, text in speech_by_slide.items():
        try:
            idx = int(raw_idx)
        except (TypeError, ValueError):
            continue
        if 1 <= idx <= total:
            cleaned = str(text or "").strip()
            if cleaned:
                spec.slides[idx - 1].speaker_notes = cleaned
                updated += 1
    return updated


def _format_mmss(total_sec: int) -> str:
    m, s = divmod(max(0, int(total_sec)), 60)
    return f"{m}:{s:02d}"


def build_offline_defense_draft(
    spec: PresentationSpec,
    title_data: TitleData | None = None,
    *,
    duration_min: int = DEFAULT_DURATION_MIN,
    question_count: int = DEFAULT_QUESTION_COUNT,
) -> DefensePrepResult:
    """Сформировать мгновенную офлайн-заготовку речи по слайдам и типовых вопросов комиссии."""
    td = title_data or TitleData()
    eff_duration = _normalize_duration(duration_min)
    eff_questions = _normalize_question_count(question_count)
    n_slides = max(1, len(spec.slides))
    per_slide = max(15, round((eff_duration * 60) / n_slides))

    topic = (td.work_title or spec.config.title or "данная работа").strip()
    author = (td.student_name or "").strip()
    group = (td.student_group or "").strip()

    speech_by_slide: dict[int, str] = {}
    speech_lines: list[str] = []
    for idx, slide in enumerate(spec.slides, start=1):
        t_start = _format_mmss((idx - 1) * per_slide)
        t_end = _format_mmss(min(eff_duration * 60, idx * per_slide))
        stitle = (slide.title or topic).strip()

        if slide.kind == "title":
            who = f", выполнил студент {author}" if author else ""
            grp = f" группы {group}" if group else ""
            body = (
                f"Здравствуйте, уважаемая комиссия! Вашему вниманию представляется "
                f"работа на тему «{topic}»{who}{grp}."
            )
        elif slide.kind == "goal_tasks":
            goal = slide.goal_text.strip() or topic
            tasks_part = ""
            if slide.tasks:
                tasks_part = " Для достижения цели решены следующие задачи: " + "; ".join(
                    t.rstrip(".") for t in slide.tasks[:4]
                ) + "."
            body = f"Целью работы является: {goal.rstrip('.')}.{tasks_part}"
        elif slide.kind == "table":
            cap = slide.table_caption.strip() or stitle
            body = (
                f"На данном слайде представлена таблица «{cap}». "
                f"Приведённые значения позволяют сравнить ключевые показатели и подтвердить корректность расчётов."
            )
        elif slide.kind in ("figure", "diagram"):
            cap = slide.image_caption.strip() or stitle
            body = (
                f"На слайде показан материал «{cap}». "
                f"Поясните основные элементы схемы или тренды графика и их связь с результатами работы."
            )
        elif slide.kind == "closing":
            body = "Благодарю за внимание! Готов ответить на ваши вопросы."
        else:
            if slide.bullets:
                pts = "; ".join(b.rstrip(".") for b in slide.bullets[:3])
                body = f"Перейдём к разделу «{stitle}». Основные положения: {pts}."
            else:
                body = f"На этом слайде раскрывается раздел «{stitle}». Кратко озвучьте главный результат."

        speech_by_slide[idx] = f"({t_start}–{t_end}) {body}"
        speech_lines.append(f"[Слайд {idx}] ({t_start}–{t_end})\n{body}")

    base_qa = [
        DefenseQA(
            question=f"В чём заключается актуальность и практическая ценность темы «{topic}»?",
            answer="Опишите конкретную проблему предметной области и измеримый эффект от предложенного решения.",
        ),
        DefenseQA(
            question="Какие альтернативные методы или аналоги были рассмотрены перед выбором решения?",
            answer="Назовите 2–3 аналога и аргументируйте выбор по критериям точности, простоты и ограничений.",
        ),
        DefenseQA(
            question="Какие исходные данные и допущения использовались в расчётах и экспериментах?",
            answer="Уточните объём выборки, тестовую среду, версии инструментов и принятые ограничения.",
        ),
        DefenseQA(
            question="Как проверялась корректность и воспроизводимость полученных результатов?",
            answer="Перечислите тестовые сценарии, контрольные примеры, метрики качества и результаты верификации.",
        ),
        DefenseQA(
            question="Какие узкие места или ограничения имеет разработанное решение?",
            answer="Честно обозначьте границы применимости (производительность, объём данных, допущения модели).",
        ),
        DefenseQA(
            question="Каков ваш личный вклад в выполнение представленной работы?",
            answer="Чётко разделите собственные реализации/расчёты и использованные готовые библиотеки.",
        ),
        DefenseQA(
            question="Какие численные показатели подтверждают достижение поставленной цели?",
            answer="Сошлитесь на конкретную таблицу и график из отчёта, назвав абсолютные и относительные значения.",
        ),
        DefenseQA(
            question="Как можно развить и масштабировать результаты работы в дальнейшем?",
            answer="Назовите 2–3 конкретных направления: оптимизация, расширение набора данных, интеграция или внедрение.",
        ),
        DefenseQA(
            question="Почему выбрана именно такая архитектура / структура алгоритма?",
            answer="Поясните разделение модулей, ключевые потоки данных и преимущества выбранной декомпозиции.",
        ),
        DefenseQA(
            question="Какие риски или ошибки чаще всего возникают при эксплуатации решения?",
            answer="Опишите типовые нештатные ситуации и способы их обработки в реализации.",
        ),
        DefenseQA(
            question="Соответствуют ли полученные результаты требованиям задания и стандартов ГУАП/ГОСТ?",
            answer="Подтвердите выполнение всех пунктов задания и наличие проверяющих тестов / нормоконтроля.",
        ),
        DefenseQA(
            question="Какой объём ресурсов (время, память, трудозатраты) требуется для работы решения?",
            answer="Приведите измеренные оценки времени выполнения и потребления ресурсов на контрольном запуске.",
        ),
        DefenseQA(
            question="Каким образом обеспечивается безопасность и корректность входных данных?",
            answer="Укажите реализованную валидацию входов, обработку исключений и защиту от некорректных форматов.",
        ),
        DefenseQA(
            question="Можно ли воспроизвести эксперимент без подключения к сети интернет?",
            answer="Подтвердите локальную воспроизводимость и список необходимых локальных зависимостей.",
        ),
        DefenseQA(
            question="Какая задача оказалась наиболее трудоёмкой в ходе выполнения работы и как вы её решили?",
            answer="Кратко опишите техническую сложность, причину и применённое инженерное решение.",
        ),
    ]
    qa_list = base_qa[:eff_questions]

    raw = format_defense_prep_markdown(
        DefensePrepResult(
            raw_text="",
            full_speech="\n\n".join(speech_lines),
            speech_by_slide=speech_by_slide,
            qa_list=qa_list,
        ),
        spec,
        td,
    )
    return DefensePrepResult(
        raw_text=raw,
        full_speech="\n\n".join(speech_lines),
        speech_by_slide=speech_by_slide,
        qa_list=qa_list,
    )


def format_defense_prep_markdown(
    result: DefensePrepResult,
    spec: PresentationSpec | None = None,
    title_data: TitleData | None = None,
) -> str:
    """Сформировать аккуратный Markdown-файл с речью по слайдам и вопросами комиссии."""
    topic = (
        (title_data.work_title if title_data else "")
        or (spec.config.title if spec else "")
        or "Подготовка к защите"
    ).strip()
    parts: list[str] = [f"# Подготовка к защите: {topic}", ""]
    parts.append("## Блок 1. Защитная речь с привязкой к слайдам")
    parts.append("")
    if result.speech_by_slide:
        for idx in sorted(result.speech_by_slide):
            parts.append(f"[Слайд {idx}] {result.speech_by_slide[idx]}")
            parts.append("")
    elif result.full_speech.strip():
        parts.append(result.full_speech.strip())
        parts.append("")
    else:
        parts.append("(Речь ещё не сформирована.)")
        parts.append("")

    parts.append("## Блок 2. Вопросы комиссии и ответы")
    parts.append("")
    if result.qa_list:
        for idx, qa in enumerate(result.qa_list, start=1):
            parts.append(f"{idx}. Вопрос: {qa.question}")
            if qa.answer:
                parts.append(f"   Ответ: {qa.answer}")
            parts.append("")
    else:
        parts.append("(Вопросы ещё не сформированы.)")
        parts.append("")

    return "\n".join(parts).strip() + "\n"


def generate_defense_prep_via_ai(
    config: AIConfig,
    prompt: str,
    cancel_event: threading.Event | None = None,
    *,
    max_tokens: int = 3200,
) -> DefensePrepResult:
    """Выполнить генерацию речи и вопросов через настроенный BYOK API (``core.ai_client``)."""
    if not config.is_ready():
        raise AIError("ИИ-подключение не настроено. Используйте офлайн-промт или настройте API.")
    system_prompt = (
        "Ты — академический консультант ГУАП. Отвечай строго в двух блоках: "
        "«БЛОК 1. ЗАЩИТНАЯ РЕЧЬ С ПРИВЯЗКОЙ К СЛАЙДАМ» с маркерами [Слайд N] и "
        "«БЛОК 2. ВОПРОСЫ КОМИССИИ И ОТВЕТЫ» с нумерованными парами Вопрос:/Ответ:."
    )
    gen = generate_report_markdown(
        config,
        system_prompt=system_prompt,
        user_message=prompt,
        cancel_event=cancel_event,
        max_tokens=max_tokens,
    )
    return parse_defense_prep_response(gen.markdown)
