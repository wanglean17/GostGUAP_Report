"""Пакетная генерация серии проектов .gostrep на семестр (N14, строго без PySide6)."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
import re
from typing import Any, Mapping, Sequence

from core.doc_types import get_doc_type_spec, list_doc_types
from core.models import DEFAULT_PROFILE_ID, ProjectDraft, TitleData
from core.profiles import ProfileManager
from core.project_io import PROJECT_EXTENSION, save_project

_WIN_FORBIDDEN_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')
_WS_AND_SEP_RE = re.compile(r"[\s\-–—]+")
_MULTI_UNDERSCORE_RE = re.compile(r"_+")
_WIN_RESERVED_NAMES: frozenset[str] = frozenset(
    {
        "CON",
        "PRN",
        "AUX",
        "NUL",
        *(f"COM{i}" for i in range(1, 10)),
        *(f"LPT{i}" for i in range(1, 10)),
    }
)

_DOC_TYPE_FILE_PREFIX: dict[str, str] = {
    "lab": "ЛР",
    "practice_work": "ПР",
    "control_work": "КР",
    "essay": "Реферат",
    "coursework": "Курсовая",
    "internship": "Практика",
    "vkr_bachelor": "ВКР_Бак",
    "vkr_master": "ВКР_Маг",
    "vkr_spec_work": "ДР",
    "vkr_spec_project": "ДП",
}


class SemesterBatchError(ValueError):
    """Ошибка конфигурации или генерации серии проектов на семестр."""


@dataclass
class SemesterBatchConfig:
    """Параметры пакетной генерации серии проектов .gostrep на семестр."""

    title: TitleData = field(default_factory=TitleData)
    doc_type: str = "lab"
    profile_id: str = DEFAULT_PROFILE_ID
    course_name: str = ""
    start_number: int = 1
    topics: list[str] = field(default_factory=list)
    include_skeleton: bool = True
    output_dir: Path | str = "."
    overwrite: bool = False
    extra_meta: dict[str, Any] = field(default_factory=dict)


@dataclass(frozen=True)
class BatchItemPreview:
    """Предпросмотр одного будущего проекта .gostrep в серии."""

    work_number: int
    topic: str
    filename: str
    path: Path
    exists: bool = False


@dataclass
class SemesterBatchResult:
    """Результат пакетной генерации серии проектов на семестр."""

    output_dir: Path
    created: list[Path] = field(default_factory=list)
    skipped: list[Path] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)


def supported_batch_doc_types() -> list[str]:
    """Вернуть список ID отчётных типов работ с выходом .docx."""
    return [spec.id for spec in list_doc_types(output_format="docx")]


def normalize_topics(raw_topics: Sequence[str] | str) -> list[str]:
    """Очистить список тем от пустых строк и лишних пробелов."""
    if isinstance(raw_topics, str):
        lines = raw_topics.splitlines()
    else:
        lines = list(raw_topics)
    result: list[str] = []
    for item in lines:
        cleaned = " ".join(str(item or "").strip().split())
        if cleaned:
            result.append(cleaned)
    return result


def sanitize_topic_slug(topic: str, *, max_len: int = 48) -> str:
    """Преобразовать тему работы в безопасный фрагмент имени файла под Windows."""
    raw = str(topic or "").strip()
    if not raw:
        return "Тема"
    # Убираем попытки обхода путей и запрещённые символы Windows
    cleaned = raw.replace("..", " ")
    cleaned = _WIN_FORBIDDEN_RE.sub(" ", cleaned)
    cleaned = cleaned.replace("/", " ").replace("\\", " ")
    cleaned = _WS_AND_SEP_RE.sub("_", cleaned)
    cleaned = _MULTI_UNDERSCORE_RE.sub("_", cleaned).strip("._ ")
    if not cleaned:
        cleaned = "Тема"
    if len(cleaned) > max_len:
        cut = cleaned[:max_len]
        if "_" in cut and len(cut.rsplit("_", 1)[0]) >= 12:
            cut = cut.rsplit("_", 1)[0]
        cleaned = cut.strip("._ ") or "Тема"
    if cleaned.upper() in _WIN_RESERVED_NAMES:
        cleaned = f"{cleaned}_work"
    return cleaned


def build_batch_filename(
    doc_type: str,
    work_number: int,
    topic: str,
    *,
    used_names: set[str] | None = None,
) -> str:
    """Сформировать безопасное уникальное имя ``.gostrep`` для элемента серии."""
    spec = get_doc_type_spec(doc_type)
    raw_prefix = _DOC_TYPE_FILE_PREFIX.get(spec.id) or sanitize_topic_slug(
        spec.short_name, max_len=16
    )
    prefix = sanitize_topic_slug(raw_prefix, max_len=20)
    num_str = f"{work_number:02d}" if 0 <= work_number < 100 else str(work_number)
    slug = sanitize_topic_slug(topic, max_len=48)

    base_stem = f"{prefix}{num_str}_{slug}"
    if base_stem.upper() in _WIN_RESERVED_NAMES:
        base_stem = f"work_{base_stem}"

    candidate = f"{base_stem}{PROJECT_EXTENSION}"
    if used_names is not None:
        key = candidate.lower()
        if key in used_names:
            suffix_idx = 2
            while True:
                alt = f"{base_stem}_{suffix_idx}{PROJECT_EXTENSION}"
                if alt.lower() not in used_names:
                    candidate = alt
                    key = alt.lower()
                    break
                suffix_idx += 1
        used_names.add(key)
    return candidate


def build_batch_skeleton_markdown(
    doc_type: str,
    work_number: int,
    topic: str,
    course_name: str = "",
) -> str:
    """Сформировать чистый каркас ГОСТ-отчёта с подставленной темой и номером работы."""
    spec = get_doc_type_spec(doc_type)
    work_label = spec.name
    course_part = f" по дисциплине «{course_name.strip()}»" if course_name.strip() else ""
    num_part = f" № {work_number}" if spec.show_work_number else ""

    return (
        "# ВВЕДЕНИЕ\n\n"
        f"{work_label}{num_part}{course_part} посвящена теме «{topic}».\n\n"
        "Целью работы является изучение и практическое освоение методов решения поставленной задачи.\n\n"
        "## 1 Постановка задачи\n\n"
        f"В рамках работы № {work_number} требуется рассмотреть и реализовать задачу по теме «{topic}».\n\n"
        "## 2 Ход выполнения работы\n\n"
        "Опишите выбранные алгоритмы, ключевые этапы реализации и результаты проверки [1].\n\n"
        "# ЗАКЛЮЧЕНИЕ\n\n"
        f"В ходе выполнения работы № {work_number} по теме «{topic}» достигнута поставленная цель "
        "и получены требуемые результаты.\n\n"
        "# СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n\n"
        "1. ГОСТ 7.32-2017. Система стандартов по информации, библиотечному и издательскому делу. "
        "Отчёт о научно-исследовательской работе. Структура и правила оформления. – Введ. 2018-07-01. "
        "– М. : Стандартинформ, 2017. – 28 с.\n"
    )


def _ensure_safe_target_path(output_dir: Path, filename: str) -> Path:
    if not filename or "/" in filename or "\\" in filename or ".." in filename:
        raise SemesterBatchError(f"Небезопасное имя файла: {filename!r}")
    root = output_dir.resolve()
    target = (root / filename).resolve()
    if not target.is_relative_to(root):
        raise SemesterBatchError(
            f"Попытка записи за пределы целевой папки: {filename!r}"
        )
    return target


def preview_semester_batch(config: SemesterBatchConfig) -> list[BatchItemPreview]:
    """Построить список предпросмотра создаваемых файлов серии без записи на диск."""
    valid_types = set(supported_batch_doc_types())
    doc_type = (config.doc_type or "lab").strip()
    if doc_type not in valid_types:
        allowed = ", ".join(sorted(valid_types))
        raise SemesterBatchError(
            f"Неподдерживаемый тип работы для серии: «{doc_type}». Допустимые: {allowed}."
        )
    if int(config.start_number) < 1:
        raise SemesterBatchError("Начальный номер работы должен быть не меньше 1.")

    topics = normalize_topics(config.topics)
    out_dir = Path(config.output_dir)
    used_names: set[str] = set()
    items: list[BatchItemPreview] = []

    for idx, topic in enumerate(topics):
        work_num = int(config.start_number) + idx
        filename = build_batch_filename(
            doc_type, work_num, topic, used_names=used_names
        )
        target = _ensure_safe_target_path(out_dir, filename)
        items.append(
            BatchItemPreview(
                work_number=work_num,
                topic=topic,
                filename=filename,
                path=target,
                exists=target.is_file(),
            )
        )
    return items


def generate_semester_batch(
    config: SemesterBatchConfig,
    *,
    profile_manager: ProfileManager | None = None,
) -> SemesterBatchResult:
    """Сгенерировать серию проектов ``.gostrep`` в ``config.output_dir``."""
    out_dir = Path(config.output_dir)
    result = SemesterBatchResult(output_dir=out_dir)

    items = preview_semester_batch(config)
    if not items:
        return result

    out_dir.mkdir(parents=True, exist_ok=True)
    mgr = profile_manager if profile_manager is not None else ProfileManager()
    profile = mgr.get_or_default(config.profile_id)
    doc_spec = get_doc_type_spec(config.doc_type)

    base_title_dict = config.title.to_dict() if config.title is not None else TitleData().to_dict()
    effective_course = (
        (config.course_name or "").strip()
        or str(base_title_dict.get("course_name", "")).strip()
    )
    extra_meta: dict[str, Any] = dict(config.extra_meta) if isinstance(config.extra_meta, Mapping) else {}

    for item in items:
        try:
            target = _ensure_safe_target_path(out_dir, item.filename)
            if target.exists() and not config.overwrite:
                result.skipped.append(target)
                continue

            item_title = TitleData.from_dict(base_title_dict)
            item_title.work_number = str(item.work_number)
            item_title.work_title = item.topic
            item_title.course_name = effective_course
            if doc_spec.id == "lab":
                item_title.work_type = "ЛАБОРАТОРНОЙ"
            elif doc_spec.id == "practice_work":
                item_title.work_type = "ПРАКТИЧЕСКОЙ"

            options = profile.apply_to_options()
            if config.include_skeleton:
                options.include_references = True

            markdown = (
                build_batch_skeleton_markdown(
                    doc_spec.id,
                    item.work_number,
                    item.topic,
                    effective_course,
                )
                if config.include_skeleton
                else ""
            )

            draft = ProjectDraft(
                title=item_title,
                options=options,
                markdown=markdown,
                assets={},
                profile_id=profile.id,
                profile_overrides={},
                doc_type=doc_spec.id,
                extra_meta=dict(extra_meta),
            )
            saved = save_project(draft, target)
            result.created.append(saved)
        except Exception as exc:  # noqa: BLE001
            result.errors.append(f"{item.filename}: {exc}")

    return result
