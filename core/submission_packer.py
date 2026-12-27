"""Упаковщик ZIP-архива для сдачи преподавателю (N11, строго без PySide6).

Формирует чистый архив ``Фамилия_Группа_Работа.zip``, включающий по выбору:
- итоговый ``.docx`` отчёта (и опционально сопутствующие бланки);
- готовый ``.pdf`` отчёта (если собран / доступен);
- очищенные исходники проекта в ``src/`` (из ``source_project_dir`` с учётом ``.gitignore``
  и защитой от мусора/секретов, либо прикреплённые к слотам файлы кода).
"""

from __future__ import annotations

from dataclasses import dataclass, field
import os
from pathlib import Path
import re
import tempfile
from typing import Any, Mapping, Sequence
import zipfile

from core.doc_types import (
    DocExtraMeta,
    _sanitize_filename_part,
    get_doc_type_spec,
    parse_extra_meta,
)
from core.models import TitleData
from core.project_sync import (
    DEFAULT_EXCLUDED_DIRS,
    is_ignored_path,
    parse_gitignore_patterns,
)

# Дополнительные каталоги и файлы, которые никогда не должны попадать в архив сдачи
EXTRA_EXCLUDED_DIRS: frozenset[str] = DEFAULT_EXCLUDED_DIRS | frozenset(
    {
        "__MACOSX",
        ".tox",
        ".eggs",
        ".cache",
        "coverage",
        "htmlcov",
        "target",
        "bin",
        "obj",
        "out",
        ".next",
        ".nuxt",
        "data",
        "_qa_temp",
    }
)

_SECRET_EXACT_NAMES: frozenset[str] = frozenset(
    {
        ".env",
        "ai_config.json",
        "secrets.json",
        "secret.json",
        "credentials.json",
        "service_account.json",
        "id_rsa",
        "id_dsa",
        "id_ed25519",
        "id_ecdsa",
        ".netrc",
        ".npmrc",
        ".pypirc",
        "cookies.txt",
    }
)

_SECRET_EXTENSIONS: frozenset[str] = frozenset(
    {
        ".key",
        ".pem",
        ".p12",
        ".pfx",
        ".jks",
        ".kdbx",
        ".secret",
        ".keystore",
    }
)

_WORK_LABEL_BY_DOC_TYPE: dict[str, str] = {
    "lab": "ЛР",
    "practice_work": "ПР",
    "coursework": "Курсовая",
    "internship": "Практика",
    "control_work": "Контрольная",
    "essay": "Реферат",
    "vkr_bachelor": "ВКР_Бакалавр",
    "vkr_master": "ВКР_Магистр",
    "vkr_spec_work": "ВКР_Специалитет",
    "vkr_spec_project": "ВКР_Проект",
}

DEFAULT_MAX_SOURCE_FILE_BYTES = 15 * 1024 * 1024  # 15 МБ
DEFAULT_MAX_SOURCE_FILES = 1500


class SubmissionPackError(Exception):
    """Ошибка формирования ZIP-архива для сдачи."""


@dataclass
class SubmissionOptions:
    """Параметры состава ZIP-архива для сдачи преподавателю."""

    include_docx: bool = True
    include_blanks: bool = True
    include_pdf: bool = True
    include_sources: bool = True
    include_pptx: bool = False
    pptx_path: Path | str | None = None


@dataclass
class SubmissionPlanItem:
    """Один файл, запланированный для включения в архив сдачи."""

    arcname: str
    source_path: Path
    category: str  # "docx" | "blanks" | "pdf" | "pptx" | "src"
    size_bytes: int


@dataclass
class SubmissionPlan:
    """Предпросмотр состава архива сдачи до записи на диск."""

    suggested_filename: str
    items: list[SubmissionPlanItem] = field(default_factory=list)
    skipped_count: int = 0
    skipped_reasons: list[str] = field(default_factory=list)
    total_bytes: int = 0
    pptx_suggested_name: str = ""


@dataclass
class SubmissionPackResult:
    """Результат сборки архива сдачи."""

    zip_path: Path
    file_count: int
    total_uncompressed_bytes: int
    zip_size_bytes: int
    skipped_count: int = 0
    skipped_reasons: list[str] = field(default_factory=list)
    entries: list[str] = field(default_factory=list)


def is_secret_or_unsafe_file(path: Path | str) -> bool:
    """Проверить, является ли файл секретом (API-ключи, .env, приватные ключи и т.п.)."""
    p = Path(path)
    name_low = p.name.lower()
    if name_low in _SECRET_EXACT_NAMES:
        return True
    if name_low.startswith(".env.") and name_low not in (".env.example", ".env.sample", ".env.template"):
        return True
    if p.suffix.lower() in _SECRET_EXTENSIONS:
        return True
    if re.search(r"(^|[._-])(secret|secrets|token|apikey|api_key|private_key)s?\.(json|ya?ml|ini|cfg|txt)$", name_low):
        return True
    return False


_INITIAL_TOKEN_RE = re.compile(r"^(?:[А-ЯЁA-Z]\.){1,2}$|^[А-ЯЁA-Z]$")


def _extract_surname(student_name: str) -> str:
    raw = (student_name or "").strip()
    if not raw:
        return "Студент"
    tokens = raw.split()
    non_initials = [t for t in tokens if not _INITIAL_TOKEN_RE.match(t)]
    candidate = non_initials[0] if non_initials else tokens[0]
    cleaned = _sanitize_filename_part(candidate)
    return cleaned or "Студент"


def suggest_submission_zip_name(
    title_data: TitleData | Mapping[str, Any] | None,
    doc_type: str = "lab",
    extra_meta: Mapping[str, Any] | DocExtraMeta | None = None,
) -> str:
    """Сформировать безопасное имя архива в формате ``Фамилия_Группа_Работа.zip``."""
    spec = get_doc_type_spec(doc_type)
    extra = parse_extra_meta(extra_meta)

    if isinstance(title_data, Mapping):
        raw_student = str(title_data.get("student_name", "") or "")
        raw_group = str(title_data.get("student_group", "") or "")
        raw_num = str(title_data.get("work_number", "") or "")
    elif title_data is not None:
        raw_student = str(getattr(title_data, "student_name", "") or "")
        raw_group = str(getattr(title_data, "student_group", "") or "")
        raw_num = str(getattr(title_data, "work_number", "") or "")
    else:
        raw_student = raw_group = raw_num = ""

    surname = _extract_surname(raw_student)
    group = _sanitize_filename_part(raw_group)
    num = _sanitize_filename_part(raw_num)

    if spec.id == "coursework":
        work_part = "Курсовой_проект" if extra.coursework_kind == "project" else "Курсовая_работа"
    else:
        base_lbl = _WORK_LABEL_BY_DOC_TYPE.get(spec.id, "Отчет")
        if spec.id in ("lab", "practice_work"):
            work_part = f"{base_lbl}{num or '1'}"
        elif spec.id == "control_work" and num:
            work_part = f"{base_lbl}_{num}"
        else:
            work_part = base_lbl

    parts = [p for p in (surname, group, work_part) if p]
    stem = "_".join(parts) if parts else "Отчет_ГУАП"
    return f"{stem}.zip"


def format_size_human(num_bytes: int) -> str:
    """Человекочитаемый размер файла (Б / КБ / МБ)."""
    n = max(0, int(num_bytes))
    if n < 1024:
        return f"{n} Б"
    if n < 1024 * 1024:
        return f"{n / 1024:.1f} КБ"
    return f"{n / (1024 * 1024):.2f} МБ"


def _make_unique_arcname(base_arc: str, used: set[str]) -> str:
    if base_arc not in used:
        used.add(base_arc)
        return base_arc
    p = Path(base_arc)
    parent = p.parent.as_posix()
    prefix = f"{parent}/" if parent and parent != "." else ""
    idx = 2
    while True:
        cand = f"{prefix}{p.stem}_{idx}{p.suffix}"
        if cand not in used:
            used.add(cand)
            return cand
        idx += 1


def collect_submission_plan(
    *,
    title_data: TitleData | Mapping[str, Any] | None = None,
    doc_type: str = "lab",
    extra_meta: Mapping[str, Any] | DocExtraMeta | None = None,
    docx_path: Path | str | None = None,
    pdf_path: Path | str | None = None,
    companion_paths: Sequence[Path | str] = (),
    source_project_dir: Path | str | None = None,
    attached_code_files: Sequence[Path | str] = (),
    include_docx: bool = True,
    include_blanks: bool = True,
    include_pdf: bool = True,
    include_sources: bool = True,
    include_pptx: bool = False,
    pptx_path: Path | str | None = None,
    options: SubmissionOptions | None = None,
    output_zip_path: Path | str | None = None,
    max_source_file_bytes: int = DEFAULT_MAX_SOURCE_FILE_BYTES,
    max_source_files: int = DEFAULT_MAX_SOURCE_FILES,
) -> SubmissionPlan:
    """Сформировать предпросмотр состава ZIP-архива сдачи преподавателю."""
    if options is not None:
        include_docx = options.include_docx
        include_blanks = options.include_blanks
        include_pdf = options.include_pdf
        include_sources = options.include_sources
        include_pptx = options.include_pptx
        if pptx_path is None:
            pptx_path = options.pptx_path

    suggested = suggest_submission_zip_name(title_data, doc_type=doc_type, extra_meta=extra_meta)
    from core.pptx_extractor import suggest_presentation_filename

    pptx_arc_name = suggest_presentation_filename(title_data)
    items: list[SubmissionPlanItem] = []
    used_arcnames: set[str] = set()
    skipped_count = 0
    skipped_reasons: list[str] = []

    resolved_out_zip = Path(output_zip_path).resolve() if output_zip_path else None

    def _add_file(src: Path, arc_base: str, category: str) -> None:
        nonlocal skipped_count
        try:
            res = src.resolve()
        except OSError:
            return
        if resolved_out_zip is not None and res == resolved_out_zip:
            skipped_count += 1
            return
        if not res.is_file():
            return
        if is_secret_or_unsafe_file(res):
            skipped_count += 1
            if len(skipped_reasons) < 15:
                skipped_reasons.append(f"Исключён секретный файл: {res.name}")
            return
        size = res.stat().st_size
        arc = _make_unique_arcname(arc_base, used_arcnames)
        items.append(SubmissionPlanItem(arcname=arc, source_path=res, category=category, size_bytes=size))

    # 1. Основной .docx отчёта
    resolved_docx: Path | None = None
    if docx_path:
        cand = Path(docx_path)
        if cand.is_file():
            resolved_docx = cand.resolve()
            if include_docx:
                _add_file(resolved_docx, resolved_docx.name, "docx")

    # 2. Сопутствующие бланки
    if include_blanks:
        for bp in companion_paths:
            if not bp:
                continue
            p = Path(bp)
            if p.is_file():
                _add_file(p, f"blanks/{p.name}", "blanks")

    # 3. Готовый .pdf (явный или найденный рядом с .docx)
    if include_pdf:
        resolved_pdf: Path | None = None
        if pdf_path and Path(pdf_path).is_file():
            resolved_pdf = Path(pdf_path)
        elif resolved_docx is not None:
            sibling_pdf = resolved_docx.with_suffix(".pdf")
            if sibling_pdf.is_file():
                resolved_pdf = sibling_pdf
        if resolved_pdf is not None:
            _add_file(resolved_pdf, resolved_pdf.name, "pdf")

    # 3б. Презентация для защиты (.pptx)
    if include_pptx and pptx_path:
        cand_pptx = Path(pptx_path)
        if cand_pptx.is_file():
            _add_file(cand_pptx, pptx_arc_name, "pptx")

    # 4. Исходники проекта в src/
    if include_sources:
        src_root = Path(source_project_dir).resolve() if source_project_dir else None
        if src_root is not None and src_root.is_dir():
            patterns = parse_gitignore_patterns(src_root)
            packed_src = 0
            for dirpath, dirnames, filenames in os.walk(src_root):
                cur_dir = Path(dirpath)
                rel_dir = cur_dir.relative_to(src_root)
                rel_dir_posix = "" if str(rel_dir) == "." else rel_dir.as_posix()

                # Фильтруем подкаталоги на месте, чтобы не обходить .git / .venv / node_modules
                kept_dirs: list[str] = []
                for dname in sorted(dirnames):
                    full_d = cur_dir / dname
                    if full_d.is_symlink():
                        skipped_count += 1
                        continue
                    rel_d_posix = f"{rel_dir_posix}/{dname}" if rel_dir_posix else dname
                    if is_ignored_path(
                        rel_d_posix,
                        is_dir=True,
                        patterns=patterns,
                        excluded_names=EXTRA_EXCLUDED_DIRS,
                    ):
                        skipped_count += 1
                        continue
                    kept_dirs.append(dname)
                dirnames[:] = kept_dirs

                for fname in sorted(filenames):
                    full_f = cur_dir / fname
                    if full_f.is_symlink():
                        skipped_count += 1
                        continue
                    try:
                        resolved_f = full_f.resolve()
                    except OSError:
                        continue
                    if not resolved_f.is_relative_to(src_root):
                        skipped_count += 1
                        continue
                    if resolved_out_zip is not None and resolved_f == resolved_out_zip:
                        skipped_count += 1
                        continue

                    rel_f_posix = f"{rel_dir_posix}/{fname}" if rel_dir_posix else fname
                    if is_ignored_path(
                        rel_f_posix,
                        is_dir=False,
                        patterns=patterns,
                        excluded_names=EXTRA_EXCLUDED_DIRS,
                    ):
                        skipped_count += 1
                        continue
                    if is_secret_or_unsafe_file(resolved_f):
                        skipped_count += 1
                        if len(skipped_reasons) < 15:
                            skipped_reasons.append(f"Исключён секрет: {rel_f_posix}")
                        continue
                    # Не включаем в src/ уже упакованный основной .docx/.pdf или .zip архивы сдачи
                    if resolved_docx is not None and resolved_f == resolved_docx:
                        continue
                    if resolved_f.suffix.lower() in (".gostrep", ".exe", ".dll", ".pyd"):
                        skipped_count += 1
                        continue

                    try:
                        fsize = resolved_f.stat().st_size
                    except OSError:
                        continue
                    if fsize > max_source_file_bytes:
                        skipped_count += 1
                        if len(skipped_reasons) < 15:
                            skipped_reasons.append(
                                f"Пропущен крупный файл ({format_size_human(fsize)}): {rel_f_posix}"
                            )
                        continue

                    if packed_src >= max_source_files:
                        skipped_count += 1
                        if len(skipped_reasons) < 15:
                            skipped_reasons.append(f"Достигнут лимит файлов исходников ({max_source_files}).")
                        break

                    arc = _make_unique_arcname(f"src/{rel_f_posix}", used_arcnames)
                    items.append(
                        SubmissionPlanItem(
                            arcname=arc,
                            source_path=resolved_f,
                            category="src",
                            size_bytes=fsize,
                        )
                    )
                    packed_src += 1
                if packed_src >= max_source_files:
                    break
        elif attached_code_files:
            seen_paths: set[Path] = set()
            for raw_cf in attached_code_files:
                if not raw_cf:
                    continue
                p = Path(raw_cf)
                if not p.is_file():
                    continue
                res = p.resolve()
                if res in seen_paths:
                    continue
                seen_paths.add(res)
                _add_file(res, f"src/{res.name}", "src")

    total_bytes = sum(it.size_bytes for it in items)
    return SubmissionPlan(
        suggested_filename=suggested,
        items=items,
        skipped_count=skipped_count,
        skipped_reasons=skipped_reasons,
        total_bytes=total_bytes,
        pptx_suggested_name=pptx_arc_name,
    )


def pack_submission_zip(
    plan: SubmissionPlan,
    output_path: Path | str,
) -> SubmissionPackResult:
    """Атомарно записать ZIP-архив сдачи по готовому плану ``SubmissionPlan``."""
    if not plan.items:
        raise SubmissionPackError(
            "Нет файлов для включения в архив сдачи. Соберите .docx или выберите исходники."
        )

    dest = Path(output_path)
    if dest.suffix.lower() != ".zip":
        dest = dest.with_suffix(".zip")
    dest.parent.mkdir(parents=True, exist_ok=True)
    resolved_dest = dest.resolve()

    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{dest.name}.",
        suffix=".tmp",
        dir=str(dest.parent),
    )
    os.close(fd)
    tmp_path = Path(tmp_name)

    entries: list[str] = []
    total_uncompressed = 0
    try:
        with zipfile.ZipFile(
            tmp_path,
            mode="w",
            compression=zipfile.ZIP_DEFLATED,
            compresslevel=6,
        ) as zf:
            for item in plan.items:
                if item.source_path.resolve() == resolved_dest:
                    continue
                if is_secret_or_unsafe_file(item.source_path):
                    continue
                if not item.source_path.is_file():
                    continue
                zf.write(item.source_path, arcname=item.arcname)
                entries.append(item.arcname)
                total_uncompressed += item.size_bytes

        if not entries:
            raise SubmissionPackError("После фильтрации не осталось файлов для упаковки в ZIP.")

        os.replace(tmp_path, dest)
    except BaseException:
        tmp_path.unlink(missing_ok=True)
        raise

    zip_size = dest.stat().st_size if dest.is_file() else 0
    return SubmissionPackResult(
        zip_path=dest,
        file_count=len(entries),
        total_uncompressed_bytes=total_uncompressed,
        zip_size_bytes=zip_size,
        skipped_count=plan.skipped_count,
        skipped_reasons=list(plan.skipped_reasons),
        entries=entries,
    )
