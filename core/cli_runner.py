"""Headless CLI для пакетной сборки, линтера, библиографии и перевёрстки .docx (без PySide6)."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import re
import sys
from typing import Any, Sequence

from core.bibliography import (
    check_bibliography_consistency,
    parse_bibliography_section,
    reorder_bibliography_by_citations,
)
from core.blank_generator import export_companion_blanks
from core.doc_types import (
    DOC_TYPES,
    get_doc_type_spec,
    list_doc_types,
    suggest_output_filename,
)
from core.docx_builder import (
    ReportBuildError,
    _describe_companion_path,
    build_report,
    export_vkr_bundle,
)
from core.docx_importer import (
    DEFAULT_IMPORTED_IMAGES_DIR,
    DocxImportOptions,
    format_audit_report_markdown,
    format_audit_report_text,
    import_docx_for_gost,
)
from core.linter import apply_safe_typography_fixes, lint_markdown_report
from core.models import ReportOptions, TitleData
from core.normcontrol import (
    NormControlError,
    export_normcontrol_html,
    export_normcontrol_pdf,
    format_normcontrol_text,
    run_normcontrol,
)
from core.parser import parse_markdown
from core.pptx_builder import (
    GUAP_INSTITUTES,
    PresentationBuildError,
    PresentationConfig,
    PresentationSpec,
    SUPPORTED_FONTS,
    SUPPORTED_LANGUAGES,
    build_presentation,
    build_sample_presentation_spec,
    list_institutes,
)
from core.pptx_extractor import (
    DEFAULT_TARGET_SLIDES,
    extract_presentation_from_markdown,
    spec_from_project_or_extract,
)
from core.pptx_markdown import is_presentation_markdown, parse_presentation_markdown
from core.profiles import (
    ProfileError,
    ProfileManager,
    StyleProfile,
    resolve_custom_title_template_path,
)
from core.project_io import ProjectIOError, cleanup_temp_dir, load_project_bundle
from core.validator import IssueLevel, validate_report
from core.version import APP_NAME, APP_VERSION

EXIT_OK = 0
EXIT_STRICT_FAIL = 1
EXIT_USAGE_OR_IO_ERROR = 2


def configure_utf8_stdio() -> None:
    """Включить UTF-8 на Windows-консоли без падения в перехваченных потоках pytest."""
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        reconfigure = getattr(stream, "reconfigure", None)
        if callable(reconfigure):
            try:
                reconfigure(encoding="utf-8", errors="replace")
            except (ValueError, OSError, AttributeError):
                pass


def _print_err(msg: str) -> None:
    print(f"Ошибка: {msg}", file=sys.stderr)


def _print_json(payload: dict[str, Any]) -> None:
    print(json.dumps(payload, ensure_ascii=False, indent=2))


def _read_utf8(path: Path) -> str:
    return path.read_text(encoding="utf-8")


def _write_utf8(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8")


def _resolve_profile(profile_arg: str, manager: ProfileManager | None = None) -> StyleProfile:
    """Разрешить --profile <id|path> в StyleProfile или выбросить ProfileError."""
    raw = (profile_arg or "").strip()
    if not raw:
        raise ProfileError("Укажите ID профиля или путь к JSON-файлу после --profile.")

    mgr = manager if manager is not None else ProfileManager()
    found = mgr.get(raw)
    if found is not None:
        return found

    candidate = Path(raw)
    looks_like_path = (
        candidate.suffix.lower() == ".json"
        or "/" in raw
        or "\\" in raw
        or candidate.is_file()
    )
    if looks_like_path:
        if not candidate.is_file():
            raise ProfileError(f"Файл профиля не найден: {candidate}")
        loaded = ProfileManager._load_file(candidate, force_builtin=False)
        if loaded.custom_title_template.strip():
            resolved_tpl = resolve_custom_title_template_path(
                loaded.custom_title_template,
                profile_file=candidate,
            )
            if resolved_tpl is not None and resolved_tpl.is_file():
                loaded.custom_title_template = str(resolved_tpl)
        return loaded

    available = ", ".join(p.id for p in mgr.list_profiles())
    raise ProfileError(
        f"Неизвестный профиль «{raw}». Доступные профили: {available} "
        "(или укажите путь к .json файлу профиля)."
    )


def _validate_doc_type(doc_type_arg: str) -> str:
    """Проверить --doc-type по реестру DOC_TYPES."""
    key = (doc_type_arg or "").strip()
    if key not in DOC_TYPES:
        allowed = ", ".join(DOC_TYPES.keys())
        raise ValueError(
            f"Неизвестный тип работы «{doc_type_arg}». Допустимые значения: {allowed}."
        )
    return key


def _print_profiles_list() -> None:
    mgr = ProfileManager()
    profiles = mgr.list_profiles()
    print(f"Доступные профили оформления ({len(profiles)}):")
    for prof in profiles:
        kind = "встроенный" if prof.builtin else "пользовательский"
        font_pattern = rf"\b{prof.body_font_size}\s*пт\b"
        if re.search(font_pattern, prof.name, re.IGNORECASE):
            print(f"  {prof.id:<22} [{kind}] {prof.name}")
        else:
            print(f"  {prof.id:<22} [{kind}] {prof.name} ({prof.body_font_size} пт)")


def _print_doc_types_list() -> None:
    specs = list_doc_types()
    print(f"Доступные типы работ ({len(specs)}):")
    for spec in specs:
        print(
            f"  {spec.id:<18} [{spec.category}] {spec.name} "
            f"(профиль по умолчанию: {spec.default_profile_id})"
        )


def _print_institutes_list() -> None:
    institutes = list_institutes()
    print(f"Подразделения ГУАП ({len(institutes)}):")
    for info in institutes:
        print(f"  {info.code:<8} {info.name_ru}  |  {info.name_en}")


def _apply_common_build_flags(options: ReportOptions, args: argparse.Namespace) -> None:
    if args.font_size is not None:
        options.body_font_size = int(args.font_size)
    if args.table_caption_align is not None:
        options.table_caption_align = args.table_caption_align
    if args.syntax_highlight is not None:
        options.syntax_highlight = bool(args.syntax_highlight)
    if args.references is not None:
        options.include_references = bool(args.references)


def _build_parser() -> argparse.ArgumentParser:
    doc_type_ids = ", ".join(DOC_TYPES.keys())
    parser = argparse.ArgumentParser(
        prog="cli.py",
        description=f"{APP_NAME} v{APP_VERSION} — headless CLI (без GUI)",
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"{APP_NAME} v{APP_VERSION}",
    )
    parser.add_argument(
        "--list-profiles",
        action="store_true",
        help="Вывести доступные профили оформления (ID и названия) и завершиться",
    )
    parser.add_argument(
        "--list-doc-types",
        action="store_true",
        help="Вывести доступные типы работ (10 видов) и завершиться",
    )
    parser.add_argument(
        "--list-institutes",
        action="store_true",
        help="Вывести таблицу всех 12 подразделений ГУАП (код и название) и завершиться",
    )

    subparsers = parser.add_subparsers(dest="command", required=False)

    # --- build ---
    p_build = subparsers.add_parser(
        "build",
        help="Собрать итоговый .docx или комплект документов из .gostrep / Markdown (.md/.txt)",
    )
    p_build.add_argument("input", help="Путь к .gostrep или .md/.txt")
    p_build.add_argument("-o", "--output", help="Путь к выходному .docx (если не задан --export-bundle)")
    p_build.add_argument("--title-json", help="Путь к JSON с полями TitleData (для .md/.txt)")
    p_build.add_argument(
        "--profile",
        default=None,
        help="ID встроенного/пользовательского профиля (напр., guap_gost_14) или путь к .json файлу профиля",
    )
    p_build.add_argument(
        "--doc-type",
        dest="doc_type",
        default=None,
        help=f"Тип работы (10 видов: {doc_type_ids})",
    )
    p_build.add_argument(
        "--export-bundle",
        dest="export_bundle",
        default=None,
        help="Папка для пакетного экспорта комплекта (основной .docx + сопутствующие бланки)",
    )
    p_build.add_argument(
        "--update-fields",
        dest="update_fields",
        action="store_true",
        help="При --export-bundle для ВКР обновить поля и содержание через MS Word (если установлен)",
    )
    p_build.add_argument("--font-size", type=int, choices=(12, 14), default=None)
    p_build.add_argument("--table-caption-align", choices=("left", "right"), default=None)
    p_build.add_argument(
        "--syntax-highlight",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="Включить/выключить подсветку синтаксиса в листингах",
    )
    p_build.add_argument(
        "--references",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="Включить/выключить раздел списка использованных источников",
    )
    p_build.add_argument(
        "--strict",
        action="store_true",
        help="Завершиться с кодом 1 при ошибках валидатора уровня ERROR",
    )

    # --- lint ---
    p_lint = subparsers.add_parser(
        "lint",
        help="Академический линтер, валидатор и проверка библиографии для .md",
    )
    p_lint.add_argument("input", help="Путь к входному Markdown-файлу")
    p_lint.add_argument("--fix", action="store_true", help="Применить безопасный автофикс типографики")
    p_lint.add_argument("-o", "--output", help="Путь сохранения после --fix (по умолчанию поверх input)")
    p_lint.add_argument("--json", dest="as_json", action="store_true", help="Вывести JSON-отчёт в stdout")
    p_lint.add_argument(
        "--strict",
        action="store_true",
        help="Завершиться с кодом 1 при ошибках валидатора уровня ERROR",
    )

    # --- bib-check ---
    p_bib = subparsers.add_parser(
        "bib-check",
        help="Проверить и при необходимости переупорядочить ссылки [N] и список источников",
    )
    p_bib.add_argument("input", help="Путь к входному Markdown-файлу")
    p_bib.add_argument("--reorder", action="store_true", help="Перенумеровать по порядку первого упоминания")
    p_bib.add_argument("-o", "--output", help="Путь сохранения после --reorder (по умолчанию поверх input)")
    p_bib.add_argument("--json", dest="as_json", action="store_true", help="Вывести JSON-отчёт в stdout")

    # --- import-docx ---
    p_imp = subparsers.add_parser(
        "import-docx",
        help="Разобрать .docx, выполнить ГОСТ-аудит и при необходимости пересобрать .docx",
    )
    p_imp.add_argument("input", help="Путь к входному .docx")
    p_imp.add_argument("--out-md", help="Сохранить извлечённый Markdown в файл")
    p_imp.add_argument("--audit-out", help="Сохранить журнал аудита (.md или .txt)")
    p_imp.add_argument("--images-dir", help="Папка для извлечения изображений из .docx")
    p_imp.add_argument("--rebuild-docx", help="Сразу пересобрать чистый .docx по ГОСТ в указанный путь")
    p_imp.add_argument("--keep-title-page", action="store_true", help="Не пропускать титульный лист исходника")
    p_imp.add_argument("--keep-toc", action="store_true", help="Не пропускать старое оглавление исходника")
    p_imp.add_argument(
        "--profile",
        default=None,
        help="ID встроенного/пользовательского профиля или путь к .json файлу профиля",
    )
    p_imp.add_argument("--font-size", type=int, choices=(12, 14), default=None)
    p_imp.add_argument("--table-caption-align", choices=("left", "right"), default=None)
    p_imp.add_argument("--json", dest="as_json", action="store_true", help="Вывести JSON-сводку в stdout")

    # --- audit ---
    p_audit = subparsers.add_parser(
        "audit",
        help="Нормоконтроль чужого .docx по ГОСТ/ГУАП (с экспортом HTML/PDF чеклиста)",
    )
    p_audit.add_argument("input", help="Путь к проверяемому файлу .docx")
    p_audit.add_argument(
        "--profile",
        default=None,
        help="ID встроенного/пользовательского профиля (по умолчанию guap_gost_14) или путь к .json",
    )
    p_audit.add_argument("--html", dest="out_html", default=None, help="Сохранить HTML-чеклист в файл")
    p_audit.add_argument("--pdf", dest="out_pdf", default=None, help="Сохранить PDF-чеклист в файл")
    p_audit.add_argument("--json", dest="as_json", action="store_true", help="Вывести JSON-отчёт в stdout")
    p_audit.add_argument(
        "--strict",
        action="store_true",
        help="Завершиться с кодом 1 при наличии замечаний уровня error",
    )

    # --- build-pptx ---
    p_pptx = subparsers.add_parser(
        "build-pptx",
        help="Собрать фирменную презентацию ГУАП (.pptx) из .json, .gostrep, .md или --demo",
    )
    p_pptx.add_argument(
        "input",
        nargs="?",
        default=None,
        help="Путь к .json (спецификация), .gostrep (проект), .md (отчёт); можно опустить при --demo",
    )
    p_pptx.add_argument(
        "-o", "--output",
        required=True,
        help="Путь к выходному файлу .pptx",
    )
    p_pptx.add_argument(
        "--demo",
        action="store_true",
        help="Собрать встроенную демо-презентацию со всеми 9 типами слайдов",
    )
    p_pptx.add_argument(
        "--slides",
        type=int,
        default=DEFAULT_TARGET_SLIDES,
        help="Целевое число слайдов при автосборке из .gostrep / .md (8–14, по умолчанию 12)",
    )
    p_pptx.add_argument(
        "--institute",
        default=None,
        help=f"Код подразделения ГУАП ({', '.join(GUAP_INSTITUTES.keys())})",
    )
    p_pptx.add_argument(
        "--lang",
        choices=SUPPORTED_LANGUAGES,
        default=None,
        help="Язык оформления презентации (ru | en)",
    )
    p_pptx.add_argument(
        "--font",
        choices=SUPPORTED_FONTS,
        default=None,
        help="Шрифт презентации (Arial | Roboto)",
    )
    p_pptx.add_argument(
        "--no-round-corners",
        action="store_true",
        help="Отключить фирменное скругление верхнего левого угла изображений",
    )

    return parser


def _cmd_build(args: argparse.Namespace) -> int:
    in_path = Path(args.input)
    if not in_path.is_file():
        _print_err(f"Входной файл не найден: {in_path}")
        return EXIT_USAGE_OR_IO_ERROR

    suffix = in_path.suffix.lower()
    if suffix not in {".gostrep", ".md", ".txt"}:
        _print_err(f"Неподдерживаемый формат входа '{suffix}'. Ожидается .gostrep, .md или .txt.")
        return EXIT_USAGE_OR_IO_ERROR

    resolved_doc_type: str | None = None
    if args.doc_type is not None:
        try:
            resolved_doc_type = _validate_doc_type(args.doc_type)
        except ValueError as exc:
            _print_err(str(exc))
            return EXIT_USAGE_OR_IO_ERROR

    profile_manager = ProfileManager()
    resolved_profile: StyleProfile | None = None
    if args.profile is not None:
        try:
            resolved_profile = _resolve_profile(args.profile, manager=profile_manager)
        except ProfileError as exc:
            _print_err(str(exc))
            return EXIT_USAGE_OR_IO_ERROR

    out_path = Path(args.output) if args.output else in_path.with_suffix(".docx")

    temp_dir: Path | None = None
    extra_mermaid_dirs: tuple[Path, ...] = ()
    base_dir: Path | None = in_path.parent
    raw_markdown = ""
    title = TitleData()
    options = ReportOptions()
    assets: dict[str, list[str]] = {}
    doc_type = "lab"
    extra_meta: dict[str, Any] = {}

    try:
        if suffix == ".gostrep":
            if args.title_json:
                _print_err("Флаг --title-json поддерживается только для входных .md/.txt файлов.")
                return EXIT_USAGE_OR_IO_ERROR
            bundle = load_project_bundle(in_path)
            temp_dir = bundle.temp_dir
            if bundle.mermaid_cache_dir is not None:
                extra_mermaid_dirs = (bundle.mermaid_cache_dir,)
            title = bundle.draft.title
            options = bundle.draft.options
            raw_markdown = bundle.draft.markdown
            assets = {k: list(v) for k, v in bundle.draft.assets.items()}
            doc_type = bundle.draft.doc_type or "lab"
            extra_meta = dict(bundle.draft.extra_meta or {})
            base_dir = bundle.temp_dir or in_path.parent
        else:
            raw_markdown = _read_utf8(in_path)
            if args.title_json:
                title_path = Path(args.title_json)
                if not title_path.is_file():
                    _print_err(f"Файл --title-json не найден: {title_path}")
                    return EXIT_USAGE_OR_IO_ERROR
                try:
                    title_data_raw = json.loads(_read_utf8(title_path))
                except (ValueError, OSError) as exc:
                    _print_err(f"Не удалось прочитать --title-json: {exc}")
                    return EXIT_USAGE_OR_IO_ERROR
                if not isinstance(title_data_raw, dict):
                    _print_err("Содержимое --title-json должно быть JSON-объектом.")
                    return EXIT_USAGE_OR_IO_ERROR
                title = TitleData.from_dict(title_data_raw)
                raw_extra = title_data_raw.get("extra_meta")
                if isinstance(raw_extra, dict):
                    extra_meta = dict(raw_extra)

        if resolved_doc_type is not None:
            doc_type = resolved_doc_type

        if resolved_profile is not None:
            options = resolved_profile.apply_to_options(base_options=options)
        elif suffix != ".gostrep" and resolved_doc_type is not None:
            spec = get_doc_type_spec(doc_type)
            default_prof = profile_manager.get_or_default(spec.default_profile_id)
            options = default_prof.apply_to_options(base_options=options)

        _apply_common_build_flags(options, args)

        parsed = parse_markdown(raw_markdown, work_num=title.work_number or "1")
        report = parsed.document
        report.title = title
        report.options = options
        report.doc_type = doc_type
        report.extra_meta = extra_meta

        # Если есть раздел источников и флаг --references не передавали явно, оставляем опцию как есть.
        issues = validate_report(
            report,
            assets=assets,
            options=options,
            mermaid_cache_dirs=extra_mermaid_dirs or None,
            raw_markdown=raw_markdown,
            doc_type=doc_type,
        )
        errors = [i for i in issues if i.level == IssueLevel.ERROR]
        warnings = [i for i in issues if i.level == IssueLevel.WARNING]

        for issue in issues:
            line_info = f" (стр. {issue.source_line})" if issue.source_line else ""
            print(f"[{issue.level.value}] {issue.message}{line_info}", file=sys.stderr)

        if args.strict and errors:
            print(
                f"Сборка остановлена (--strict): ошибок={len(errors)}, предупреждений={len(warnings)}.",
                file=sys.stderr,
            )
            return EXIT_STRICT_FAIL

        if args.export_bundle:
            bundle_dir = Path(args.export_bundle)
            spec = get_doc_type_spec(doc_type)
            if spec.is_vkr:
                vkr_result = export_vkr_bundle(
                    report,
                    bundle_dir,
                    assets=assets,
                    base_dir=base_dir,
                    extra_mermaid_cache_dirs=extra_mermaid_dirs,
                    update_fields=bool(args.update_fields),
                )
                for w in vkr_result.warnings:
                    print(f"[WARNING] {w}", file=sys.stderr)
                created_files = vkr_result.created_files
            else:
                if suffix != ".gostrep" and spec.has_assignment_blank:
                    bundle_extra = dict(extra_meta)
                    bundle_extra.setdefault("include_assignment_blank", True)
                    bundle_extra.setdefault("assignment_blank_mode", "separate")
                    if (
                        spec.has_external_review
                        and "has_external_org" not in bundle_extra
                        and "external_org_enabled" not in bundle_extra
                        and any(
                            str(bundle_extra.get(k) or "").strip()
                            for k in ("org_name", "external_org_name", "org_supervisor_name")
                        )
                    ):
                        bundle_extra["has_external_org"] = True
                    extra_meta = bundle_extra
                    report.extra_meta = extra_meta

                bundle_dir.mkdir(parents=True, exist_ok=True)
                main_filename = suggest_output_filename(doc_type, title, extra_meta)
                main_path = bundle_dir / main_filename
                saved = build_report(
                    report,
                    main_path,
                    assets=assets,
                    base_dir=base_dir,
                    extra_mermaid_cache_dirs=extra_mermaid_dirs,
                )
                companions = export_companion_blanks(doc_type, title, extra_meta, saved)
                created_files = [(saved, f"Основной документ ({spec.short_name})")]
                for cp in companions:
                    created_files.append((cp, _describe_companion_path(cp)))

            print(
                f"Комплект собран в {bundle_dir} (файлов: {len(created_files)}, "
                f"ошибок валидации: {len(errors)}, предупреждений: {len(warnings)}):"
            )
            for fpath, desc in created_files:
                print(f"  - {fpath} ({desc})")
            return EXIT_OK

        saved = build_report(
            report,
            out_path,
            assets=assets,
            base_dir=base_dir,
            extra_mermaid_cache_dirs=extra_mermaid_dirs,
        )
        companions = export_companion_blanks(doc_type, title, extra_meta, saved)
        extra_msg = f", сопутствующие бланки: {len(companions)}" if companions else ""
        print(
            f"Готово: {saved} (ошибок валидации: {len(errors)}, предупреждений: {len(warnings)}{extra_msg})"
        )
        return EXIT_OK
    except (ProjectIOError, ReportBuildError, ProfileError, OSError, ValueError) as exc:
        _print_err(str(exc))
        return EXIT_USAGE_OR_IO_ERROR
    finally:
        cleanup_temp_dir(temp_dir)


def _cmd_lint(args: argparse.Namespace) -> int:
    in_path = Path(args.input)
    if not in_path.is_file():
        _print_err(f"Входной файл не найден: {in_path}")
        return EXIT_USAGE_OR_IO_ERROR

    try:
        text = _read_utf8(in_path)
    except OSError as exc:
        _print_err(f"Не удалось прочитать файл: {exc}")
        return EXIT_USAGE_OR_IO_ERROR

    fix_stats: dict[str, int] | None = None
    fixed_path: str | None = None
    if args.fix:
        text, fix_stats = apply_safe_typography_fixes(text)
        target = Path(args.output) if args.output else in_path
        try:
            _write_utf8(target, text)
        except OSError as exc:
            _print_err(f"Не удалось записать исправленный файл: {exc}")
            return EXIT_USAGE_OR_IO_ERROR
        fixed_path = str(target)

    lint_issues = lint_markdown_report(text)
    parsed = parse_markdown(text)
    val_issues = validate_report(parsed.document, raw_markdown=text)
    bib_issues = check_bibliography_consistency(text)

    error_count = sum(1 for i in val_issues if i.level == IssueLevel.ERROR)
    warning_count = (
        sum(1 for i in val_issues if i.level == IssueLevel.WARNING)
        + sum(1 for i in lint_issues if i.severity == "warning")
        + sum(1 for i in bib_issues if i.severity == "warning")
    )

    if args.as_json:
        payload: dict[str, Any] = {
            "file": str(in_path),
            "fixed_file": fixed_path,
            "fix_stats": fix_stats,
            "summary": {
                "errors": error_count,
                "warnings": warning_count,
                "lint_count": len(lint_issues),
                "validation_count": len(val_issues),
                "bib_count": len(bib_issues),
            },
            "lint_issues": [
                {
                    "rule_id": i.rule_id,
                    "severity": i.severity,
                    "message": i.message,
                    "source_line": i.source_line,
                    "snippet": i.snippet,
                    "auto_fixable": i.auto_fixable,
                }
                for i in lint_issues
            ],
            "validation_issues": [
                {
                    "level": i.level.value,
                    "message": i.message,
                    "source_line": i.source_line,
                    "slot_id": i.slot_id,
                }
                for i in val_issues
            ],
            "bib_issues": [
                {
                    "kind": i.kind,
                    "severity": i.severity,
                    "message": i.message,
                    "source_line": i.source_line,
                    "number": i.number,
                }
                for i in bib_issues
            ],
        }
        _print_json(payload)
    else:
        if fix_stats is not None:
            print(
                f"Автофикс типографики сохранён в {fixed_path}: "
                f"всего={fix_stats.get('total', 0)} "
                f"(nbsp={fix_stats.get('nbsp', 0)}, quotes={fix_stats.get('quotes', 0)}, "
                f"spaces={fix_stats.get('spaces', 0)})"
            )
        print(
            f"Проверка {in_path}: ошибок={error_count}, предупреждений={warning_count}, "
            f"линтер={len(lint_issues)}, валидатор={len(val_issues)}, библиография={len(bib_issues)}"
        )
        for i in val_issues:
            line_info = f" (стр. {i.source_line})" if i.source_line else ""
            print(f"  [VAL/{i.level.value}] {i.message}{line_info}")
        for i in lint_issues:
            print(f"  [LINT/{i.severity.upper()}/{i.rule_id}] стр. {i.source_line}: {i.message}")
        for i in bib_issues:
            line_info = f" стр. {i.source_line}:" if i.source_line else ""
            print(f"  [BIB/{i.severity.upper()}/{i.kind}]{line_info} {i.message}")

    if args.strict and error_count > 0:
        return EXIT_STRICT_FAIL
    return EXIT_OK


def _cmd_bib_check(args: argparse.Namespace) -> int:
    in_path = Path(args.input)
    if not in_path.is_file():
        _print_err(f"Входной файл не найден: {in_path}")
        return EXIT_USAGE_OR_IO_ERROR

    try:
        text = _read_utf8(in_path)
    except OSError as exc:
        _print_err(f"Не удалось прочитать файл: {exc}")
        return EXIT_USAGE_OR_IO_ERROR

    reorder_stats: dict[str, Any] | None = None
    output_file: str | None = None
    if args.reorder:
        text, reorder_stats = reorder_bibliography_by_citations(text)
        target = Path(args.output) if args.output else in_path
        try:
            _write_utf8(target, text)
        except OSError as exc:
            _print_err(f"Не удалось записать файл: {exc}")
            return EXIT_USAGE_OR_IO_ERROR
        output_file = str(target)

    section = parse_bibliography_section(text)
    issues = check_bibliography_consistency(text)

    if args.as_json:
        _print_json(
            {
                "file": str(in_path),
                "output_file": output_file,
                "section_exists": section.exists,
                "entries_count": len(section.entries),
                "reorder_stats": reorder_stats,
                "issues": [
                    {
                        "kind": i.kind,
                        "severity": i.severity,
                        "message": i.message,
                        "source_line": i.source_line,
                        "number": i.number,
                    }
                    for i in issues
                ],
            }
        )
    else:
        if reorder_stats is not None:
            print(
                f"Переупорядочивание выполнено ({output_file}): "
                f"изменено={reorder_stats.get('reordered', False)}, "
                f"обновлено ссылок={reorder_stats.get('updated_citations', 0)}, "
                f"неиспользованных={reorder_stats.get('unused_count', 0)}"
            )
        print(
            f"Библиография {in_path}: раздел={'есть' if section.exists else 'нет'}, "
            f"источников={len(section.entries)}, замечаний={len(issues)}"
        )
        for i in issues:
            line_info = f" (стр. {i.source_line})" if i.source_line else ""
            print(f"  [{i.severity.upper()}/{i.kind}] {i.message}{line_info}")

    return EXIT_OK


def _cmd_import_docx(args: argparse.Namespace) -> int:
    in_path = Path(args.input)
    if not in_path.is_file():
        _print_err(f"Входной файл не найден: {in_path}")
        return EXIT_USAGE_OR_IO_ERROR
    if in_path.suffix.lower() != ".docx":
        _print_err(f"Ожидается файл .docx, получено: {in_path.suffix}")
        return EXIT_USAGE_OR_IO_ERROR

    target_opts = ReportOptions()
    if getattr(args, "profile", None) is not None:
        try:
            resolved_prof = _resolve_profile(args.profile)
        except ProfileError as exc:
            _print_err(str(exc))
            return EXIT_USAGE_OR_IO_ERROR
        target_opts = resolved_prof.apply_to_options(base_options=target_opts)
    if args.font_size is not None:
        target_opts.body_font_size = int(args.font_size)
    if args.table_caption_align is not None:
        target_opts.table_caption_align = args.table_caption_align

    import_opts = DocxImportOptions(
        skip_title_page=not args.keep_title_page,
        skip_toc=not args.keep_toc,
        extract_images=True,
        target_options=target_opts,
    )
    images_dir = Path(args.images_dir) if args.images_dir else DEFAULT_IMPORTED_IMAGES_DIR

    try:
        result = import_docx_for_gost(in_path, options=import_opts, output_images_dir=images_dir)

        out_md_path: str | None = None
        if args.out_md:
            p_md = Path(args.out_md)
            _write_utf8(p_md, result.markdown)
            out_md_path = str(p_md)

        audit_out_path: str | None = None
        if args.audit_out:
            p_audit = Path(args.audit_out)
            if p_audit.suffix.lower() == ".md":
                audit_text = format_audit_report_markdown(result)
            else:
                audit_text = format_audit_report_text(result)
            _write_utf8(p_audit, audit_text)
            audit_out_path = str(p_audit)

        rebuilt_docx_path: str | None = None
        if args.rebuild_docx:
            parsed = parse_markdown(result.markdown, work_num="1")
            report = parsed.document
            report.options = target_opts
            saved = build_report(
                report,
                args.rebuild_docx,
                assets=result.image_attachments,
                base_dir=images_dir,
            )
            rebuilt_docx_path = str(saved)
    except (ReportBuildError, OSError, ValueError) as exc:
        _print_err(str(exc))
        return EXIT_USAGE_OR_IO_ERROR
    except Exception as exc:  # noqa: BLE001
        _print_err(f"Не удалось обработать .docx: {exc}")
        return EXIT_USAGE_OR_IO_ERROR

    if args.as_json:
        _print_json(
            {
                "source": str(in_path),
                "out_md": out_md_path,
                "audit_out": audit_out_path,
                "rebuild_docx": rebuilt_docx_path,
                "images_dir": str(images_dir),
                "stats": result.stats,
                "audit_entries_count": len(result.audit_entries),
                "manual_review_count": len(result.manual_review_items),
            }
        )
    else:
        print(
            f"Импорт {in_path} завершён: записей аудита={len(result.audit_entries)}, "
            f"ручная проверка={len(result.manual_review_items)}, "
            f"статистика={result.stats}"
        )
        if out_md_path:
            print(f"  Markdown: {out_md_path}")
        if audit_out_path:
            print(f"  Аудит: {audit_out_path}")
        if rebuilt_docx_path:
            print(f"  Пересобранный DOCX: {rebuilt_docx_path}")

    return EXIT_OK


def _cmd_audit(args: argparse.Namespace) -> int:
    in_path = Path(args.input)
    if not in_path.is_file():
        _print_err(f"Входной .docx не найден: {in_path}")
        return EXIT_USAGE_OR_IO_ERROR

    profile_obj: StyleProfile | None = None
    if args.profile is not None:
        try:
            profile_obj = _resolve_profile(args.profile)
        except ProfileError as exc:
            _print_err(str(exc))
            return EXIT_USAGE_OR_IO_ERROR

    try:
        report = run_normcontrol(in_path, profile=profile_obj)
    except (FileNotFoundError, NormControlError, OSError) as exc:
        _print_err(f"Ошибка нормоконтроля .docx: {exc}")
        return EXIT_USAGE_OR_IO_ERROR

    html_out: Path | None = None
    if args.out_html:
        try:
            html_out = export_normcontrol_html(report, args.out_html)
        except OSError as exc:
            _print_err(f"Не удалось сохранить HTML-чеклист: {exc}")
            return EXIT_USAGE_OR_IO_ERROR

    pdf_out: Path | None = None
    if args.out_pdf:
        try:
            pdf_out = export_normcontrol_pdf(report, args.out_pdf)
        except Exception as exc:  # noqa: BLE001
            _print_err(f"Не удалось сохранить PDF-чеклист: {exc}")
            return EXIT_USAGE_OR_IO_ERROR

    if args.as_json:
        payload = report.to_dict()
        payload["html_path"] = str(html_out) if html_out else None
        payload["pdf_path"] = str(pdf_out) if pdf_out else None
        _print_json(payload)
    else:
        print(format_normcontrol_text(report))
        if html_out:
            print(f"\nHTML-чеклист: {html_out}")
        if pdf_out:
            print(f"PDF-чеклист: {pdf_out}")

    if args.strict and report.summary.errors > 0:
        return EXIT_STRICT_FAIL
    return EXIT_OK


def _cmd_build_pptx(args: argparse.Namespace) -> int:
    out_path = Path(args.output)
    base_dir: Path | None = None
    temp_dir_to_clean: Path | None = None

    try:
        if args.demo:
            if args.input:
                _print_err("При использовании --demo не указывайте входной файл.")
                return EXIT_USAGE_OR_IO_ERROR
            spec = build_sample_presentation_spec(
                language=args.lang or "ru",
                institute_code=args.institute if args.institute is not None else "i04",
                font_family=args.font or "Arial",
                round_image_corner=not args.no_round_corners,
            )
        else:
            if not args.input:
                _print_err("Укажите путь к файлу (.json, .gostrep, .md) или используйте флаг --demo.")
                return EXIT_USAGE_OR_IO_ERROR
            in_path = Path(args.input)
            if not in_path.is_file():
                _print_err(f"Входной файл для сборки презентации не найден: {in_path}")
                return EXIT_USAGE_OR_IO_ERROR
            base_dir = in_path.parent
            suffix = in_path.suffix.lower()

            if suffix == ".gostrep":
                try:
                    loaded = load_project_bundle(in_path)
                    temp_dir_to_clean = loaded.temp_dir
                    draft = loaded.draft
                    spec = spec_from_project_or_extract(
                        presentation_spec=draft.presentation_spec,
                        markdown=draft.markdown,
                        title_data=draft.title,
                        extra_meta=draft.extra_meta,
                        doc_type=draft.doc_type,
                        assets=draft.assets,
                        base_dir=in_path.parent,
                        target_slides=args.slides,
                    )
                except (ProjectIOError, PresentationBuildError, OSError, ValueError) as exc:
                    _print_err(f"Не удалось собрать спецификацию из '{in_path}': {exc}")
                    return EXIT_USAGE_OR_IO_ERROR
            elif suffix in (".md", ".markdown", ".txt"):
                try:
                    raw_md = _read_utf8(in_path)
                    if is_presentation_markdown(raw_md):
                        base_cfg = PresentationConfig(
                            language=args.lang or "ru",
                            font_family=args.font or "Arial",
                            round_image_corner=not args.no_round_corners,
                            institute_code=args.institute or "",
                        )
                        spec = parse_presentation_markdown(
                            raw_md,
                            config=base_cfg,
                            base_dir=in_path.parent,
                        )
                    else:
                        spec = extract_presentation_from_markdown(
                            raw_md,
                            base_dir=in_path.parent,
                            target_slides=args.slides,
                            language=args.lang or "ru",
                            font_family=args.font or "Arial",
                            round_image_corner=not args.no_round_corners,
                            institute_code=args.institute or "",
                        )
                except (PresentationBuildError, OSError, UnicodeDecodeError, ValueError) as exc:
                    _print_err(f"Не удалось извлечь презентацию из '{in_path}': {exc}")
                    return EXIT_USAGE_OR_IO_ERROR
            else:
                try:
                    raw_text = _read_utf8(in_path)
                    payload = json.loads(raw_text)
                except (OSError, UnicodeDecodeError) as exc:
                    _print_err(f"Не удалось прочитать файл спецификации '{in_path}': {exc}")
                    return EXIT_USAGE_OR_IO_ERROR
                except json.JSONDecodeError as exc:
                    _print_err(f"Некорректный JSON в '{in_path}': {exc}")
                    return EXIT_USAGE_OR_IO_ERROR

                try:
                    spec = PresentationSpec.from_dict(payload)
                except PresentationBuildError as exc:
                    _print_err(str(exc))
                    return EXIT_USAGE_OR_IO_ERROR

            if args.institute is not None:
                spec.config.institute_code = args.institute
            if args.lang is not None:
                spec.config.language = args.lang
            if args.font is not None:
                spec.config.font_family = args.font
            if args.no_round_corners:
                spec.config.round_image_corner = False

        try:
            saved = build_presentation(spec, out_path, base_dir=base_dir)
        except (PresentationBuildError, OSError, ValueError) as exc:
            _print_err(str(exc))
            return EXIT_USAGE_OR_IO_ERROR

        print(
            f"Презентация собрана: {saved} "
            f"(слайдов: {len(spec.slides)}, язык: {spec.config.language}, "
            f"шрифт: {spec.config.font_family}, подразделение: {spec.config.institute_code or '—'})"
        )
        return EXIT_OK
    finally:
        if temp_dir_to_clean is not None:
            cleanup_temp_dir(temp_dir_to_clean)


def main(argv: Sequence[str] | None = None) -> int:
    """Точка входа headless CLI. Возвращает код выхода (0 / 1 / 2)."""
    configure_utf8_stdio()
    parser = _build_parser()
    try:
        args = parser.parse_args(list(argv) if argv is not None else None)
    except SystemExit as exc:
        code = exc.code
        if code is None:
            return EXIT_OK
        if isinstance(code, int):
            return code
        return EXIT_USAGE_OR_IO_ERROR

    if args.list_profiles or args.list_doc_types or args.list_institutes:
        printed = False
        if args.list_profiles:
            _print_profiles_list()
            printed = True
        if args.list_doc_types:
            if printed:
                print()
            _print_doc_types_list()
            printed = True
        if args.list_institutes:
            if printed:
                print()
            _print_institutes_list()
        return EXIT_OK

    if not args.command:
        parser.print_usage(sys.stderr)
        _print_err(
            "Укажите подкоманду (build, lint, bib-check, import-docx, audit, build-pptx) "
            "или информационный флаг."
        )
        return EXIT_USAGE_OR_IO_ERROR

    if args.command == "build":
        return _cmd_build(args)
    if args.command == "lint":
        return _cmd_lint(args)
    if args.command == "bib-check":
        return _cmd_bib_check(args)
    if args.command == "import-docx":
        return _cmd_import_docx(args)
    if args.command == "audit":
        return _cmd_audit(args)
    if args.command == "build-pptx":
        return _cmd_build_pptx(args)

    _print_err(f"Неизвестная команда: {args.command}")
    return EXIT_USAGE_OR_IO_ERROR
