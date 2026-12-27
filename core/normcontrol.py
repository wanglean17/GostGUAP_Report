"""Автономный режим «Нормоконтроль чужого .docx» по ГОСТ 7.32-2017 и правилам ГУАП.

Headless-модуль (строго без PySide6):
- Валидация входного .docx через ``core.security.validate_zip_archive`` (Zip-Slip / zip-бомбы).
- Структурно-форматная проверка документа относительно целевого ``StyleProfile``.
- Скоринг соответствия ГОСТ и сводка (errors / warnings / infos / score_percent).
- Экспорт самодостаточного HTML-чеклиста и офлайн PDF-чеклиста через PyMuPDF.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
import html as html_mod
import io
from pathlib import Path
import re
import zipfile
from typing import Any, Sequence

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.table import Table
from docx.text.paragraph import Paragraph

from core.docx_importer import (
    _effective_outline_level,
    _effective_paragraph_fonts,
    _effective_paragraph_format,
    _emu_to_cm,
    _has_page_break,
    _has_toc_field,
    _is_monospace_font,
    _iter_body_items,
    _snippet,
    _style_name_low,
)
from core.docx_importer import _get_doc_defaults_font
from core.profiles import DEFAULT_PROFILE_ID, ProfileManager, StyleProfile
from core.security import ZipSecurityError, validate_zip_archive

_NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_NS_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_NS_V = "urn:schemas-microsoft-com:vml"
_NS_DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"

# Категории проверок нормоконтроля
CAT_PAGE = "Страница и колонтитулы"
CAT_TYPO = "Шрифт и абзацы"
CAT_STRUCT = "Структура"
CAT_REFS = "Подписи и ссылки"
CAT_BIB_STYLE = "Библиография и стиль"

ALL_CATEGORIES: tuple[str, ...] = (
    CAT_PAGE,
    CAT_TYPO,
    CAT_STRUCT,
    CAT_REFS,
    CAT_BIB_STYLE,
)

# Целевые размеры A4 и полей по ГОСТ 7.32-2017 / ГУАП
_A4_WIDTH_CM = 21.0
_A4_HEIGHT_CM = 29.7
_A4_TOL_CM = 0.35
_MARGIN_TOL_CM = 0.18
_INDENT_TOL_CM = 0.18
_LINE_SPACING_TOL = 0.12

# Структурные заголовки (верхний регистр)
_STRUCTURAL_TITLES: dict[str, str] = {
    "СОДЕРЖАНИЕ": "СОДЕРЖАНИЕ",
    "ОГЛАВЛЕНИЕ": "СОДЕРЖАНИЕ",
    "РЕФЕРАТ": "РЕФЕРАТ",
    "ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ": "ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ",
    "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ": "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ",
    "ВВЕДЕНИЕ": "ВВЕДЕНИЕ",
    "ЗАКЛЮЧЕНИЕ": "ЗАКЛЮЧЕНИЕ",
    "ВЫВОДЫ": "ЗАКЛЮЧЕНИЕ",
    "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ": "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
    "СПИСОК ИСПОЛЬЗУЕМЫХ ИСТОЧНИКОВ": "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
    "СПИСОК ЛИТЕРАТУРЫ": "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
}

_REQUIRED_SECTIONS: tuple[str, ...] = (
    "ВВЕДЕНИЕ",
    "ЗАКЛЮЧЕНИЕ",
    "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
)

_RE_APPENDIX_HEADING = re.compile(
    r"^\s*ПРИЛОЖЕНИЕ\s+([А-ЯЁA-Z])(?:\b|[\s.\-–—:])",
    re.IGNORECASE,
)
_RE_NUMBERED_HEADING = re.compile(
    r"^\s*(\d+(?:\.\d+){0,2})(\.)?(?:\t|\s+)(.+?)\s*$"
)
_RE_FIG_CAPTION = re.compile(
    r"^\s*Рисунок\s+((?:[А-ЯЁ]\.)?\d+(?:\.\d+)?)\s*([–—\-:])?\s*(.*)$"
)
_RE_TABLE_CAPTION = re.compile(
    r"^\s*Таблица\s+((?:[А-ЯЁ]\.)?\d+(?:\.\d+)?)\s*([–—\-:])?\s*(.*)$"
)
_RE_TABLE_CONT = re.compile(
    r"^\s*Продолжение\s+таблицы\s+((?:[А-ЯЁ]\.)?\d+(?:\.\d+)?)\s*$",
    re.IGNORECASE,
)
_RE_LISTING_CAPTION = re.compile(
    r"^\s*Листинг\s+((?:[А-ЯЁ]\.)?\d+(?:\.\d+)?)\s*([–—\-:])?\s*(.*)$"
)
_RE_LIST_ITEM = re.compile(
    r"^\s*(?:\d+[.)]|[а-яa-z]\)|[-–—•*])\s+",
    re.IGNORECASE,
)
_RE_BIB_ITEM = re.compile(r"^\s*(\d+)\.\s+(.+)$")

# Ссылки в тексте
_RE_FIG_REF = re.compile(
    r"(?:на\s+|см\.\s*|в\s+)?(?:рисунк[а-яё]*|рис\.)\s*((?:[А-ЯЁ]\.)?\d+(?:\.\d+)?)",
    re.IGNORECASE,
)
_RE_TABLE_REF = re.compile(
    r"(?:в\s+|см\.\s*|из\s+|по\s+)?(?:таблиц[а-яё]*|табл\.)\s*((?:[А-ЯЁ]\.)?\d+(?:\.\d+)?)",
    re.IGNORECASE,
)
_RE_LISTING_REF = re.compile(
    r"(?:в\s+|на\s+|см\.\s*)?листинг[а-яё]*\s*((?:[А-ЯЁ]\.)?\d+(?:\.\d+)?)",
    re.IGNORECASE,
)
_RE_APPENDIX_REF = re.compile(
    r"приложени[яеиюй]\s+([А-ЯЁ])(?:\b|[^а-яёА-ЯЁ])",
    re.IGNORECASE,
)
_RE_BIB_CITATION = re.compile(r"\[(\d+(?:\s*[,;–—-]\s*\d+)*)\]")

# Правила брендбука ГУАП
_RE_GUAP_TAUTOLOGY = re.compile(
    r"\b(?:университет[а-яё]*|вуз[а-яё]*)\s+ГУАП\b|\bГУАП\s+университет[а-яё]*\b",
    re.IGNORECASE,
)
_RE_GUAP_DECLINED = re.compile(r"\bГУАП(?:а|у|ом|е|ов|ам|ами|ах)\b")

_TITLE_KEYWORDS = (
    "гуап",
    "минобрнауки",
    "министерство науки",
    "санкт-петербург",
    "кафедра",
    "выполнил",
    "руководитель",
    "преподаватель",
    "отчет",
    "отчёт",
    "курсовая",
    "выпускная квалификационная",
    "лабораторн",
)

_FONT_PDF_CANDIDATES: tuple[str, ...] = (
    r"C:\Windows\Fonts\arial.ttf",
    r"C:\Windows\Fonts\times.ttf",
    r"C:\Windows\Fonts\calibri.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
)

_FONT_PDF_BOLD_CANDIDATES: tuple[str, ...] = (
    r"C:\Windows\Fonts\arialbd.ttf",
    r"C:\Windows\Fonts\timesbd.ttf",
    r"C:\Windows\Fonts\calibrib.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
)


class NormControlError(Exception):
    """Ошибка запуска нормоконтроля (невалидный файл, нарушение безопасности ZIP и т.п.)."""


@dataclass
class NormControlIssue:
    """Одно замечание нормоконтроля с привязкой к позиции в документе."""

    code: str
    category: str
    severity: str  # "error" | "warning" | "info"
    location: str
    message: str
    recommendation: str
    paragraph_index: int | None = None
    table_index: int | None = None
    snippet: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "code": self.code,
            "category": self.category,
            "severity": self.severity,
            "location": self.location,
            "paragraph_index": self.paragraph_index,
            "table_index": self.table_index,
            "message": self.message,
            "recommendation": self.recommendation,
            "snippet": self.snippet,
        }


@dataclass
class NormControlSummary:
    """Итоговая сводка и скоринг соответствия ГОСТ."""

    total_checks: int
    passed_checks: int
    errors: int
    warnings: int
    infos: int
    score_percent: float
    verdict: str

    def to_dict(self) -> dict[str, Any]:
        return {
            "total_checks": self.total_checks,
            "passed_checks": self.passed_checks,
            "errors": self.errors,
            "warnings": self.warnings,
            "infos": self.infos,
            "score_percent": self.score_percent,
            "verdict": self.verdict,
        }


@dataclass
class NormControlReport:
    """Полный результат нормоконтроля внешнего .docx."""

    docx_path: str
    profile_id: str
    profile_name: str
    checked_at: str
    paragraph_count: int
    table_count: int
    issues: list[NormControlIssue] = field(default_factory=list)
    summary: NormControlSummary = field(
        default_factory=lambda: NormControlSummary(0, 0, 0, 0, 0, 100.0, "Соответствует ГОСТ")
    )
    stats: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return {
            "docx_path": self.docx_path,
            "profile_id": self.profile_id,
            "profile_name": self.profile_name,
            "checked_at": self.checked_at,
            "paragraph_count": self.paragraph_count,
            "table_count": self.table_count,
            "summary": self.summary.to_dict(),
            "stats": dict(self.stats),
            "issues": [item.to_dict() for item in self.issues],
        }


def _resolve_target_profile(profile: StyleProfile | str | Path | None) -> StyleProfile:
    if isinstance(profile, StyleProfile):
        return profile
    mgr = ProfileManager()
    if profile is None or str(profile).strip() == "":
        return mgr.get("guap_gost_14") or mgr.get_or_default(DEFAULT_PROFILE_ID)
    raw = str(profile).strip()
    found = mgr.get(raw)
    if found is not None:
        return found
    p = Path(raw)
    if p.is_file():
        import json

        data = json.loads(p.read_text(encoding="utf-8"))
        return StyleProfile.from_dict(data, builtin=False)
    raise NormControlError(f"Профиль оформления не найден: {raw}")


def _paragraph_has_drawing(p: Paragraph) -> bool:
    el = p._element
    return (
        el.find(f".//{{{_NS_W}}}drawing") is not None
        or el.find(f".//{{{_NS_DRAWING}}}inline") is not None
        or el.find(f".//{{{_NS_V}}}imagedata") is not None
    )


def _paragraph_has_omml(p: Paragraph) -> bool:
    el = p._element
    return (
        el.find(f".//{{{_NS_M}}}oMath") is not None
        or el.find(f".//{{{_NS_M}}}oMathPara") is not None
    )


def _paragraph_has_num_pr(p: Paragraph) -> bool:
    ppr = p._element.find(f"{{{_NS_W}}}pPr")
    if ppr is not None and ppr.find(f"{{{_NS_W}}}numPr") is not None:
        return True
    return False


def _footer_has_page_field(section: Any) -> bool:
    """Проверить наличие поля PAGE в нижнем колонтитуле секции."""
    footers = [getattr(section, "footer", None), getattr(section, "even_page_footer", None)]
    for footer in footers:
        if footer is None:
            continue
        el = getattr(footer, "_element", None)
        if el is None:
            continue
        for instr in el.findall(f".//{{{_NS_W}}}instrText"):
            if instr.text and "PAGE" in instr.text.upper() and "NUMPAGES" not in instr.text.upper():
                return True
        for fld in el.findall(f".//{{{_NS_W}}}fldSimple"):
            val = (fld.get(f"{{{_NS_W}}}instr") or "").upper()
            if "PAGE" in val and "NUMPAGES" not in val:
                return True
    return False


def _is_code_listing_table(table: Table) -> bool:
    """Определить, является ли таблица контейнером листинга кода (1×1 моноширинный)."""
    if len(table.rows) != 1 or len(table.columns) != 1:
        return False
    cell = table.rows[0].cells[0]
    mono = 0
    total = 0
    for p in cell.paragraphs:
        for r in p.runs:
            if not (r.text or "").strip():
                continue
            total += 1
            fn = r.font.name or ""
            if _is_monospace_font(fn):
                mono += 1
    return total > 0 and (mono / total) >= 0.6


def _detect_title_page_end(paragraphs: Sequence[Paragraph]) -> int:
    """Вернуть индекс первого абзаца после титульного листа (0, если титульник не обнаружен)."""
    if not paragraphs:
        return 0
    scan_limit = min(len(paragraphs), 45)
    title_hits = 0
    first_structural_idx: int | None = None
    first_break_idx: int | None = None

    for idx in range(scan_limit):
        p = paragraphs[idx]
        txt = (p.text or "").strip()
        low = txt.lower()
        norm_upper = re.sub(r"\s+", " ", txt).strip(" .:").upper()

        if idx > 0 and (norm_upper in _STRUCTURAL_TITLES or _RE_APPENDIX_HEADING.match(txt)):
            first_structural_idx = idx
            break
        if idx == 0 and norm_upper in _STRUCTURAL_TITLES:
            return 0

        if any(kw in low for kw in _TITLE_KEYWORDS):
            title_hits += 1

        if _has_page_break(p) and first_break_idx is None:
            # Разрыв перед абзацем означает, что абзац idx уже на следующей странице
            ppr = p._element.find(f"{{{_NS_W}}}pPr")
            pb_before = ppr is not None and ppr.find(f"{{{_NS_W}}}pageBreakBefore") is not None
            if pb_before and idx > 0:
                first_break_idx = idx
                break
            # Явный <w:br w:type="page"/> внутри абзаца: следующая страница начинается с idx + 1
            first_break_idx = idx + 1
            break

    if title_hits >= 2:
        if first_structural_idx is not None:
            return first_structural_idx
        if first_break_idx is not None:
            return first_break_idx
    elif first_structural_idx is not None and first_structural_idx > 0 and title_hits >= 1:
        return first_structural_idx
    return 0


def _expand_bib_citation_numbers(raw_group: str) -> list[int]:
    """Развернуть выражение внутри квадратных скобок: '1, 3-5' -> [1, 3, 4, 5]."""
    nums: list[int] = []
    for part in re.split(r"[,;]", raw_group):
        s = part.strip()
        if not s:
            continue
        m_range = re.match(r"^(\d+)\s*[–—-]\s*(\d+)$", s)
        if m_range:
            a, b = int(m_range.group(1)), int(m_range.group(2))
            if a <= b and (b - a) <= 50:
                nums.extend(range(a, b + 1))
            else:
                nums.extend([a, b])
        elif s.isdigit():
            nums.append(int(s))
    return nums


def _normalize_structural_heading(text: str) -> str | None:
    cleaned = re.sub(r"\s+", " ", text or "").strip()
    if not cleaned:
        return None
    stripped = cleaned.rstrip(" .:")
    return _STRUCTURAL_TITLES.get(stripped.upper())


def _is_probable_heading(
    p: Paragraph,
    text: str,
    font_info: dict[str, Any],
) -> tuple[bool, int | None, str, bool]:
    """Определить, является ли абзац заголовком раздела/подраздела/пункта.

    Возвращает ``(is_heading, level, num_str, has_dot_after_num)``.
    """
    if not text or len(text) > 220:
        return False, None, "", False
    if _RE_FIG_CAPTION.match(text) or _RE_TABLE_CAPTION.match(text) or _RE_LISTING_CAPTION.match(text):
        return False, None, "", False
    if _RE_TABLE_CONT.match(text):
        return False, None, "", False

    st_low = _style_name_low(p)
    outline_lvl = _effective_outline_level(p)
    is_style_heading = (
        outline_lvl is not None
        or st_low.startswith("heading")
        or st_low.startswith("заголовок")
    )

    m_num = _RE_NUMBERED_HEADING.match(text)
    if m_num:
        num_str = m_num.group(1)
        dot_after_num = bool(m_num.group(2))
        title_part = m_num.group(3).strip()
        lvl = num_str.count(".") + 1
        # Не путаем нумерованный пункт списка «1. Текст...» с заголовком:
        # для 1 уровня без стиля заголовка требуем полужирный или отсутствие точки после цифры
        is_all_bold = bool(font_info.get("all_bold"))
        if is_style_heading:
            return True, min(lvl, 3), num_str, dot_after_num
        if is_all_bold and len(title_part) >= 2 and not text.endswith(";"):
            return True, min(lvl, 3), num_str, dot_after_num
        return False, None, "", False

    if is_style_heading and outline_lvl is not None:
        return True, min(outline_lvl + 1, 3), "", False
    return False, None, "", False


def _compute_summary(
    issues: Sequence[NormControlIssue],
    check_results: dict[str, bool],
) -> NormControlSummary:
    errors = sum(1 for i in issues if i.severity == "error")
    warnings = sum(1 for i in issues if i.severity == "warning")
    infos = sum(1 for i in issues if i.severity == "info")

    total_checks = max(len(check_results), 1)
    passed_checks = sum(1 for ok in check_results.values() if ok)

    # Взвешенный скоринг: каждое нарушенное правило снижает балл с ограничением на повторения
    by_code: dict[str, list[NormControlIssue]] = {}
    for issue in issues:
        by_code.setdefault(issue.code, []).append(issue)

    penalty = 0.0
    for code_issues in by_code.values():
        severities = {i.severity for i in code_issues}
        count = len(code_issues)
        if "error" in severities:
            penalty += 11.0 + min(count - 1, 4) * 1.5
        elif "warning" in severities:
            penalty += 4.5 + min(count - 1, 4) * 0.75
        else:
            penalty += 1.0

    score = max(0.0, min(100.0, round(100.0 - penalty, 1)))
    if errors == 0 and warnings == 0:
        verdict = "Соответствует ГОСТ"
    elif errors == 0 and score >= 80.0:
        verdict = "Соответствует с замечаниями"
    elif errors <= 2 and score >= 55.0:
        verdict = "Требуются доработки"
    else:
        verdict = "Критические нарушения ГОСТ"

    return NormControlSummary(
        total_checks=total_checks,
        passed_checks=passed_checks,
        errors=errors,
        warnings=warnings,
        infos=infos,
        score_percent=score,
        verdict=verdict,
    )


def run_normcontrol(
    docx_path: Path | str,
    *,
    profile: StyleProfile | str | Path | None = None,
    max_per_rule_issues: int = 12,
) -> NormControlReport:
    """Выполнить полный нормоконтроль внешнего ``.docx`` относительно профиля ГОСТ/ГУАП."""
    path = Path(docx_path)
    if not path.is_file():
        raise FileNotFoundError(f"Файл .docx не найден: {path}")

    target_profile = _resolve_target_profile(profile)

    # Обязательная проверка безопасности ZIP до открытия python-docx
    try:
        with zipfile.ZipFile(path, "r") as zf:
            validate_zip_archive(zf, archive_label="файле .docx")
    except zipfile.BadZipFile as exc:
        raise NormControlError(f"Файл не является корректным архивом .docx: {path}") from exc
    except ZipSecurityError as exc:
        raise NormControlError(str(exc)) from exc

    try:
        doc = Document(str(path))
    except Exception as exc:  # noqa: BLE001
        raise NormControlError(f"Не удалось прочитать .docx ({path.name}): {exc}") from exc

    issues: list[NormControlIssue] = []
    rule_counts: dict[str, int] = {}

    def add_issue(
        *,
        code: str,
        category: str,
        severity: str,
        location: str,
        message: str,
        recommendation: str,
        paragraph_index: int | None = None,
        table_index: int | None = None,
        snippet: str = "",
    ) -> None:
        cur = rule_counts.get(code, 0)
        if cur >= max_per_rule_issues:
            return
        rule_counts[code] = cur + 1
        issues.append(
            NormControlIssue(
                code=code,
                category=category,
                severity=severity,
                location=location,
                paragraph_index=paragraph_index,
                table_index=table_index,
                message=message,
                recommendation=recommendation,
                snippet=snippet,
            )
        )

    # Флаги прохождения базовых проверок для сводки
    checks: dict[str, bool] = {
        "page_size_a4": True,
        "page_margins": True,
        "first_page_footer": True,
        "page_number_field": True,
        "body_font_family": True,
        "body_font_size": True,
        "body_line_spacing": True,
        "body_first_line_indent": True,
        "body_alignment": True,
        "required_sections": True,
        "heading_punctuation": True,
        "heading_hierarchy": True,
        "captions_and_refs": True,
        "bibliography": True,
        "guap_brand": True,
    }

    # ------------------------------------------------------------------
    # 1. Страница, поля и колонтитулы
    # ------------------------------------------------------------------
    exp_top = float(target_profile.margin_top_cm)
    exp_bottom = float(target_profile.margin_bottom_cm)
    exp_left = float(target_profile.margin_left_cm)
    exp_right = float(target_profile.margin_right_cm)
    exp_font_size = float(target_profile.body_font_size)
    exp_indent = float(target_profile.first_line_indent_cm)
    exp_line_spacing = float(target_profile.line_spacing)

    has_any_page_field = False
    for sec_idx, sec in enumerate(doc.sections, start=1):
        sec_loc = f"Секция {sec_idx}"
        w_cm = _emu_to_cm(sec.page_width)
        h_cm = _emu_to_cm(sec.page_height)
        if w_cm is not None and h_cm is not None:
            if abs(w_cm - _A4_WIDTH_CM) > _A4_TOL_CM or abs(h_cm - _A4_HEIGHT_CM) > _A4_TOL_CM:
                checks["page_size_a4"] = False
                add_issue(
                    code="page_size",
                    category=CAT_PAGE,
                    severity="error",
                    location=sec_loc,
                    message=f"Формат страницы {w_cm:.1f}×{h_cm:.1f} см не соответствует книжному A4 (21.0×29.7 см).",
                    recommendation="Установите формат страницы A4 (21.0×29.7 см), книжная ориентация.",
                )

        margins_actual = (
            ("верхнее", _emu_to_cm(sec.top_margin), exp_top),
            ("нижнее", _emu_to_cm(sec.bottom_margin), exp_bottom),
            ("левое", _emu_to_cm(sec.left_margin), exp_left),
            ("правое", _emu_to_cm(sec.right_margin), exp_right),
        )
        bad_margins: list[str] = []
        for m_label, actual_val, exp_val in margins_actual:
            if actual_val is None or abs(actual_val - exp_val) > _MARGIN_TOL_CM:
                a_str = f"{actual_val:.2f}" if actual_val is not None else "—"
                bad_margins.append(f"{m_label}: {a_str} см (ожидается {exp_val:.1f} см)")
        if bad_margins:
            checks["page_margins"] = False
            add_issue(
                code="page_margin",
                category=CAT_PAGE,
                severity="error",
                location=sec_loc,
                message="Поля страницы не соответствуют профилю: " + "; ".join(bad_margins) + ".",
                recommendation=(
                    f"Задайте поля страницы: верхнее {exp_top:.1f} см, нижнее {exp_bottom:.1f} см, "
                    f"левое {exp_left:.1f} см, правое {exp_right:.1f} см."
                ),
            )

        if _footer_has_page_field(sec):
            has_any_page_field = True

    if doc.sections:
        if not bool(doc.sections[0].different_first_page_header_footer):
            checks["first_page_footer"] = False
            add_issue(
                code="first_page_footer",
                category=CAT_PAGE,
                severity="warning",
                location="Секция 1",
                message="Не включён особый колонтитул для первой страницы (номер может печататься на титульном листе).",
                recommendation="Включите параметр «Особый колонтитул для первой страницы» (different_first_page_header_footer).",
            )
        if not has_any_page_field:
            checks["page_number_field"] = False
            add_issue(
                code="page_number_field",
                category=CAT_PAGE,
                severity="error",
                location="Нижний колонтитул",
                message="В нижнем колонтитуле не найдено автополе нумерации страниц PAGE.",
                recommendation="Добавьте поле PAGE в нижний колонтитул по центру (Times New Roman, без точки).",
            )

    # ------------------------------------------------------------------
    # Подготовка прохода по абзацам и таблицам
    # ------------------------------------------------------------------
    default_font, default_size = _get_doc_defaults_font(doc)
    paragraphs = list(doc.paragraphs)
    tables = list(doc.tables)
    title_end_idx = _detect_title_page_end(paragraphs)

    found_structural: set[str] = set()
    has_toc = False
    headings_seen: list[tuple[int, int, str]] = []  # (p_idx_1based, level, num_str)

    declared_figs: dict[str, int] = {}
    declared_tables: dict[str, int] = {}
    declared_listings: dict[str, int] = {}
    declared_appendices: dict[str, int] = {}

    referenced_figs: dict[str, list[int]] = {}
    referenced_tables: dict[str, list[int]] = {}
    referenced_listings: dict[str, list[int]] = {}
    referenced_appendices: dict[str, list[int]] = {}
    referenced_bibs: dict[int, list[int]] = {}

    in_bib_section = False
    in_toc_block = False
    bib_numbers: list[tuple[int, int]] = []  # (p_idx_1based, number)
    bib_auto_count = 0

    body_checked_count = 0

    for idx0, p in enumerate(paragraphs):
        p_num = idx0 + 1
        loc = f"Абзац #{p_num}"
        text = (p.text or "").strip()
        st_low = _style_name_low(p)

        if _has_toc_field(p) or st_low.startswith("toc"):
            has_toc = True
            in_toc_block = True
            continue

        # Пропускаем титульный лист
        if idx0 < title_end_idx:
            continue

        # Пропускаем пустые разделительные абзацы и абзацы только с рисунками
        if not text:
            continue

        # Проверка структурных элементов
        struct_name = _normalize_structural_heading(text)
        if struct_name is not None:
            in_toc_block = False
            found_structural.add(struct_name)
            in_bib_section = struct_name == "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
            if struct_name == "СОДЕРЖАНИЕ":
                has_toc = True
            if text.endswith("."):
                checks["heading_punctuation"] = False
                add_issue(
                    code="heading_trailing_dot",
                    category=CAT_STRUCT,
                    severity="error",
                    location=loc,
                    paragraph_index=p_num,
                    message=f"Точка в конце структурного заголовка «{_snippet(text, 60)}».",
                    recommendation="Удалите точку в конце заголовка структурного элемента (ГОСТ 7.32-2017).",
                    snippet=_snippet(text),
                )
            continue

        # Проверка заголовка приложения
        m_app = _RE_APPENDIX_HEADING.match(text)
        if m_app and len(text) <= 120:
            in_toc_block = False
            in_bib_section = False
            app_letter = m_app.group(1).upper()
            declared_appendices.setdefault(app_letter, p_num)
            continue

        # Если мы находимся внутри визуальных строк TOC до следующего заголовка
        if in_toc_block and (st_low.startswith("toc") or re.search(r"\t\d+\s*$", text)):
            continue
        in_toc_block = False

        font_info = _effective_paragraph_fonts(p, default_font, default_size)
        fmt_info = _effective_paragraph_format(p)

        # Проверяем, не заголовок ли это раздела/подраздела/пункта
        is_head, h_level, h_num_str, dot_after_num = _is_probable_heading(p, text, font_info)
        if is_head and h_level is not None and not in_bib_section:
            headings_seen.append((p_num, h_level, h_num_str))
            if text.endswith("."):
                checks["heading_punctuation"] = False
                add_issue(
                    code="heading_trailing_dot",
                    category=CAT_STRUCT,
                    severity="error",
                    location=loc,
                    paragraph_index=p_num,
                    message=f"Точка в конце заголовка «{_snippet(text, 70)}».",
                    recommendation="Удалите точку в конце заголовка раздела/подраздела.",
                    snippet=_snippet(text),
                )
            if dot_after_num:
                checks["heading_punctuation"] = False
                add_issue(
                    code="heading_number_dot",
                    category=CAT_STRUCT,
                    severity="warning",
                    location=loc,
                    paragraph_index=p_num,
                    message=f"Точка после номера заголовка «{h_num_str}.» в «{_snippet(text, 65)}».",
                    recommendation="По ГОСТ 7.32-2017 точка после номера раздела/подраздела не ставится.",
                    snippet=_snippet(text),
                )
            continue

        # Подписи рисунков, таблиц, листингов
        m_fig = _RE_FIG_CAPTION.match(text)
        if m_fig:
            fig_id = m_fig.group(1)
            sep = m_fig.group(2) or ""
            tail = (m_fig.group(3) or "").strip()
            declared_figs.setdefault(fig_id, p_num)
            if sep not in ("–", "—", "-") or not tail:
                checks["captions_and_refs"] = False
                add_issue(
                    code="caption_format",
                    category=CAT_REFS,
                    severity="warning",
                    location=loc,
                    paragraph_index=p_num,
                    message=f"Нестандартный формат подписи рисунка: «{_snippet(text, 70)}».",
                    recommendation="Используйте формат «Рисунок N – Название» (с тире и без точки в конце).",
                    snippet=_snippet(text),
                )
            elif text.endswith("."):
                checks["captions_and_refs"] = False
                add_issue(
                    code="caption_trailing_dot",
                    category=CAT_REFS,
                    severity="warning",
                    location=loc,
                    paragraph_index=p_num,
                    message=f"Точка в конце подписи рисунка: «{_snippet(text, 70)}».",
                    recommendation="Удалите точку в конце подписи рисунка.",
                    snippet=_snippet(text),
                )
            continue

        m_tbl = _RE_TABLE_CAPTION.match(text)
        if m_tbl:
            tbl_id = m_tbl.group(1)
            sep = m_tbl.group(2) or ""
            tail = (m_tbl.group(3) or "").strip()
            declared_tables.setdefault(tbl_id, p_num)
            if sep not in ("–", "—", "-") or not tail:
                checks["captions_and_refs"] = False
                add_issue(
                    code="caption_format",
                    category=CAT_REFS,
                    severity="warning",
                    location=loc,
                    paragraph_index=p_num,
                    message=f"Нестандартный формат подписи таблицы: «{_snippet(text, 70)}».",
                    recommendation="Используйте формат «Таблица N – Название» без точки в конце.",
                    snippet=_snippet(text),
                )
            elif text.endswith("."):
                checks["captions_and_refs"] = False
                add_issue(
                    code="caption_trailing_dot",
                    category=CAT_REFS,
                    severity="warning",
                    location=loc,
                    paragraph_index=p_num,
                    message=f"Точка в конце подписи таблицы: «{_snippet(text, 70)}».",
                    recommendation="Удалите точку в конце подписи таблицы.",
                    snippet=_snippet(text),
                )
            continue

        if _RE_TABLE_CONT.match(text):
            continue

        m_lst = _RE_LISTING_CAPTION.match(text)
        if m_lst:
            lst_id = m_lst.group(1)
            sep = m_lst.group(2) or ""
            tail = (m_lst.group(3) or "").strip()
            declared_listings.setdefault(lst_id, p_num)
            if sep not in ("–", "—", "-") or not tail:
                checks["captions_and_refs"] = False
                add_issue(
                    code="caption_format",
                    category=CAT_REFS,
                    severity="warning",
                    location=loc,
                    paragraph_index=p_num,
                    message=f"Нестандартный формат подписи листинга: «{_snippet(text, 70)}».",
                    recommendation="Используйте формат «Листинг N – Название» без точки в конце.",
                    snippet=_snippet(text),
                )
            continue

        # Внутри списка использованных источников
        if in_bib_section:
            m_bib = _RE_BIB_ITEM.match(text)
            if m_bib:
                bib_numbers.append((p_num, int(m_bib.group(1))))
            elif _paragraph_has_num_pr(p):
                bib_auto_count += 1
                bib_numbers.append((p_num, bib_auto_count))
            # Проверим шрифт/кегль и в библиографии
            dom_font = font_info.get("font")
            dom_size = font_info.get("size")
            if dom_font and "times new roman" not in dom_font.lower():
                checks["body_font_family"] = False
                add_issue(
                    code="body_font",
                    category=CAT_TYPO,
                    severity="error",
                    location=loc,
                    paragraph_index=p_num,
                    message=f"В списке источников использован шрифт «{dom_font}» вместо Times New Roman.",
                    recommendation="Установите шрифт Times New Roman для всех записей списка источников.",
                    snippet=_snippet(text),
                )
            if dom_size is not None and abs(dom_size - exp_font_size) > 0.6:
                checks["body_font_size"] = False
                add_issue(
                    code="body_font_size",
                    category=CAT_TYPO,
                    severity="error",
                    location=loc,
                    paragraph_index=p_num,
                    message=f"Кегль {dom_size:g} пт в списке источников не соответствует профилю ({exp_font_size:g} пт).",
                    recommendation=f"Приведите кегль списка источников к {exp_font_size:g} пт.",
                    snippet=_snippet(text),
                )
            continue

        # ------------------------------------------------------------------
        # Сбор ссылок и стилистические проверки ГУАП в содержательном тексте
        # ------------------------------------------------------------------
        for m in _RE_FIG_REF.finditer(text):
            referenced_figs.setdefault(m.group(1), []).append(p_num)
        for m in _RE_TABLE_REF.finditer(text):
            referenced_tables.setdefault(m.group(1), []).append(p_num)
        for m in _RE_LISTING_REF.finditer(text):
            referenced_listings.setdefault(m.group(1), []).append(p_num)
        for m in _RE_APPENDIX_REF.finditer(text):
            referenced_appendices.setdefault(m.group(1).upper(), []).append(p_num)
        for m in _RE_BIB_CITATION.finditer(text):
            for num in _expand_bib_citation_numbers(m.group(1)):
                referenced_bibs.setdefault(num, []).append(p_num)

        if _RE_GUAP_TAUTOLOGY.search(text):
            checks["guap_brand"] = False
            add_issue(
                code="guap_brand",
                category=CAT_BIB_STYLE,
                severity="warning",
                location=loc,
                paragraph_index=p_num,
                message="Обнаружена тавтология «Университет ГУАП» (слово «университет» уже входит в аббревиатуру).",
                recommendation="Используйте «ГУАП» или полное наименование «Санкт-Петербургский государственный университет аэрокосмического приборостроения».",
                snippet=_snippet(text),
            )
        elif _RE_GUAP_DECLINED.search(text):
            checks["guap_brand"] = False
            add_issue(
                code="guap_brand",
                category=CAT_BIB_STYLE,
                severity="warning",
                location=loc,
                paragraph_index=p_num,
                message="Аббревиатура «ГУАП» просклонена (например, «в ГУАПе» / «ГУАПа»).",
                recommendation="По правилам брендбука ГУАП аббревиатура не склоняется: пишите «в ГУАП», «студент ГУАП».",
                snippet=_snippet(text),
            )

        # Пропускаем выносные формулы и абзацы с вложенными изображениями для строгих проверок абзаца
        if _paragraph_has_omml(p) or _paragraph_has_drawing(p):
            continue

        # Пропускаем короткие служебные строки («Примечание – ...», «Источник: ...», «где ...»)
        low_text = text.lower()
        is_special_line = (
            low_text.startswith("примечание")
            or low_text.startswith("источник:")
            or low_text.startswith("подрисуночный текст:")
            or low_text.startswith("где ")
        )
        is_list_item = bool(_RE_LIST_ITEM.match(text)) or _paragraph_has_num_pr(p)

        # ------------------------------------------------------------------
        # 2. Шрифт, кегль, интервал, красная строка и выравнивание
        # ------------------------------------------------------------------
        body_checked_count += 1
        dom_font = font_info.get("font")
        dom_size = font_info.get("size")

        if dom_font and "times new roman" not in dom_font.lower() and not _is_monospace_font(dom_font):
            checks["body_font_family"] = False
            add_issue(
                code="body_font",
                category=CAT_TYPO,
                severity="error",
                location=loc,
                paragraph_index=p_num,
                message=f"Использован шрифт «{dom_font}» вместо Times New Roman.",
                recommendation="Замените шрифт основного текста на Times New Roman.",
                snippet=_snippet(text),
            )

        if dom_size is not None and abs(dom_size - exp_font_size) > 0.6:
            checks["body_font_size"] = False
            add_issue(
                code="body_font_size",
                category=CAT_TYPO,
                severity="error",
                location=loc,
                paragraph_index=p_num,
                message=f"Размер шрифта {dom_size:g} пт не соответствует профилю «{target_profile.name}» ({exp_font_size:g} пт).",
                recommendation=f"Установите кегль основного текста {exp_font_size:g} пт.",
                snippet=_snippet(text),
            )

        ls_mult = fmt_info.get("line_spacing_mult")
        if ls_mult is not None and abs(ls_mult - exp_line_spacing) > _LINE_SPACING_TOL:
            checks["body_line_spacing"] = False
            add_issue(
                code="line_spacing",
                category=CAT_TYPO,
                severity="error",
                location=loc,
                paragraph_index=p_num,
                message=f"Межстрочный интервал {ls_mult:.2f} отличается от требуемого ({exp_line_spacing:.2f}).",
                recommendation=f"Установите межстрочный интервал {exp_line_spacing:g} для основного текста.",
                snippet=_snippet(text),
            )

        if not is_list_item and not is_special_line and len(text) >= 25:
            indent_cm = fmt_info.get("first_line_indent_cm")
            if indent_cm is None or abs(indent_cm - exp_indent) > _INDENT_TOL_CM:
                checks["body_first_line_indent"] = False
                actual_s = f"{indent_cm:.2f} см" if indent_cm is not None else "0 см (не задан)"
                add_issue(
                    code="first_line_indent",
                    category=CAT_TYPO,
                    severity="error",
                    location=loc,
                    paragraph_index=p_num,
                    message=f"Абзацный отступ (красная строка) {actual_s}, ожидается {exp_indent:.2f} см.",
                    recommendation=f"Задайте отступ первой строки {exp_indent:.2f} см.",
                    snippet=_snippet(text),
                )

            align = fmt_info.get("alignment")
            if align is not None and align != WD_ALIGN_PARAGRAPH.JUSTIFY:
                checks["body_alignment"] = False
                align_name = str(align).split(".")[-1].split("(")[0].strip()
                add_issue(
                    code="body_alignment",
                    category=CAT_TYPO,
                    severity="warning",
                    location=loc,
                    paragraph_index=p_num,
                    message=f"Выравнивание абзаца ({align_name}) отличается от выравнивания по ширине.",
                    recommendation="Выровняйте абзац основного текста по ширине (JUSTIFY).",
                    snippet=_snippet(text),
                )

    # ------------------------------------------------------------------
    # Проверка таблиц (не листингов кода)
    # ------------------------------------------------------------------
    non_code_tables = 0
    for tbl_idx, tbl in enumerate(tables, start=1):
        if _is_code_listing_table(tbl):
            continue
        non_code_tables += 1
        # Проверим шрифт в ячейках таблицы (выборочно первые 10 ячеек)
        checked_cells = 0
        bad_table_font: str | None = None
        for row in tbl.rows:
            for cell in row.cells:
                if checked_cells >= 12:
                    break
                for cp in cell.paragraphs:
                    if not (cp.text or "").strip():
                        continue
                    checked_cells += 1
                    fi = _effective_paragraph_fonts(cp, default_font, default_size)
                    df = fi.get("font")
                    if df and "times new roman" not in df.lower() and not _is_monospace_font(df):
                        bad_table_font = df
                        break
                if bad_table_font:
                    break
            if bad_table_font or checked_cells >= 12:
                break
        if bad_table_font:
            checks["body_font_family"] = False
            add_issue(
                code="table_font",
                category=CAT_TYPO,
                severity="warning",
                location=f"Таблица #{tbl_idx}",
                table_index=tbl_idx,
                message=f"В ячейках таблицы используется шрифт «{bad_table_font}» вместо Times New Roman.",
                recommendation="Оформите текст ячеек таблицы шрифтом Times New Roman.",
            )

    # ------------------------------------------------------------------
    # 3. Структура документа: обязательные разделы и иерархия заголовков
    # ------------------------------------------------------------------
    for req_sec in _REQUIRED_SECTIONS:
        if req_sec not in found_structural:
            checks["required_sections"] = False
            add_issue(
                code="missing_section",
                category=CAT_STRUCT,
                severity="error",
                location="Документ",
                message=f"Отсутствует обязательный структурный элемент «{req_sec}».",
                recommendation=f"Добавьте раздел «{req_sec}» прописными буквами по центру с новой страницы.",
            )

    if not has_toc and "СОДЕРЖАНИЕ" not in found_structural:
        checks["required_sections"] = False
        add_issue(
            code="missing_toc",
            category=CAT_STRUCT,
            severity="warning",
            location="Документ",
            message="Не обнаружен структурный элемент «СОДЕРЖАНИЕ» (или автополе TOC).",
            recommendation="Добавьте автосодержание «СОДЕРЖАНИЕ» на второй странице документа.",
        )

    prev_lvl = 0
    for h_p_num, h_lvl, h_num_str in headings_seen:
        if prev_lvl == 0 and h_lvl > 1:
            checks["heading_hierarchy"] = False
            add_issue(
                code="heading_hierarchy",
                category=CAT_STRUCT,
                severity="error",
                location=f"Абзац #{h_p_num}",
                paragraph_index=h_p_num,
                message=f"Нарушена иерархия заголовков: подраздел уровня {h_lvl} ({h_num_str or 'без номера'}) идёт раньше раздела 1-го уровня.",
                recommendation="Начинайте основную часть с заголовка раздела 1-го уровня (например, «1 Анализ предметной области»).",
            )
        elif prev_lvl > 0 and h_lvl > prev_lvl + 1:
            checks["heading_hierarchy"] = False
            add_issue(
                code="heading_hierarchy",
                category=CAT_STRUCT,
                severity="error",
                location=f"Абзац #{h_p_num}",
                paragraph_index=h_p_num,
                message=f"Перескок уровня заголовков: с уровня {prev_lvl} сразу на уровень {h_lvl} ({h_num_str or 'без номера'}).",
                recommendation="Соблюдайте последовательность уровней: раздел (1) → подраздел (1.1) → пункт (1.1.1).",
            )
        prev_lvl = h_lvl

    # ------------------------------------------------------------------
    # 4. Перекрёстные ссылки на рисунки, таблицы, листинги и приложения
    # ------------------------------------------------------------------
    for fig_id, p_num in declared_figs.items():
        if fig_id not in referenced_figs:
            checks["captions_and_refs"] = False
            add_issue(
                code="figure_unreferenced",
                category=CAT_REFS,
                severity="warning",
                location=f"Абзац #{p_num}",
                paragraph_index=p_num,
                message=f"Рисунок {fig_id} не упомянут в основном тексте отчёта.",
                recommendation=f"Добавьте ссылку на рисунок {fig_id} в тексте перед ним (например, «как показано на рисунке {fig_id}»).",
            )

    for fig_id, ref_ps in referenced_figs.items():
        if fig_id not in declared_figs:
            checks["captions_and_refs"] = False
            add_issue(
                code="broken_fig_ref",
                category=CAT_REFS,
                severity="error",
                location=f"Абзац #{ref_ps[0]}",
                paragraph_index=ref_ps[0],
                message=f"Битая ссылка в тексте на несуществующий рисунок {fig_id}.",
                recommendation=f"Проверьте номер рисунка {fig_id} или добавьте соответствующую подпись «Рисунок {fig_id} – ...».",
            )

    for tbl_id, p_num in declared_tables.items():
        if tbl_id not in referenced_tables:
            checks["captions_and_refs"] = False
            add_issue(
                code="table_unreferenced",
                category=CAT_REFS,
                severity="warning",
                location=f"Абзац #{p_num}",
                paragraph_index=p_num,
                message=f"Таблица {tbl_id} не упомянута в основном тексте отчёта.",
                recommendation=f"Добавьте ссылку на таблицу {tbl_id} в тексте (например, «представлены в таблице {tbl_id}»).",
            )

    for tbl_id, ref_ps in referenced_tables.items():
        if tbl_id not in declared_tables:
            checks["captions_and_refs"] = False
            add_issue(
                code="broken_table_ref",
                category=CAT_REFS,
                severity="error",
                location=f"Абзац #{ref_ps[0]}",
                paragraph_index=ref_ps[0],
                message=f"Битая ссылка в тексте на несуществующую таблицу {tbl_id}.",
                recommendation=f"Проверьте номер таблицы {tbl_id} или добавьте подпись «Таблица {tbl_id} – ...».",
            )

    for lst_id, ref_ps in referenced_listings.items():
        if lst_id not in declared_listings:
            checks["captions_and_refs"] = False
            add_issue(
                code="broken_listing_ref",
                category=CAT_REFS,
                severity="error",
                location=f"Абзац #{ref_ps[0]}",
                paragraph_index=ref_ps[0],
                message=f"Битая ссылка в тексте на несуществующий листинг {lst_id}.",
                recommendation=f"Проверьте номер листинга {lst_id} или добавьте подпись «Листинг {lst_id} – ...».",
            )

    for app_letter, p_num in declared_appendices.items():
        if app_letter not in referenced_appendices:
            checks["captions_and_refs"] = False
            add_issue(
                code="appendix_unreferenced",
                category=CAT_REFS,
                severity="warning",
                location=f"Абзац #{p_num}",
                paragraph_index=p_num,
                message=f"Приложение {app_letter} не упомянуто в основном тексте отчёта.",
                recommendation=f"По ГОСТ 7.32-2017 на каждое приложение должна быть ссылка в тексте (например, «в приложении {app_letter}»).",
            )

    # ------------------------------------------------------------------
    # 5. Библиография: последовательность нумерации и ссылки [N]
    # ------------------------------------------------------------------
    bib_set: set[int] = set()
    if "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ" in found_structural:
        if not bib_numbers:
            checks["bibliography"] = False
            add_issue(
                code="bib_empty",
                category=CAT_BIB_STYLE,
                severity="warning",
                location="Список источников",
                message="Раздел «СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ» не содержит нумерованных записей.",
                recommendation="Оформите источники пронумерованным списком «1. ...», «2. ...» по ГОСТ Р 7.0.100-2018.",
            )
        else:
            expected_n = 1
            for b_p_num, actual_n in bib_numbers:
                bib_set.add(actual_n)
                if actual_n != expected_n:
                    checks["bibliography"] = False
                    add_issue(
                        code="bib_numbering",
                        category=CAT_BIB_STYLE,
                        severity="error",
                        location=f"Абзац #{b_p_num}",
                        paragraph_index=b_p_num,
                        message=f"Нарушена сквозная нумерация источников: встречен №{actual_n}, ожидался №{expected_n}.",
                        recommendation="Выровняйте последовательную нумерацию списка источников с 1 без пропусков.",
                    )
                    expected_n = actual_n + 1
                else:
                    expected_n += 1

    for cited_n, ref_ps in sorted(referenced_bibs.items()):
        if cited_n < 1 or cited_n not in bib_set:
            checks["bibliography"] = False
            add_issue(
                code="bib_broken_ref",
                category=CAT_BIB_STYLE,
                severity="error",
                location=f"Абзац #{ref_ps[0]}",
                paragraph_index=ref_ps[0],
                message=f"Ссылка на источник [{cited_n}] отсутствует в списке использованных источников.",
                recommendation=f"Добавьте источник №{cited_n} в список использованных источников или исправьте номер ссылки.",
            )

    if bib_set:
        for b_n in sorted(bib_set):
            if b_n not in referenced_bibs:
                checks["bibliography"] = False
                add_issue(
                    code="bib_unreferenced",
                    category=CAT_BIB_STYLE,
                    severity="warning",
                    location="Список источников",
                    message=f"Источник №{b_n} из списка литературы ни разу не упомянут в тексте ([{b_n}]).",
                    recommendation=f"Сошлитесь на источник [{b_n}] в тексте отчёта или исключите неиспользуемый источник.",
                )

    summary = _compute_summary(issues, checks)
    stats = {
        "body_paragraphs_checked": body_checked_count,
        "headings": len(headings_seen),
        "figures": len(declared_figs),
        "tables": len(declared_tables),
        "non_code_tables": non_code_tables,
        "listings": len(declared_listings),
        "appendices": len(declared_appendices),
        "bib_items": len(bib_set),
    }

    return NormControlReport(
        docx_path=str(path),
        profile_id=target_profile.id,
        profile_name=target_profile.name,
        checked_at=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        paragraph_count=len(paragraphs),
        table_count=len(tables),
        issues=issues,
        summary=summary,
        stats=stats,
    )


def format_normcontrol_text(report: NormControlReport) -> str:
    """Отформатировать текстовую сводку нормоконтроля для CLI и буфера обмена."""
    s = report.summary
    lines = [
        f"Нормоконтроль ГОСТ: {Path(report.docx_path).name}",
        f"Профиль: {report.profile_name} ({report.profile_id})",
        f"Дата проверки: {report.checked_at}",
        f"Итог: {s.verdict} — соответствие {s.score_percent:.1f}% "
        f"(проверок пройдено: {s.passed_checks}/{s.total_checks}; "
        f"ошибок: {s.errors}, предупреждений: {s.warnings}, инфо: {s.infos})",
    ]
    if report.issues:
        lines.append("")
        lines.append("Замечания:")
        for idx, issue in enumerate(report.issues, start=1):
            sev = issue.severity.upper()
            lines.append(
                f"  {idx}. [{sev}] ({issue.category}) {issue.location}: {issue.message}"
            )
            if issue.recommendation:
                lines.append(f"     Рекомендация: {issue.recommendation}")
    else:
        lines.append("")
        lines.append("Нарушений ГОСТ не обнаружено.")
    return "\n".join(lines)


def _severity_label_ru(sev: str) -> str:
    return {"error": "Ошибка", "warning": "Предупреждение", "info": "Инфо"}.get(sev, sev)


def _render_normcontrol_html_body(
    report: NormControlReport,
    *,
    font_css: str = "",
) -> str:
    esc = html_mod.escape
    s = report.summary
    score_color = "#15803d" if s.errors == 0 and s.score_percent >= 85 else (
        "#b45309" if s.score_percent >= 60 else "#b91c1c"
    )

    grouped: dict[str, list[NormControlIssue]] = {cat: [] for cat in ALL_CATEGORIES}
    for issue in report.issues:
        grouped.setdefault(issue.category, []).append(issue)

    sections_html: list[str] = []
    if not report.issues:
        sections_html.append(
            '<div class="ok-box">Нарушений ГОСТ по выбранному профилю не обнаружено. '
            "Документ готов к сдаче.</div>"
        )
    else:
        for cat, cat_issues in grouped.items():
            if not cat_issues:
                continue
            rows: list[str] = []
            for item in cat_issues:
                badge_cls = f"badge-{item.severity}"
                snip_html = (
                    f'<div class="snippet">{esc(item.snippet)}</div>' if item.snippet else ""
                )
                rows.append(
                    "<tr>"
                    f'<td><span class="badge {badge_cls}">{esc(_severity_label_ru(item.severity))}</span></td>'
                    f'<td class="loc">{esc(item.location)}</td>'
                    f"<td><div class=\"msg\">{esc(item.message)}</div>{snip_html}</td>"
                    f'<td class="rec">{esc(item.recommendation)}</td>'
                    "</tr>"
                )
            sections_html.append(
                f"<h2>{esc(cat)} ({len(cat_issues)})</h2>"
                "<table>"
                "<thead><tr>"
                '<th style="width:12%">Уровень</th>'
                '<th style="width:14%">Позиция</th>'
                '<th style="width:42%">Замечание</th>'
                '<th style="width:32%">Рекомендация</th>'
                "</tr></thead>"
                "<tbody>" + "".join(rows) + "</tbody></table>"
            )

    st = report.stats
    return f"""<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8">
<title>Чеклист нормоконтроля — {esc(Path(report.docx_path).name)}</title>
<style>
{font_css}
body {{
    font-family: {("'ReportSans', " if font_css else "")}'Segoe UI', Arial, sans-serif;
    color: #1f2937;
    background: #ffffff;
    margin: 24px;
    font-size: 10.5pt;
    line-height: 1.45;
}}
h1 {{
    font-size: 16pt;
    margin: 0 0 6px 0;
    color: #111827;
}}
h2 {{
    font-size: 12pt;
    margin: 18px 0 8px 0;
    color: #1e3a8a;
    border-bottom: 1px solid #d1d5db;
    padding-bottom: 3px;
}}
.meta {{
    color: #4b5563;
    font-size: 9.5pt;
    margin-bottom: 14px;
}}
.summary-grid {{
    width: 100%;
    border-collapse: separate;
    border-spacing: 8px 0;
    margin: 0 -8px 16px -8px;
}}
.kpi {{
    border: 1px solid #d1d5db;
    border-radius: 6px;
    padding: 10px 12px;
    background: #f9fafb;
    text-align: center;
}}
.kpi-val {{
    font-size: 15pt;
    font-weight: bold;
    margin-bottom: 2px;
}}
.kpi-lbl {{
    font-size: 8.5pt;
    color: #4b5563;
}}
.verdict {{
    font-weight: bold;
    color: {score_color};
    margin-bottom: 10px;
}}
.ok-box {{
    border: 1px solid #86efac;
    background: #f0fdf4;
    color: #166534;
    padding: 12px 14px;
    border-radius: 6px;
    font-weight: bold;
}}
table {{
    width: 100%;
    border-collapse: collapse;
    margin-bottom: 12px;
    font-size: 9.2pt;
}}
th, td {{
    border: 1px solid #d1d5db;
    padding: 6px 8px;
    vertical-align: top;
    text-align: left;
}}
th {{
    background: #f3f4f6;
    font-weight: bold;
}}
.loc {{
    white-space: nowrap;
    color: #374151;
}}
.snippet {{
    margin-top: 4px;
    font-size: 8.4pt;
    color: #6b7280;
    font-style: italic;
}}
.rec {{
    color: #1f2937;
}}
.badge {{
    display: inline-block;
    padding: 2px 6px;
    border-radius: 4px;
    font-size: 8.2pt;
    font-weight: bold;
}}
.badge-error {{
    background: #fee2e2;
    color: #991b1b;
    border: 1px solid #fca5a5;
}}
.badge-warning {{
    background: #fef3c7;
    color: #92400e;
    border: 1px solid #fcd34d;
}}
.badge-info {{
    background: #dbeafe;
    color: #1e40af;
    border: 1px solid #93c5fd;
}}
.footer {{
    margin-top: 18px;
    font-size: 8.5pt;
    color: #6b7280;
    border-top: 1px solid #e5e7eb;
    padding-top: 6px;
}}
</style>
</head>
<body>
<h1>Чеклист нормоконтроля ГОСТ / ГУАП</h1>
<div class="meta">
  Файл: <strong>{esc(Path(report.docx_path).name)}</strong> &nbsp;|&nbsp;
  Профиль: <strong>{esc(report.profile_name)}</strong> ({esc(report.profile_id)}) &nbsp;|&nbsp;
  Дата: {esc(report.checked_at)}
</div>
<div class="verdict">Итог: {esc(s.verdict)} ({s.score_percent:.1f}%)</div>
<table class="summary-grid">
  <tr>
    <td class="kpi"><div class="kpi-val" style="color:{score_color}">{s.score_percent:.1f}%</div><div class="kpi-lbl">Соответствие ГОСТ</div></td>
    <td class="kpi"><div class="kpi-val" style="color:#b91c1c">{s.errors}</div><div class="kpi-lbl">Ошибок</div></td>
    <td class="kpi"><div class="kpi-val" style="color:#b45309">{s.warnings}</div><div class="kpi-lbl">Предупреждений</div></td>
    <td class="kpi"><div class="kpi-val" style="color:#1e40af">{s.infos}</div><div class="kpi-lbl">Инфо</div></td>
    <td class="kpi"><div class="kpi-val">{s.passed_checks}/{s.total_checks}</div><div class="kpi-lbl">Проверок пройдено</div></td>
  </tr>
</table>
{"".join(sections_html)}
<div class="footer">
  Абзацев: {report.paragraph_count} · Таблиц: {report.table_count} · Заголовков: {st.get('headings', 0)} ·
  Рисунков: {st.get('figures', 0)} · Источников: {st.get('bib_items', 0)} · Сформировано GostGUAP Report (офлайн).
</div>
</body>
</html>
"""


def export_normcontrol_html(report: NormControlReport, out_path: Path | str) -> Path:
    """Сохранить самодостаточный HTML-чеклист нормоконтроля."""
    dest = Path(out_path)
    dest.parent.mkdir(parents=True, exist_ok=True)
    html_text = _render_normcontrol_html_body(report)
    dest.write_text(html_text, encoding="utf-8")
    return dest


def _find_pdf_font_files() -> tuple[Path | None, Path | None]:
    reg: Path | None = None
    bold: Path | None = None
    for cand in _FONT_PDF_CANDIDATES:
        p = Path(cand)
        if p.is_file():
            reg = p
            break
    for cand in _FONT_PDF_BOLD_CANDIDATES:
        p = Path(cand)
        if p.is_file():
            bold = p
            break
    return reg, bold


def export_normcontrol_pdf(report: NormControlReport, out_path: Path | str) -> Path:
    """Офлайн-экспорт PDF-чеклиста нормоконтроля через PyMuPDF (без PySide6 и MS Word)."""
    import pymupdf

    dest = Path(out_path)
    dest.parent.mkdir(parents=True, exist_ok=True)

    reg_font, bold_font = _find_pdf_font_files()
    archive = None
    font_css = ""
    if reg_font is not None:
        archive = pymupdf.Archive(str(reg_font.parent))
        font_css = (
            f"@font-face {{ font-family: 'ReportSans'; src: url('{reg_font.name}'); font-weight: normal; }}\n"
        )
        if bold_font is not None and bold_font.parent == reg_font.parent:
            font_css += (
                f"@font-face {{ font-family: 'ReportSans'; src: url('{bold_font.name}'); font-weight: bold; }}\n"
            )

    html_text = _render_normcontrol_html_body(report, font_css=font_css)

    buf = io.BytesIO()
    story = pymupdf.Story(html=html_text, archive=archive)
    writer = pymupdf.DocumentWriter(buf)
    mediabox = pymupdf.paper_rect("a4")
    where = mediabox + (36, 36, -36, -36)
    more = 1
    max_pages = 50
    page_num = 0
    while more and page_num < max_pages:
        dev = writer.begin_page(mediabox)
        more, _ = story.place(where)
        story.draw(dev)
        writer.end_page()
        page_num += 1
    writer.close()

    # Сжимаем PDF и делаем subsetting шрифтов, чтобы итоговый файл весил ~25-60 КБ
    buf.seek(0)
    with pymupdf.open(stream=buf.read(), filetype="pdf") as pdf_doc:
        try:
            pdf_doc.subset_fonts()
        except Exception:  # noqa: BLE001
            pass
        pdf_doc.save(str(dest), deflate=True, garbage=3)

    return dest
