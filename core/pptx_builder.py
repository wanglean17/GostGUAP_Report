"""Движок генерации фирменных презентаций ГУАП (.pptx) без зависимостей от PySide6.

Работает полностью офлайн на базе очищенного шаблона ``assets/templates/pptx/guap_16_9.pptx``,
логотипов ``assets/templates/pptx/logos/`` и правил брендбука ГУАП (2023).
"""

from __future__ import annotations

from dataclasses import dataclass, field
from io import BytesIO
import math
from pathlib import Path
import re
from typing import Any

from lxml import etree
from PIL import Image, ImageChops, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Cm, Pt

from core.formula_omml import latex_to_unicode
from core.paths import get_asset_path

# ---------------------------------------------------------------------------
# Константы брендбука ГУАП
# ---------------------------------------------------------------------------

GUAP_BLUE = "#005AAA"
GUAP_DARK_BLUE = "#002C5F"
GUAP_CYAN = "#00B8EE"
GUAP_MAGENTA = "#AB3A8D"
GUAP_RED = "#E4003A"
GUAP_DARK_TEXT = "#242834"
GUAP_META_TEXT = "#475467"
GUAP_MUTED_TEXT = "#64748B"
GUAP_LIGHT_BG = "#F2F6FA"
GUAP_ZEBRA_BG = "#F5F8FC"
GUAP_BORDER = "#CBD5E1"
GUAP_DIVIDER_LIGHT = "#E2E8F0"
GUAP_WHITE = "#FFFFFF"

DEFAULT_CORNER_RADIUS_RATIO = 0.12
SUPPORTED_LANGUAGES: tuple[str, ...] = ("ru", "en")
SUPPORTED_FONTS: tuple[str, ...] = ("Arial", "Roboto")
SUPPORTED_TITLE_THEMES: tuple[str, ...] = ("white", "arcs", "blue")
SLIDE_KINDS: tuple[str, ...] = (
    "title",
    "goal_tasks",
    "text_1col",
    "text_2col",
    "table",
    "figure",
    "diagram",
    "section",
    "closing",
)

# Имена нативных макетов в очищенном assets/templates/pptx/guap_16_9.pptx
LAYOUT_TITLE = "Титульная страница"
LAYOUT_TEXT_1COL = "Текст - один блок"
LAYOUT_TEXT_2COL = "Текст - два блока"
LAYOUT_BLANK_WITH_TITLE = "Пустой слайд с заголовком"
LAYOUT_CLOSING_CONTACTS = "Завершение презентации 4 - с контактами"
LAYOUT_BLANK = "Пустой слайд"

# Единая строгая сетка контентных слайдов (16:9, 33.87 × 19.05 см)
SLIDE_WIDTH_CM = 33.87
SLIDE_HEIGHT_CM = 19.05
CONTENT_LEFT_CM = 1.50
CONTENT_RIGHT_CM = 32.35
CONTENT_TOP_CM = 3.40
FOOTER_LINE_TOP_CM = 17.68
FOOTER_SAFE_GAP_CM = 0.50
SAFE_CONTENT_BOTTOM_CM = FOOTER_LINE_TOP_CM - FOOTER_SAFE_GAP_CM  # 17.18 см (зазор >= 0.5 см до линии футера)
CONTENT_BOTTOM_CM = 17.40
CONTENT_WIDTH_CM = CONTENT_RIGHT_CM - CONTENT_LEFT_CM  # 30.85 см
CONTENT_HEIGHT_CM = CONTENT_BOTTOM_CM - CONTENT_TOP_CM  # 14.00 см
CONTENT_3Q_WIDTH_CM = 23.00  # правило ¾ ширины (23.0 см из 30.85 см)
BULLET_FONT_STEPS_PT: tuple[float, ...] = (18.0, 16.0, 15.0, 14.0, 13.0, 12.0, 11.0)
_FONT_LINE_HEIGHT_FACTOR = 1.16

_LATEX_BLOCK_RE = re.compile(r"\$\$(.+?)\$\$", re.DOTALL)
_LATEX_INLINE_RE = re.compile(r"\$([^$\n]+?)\$")
_CAPTION_PREFIX_RE = re.compile(
    r"^(?:таблица|table|рисунок|figure|листинг|listing)\s+[\dA-Za-zА-Яа-я.]+\s*[–—-]\s*",
    re.IGNORECASE,
)


def _clean_latex_fragment(expr: str) -> str:
    """Перевести один LaTeX-фрагмент в чистый Unicode-текст для PowerPoint."""
    raw = (expr or "").strip()
    if not raw:
        return ""
    raw = re.sub(r"\\(?:qquad|quad|;|,|:)\s*", " ", raw)
    raw = raw.replace(r"\!", "")
    try:
        uni = latex_to_unicode(raw)
    except Exception:
        uni = raw
    # Дочистка возможных остатков команд LaTeX
    uni = uni.replace(r"\%", "%").replace(r"\_", "_").replace(r"\{", "{").replace(r"\}", "}")
    uni = uni.replace("\\", "").replace("$", "")
    return re.sub(r"\s+", " ", uni).strip()


def _clean_slide_text(text: str) -> str:
    """Очистить текст слайда от сырого LaTeX ($...$ / $$...$$) с переводом в Unicode."""
    if not text:
        return ""
    s = str(text)
    if "$" not in s and "\\" not in s:
        return s

    def _repl(match: re.Match[str]) -> str:
        return _clean_latex_fragment(match.group(1))

    s = _LATEX_BLOCK_RE.sub(_repl, s)
    s = _LATEX_INLINE_RE.sub(_repl, s)
    # Если остались одиночные служебные слеши/доллары вроде \le без $
    if "\\" in s:
        s = re.sub(r"\\(?:qquad|quad|;|,|:)\s*", " ", s)
        s = re.sub(r"\\(le|ge|ne|approx|cdot|times|varphi|phi|alpha|beta|gamma|delta|sum|infty|log|ln)\b", lambda m: _clean_latex_fragment(m.group(0)), s)
    s = s.replace("$", "")
    # Сохраняем явные переносы строк, нормализуя пробелы внутри каждой строки
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in s.splitlines()]
    return "\n".join(lines).strip()


def _is_duplicate_caption(caption: str, title: str) -> bool:
    """Вернуть True, если подпись полностью повторяет заголовок слайда (не добавляя новой информации)."""
    c = _clean_slide_text(caption)
    t = _clean_slide_text(title)
    if not c or not t:
        return False

    def _norm(val: str) -> str:
        return re.sub(r"\s+", " ", val.lower().replace("ё", "е")).strip(" .:;–—-")

    nc = _norm(c)
    nt = _norm(t)
    if nc == nt:
        return True
    nc_core = _norm(_CAPTION_PREFIX_RE.sub("", c))
    if nc_core and nc_core == nt:
        return True
    return False


class PresentationBuildError(Exception):
    """Ошибка валидации спецификации или сборки .pptx презентации."""


# ---------------------------------------------------------------------------
# Реестр 12 подразделений ГУАП
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class InstituteInfo:
    code: str
    name_ru: str
    name_en: str
    keywords: tuple[str, ...]

    def display_name(self, language: str = "ru") -> str:
        return self.name_en if language == "en" else self.name_ru

    def logo_path(self, *, on_dark: bool) -> Path:
        suffix = "" if on_dark else "_blue"
        return get_asset_path("templates", "pptx", "logos", "institutes", f"{self.code}{suffix}.png")


GUAP_INSTITUTES: dict[str, InstituteInfo] = {
    "i01": InstituteInfo(
        code="i01",
        name_ru="Институт аэрокосмических приборов и систем",
        name_en="Institute of Aerospace Instrumentation and Systems",
        keywords=(
            "i01", "иапс", "институт №1", "институт 1", "№ 1", "факультет 1",
            "аэрокосмическ", "приборов и систем", "aerospace instrumentation",
        ),
    ),
    "i02": InstituteInfo(
        code="i02",
        name_ru="Институт радиотехники и инфокоммуникационных технологий",
        name_en="Institute of Radio Engineering and Infocommunication Technologies",
        keywords=(
            "i02", "ирит", "институт №2", "институт 2", "№ 2", "факультет 2",
            "радиотехник", "инфокоммуникацион", "radio engineering", "infocommunication",
        ),
    ),
    "i03": InstituteInfo(
        code="i03",
        name_ru="Институт киберфизических систем",
        name_en="Institute of Cyberphysical Systems",
        keywords=(
            "i03", "икфс", "институт №3", "институт 3", "№ 3", "факультет 3",
            "киберфизическ", "инновационных технологий", "cyberphysical",
        ),
    ),
    "i04": InstituteInfo(
        code="i04",
        name_ru="Институт информационных технологий и программирования",
        name_en="Institute of Information Technologies and Programming",
        keywords=(
            "i04", "иитп", "институт №4", "институт 4", "№ 4", "факультет 4",
            "информационных технологий", "программирования", "information technologies",
            "programming",
        ),
    ),
    "i08": InstituteInfo(
        code="i08",
        name_ru="Институт технологий предпринимательства и права",
        name_en="Institute of Technology of Entrepreneurship and Law",
        keywords=(
            "i08", "итпп", "институт №8", "институт 8", "№ 8", "факультет 8",
            "предпринимательства", "права", "entrepreneurship",
        ),
    ),
    "ifpti": InstituteInfo(
        code="ifpti",
        name_ru="Институт фундаментальной подготовки и технологических инноваций",
        name_en="Institute of Fundamental Training and Technological Innovations",
        keywords=(
            "ifpti", "ифпти", "фундаментальной подготовки", "технологических инноваций",
            "fundamental training", "technological innovations",
        ),
    ),
    "igf": InstituteInfo(
        code="igf",
        name_ru="Ивангородский филиал",
        name_en="Ivangorod Branch",
        keywords=("igf", "игф", "ивангород", "ivangorod"),
    ),
    "humf": InstituteInfo(
        code="humf",
        name_ru="Гуманитарный факультет",
        name_en="Faculty of Humanities",
        keywords=("humf", "гф", "гуманитарн", "humanities"),
    ),
    "fspo": InstituteInfo(
        code="fspo",
        name_ru="Факультет среднего профессионального образования",
        name_en="Faculty of Secondary Vocational Education",
        keywords=("fspo", "фспо", "среднего профессионального", "колледж", "vocational"),
    ),
    "fdpo": InstituteInfo(
        code="fdpo",
        name_ru="Факультет дополнительного профессионального образования",
        name_en="Faculty of Additional Professional Education",
        keywords=("fdpo", "фдпо", "дополнительного профессионального", "additional professional"),
    ),
    "indo": InstituteInfo(
        code="indo",
        name_ru="Институт непрерывного и дистанционного образования",
        name_en="Institute of Continuing and Distance Education",
        keywords=("indo", "индо", "непрерывного и дистанционного", "дистанционн", "continuing and distance"),
    ),
    "vuc": InstituteInfo(
        code="vuc",
        name_ru="Военный учебный центр",
        name_en="Military Training Center",
        keywords=("vuc", "вуц", "военный учебный", "военн", "military training"),
    ),
}


def resolve_institute_code(text: str) -> str:
    """Подобрать код подразделения ГУАП (один из 12) по тексту/названию/аббревиатуре.

    Возвращает пустую строку, если подразделение не распознано.
    """
    raw = (text or "").strip().lower()
    if not raw:
        return ""
    if raw in GUAP_INSTITUTES:
        return raw

    # Нормализация пробелов и тире для стабильного поиска
    norm = re.sub(r"\s+", " ", raw.replace("ё", "е"))

    # Сначала точные совпадения по полному названию RU/EN
    for code, info in GUAP_INSTITUTES.items():
        if info.name_ru.lower().replace("ё", "е") in norm or info.name_en.lower() in norm:
            return code

    # Затем поиск по ключевым словам (более длинные фразы имеют приоритет)
    best_code = ""
    best_len = 0
    for code, info in GUAP_INSTITUTES.items():
        for kw in info.keywords:
            kw_norm = kw.lower().replace("ё", "е")
            if len(kw_norm) <= 4 and re.fullmatch(r"[a-zа-я0-9]+", kw_norm):
                matched = bool(re.search(rf"(?<![a-zа-я0-9]){re.escape(kw_norm)}(?![a-zа-я0-9])", norm))
            else:
                matched = kw_norm in norm
            if matched and len(kw_norm) > best_len:
                best_len = len(kw_norm)
                best_code = code
    return best_code


def list_institutes() -> list[InstituteInfo]:
    """Вернуть упорядоченный список всех 12 подразделений ГУАП."""
    return list(GUAP_INSTITUTES.values())


def get_template_path() -> Path:
    """Путь к очищенному шаблону ``assets/templates/pptx/guap_16_9.pptx``."""
    return get_asset_path("templates", "pptx", "guap_16_9.pptx")


def get_university_logo_path(*, language: str = "ru", on_dark: bool, with_descriptor: bool = False) -> Path:
    """Подобрать официальный логотип ГУАП / SUAI под язык и фон слайда."""
    lang = (language or "ru").lower()
    if lang == "en":
        if on_dark:
            return get_asset_path("templates", "pptx", "logos", "suai_w.png")
        return get_asset_path("templates", "pptx", "logos", "suai-desc-line.png")
    if on_dark:
        return get_asset_path("templates", "pptx", "logos", "s_guap_w.png")
    filename = "guap-desc-line.png" if with_descriptor else "guap-main.png"
    return get_asset_path("templates", "pptx", "logos", filename)


# ---------------------------------------------------------------------------
# Модели данных (JSON-сериализуемые dataclasses)
# ---------------------------------------------------------------------------

def _as_str_list(value: Any, field_name: str) -> list[str]:
    if value is None:
        return []
    if not isinstance(value, list):
        raise PresentationBuildError(f"Поле '{field_name}' должно быть списком строк.")
    return [str(x) for x in value]


def _as_table_rows(value: Any) -> list[list[str]]:
    if value is None:
        return []
    if not isinstance(value, list):
        raise PresentationBuildError("Поле 'table_rows' должно быть списком строк таблицы.")
    rows: list[list[str]] = []
    for row in value:
        if not isinstance(row, list):
            raise PresentationBuildError("Каждая строка 'table_rows' должна быть списком ячеек.")
        rows.append([str(cell) for cell in row])
    return rows


@dataclass
class PresentationConfig:
    """Параметры оформления и метаданные презентации ГУАП."""

    title: str = ""
    subtitle: str = ""
    author: str = ""
    supervisor: str = ""
    date_text: str = ""
    institute_code: str = ""
    language: str = "ru"
    font_family: str = "Arial"
    title_theme: str = "white"
    round_image_corner: bool = True
    show_slide_numbers: bool = True
    footer_text: str = ""

    def validate(self) -> None:
        self.language = (self.language or "ru").strip().lower()
        if self.language not in SUPPORTED_LANGUAGES:
            raise PresentationBuildError(
                f"Неподдерживаемый язык '{self.language}'. Допустимо: {', '.join(SUPPORTED_LANGUAGES)}."
            )
        if self.font_family not in SUPPORTED_FONTS:
            raise PresentationBuildError(
                f"Неподдерживаемый шрифт '{self.font_family}'. Допустимо: {', '.join(SUPPORTED_FONTS)}."
            )
        self.title_theme = (self.title_theme or "white").strip().lower()
        if self.title_theme not in SUPPORTED_TITLE_THEMES:
            raise PresentationBuildError(
                f"Неподдерживаемая тема титульного слайда '{self.title_theme}'. "
                f"Допустимо: {', '.join(SUPPORTED_TITLE_THEMES)}."
            )
        code = (self.institute_code or "").strip().lower()
        if code and code not in GUAP_INSTITUTES:
            allowed = ", ".join(GUAP_INSTITUTES.keys())
            raise PresentationBuildError(
                f"Неизвестный код подразделения '{self.institute_code}'. Допустимо: {allowed} (или пустая строка)."
            )
        self.institute_code = code

    def to_dict(self) -> dict[str, Any]:
        return {
            "title": self.title,
            "subtitle": self.subtitle,
            "author": self.author,
            "supervisor": self.supervisor,
            "date_text": self.date_text,
            "institute_code": self.institute_code,
            "language": self.language,
            "font_family": self.font_family,
            "title_theme": self.title_theme,
            "round_image_corner": bool(self.round_image_corner),
            "show_slide_numbers": bool(self.show_slide_numbers),
            "footer_text": self.footer_text,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> PresentationConfig:
        if not isinstance(data, dict):
            raise PresentationBuildError("Блок 'config' должен быть JSON-объектом.")
        cfg = cls(
            title=str(data.get("title", "")),
            subtitle=str(data.get("subtitle", "")),
            author=str(data.get("author", "")),
            supervisor=str(data.get("supervisor", "")),
            date_text=str(data.get("date_text", data.get("year", ""))),
            institute_code=str(data.get("institute_code", "")),
            language=str(data.get("language", "ru")),
            font_family=str(data.get("font_family", "Arial")),
            title_theme=str(data.get("title_theme", "white")),
            round_image_corner=bool(data.get("round_image_corner", True)),
            show_slide_numbers=bool(data.get("show_slide_numbers", True)),
            footer_text=str(data.get("footer_text", "")),
        )
        cfg.validate()
        return cfg


@dataclass
class SlideSpec:
    """Спецификация одного слайда презентации (для CLI JSON и мастера 3.0-2)."""

    kind: str
    title: str = ""
    subtitle: str = ""
    bullets: list[str] = field(default_factory=list)
    right_bullets: list[str] = field(default_factory=list)
    left_heading: str = ""
    right_heading: str = ""
    goal_text: str = ""
    tasks: list[str] = field(default_factory=list)
    table_headers: list[str] = field(default_factory=list)
    table_rows: list[list[str]] = field(default_factory=list)
    table_caption: str = ""
    image_path: str = ""
    image_caption: str = ""
    round_top_left: bool | None = None
    contacts: list[str] = field(default_factory=list)
    speaker_notes: str = ""

    def validate(self) -> None:
        self.kind = (self.kind or "").strip().lower()
        if self.kind not in SLIDE_KINDS:
            raise PresentationBuildError(
                f"Неизвестный тип слайда '{self.kind}'. Допустимо: {', '.join(SLIDE_KINDS)}."
            )

    def to_dict(self) -> dict[str, Any]:
        return {
            "kind": self.kind,
            "title": self.title,
            "subtitle": self.subtitle,
            "bullets": list(self.bullets),
            "right_bullets": list(self.right_bullets),
            "left_heading": self.left_heading,
            "right_heading": self.right_heading,
            "goal_text": self.goal_text,
            "tasks": list(self.tasks),
            "table_headers": list(self.table_headers),
            "table_rows": [list(r) for r in self.table_rows],
            "table_caption": self.table_caption,
            "image_path": self.image_path,
            "image_caption": self.image_caption,
            "round_top_left": self.round_top_left,
            "contacts": list(self.contacts),
            "speaker_notes": self.speaker_notes,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> SlideSpec:
        if not isinstance(data, dict):
            raise PresentationBuildError("Каждый элемент 'slides' должен быть JSON-объектом.")
        rtl_raw = data.get("round_top_left")
        rtl = None if rtl_raw is None else bool(rtl_raw)
        spec = cls(
            kind=str(data.get("kind", "")),
            title=str(data.get("title", "")),
            subtitle=str(data.get("subtitle", "")),
            bullets=_as_str_list(data.get("bullets"), "bullets"),
            right_bullets=_as_str_list(data.get("right_bullets"), "right_bullets"),
            left_heading=str(data.get("left_heading", "")),
            right_heading=str(data.get("right_heading", "")),
            goal_text=str(data.get("goal_text", "")),
            tasks=_as_str_list(data.get("tasks"), "tasks"),
            table_headers=_as_str_list(data.get("table_headers"), "table_headers"),
            table_rows=_as_table_rows(data.get("table_rows")),
            table_caption=str(data.get("table_caption", "")),
            image_path=str(data.get("image_path", "")),
            image_caption=str(data.get("image_caption", "")),
            round_top_left=rtl,
            contacts=_as_str_list(data.get("contacts"), "contacts"),
            speaker_notes=str(data.get("speaker_notes", "")),
        )
        spec.validate()
        return spec


@dataclass
class PresentationSpec:
    """Полная спецификация презентации (config + slides)."""

    config: PresentationConfig
    slides: list[SlideSpec] = field(default_factory=list)

    def validate(self) -> None:
        self.config.validate()
        for slide in self.slides:
            slide.validate()

    def to_dict(self) -> dict[str, Any]:
        return {
            "config": self.config.to_dict(),
            "slides": [s.to_dict() for s in self.slides],
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> PresentationSpec:
        if not isinstance(data, dict):
            raise PresentationBuildError("Корневой JSON презентации должен быть объектом с ключами 'config' и 'slides'.")
        config = PresentationConfig.from_dict(data.get("config") or {})
        raw_slides = data.get("slides")
        if not isinstance(raw_slides, list) or not raw_slides:
            raise PresentationBuildError("Поле 'slides' должно быть непустым списком слайдов.")
        slides = [SlideSpec.from_dict(item) for item in raw_slides]
        spec = cls(config=config, slides=slides)
        spec.validate()
        return spec


# ---------------------------------------------------------------------------
# Обработка изображений (локально через Pillow, без изменения исходника)
# ---------------------------------------------------------------------------

def apply_guap_top_left_rounding(
    image_path: str | Path,
    radius_ratio: float = DEFAULT_CORNER_RADIUS_RATIO,
) -> BytesIO:
    """Вернуть PNG-поток в памяти с фирменным скруглением только верхнего левого угла.

    Исходный файл на диске не изменяется. Для гладкой кромки используется 4× суперсэмплинг.
    """
    src = Path(image_path)
    if not src.is_file():
        raise PresentationBuildError(f"Файл изображения не найден: {src}")

    ratio = max(0.0, min(0.45, float(radius_ratio)))
    with Image.open(src) as img:
        rgba = img.convert("RGBA")
        w, h = rgba.size
        radius = int(round(min(w, h) * ratio))
        if radius <= 0:
            buf = BytesIO()
            rgba.save(buf, format="PNG")
            buf.seek(0)
            return buf

        scale = 4
        mw, mh, mr = w * scale, h * scale, radius * scale
        mask = Image.new("L", (mw, mh), 255)
        draw = ImageDraw.Draw(mask)
        # Вырезаем только верхний левый квадрат и возвращаем в него четверть круга
        draw.rectangle([0, 0, mr, mr], fill=0)
        draw.pieslice([0, 0, 2 * mr, 2 * mr], start=180, end=270, fill=255)
        mask_small = mask.resize((w, h), Image.Resampling.LANCZOS)

        alpha = rgba.getchannel("A")
        combined_alpha = ImageChops.multiply(alpha, mask_small)
        rgba.putalpha(combined_alpha)

        buf = BytesIO()
        rgba.save(buf, format="PNG")
        buf.seek(0)
        return buf


# ---------------------------------------------------------------------------
# Вспомогательные утилиты PowerPoint / XML / расчёта кегля
# ---------------------------------------------------------------------------

def _rgb(hex_color: str) -> RGBColor:
    h = hex_color.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _find_layout(prs: Presentation, name: str):
    for master in prs.slide_masters:
        for layout in master.slide_layouts:
            if layout.name == name:
                return layout
    raise PresentationBuildError(f"В шаблоне отсутствует необходимый макет: '{name}'.")


def _get_placeholder(slide, idx: int):
    for ph in slide.placeholders:
        if ph.placeholder_format.idx == idx:
            return ph
    return None


def _estimate_wrapped_lines(
    text: str,
    width_cm: float,
    font_pt: float,
    *,
    char_width_factor: float = 0.56,
    wrap_safety: float = 0.88,
    first_line_prefix_chars: int = 0,
) -> int:
    """Оценить реальное число визуальных строк текста при переносе по ширине width_cm."""
    raw = (text or "").strip()
    if not raw:
        return 0
    eff_w_cm = max(width_cm - 0.12, 2.0)
    chars_per_line = max(10.0, (eff_w_cm * 28.35) / (font_pt * char_width_factor) * wrap_safety)

    total_lines = 0
    for seg_idx, seg in enumerate(raw.splitlines() or [""]):
        prefix = first_line_prefix_chars if seg_idx == 0 else 0
        words = seg.split()
        if not words:
            total_lines += 1
            continue
        lines_by_words = 1
        cur_len = float(prefix)
        for word in words:
            w_len = len(word)
            if cur_len > 0 and cur_len + 1 + w_len > chars_per_line:
                lines_by_words += 1
                cur_len = 0.0
            if w_len > chars_per_line:
                extra = math.ceil(w_len / chars_per_line) - 1
                lines_by_words += extra
                cur_len = float(w_len - extra * chars_per_line)
            else:
                cur_len = w_len if cur_len == 0 else (cur_len + 1 + w_len)
        lines_by_chars = max(1, math.ceil((len(seg) + prefix) / chars_per_line))
        total_lines += max(lines_by_words, lines_by_chars)
    return max(1, total_lines)


def _estimate_bullets_height_cm(
    items: list[str],
    width_cm: float,
    font_pt: float,
    *,
    line_spacing: float = 1.24,
    space_after_pt: float = 9.0,
    prefix_chars: int = 3,
    char_width_factor: float = 0.56,
    wrap_safety: float = 0.88,
) -> float:
    """Оценить суммарную высоту блока буллитов в сантиметрах с учётом переносов и интервалов."""
    cleaned = [t.strip() for t in items if t and t.strip()]
    if not cleaned:
        return 0.0
    total_lines = sum(
        _estimate_wrapped_lines(
            item,
            width_cm,
            font_pt,
            char_width_factor=char_width_factor,
            wrap_safety=wrap_safety,
            first_line_prefix_chars=prefix_chars,
        )
        for item in cleaned
    )
    line_h_pt = font_pt * _FONT_LINE_HEIGHT_FACTOR * line_spacing
    total_pt = total_lines * line_h_pt + max(0, len(cleaned) - 1) * space_after_pt + 8.0
    return total_pt / 28.3465


def _fit_bullets_layout(
    items: list[str],
    width_cm: float,
    available_height_cm: float,
    *,
    base_pt: float = 18.0,
    base_space_after_pt: float = 10.0,
    line_spacing: float = 1.24,
    prefix_chars: int = 3,
    steps: tuple[float, ...] = BULLET_FONT_STEPS_PT,
) -> tuple[float, float, float]:
    """Подобрать максимальный кегль из ступеней (18..11 пт), space_after и line_spacing,
    чтобы буллиты гарантированно поместились в available_height_cm."""
    cleaned = [t.strip() for t in items if t and t.strip()]
    cand_steps = [pt for pt in steps if pt <= base_pt + 1e-6]
    if not cand_steps:
        cand_steps = [float(base_pt)]
    if not cleaned:
        return (cand_steps[0], float(base_space_after_pt), float(line_spacing))

    for pt in cand_steps:
        scale = pt / max(base_pt, 1.0)
        sa = round(max(3.0, base_space_after_pt * (scale ** 1.35)), 1)
        if pt <= 11.0:
            ls = min(line_spacing, 1.15)
        elif pt <= 13.0:
            ls = min(line_spacing, 1.18)
        elif pt <= 14.0:
            ls = min(line_spacing, 1.22)
        else:
            ls = line_spacing
        est_h = _estimate_bullets_height_cm(
            cleaned, width_cm, pt, line_spacing=ls, space_after_pt=sa, prefix_chars=prefix_chars
        )
        if est_h <= available_height_cm:
            return (pt, sa, ls)

    # Крайний случай экстремального объёма текста: минимальная ступень и плотные интервалы
    min_pt = cand_steps[-1]
    for sa_try, ls_try in ((2.5, 1.12), (2.0, 1.08)):
        est_h = _estimate_bullets_height_cm(
            cleaned, width_cm, min_pt, line_spacing=ls_try, space_after_pt=sa_try, prefix_chars=prefix_chars
        )
        if est_h <= available_height_cm:
            return (min_pt, sa_try, ls_try)
    return (min_pt, 2.0, 1.08)


def _fit_font_size(
    texts: list[str],
    box_width_cm: float,
    box_height_cm: float,
    base_pt: float,
    min_pt: float = 11.0,
    line_spacing: float = 1.22,
    space_after_pt: float = 6.0,
) -> float:
    """Мягкий расчёт кегля под доступную область, чтобы текст не переполнял блок."""
    cleaned = [t.strip() for t in texts if t and t.strip()]
    if not cleaned:
        return base_pt

    pt = float(base_pt)
    while pt > min_pt:
        est_h = _estimate_bullets_height_cm(
            cleaned,
            box_width_cm,
            pt,
            line_spacing=line_spacing,
            space_after_pt=space_after_pt,
            prefix_chars=0,
        )
        if est_h <= box_height_cm:
            return pt
        pt -= 1.0
    return float(min_pt)


def _set_run_font(
    run,
    font_family: str,
    size_pt: float,
    color_hex: str,
    *,
    bold: bool = False,
    italic: bool = False,
) -> None:
    run.font.name = font_family
    run.font.size = Pt(size_pt)
    run.font.color.rgb = _rgb(color_hex)
    run.font.bold = bold
    run.font.italic = italic


def _add_textbox(
    slide,
    left_cm: float,
    top_cm: float,
    width_cm: float,
    height_cm: float,
    text: str,
    *,
    font_family: str,
    size_pt: float,
    color_hex: str = GUAP_DARK_TEXT,
    bold: bool = False,
    italic: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    line_spacing: float = 1.18,
):
    tb = slide.shapes.add_textbox(Cm(left_cm), Cm(top_cm), Cm(width_cm), Cm(height_cm))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Cm(0.05)
    tf.margin_right = Cm(0.05)
    tf.margin_top = Cm(0.03)
    tf.margin_bottom = Cm(0.03)
    lines = text.splitlines() if text else [""]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        run = p.add_run()
        run.text = line
        _set_run_font(run, font_family, size_pt, color_hex, bold=bold, italic=italic)
    return tb


def _add_picture_fit(
    slide,
    image_source: str | Path | BytesIO,
    box_left_cm: float,
    box_top_cm: float,
    box_width_cm: float,
    box_height_cm: float,
    *,
    center_h: bool = True,
    center_v: bool = True,
):
    """Вписать изображение пропорционально в прямоугольник без искажения сторон."""
    if isinstance(image_source, BytesIO):
        image_source.seek(0)
        with Image.open(image_source) as im:
            iw, ih = im.size
        image_source.seek(0)
        src_arg: Any = image_source
    else:
        p = Path(image_source)
        with Image.open(p) as im:
            iw, ih = im.size
        src_arg = str(p)

    if iw <= 0 or ih <= 0:
        raise PresentationBuildError("Изображение имеет нулевой размер.")

    ratio = iw / ih
    box_ratio = box_width_cm / box_height_cm
    if ratio >= box_ratio:
        draw_w = box_width_cm
        draw_h = box_width_cm / ratio
    else:
        draw_h = box_height_cm
        draw_w = box_height_cm * ratio

    left = box_left_cm + (box_width_cm - draw_w) / 2.0 if center_h else box_left_cm
    top = box_top_cm + (box_height_cm - draw_h) / 2.0 if center_v else box_top_cm
    return slide.shapes.add_picture(src_arg, Cm(left), Cm(top), width=Cm(draw_w), height=Cm(draw_h))


def _set_slide_bg(slide, color_hex: str) -> None:
    """Явно задать сплошной цвет фона слайда."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = _rgb(color_hex)


def _set_slide_title(slide, text: str, font_family: str, *, max_width_cm: float = 25.5) -> None:
    clean_title = _clean_slide_text(text)
    if not clean_title:
        return
    pt = _fit_font_size(
        [clean_title], max_width_cm, 2.0, base_pt=25.0, min_pt=20.0, line_spacing=1.08, space_after_pt=0
    )
    _add_textbox(
        slide, CONTENT_LEFT_CM, 0.75, max_width_cm, 2.0, clean_title,
        font_family=font_family, size_pt=pt, color_hex=GUAP_BLUE, bold=True,
        anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.08,
    )


def _decorate_content_chrome(
    slide,
    cfg: PresentationConfig,
    *,
    slide_num: int = 0,
) -> None:
    """Оформить единую шапку (логотип + тонкая полоса-разделитель) и футер на L14."""
    # Логотип университета на белом фоне (правый верхний угол)
    logo = get_university_logo_path(language=cfg.language, on_dark=False, with_descriptor=False)
    if logo.is_file():
        _add_picture_fit(slide, logo, 27.80, 0.80, 4.55, 1.15, center_h=True, center_v=True)

    # Тонкая фирменная градиентно-составная линия-разделитель под шапкой
    bar_y = 2.95
    bar_h = 0.055
    _add_accent_bar(slide, CONTENT_LEFT_CM, bar_y, 9.2, bar_h, GUAP_BLUE)
    _add_accent_bar(slide, CONTENT_LEFT_CM + 9.2, bar_y, 2.4, bar_h, GUAP_MAGENTA)
    _add_accent_bar(slide, CONTENT_LEFT_CM + 11.6, bar_y, 1.1, bar_h, GUAP_RED)
    _add_accent_bar(
        slide, CONTENT_LEFT_CM + 12.7, bar_y + 0.015, CONTENT_WIDTH_CM - 12.7, 0.025, GUAP_DIVIDER_LIGHT
    )

    # Тонкая линия над футером
    _add_accent_bar(slide, CONTENT_LEFT_CM, 17.68, CONTENT_WIDTH_CM, 0.025, GUAP_DIVIDER_LIGHT)

    # Единый нижний колонтитул слева
    footer_label = _clean_slide_text(cfg.footer_text.strip())
    if not footer_label:
        prefix = "SUAI" if cfg.language == "en" else "ГУАП"
        title_clean = _clean_slide_text(cfg.title.strip())
        footer_label = f"{prefix} · {title_clean[:56]}" if title_clean else prefix
    _add_textbox(
        slide, CONTENT_LEFT_CM, 17.85, 26.0, 0.72, footer_label,
        font_family=cfg.font_family, size_pt=10.0, color_hex=GUAP_MUTED_TEXT,
        anchor=MSO_ANCHOR.MIDDLE,
    )

    # Номер слайда справа
    if cfg.show_slide_numbers and slide_num > 0:
        _add_textbox(
            slide, 28.85, 17.85, 3.50, 0.72, str(slide_num),
            font_family=cfg.font_family, size_pt=10.0, color_hex=GUAP_MUTED_TEXT,
            align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE,
        )


def _fill_bullets_frame(
    tf,
    items: list[str],
    *,
    font_family: str,
    size_pt: float,
    color_hex: str = GUAP_DARK_TEXT,
    marker: str = "•  ",
    space_after_pt: float = 8.0,
    line_spacing: float = 1.24,
    numbered: bool = False,
) -> None:
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Cm(0.06)
    tf.margin_right = Cm(0.06)
    tf.margin_top = Cm(0.04)
    tf.margin_bottom = Cm(0.04)
    tf.clear()
    cleaned = [_clean_slide_text(x).strip() for x in items if x and _clean_slide_text(x).strip()]
    if not cleaned:
        return
    for idx, item in enumerate(cleaned):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(space_after_pt)
        p.line_spacing = line_spacing
        prefix = f"{idx + 1}.  " if numbered else marker
        # Аккуратное цветовое выделение маркера/номера без перегруза
        if prefix:
            r_mark = p.add_run()
            r_mark.text = prefix
            _set_run_font(r_mark, font_family, size_pt, GUAP_BLUE, bold=True)
        r_txt = p.add_run()
        r_txt.text = item
        _set_run_font(r_txt, font_family, size_pt, color_hex, bold=False)


def _set_cell_borders(cell, color_hex: str = GUAP_BORDER, width_emu: int = 6350) -> None:
    """Задать тонкие сплошные границы ячейки таблицы PowerPoint через OOXML."""
    tcPr = cell._tc.get_or_add_tcPr()
    hex_val = color_hex.lstrip("#").upper()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)
        ln = etree.SubElement(tcPr, qn(tag))
        ln.set("w", str(width_emu))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        sf = etree.SubElement(ln, qn("a:solidFill"))
        clr = etree.SubElement(sf, qn("a:srgbClr"))
        clr.set("val", hex_val)


def _render_image_placeholder(
    slide,
    left_cm: float,
    top_cm: float,
    width_cm: float,
    height_cm: float,
    label: str,
    font_family: str,
) -> None:
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(left_cm), Cm(top_cm), Cm(width_cm), Cm(height_cm))
    try:
        box.adjustments[0] = 0.04
    except Exception:
        pass
    box.fill.solid()
    box.fill.fore_color.rgb = _rgb(GUAP_LIGHT_BG)
    box.line.color.rgb = _rgb(GUAP_BORDER)
    box.line.width = Pt(1.0)
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = label
    _set_run_font(r, font_family, 15.0, GUAP_MUTED_TEXT, italic=True)


def _add_accent_bar(slide, left_cm: float, top_cm: float, width_cm: float, height_cm: float, color_hex: str) -> None:
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(left_cm), Cm(top_cm), Cm(width_cm), Cm(height_cm))
    bar.fill.solid()
    bar.fill.fore_color.rgb = _rgb(color_hex)
    bar.line.fill.background()


def _resolve_image_path(image_path: str, base_dir: Path | None) -> Path:
    p = Path(image_path)
    if not p.is_absolute() and base_dir is not None:
        candidate = base_dir / p
        if candidate.is_file():
            return candidate
    if not p.is_file():
        raise PresentationBuildError(f"Файл изображения не найден: {image_path}")
    return p


def _place_slide_image(
    slide,
    spec: SlideSpec,
    cfg: PresentationConfig,
    *,
    left_cm: float,
    top_cm: float,
    width_cm: float,
    height_cm: float,
    default_round: bool,
    placeholder_label: str,
    base_dir: Path | None,
) -> None:
    if not spec.image_path.strip():
        _render_image_placeholder(slide, left_cm, top_cm, width_cm, height_cm, placeholder_label, cfg.font_family)
        return
    resolved = _resolve_image_path(spec.image_path.strip(), base_dir)
    should_round = default_round if spec.round_top_left is None else bool(spec.round_top_left)
    if should_round:
        stream = apply_guap_top_left_rounding(resolved, radius_ratio=DEFAULT_CORNER_RADIUS_RATIO)
        _add_picture_fit(slide, stream, left_cm, top_cm, width_cm, height_cm)
    else:
        _add_picture_fit(slide, resolved, left_cm, top_cm, width_cm, height_cm)


def _set_speaker_notes(slide, notes_text: str) -> None:
    text = (notes_text or "").strip()
    if not text:
        return
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.text = text


# ---------------------------------------------------------------------------
# Рендереры 9 типов слайдов
# ---------------------------------------------------------------------------

def _make_white_logo_stream(logo_path: Path) -> BytesIO:
    """Сформировать в памяти чистый белый вариант прозрачного PNG-логотипа для тёмного фона #005AAA."""
    with Image.open(logo_path) as im:
        rgba = im.convert("RGBA")
        alpha = rgba.getchannel("A")
        white = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
        white.putalpha(alpha)
        buf = BytesIO()
        white.save(buf, format="PNG")
        buf.seek(0)
        return buf


def _render_title_slide(prs: Presentation, spec: SlideSpec, cfg: PresentationConfig) -> object:
    is_blue = cfg.title_theme == "blue"
    layout = _find_layout(prs, LAYOUT_BLANK if is_blue else LAYOUT_TITLE)
    slide = prs.slides.add_slide(layout)

    raw_title = spec.title.strip() or cfg.title.strip() or (
        "Заголовок презентации" if cfg.language == "ru" else "Presentation Title"
    )
    title_text = _clean_slide_text(raw_title)
    subtitle_text = _clean_slide_text(spec.subtitle.strip() or cfg.subtitle.strip())
    date_text = _clean_slide_text(cfg.date_text.strip())

    meta_lines: list[str] = []
    if cfg.author.strip():
        meta_lines.append(_clean_slide_text(cfg.author.strip()))
    if cfg.supervisor.strip():
        meta_lines.append(_clean_slide_text(cfg.supervisor.strip()))
    if cfg.institute_code and cfg.institute_code in GUAP_INSTITUTES:
        meta_lines.append(GUAP_INSTITUTES[cfg.institute_code].display_name(cfg.language))

    if is_blue:
        # Чистая тёмно-синяя обложка на L14 с явной заливкой фона #005AAA и белыми логотипами
        _set_slide_bg(slide, GUAP_BLUE)
        # Аккуратные декоративные геометрические акценты в фирменной палитре
        _add_accent_bar(slide, 0.0, 18.70, SLIDE_WIDTH_CM, 0.35, GUAP_DARK_BLUE)
        _add_accent_bar(slide, 0.0, 18.58, 12.0, 0.12, GUAP_CYAN)
        _add_accent_bar(slide, 33.42, 0.0, 0.45, 18.70, GUAP_CYAN)

        uni_logo = get_university_logo_path(language=cfg.language, on_dark=True, with_descriptor=True)
        if uni_logo.is_file():
            _add_picture_fit(slide, uni_logo, 1.50, 1.05, 6.0, 2.0, center_h=False, center_v=True)

        if cfg.institute_code and cfg.institute_code in GUAP_INSTITUTES:
            inst_logo = GUAP_INSTITUTES[cfg.institute_code].logo_path(on_dark=False)
            if inst_logo.is_file():
                _add_picture_fit(
                    slide, _make_white_logo_stream(inst_logo), 23.60, 1.15, 8.60, 1.85, center_h=True, center_v=True
                )

        title_pt = _fit_font_size([title_text], 26.0, 4.6, base_pt=36.0, min_pt=24.0, line_spacing=1.12)
        _add_textbox(
            slide, 1.50, 4.95, 26.0, 4.6, title_text,
            font_family=cfg.font_family, size_pt=title_pt, color_hex=GUAP_WHITE, bold=True,
            anchor=MSO_ANCHOR.BOTTOM, line_spacing=1.12,
        )
        _add_accent_bar(slide, 1.50, 9.95, 4.2, 0.09, GUAP_CYAN)
        if subtitle_text:
            sub_pt = _fit_font_size([subtitle_text], 23.5, 1.6, base_pt=19.0, min_pt=14.0, line_spacing=1.2)
            _add_textbox(
                slide, 1.50, 10.30, 23.5, 1.6, subtitle_text,
                font_family=cfg.font_family, size_pt=sub_pt, color_hex="#DCEEFF", line_spacing=1.2,
            )
        if meta_lines:
            _add_textbox(
                slide, 1.50, 12.60, 20.5, 3.6, "\n".join(meta_lines),
                font_family=cfg.font_family, size_pt=15.0, color_hex=GUAP_WHITE, line_spacing=1.35,
            )
        if date_text:
            _add_textbox(
                slide, 22.65, 16.45, 9.70, 1.0, date_text,
                font_family=cfg.font_family, size_pt=15.0, color_hex="#DCEEFF",
                align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.BOTTOM,
            )
        return slide

    # Фирменная белая обложка с дугами поверх нативного L01
    # Очищаем встроенные плейсхолдеры L01, чтобы не осталось фантомного текста
    for ph_idx in (0, 10, 12):
        ph = _get_placeholder(slide, ph_idx)
        if ph is not None:
            ph.text_frame.clear()

    # Цветной/синий логотип ГУАП/SUAI слева + синий логотип института строго в свободной белой зоне
    uni_logo = get_university_logo_path(language=cfg.language, on_dark=False, with_descriptor=True)
    if uni_logo.is_file():
        _add_picture_fit(slide, uni_logo, 1.50, 0.95, 7.90, 1.60, center_h=False, center_v=True)

    if cfg.institute_code and cfg.institute_code in GUAP_INSTITUTES:
        inst_logo = GUAP_INSTITUTES[cfg.institute_code].logo_path(on_dark=False)
        if inst_logo.is_file():
            _add_picture_fit(slide, inst_logo, 10.00, 0.95, 8.00, 1.55, center_h=False, center_v=True)

    # Тонкая фирменная линейка строго в левой белой зоне до дуг
    _add_accent_bar(slide, 1.50, 3.20, 6.2, 0.085, GUAP_BLUE)
    _add_accent_bar(slide, 7.70, 3.20, 2.4, 0.085, GUAP_MAGENTA)
    _add_accent_bar(slide, 10.10, 3.20, 1.3, 0.085, GUAP_RED)

    # Заголовок работы: тёмно-синий #005AAA, строго до правой малиновой дуги
    title_pt = _fit_font_size([title_text], 19.5, 4.5, base_pt=34.0, min_pt=22.0, line_spacing=1.12)
    _add_textbox(
        slide, 1.50, 4.05, 19.5, 4.5, title_text,
        font_family=cfg.font_family, size_pt=title_pt, color_hex=GUAP_BLUE, bold=True,
        anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.12,
    )
    if subtitle_text:
        sub_pt = _fit_font_size([subtitle_text], 18.5, 1.45, base_pt=18.0, min_pt=13.5, line_spacing=1.2)
        _add_textbox(
            slide, 1.50, 8.85, 18.5, 1.45, subtitle_text,
            font_family=cfg.font_family, size_pt=sub_pt, color_hex=GUAP_DARK_TEXT, line_spacing=1.2,
        )
    if meta_lines:
        meta_pt = _fit_font_size(meta_lines, 18.2, 3.0, base_pt=14.5, min_pt=12.0, line_spacing=1.3)
        _add_textbox(
            slide, 1.50, 10.65, 18.2, 3.05, "\n".join(meta_lines),
            font_family=cfg.font_family, size_pt=meta_pt, color_hex=GUAP_META_TEXT, line_spacing=1.32,
        )
    if date_text:
        _add_textbox(
            slide, 22.65, 16.45, 9.70, 1.0, date_text,
            font_family=cfg.font_family, size_pt=14.5, color_hex=GUAP_BLUE, bold=False,
            align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.BOTTOM,
        )
    return slide


def _render_goal_tasks_slide(
    prs: Presentation,
    spec: SlideSpec,
    cfg: PresentationConfig,
    *,
    slide_num: int = 0,
) -> object:
    slide = prs.slides.add_slide(_find_layout(prs, LAYOUT_BLANK))
    _set_slide_bg(slide, GUAP_WHITE)
    default_title = "Цель и задачи" if cfg.language == "ru" else "Goal and Objectives"
    _set_slide_title(slide, spec.title.strip() or default_title, cfg.font_family)
    _decorate_content_chrome(slide, cfg, slide_num=slide_num)

    goal_label = "ЦЕЛЬ РАБОТЫ" if cfg.language == "ru" else "GOAL"
    tasks_label = "ЗАДАЧИ" if cfg.language == "ru" else "OBJECTIVES"

    # Выделенный блок цели (левая синяя акцент-полоса + светлая плашка)
    goal_box_h = 3.70
    card = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Cm(CONTENT_LEFT_CM), Cm(CONTENT_TOP_CM), Cm(CONTENT_WIDTH_CM), Cm(goal_box_h)
    )
    card.fill.solid()
    card.fill.fore_color.rgb = _rgb(GUAP_LIGHT_BG)
    card.line.color.rgb = _rgb(GUAP_BORDER)
    card.line.width = Pt(0.75)
    _add_accent_bar(slide, CONTENT_LEFT_CM, CONTENT_TOP_CM, 0.28, goal_box_h, GUAP_BLUE)
    _add_accent_bar(slide, CONTENT_LEFT_CM + 0.28, CONTENT_TOP_CM, 0.08, goal_box_h, GUAP_CYAN)

    _add_textbox(
        slide, CONTENT_LEFT_CM + 0.75, CONTENT_TOP_CM + 0.30, 12.0, 0.58, goal_label,
        font_family=cfg.font_family, size_pt=12.5, color_hex=GUAP_BLUE, bold=True,
    )
    goal_text = _clean_slide_text(spec.goal_text.strip() or spec.subtitle.strip())
    goal_pt = _fit_font_size([goal_text], CONTENT_WIDTH_CM - 1.5, goal_box_h - 1.15, base_pt=18.5, min_pt=13.0)
    _add_textbox(
        slide, CONTENT_LEFT_CM + 0.75, CONTENT_TOP_CM + 0.92, CONTENT_WIDTH_CM - 1.5, goal_box_h - 1.15, goal_text,
        font_family=cfg.font_family, size_pt=goal_pt, color_hex=GUAP_DARK_TEXT, bold=False,
        anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.22,
    )

    # Блок задач (с гарантированным безопасным зазором >= 0.5 см до линии футера)
    tasks_top = CONTENT_TOP_CM + goal_box_h + 0.75
    _add_textbox(
        slide, CONTENT_LEFT_CM, tasks_top, 12.0, 0.62, tasks_label,
        font_family=cfg.font_family, size_pt=12.5, color_hex=GUAP_BLUE, bold=True,
    )
    items = [_clean_slide_text(x) for x in (spec.tasks if spec.tasks else spec.bullets) if _clean_slide_text(x)]
    tasks_box_top = tasks_top + 0.68
    tasks_box_w = CONTENT_WIDTH_CM - 1.0
    tasks_box_h = SAFE_CONTENT_BOTTOM_CM - tasks_box_top
    tb = slide.shapes.add_textbox(
        Cm(CONTENT_LEFT_CM), Cm(tasks_box_top), Cm(tasks_box_w), Cm(tasks_box_h)
    )
    pt, sa_pt, ls = _fit_bullets_layout(
        items,
        tasks_box_w,
        tasks_box_h,
        base_pt=18.0,
        base_space_after_pt=10.0,
        line_spacing=1.24,
        prefix_chars=4,
    )
    _fill_bullets_frame(
        tb.text_frame, items, font_family=cfg.font_family, size_pt=pt,
        space_after_pt=sa_pt, line_spacing=ls, numbered=True,
    )
    return slide


def _render_text_1col_slide(
    prs: Presentation,
    spec: SlideSpec,
    cfg: PresentationConfig,
    *,
    slide_num: int = 0,
) -> object:
    slide = prs.slides.add_slide(_find_layout(prs, LAYOUT_BLANK))
    _set_slide_bg(slide, GUAP_WHITE)
    _set_slide_title(slide, spec.title.strip(), cfg.font_family)
    _decorate_content_chrome(slide, cfg, slide_num=slide_num)

    # Явный textbox строго в рабочей зоне (правило ¾ ширины: 23.0 см из 30.85 см)
    raw_items = spec.bullets if spec.bullets else ([spec.subtitle] if spec.subtitle.strip() else [])
    items = [_clean_slide_text(x) for x in raw_items if _clean_slide_text(x)]
    tb_top = 3.50
    tb_h = SAFE_CONTENT_BOTTOM_CM - tb_top  # 13.68 см (зазор >= 0.5 см до линии футера 17.68 см)
    tb = slide.shapes.add_textbox(Cm(CONTENT_LEFT_CM), Cm(tb_top), Cm(CONTENT_3Q_WIDTH_CM), Cm(tb_h))
    eff_pt, eff_sa, eff_ls = _fit_bullets_layout(
        items,
        CONTENT_3Q_WIDTH_CM,
        tb_h,
        base_pt=18.0,
        base_space_after_pt=11.0,
        line_spacing=1.28,
        prefix_chars=3,
    )
    _fill_bullets_frame(
        tb.text_frame, items, font_family=cfg.font_family, size_pt=eff_pt,
        marker="–  ", space_after_pt=eff_sa, line_spacing=eff_ls,
    )

    # Если передан subtitle и отдельные bullets — показываем аккуратный callout справа
    subtitle_clean = _clean_slide_text(spec.subtitle.strip())
    if subtitle_clean and spec.bullets:
        c_left = CONTENT_LEFT_CM + CONTENT_3Q_WIDTH_CM + 0.90  # 25.40 см
        c_w = CONTENT_RIGHT_CM - c_left  # 6.95 см
        card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(c_left), Cm(tb_top), Cm(c_w), Cm(6.5))
        card.fill.solid()
        card.fill.fore_color.rgb = _rgb(GUAP_LIGHT_BG)
        card.line.color.rgb = _rgb(GUAP_BORDER)
        card.line.width = Pt(0.75)
        _add_accent_bar(slide, c_left, tb_top, c_w, 0.14, GUAP_CYAN)
        sub_pt = _fit_font_size([subtitle_clean], c_w - 0.75, 5.7, base_pt=14.5, min_pt=11.0)
        _add_textbox(
            slide, c_left + 0.38, tb_top + 0.42, c_w - 0.76, 5.7, subtitle_clean,
            font_family=cfg.font_family, size_pt=sub_pt, color_hex=GUAP_DARK_BLUE,
            anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.25,
        )
    return slide


def _render_text_2col_slide(
    prs: Presentation,
    spec: SlideSpec,
    cfg: PresentationConfig,
    *,
    slide_num: int = 0,
) -> object:
    slide = prs.slides.add_slide(_find_layout(prs, LAYOUT_BLANK))
    _set_slide_bg(slide, GUAP_WHITE)
    _set_slide_title(slide, spec.title.strip(), cfg.font_family)
    _decorate_content_chrome(slide, cfg, slide_num=slide_num)

    left_x = 1.50
    right_x = 17.60
    col_w = 14.60
    col_top = 3.50

    left_h_txt = _clean_slide_text(spec.left_heading.strip())
    right_h_txt = _clean_slide_text(spec.right_heading.strip())
    heading_pt = 17.0
    heading_line_spacing = 1.15
    if left_h_txt or right_h_txt:
        left_lines = (
            _estimate_wrapped_lines(left_h_txt, col_w, heading_pt, char_width_factor=0.60, wrap_safety=0.86)
            if left_h_txt
            else 0
        )
        right_lines = (
            _estimate_wrapped_lines(right_h_txt, col_w, heading_pt, char_width_factor=0.60, wrap_safety=0.86)
            if right_h_txt
            else 0
        )
        max_heading_lines = max(1, left_lines, right_lines)
        # Пропорциональная высота блока подзаголовка (1 / 2 / 3+ строки) с запасом под жирный шрифт
        heading_h = round(max_heading_lines * (heading_pt * _FONT_LINE_HEIGHT_FACTOR * heading_line_spacing / 28.3465) + 0.14, 2)
        heading_bottom = col_top + heading_h
        line_y = heading_bottom + 0.12
        body_top = line_y + 0.25

        if left_h_txt:
            _add_textbox(
                slide, left_x, col_top, col_w, heading_h, left_h_txt,
                font_family=cfg.font_family, size_pt=heading_pt, color_hex=GUAP_BLUE, bold=True,
                anchor=MSO_ANCHOR.TOP, line_spacing=heading_line_spacing,
            )
            _add_accent_bar(slide, left_x, line_y, 3.6, 0.07, GUAP_CYAN)
        if right_h_txt:
            _add_textbox(
                slide, right_x, col_top, col_w, heading_h, right_h_txt,
                font_family=cfg.font_family, size_pt=heading_pt, color_hex=GUAP_BLUE, bold=True,
                anchor=MSO_ANCHOR.TOP, line_spacing=heading_line_spacing,
            )
            _add_accent_bar(slide, right_x, line_y, 3.6, 0.07, GUAP_MAGENTA)
    else:
        body_top = col_top

    # Тонкий вертикальный разделитель между колонками
    _add_accent_bar(slide, 16.85, 3.60, 0.035, SAFE_CONTENT_BOTTOM_CM - 3.60, GUAP_BORDER)

    body_h = SAFE_CONTENT_BOTTOM_CM - body_top
    left_items = [_clean_slide_text(x) for x in spec.bullets if _clean_slide_text(x)]
    right_items = [_clean_slide_text(x) for x in spec.right_bullets if _clean_slide_text(x)]
    l_pt, l_sa, l_ls = _fit_bullets_layout(
        left_items, col_w, body_h, base_pt=18.0, base_space_after_pt=9.0, line_spacing=1.24, prefix_chars=3
    )
    r_pt, r_sa, r_ls = _fit_bullets_layout(
        right_items, col_w, body_h, base_pt=18.0, base_space_after_pt=9.0, line_spacing=1.24, prefix_chars=3
    )
    shared_pt = min(l_pt, r_pt)
    shared_sa = min(l_sa, r_sa)
    shared_ls = min(l_ls, r_ls)

    tb_left = slide.shapes.add_textbox(Cm(left_x), Cm(body_top), Cm(col_w), Cm(body_h))
    _fill_bullets_frame(
        tb_left.text_frame, left_items, font_family=cfg.font_family, size_pt=shared_pt,
        marker="–  ", space_after_pt=shared_sa, line_spacing=shared_ls,
    )
    tb_right = slide.shapes.add_textbox(Cm(right_x), Cm(body_top), Cm(col_w), Cm(body_h))
    _fill_bullets_frame(
        tb_right.text_frame, right_items, font_family=cfg.font_family, size_pt=shared_pt,
        marker="–  ", space_after_pt=shared_sa, line_spacing=shared_ls,
    )
    return slide


def _compute_smart_col_widths(headers: list[str], rows: list[list[str]], total_width_cm: float) -> list[float]:
    """Умный расчёт ширин столбцов: учитывает и длину ячеек, и самое длинное неразрывное слово/имя метода."""
    n_cols = len(headers)
    if n_cols == 0:
        return []
    if n_cols == 1:
        return [total_width_cm]

    weights: list[float] = []
    for c in range(n_cols):
        cells = [headers[c]] + [r[c] for r in rows]
        max_len = max((len(x) for x in cells), default=8)
        max_tok = 0
        for x in cells:
            for tok in re.split(r"\s+", x or ""):
                if len(tok) > max_tok:
                    max_tok = len(tok)
        # Приоритет длинным неразрывным токенам (например quickselect_by_price(k)), чтобы не ломались перед ')'
        score = max(float(max_len) * 0.72, float(max_tok) * 1.25)
        weights.append(max(8.0, min(52.0, score)))

    min_share = 0.09 if n_cols <= 6 else 0.07
    max_share = 0.48
    total_w = sum(weights) or 1.0
    shares = [max(min_share, min(max_share, w / total_w)) for w in weights]
    s_sum = sum(shares) or 1.0
    return [total_width_cm * (sh / s_sum) for sh in shares]


def _render_table_slide(
    prs: Presentation,
    spec: SlideSpec,
    cfg: PresentationConfig,
    *,
    slide_num: int = 0,
) -> object:
    slide = prs.slides.add_slide(_find_layout(prs, LAYOUT_BLANK))
    _set_slide_bg(slide, GUAP_WHITE)
    title_clean = _clean_slide_text(spec.title.strip())
    _set_slide_title(slide, title_clean, cfg.font_family)
    _decorate_content_chrome(slide, cfg, slide_num=slide_num)

    headers = [_clean_slide_text(h) for h in spec.table_headers]
    rows = [[_clean_slide_text(c) for c in r] for r in spec.table_rows]
    n_cols = max([len(headers)] + [len(r) for r in rows] + [1])
    if not headers:
        headers = [f"Колонка {i + 1}" if cfg.language == "ru" else f"Column {i + 1}" for i in range(n_cols)]
    while len(headers) < n_cols:
        headers.append("")
    norm_rows = [r + [""] * (n_cols - len(r)) for r in rows]
    n_rows = 1 + len(norm_rows)

    raw_caption = _clean_slide_text(spec.table_caption.strip())
    show_caption = bool(raw_caption) and not _is_duplicate_caption(raw_caption, title_clean)
    caption_h = 0.95 if show_caption else 0.0
    max_table_h = CONTENT_HEIGHT_CM - (caption_h + 0.35 if show_caption else 0.0)
    desired_row_h = 1.35 if n_rows <= 6 else (1.05 if n_rows <= 10 else 0.85)
    table_h = min(max_table_h, max(3.2, n_rows * desired_row_h))

    col_widths = _compute_smart_col_widths(headers, norm_rows, CONTENT_WIDTH_CM)

    if n_rows <= 6 and n_cols <= 5:
        cell_pt = 14.0
    elif n_rows <= 9 and n_cols <= 6:
        cell_pt = 12.5
    else:
        cell_pt = 11.0

    table_shape = slide.shapes.add_table(
        n_rows, n_cols, Cm(CONTENT_LEFT_CM), Cm(CONTENT_TOP_CM), Cm(CONTENT_WIDTH_CM), Cm(table_h)
    )
    table = table_shape.table
    for ci, cw in enumerate(col_widths):
        table.columns[ci].width = Cm(cw)

    # Шапка таблицы (#005AAA + белый жирный текст)
    for ci, h_text in enumerate(headers):
        cell = table.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = _rgb(GUAP_BLUE)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Cm(0.20)
        cell.margin_right = Cm(0.20)
        cell.margin_top = Cm(0.11)
        cell.margin_bottom = Cm(0.11)
        _set_cell_borders(cell, GUAP_BLUE, width_emu=6350)
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run()
        r.text = h_text
        _set_run_font(r, cfg.font_family, cell_pt, GUAP_WHITE, bold=True)

    # Строки данных (мягкая зебра, тонкие серые границы)
    for ri, row in enumerate(norm_rows, start=1):
        bg_hex = GUAP_ZEBRA_BG if ri % 2 == 0 else GUAP_WHITE
        for ci, val in enumerate(row):
            cell = table.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(bg_hex)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Cm(0.20)
            cell.margin_right = Cm(0.20)
            cell.margin_top = Cm(0.10)
            cell.margin_bottom = Cm(0.10)
            _set_cell_borders(cell, GUAP_BORDER, width_emu=6350)
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            r = p.add_run()
            r.text = val
            _set_run_font(r, cfg.font_family, max(10.0, cell_pt - 0.5), GUAP_DARK_TEXT, bold=False)

    if show_caption:
        cap_top = min(CONTENT_BOTTOM_CM - caption_h, CONTENT_TOP_CM + table_h + 0.30)
        _add_textbox(
            slide, CONTENT_LEFT_CM, cap_top, CONTENT_WIDTH_CM, caption_h, raw_caption,
            font_family=cfg.font_family, size_pt=13.0, color_hex=GUAP_MUTED_TEXT, italic=True,
        )
    return slide


def _render_figure_slide(
    prs: Presentation,
    spec: SlideSpec,
    cfg: PresentationConfig,
    base_dir: Path | None,
    *,
    slide_num: int = 0,
) -> object:
    slide = prs.slides.add_slide(_find_layout(prs, LAYOUT_BLANK))
    _set_slide_bg(slide, GUAP_WHITE)
    title_clean = _clean_slide_text(spec.title.strip())
    _set_slide_title(slide, title_clean, cfg.font_family)
    _decorate_content_chrome(slide, cfg, slide_num=slide_num)

    bullets_clean = [_clean_slide_text(b) for b in spec.bullets if _clean_slide_text(b)]
    has_bullets = bool(bullets_clean)
    raw_caption = _clean_slide_text(spec.image_caption.strip())
    show_caption = bool(raw_caption) and not _is_duplicate_caption(raw_caption, title_clean)
    cap_h = 0.80 if show_caption else 0.0
    ph_label = "Изображение / график" if cfg.language == "ru" else "Figure / Chart"
    max_fig_area_h = 13.80  # 3.40 .. 17.20 см

    if has_bullets:
        img_w = 19.20
        img_h = max_fig_area_h - (cap_h + 0.20 if show_caption else 0.0)
        _place_slide_image(
            slide, spec, cfg,
            left_cm=CONTENT_LEFT_CM, top_cm=CONTENT_TOP_CM, width_cm=img_w, height_cm=img_h,
            default_round=cfg.round_image_corner, placeholder_label=ph_label, base_dir=base_dir,
        )
        if show_caption:
            _add_textbox(
                slide, CONTENT_LEFT_CM, CONTENT_TOP_CM + img_h + 0.16, img_w, cap_h,
                raw_caption,
                font_family=cfg.font_family, size_pt=12.5, color_hex=GUAP_MUTED_TEXT,
                italic=True, align=PP_ALIGN.CENTER,
            )
        side_left = CONTENT_LEFT_CM + img_w + 1.00
        side_w = CONTENT_WIDTH_CM - img_w - 1.00
        r_head = _clean_slide_text(spec.right_heading.strip())
        if r_head:
            _add_textbox(
                slide, side_left, CONTENT_TOP_CM, side_w, 0.75, r_head,
                font_family=cfg.font_family, size_pt=16.5, color_hex=GUAP_BLUE, bold=True,
            )
            b_top = CONTENT_TOP_CM + 0.85
        else:
            b_top = CONTENT_TOP_CM + 0.20
        b_h = CONTENT_BOTTOM_CM - b_top
        tb = slide.shapes.add_textbox(Cm(side_left), Cm(b_top), Cm(side_w), Cm(b_h))
        pt = _fit_font_size(bullets_clean, side_w, b_h, base_pt=16.5, min_pt=11.5, space_after_pt=8.0)
        _fill_bullets_frame(
            tb.text_frame, bullets_clean, font_family=cfg.font_family, size_pt=pt,
            marker="–  ", space_after_pt=8.0,
        )
    else:
        img_h = max_fig_area_h - (cap_h + 0.20 if show_caption else 0.0)
        _place_slide_image(
            slide, spec, cfg,
            left_cm=CONTENT_LEFT_CM, top_cm=CONTENT_TOP_CM, width_cm=CONTENT_WIDTH_CM, height_cm=img_h,
            default_round=cfg.round_image_corner, placeholder_label=ph_label, base_dir=base_dir,
        )
        if show_caption:
            _add_textbox(
                slide, CONTENT_LEFT_CM, CONTENT_TOP_CM + img_h + 0.16, CONTENT_WIDTH_CM, cap_h,
                raw_caption,
                font_family=cfg.font_family, size_pt=13.0, color_hex=GUAP_MUTED_TEXT,
                italic=True, align=PP_ALIGN.CENTER,
            )
    return slide


def _render_diagram_slide(
    prs: Presentation,
    spec: SlideSpec,
    cfg: PresentationConfig,
    base_dir: Path | None,
    *,
    slide_num: int = 0,
) -> object:
    slide = prs.slides.add_slide(_find_layout(prs, LAYOUT_BLANK))
    _set_slide_bg(slide, GUAP_WHITE)
    title_clean = _clean_slide_text(spec.title.strip())
    _set_slide_title(slide, title_clean, cfg.font_family)
    _decorate_content_chrome(slide, cfg, slide_num=slide_num)

    # Для схем (UML/ER/gost-flow) по умолчанию прямые углы
    raw_note = _clean_slide_text(spec.image_caption.strip() or spec.subtitle.strip())
    show_note = bool(raw_note) and not _is_duplicate_caption(raw_note, title_clean)
    note_h = 0.85 if show_note else 0.0
    max_diag_area_h = 13.80
    diag_h = max_diag_area_h - (note_h + 0.20 if show_note else 0.0)
    ph_label = "Схема / блок-схема / UML / ER" if cfg.language == "ru" else "Diagram / Flowchart / UML / ER"

    _place_slide_image(
        slide, spec, cfg,
        left_cm=CONTENT_LEFT_CM, top_cm=CONTENT_TOP_CM, width_cm=CONTENT_WIDTH_CM, height_cm=diag_h,
        default_round=False, placeholder_label=ph_label, base_dir=base_dir,
    )
    if show_note:
        _add_textbox(
            slide, CONTENT_LEFT_CM, CONTENT_TOP_CM + diag_h + 0.16, CONTENT_WIDTH_CM, note_h,
            raw_note,
            font_family=cfg.font_family, size_pt=13.0, color_hex=GUAP_DARK_BLUE,
            align=PP_ALIGN.CENTER,
        )
    return slide


def _render_section_slide(prs: Presentation, spec: SlideSpec, cfg: PresentationConfig) -> object:
    # Используем чистый L14 с явной заливкой #005AAA (без белого текста на белом L01!)
    slide = prs.slides.add_slide(_find_layout(prs, LAYOUT_BLANK))
    _set_slide_bg(slide, GUAP_BLUE)
    _add_accent_bar(slide, 0.0, 0.0, 0.45, SLIDE_HEIGHT_CM, GUAP_CYAN)
    _add_accent_bar(slide, 0.0, 18.70, SLIDE_WIDTH_CM, 0.35, GUAP_DARK_BLUE)

    uni_logo = get_university_logo_path(language=cfg.language, on_dark=True, with_descriptor=False)
    if uni_logo.is_file():
        _add_picture_fit(slide, uni_logo, 1.50, 1.05, 4.4, 1.55, center_h=False, center_v=True)

    sub_clean = _clean_slide_text(spec.subtitle.strip())
    if sub_clean:
        _add_textbox(
            slide, 1.50, 6.20, 24.0, 1.0, sub_clean.upper(),
            font_family=cfg.font_family, size_pt=14.0, color_hex=GUAP_CYAN, bold=True,
        )
    _add_accent_bar(slide, 1.50, 7.25, 3.8, 0.10, GUAP_CYAN)

    title_clean = _clean_slide_text(spec.title.strip())
    pt = _fit_font_size([title_clean], 26.0, 4.4, base_pt=38.0, min_pt=24.0, line_spacing=1.12)
    _add_textbox(
        slide, 1.50, 7.65, 26.0, 4.4, title_clean,
        font_family=cfg.font_family, size_pt=pt, color_hex=GUAP_WHITE, bold=True, line_spacing=1.12,
    )
    return slide


def _render_closing_slide(prs: Presentation, spec: SlideSpec, cfg: PresentationConfig) -> object:
    # Нативный L13: БЕЛЫЙ фон, дуги снизу-слева и QR-код https://guap.ru справа!
    slide = prs.slides.add_slide(_find_layout(prs, LAYOUT_CLOSING_CONTACTS))

    # Цветной логотип ГУАП/SUAI и синий логотип института строго в верхней центральной белой зоне
    # (правее малиновой дуги x≈5.0 см и левее QR-кода x≈28.8 см — ноль наложений!)
    uni_logo = get_university_logo_path(language=cfg.language, on_dark=False, with_descriptor=False)
    if uni_logo.is_file():
        if cfg.language == "en":
            _add_picture_fit(slide, uni_logo, 6.20, 0.98, 4.90, 1.35, center_h=False, center_v=True)
        else:
            _add_picture_fit(slide, uni_logo, 6.30, 0.98, 4.10, 1.35, center_h=False, center_v=True)

    if cfg.institute_code and cfg.institute_code in GUAP_INSTITUTES:
        inst_logo = GUAP_INSTITUTES[cfg.institute_code].logo_path(on_dark=False)
        if inst_logo.is_file():
            _add_picture_fit(slide, inst_logo, 11.70, 0.95, 8.60, 1.55, center_h=False, center_v=True)

    # Заголовок «Спасибо за внимание!» и подзаголовок строго в свободной белой зоне (ниже QR и правее дуг)
    default_thanks = "Спасибо за внимание!" if cfg.language == "ru" else "Thank you for your attention!"
    heading = _clean_slide_text(spec.title.strip() or default_thanks)
    h_pt = _fit_font_size([heading], 19.2, 2.1, base_pt=31.0, min_pt=24.0, line_spacing=1.12)
    _add_textbox(
        slide, 13.10, 6.75, 19.25, 2.05, heading,
        font_family=cfg.font_family, size_pt=h_pt, color_hex=GUAP_BLUE, bold=True,
        align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.BOTTOM, line_spacing=1.12,
    )
    sub_clean = _clean_slide_text(spec.subtitle.strip())
    if sub_clean:
        _add_textbox(
            slide, 14.00, 8.95, 18.35, 0.95, sub_clean,
            font_family=cfg.font_family, size_pt=16.5, color_hex=GUAP_DARK_TEXT,
            align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP, line_spacing=1.2,
        )

    # Контакты докладчика в нативном плейсхолдере idx=10 макета L13 (тёмный читаемый текст!)
    ph_contacts = _get_placeholder(slide, 10)
    contact_lines = [_clean_slide_text(c) for c in spec.contacts if _clean_slide_text(c)]
    if not contact_lines:
        contact_lines = [_clean_slide_text(x) for x in (cfg.author.strip(), cfg.supervisor.strip()) if _clean_slide_text(x)]
    if ph_contacts is not None:
        ph_contacts.left = Cm(17.50)
        ph_contacts.top = Cm(10.35)
        ph_contacts.width = Cm(14.85)
        ph_contacts.height = Cm(5.40)
        tf = ph_contacts.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.TOP
        tf.clear()
        hdr = "Контакты" if cfg.language == "ru" else "Contacts"
        p0 = tf.paragraphs[0]
        p0.alignment = PP_ALIGN.RIGHT
        p0.space_after = Pt(6)
        r0 = p0.add_run()
        r0.text = hdr
        _set_run_font(r0, cfg.font_family, 16.5, GUAP_BLUE, bold=True)
        for line in contact_lines:
            p = tf.add_paragraph()
            p.alignment = PP_ALIGN.RIGHT
            p.space_after = Pt(4)
            p.line_spacing = 1.22
            r = p.add_run()
            r.text = line
            _set_run_font(r, cfg.font_family, 14.0, GUAP_DARK_TEXT)
    return slide


# ---------------------------------------------------------------------------
# Публичный API сборки и демо-пресета
# ---------------------------------------------------------------------------

def build_presentation(
    spec: PresentationSpec,
    output_path: str | Path,
    *,
    base_dir: Path | None = None,
) -> Path:
    """Собрать фирменную презентацию ГУАП (.pptx) по ``PresentationSpec``."""
    spec.validate()
    tpl = get_template_path()
    if not tpl.is_file():
        raise PresentationBuildError(f"Шаблон презентации не найден: {tpl}")

    prs = Presentation(str(tpl))
    cfg = spec.config
    prs.core_properties.title = _clean_slide_text(cfg.title) or "GUAP Presentation"
    prs.core_properties.author = _clean_slide_text(cfg.author) or "GUAP"
    prs.core_properties.subject = _clean_slide_text(cfg.subtitle) or ""

    for idx, s_spec in enumerate(spec.slides, start=1):
        kind = s_spec.kind
        if kind == "title":
            slide = _render_title_slide(prs, s_spec, cfg)
        elif kind == "goal_tasks":
            slide = _render_goal_tasks_slide(prs, s_spec, cfg, slide_num=idx)
        elif kind == "text_1col":
            slide = _render_text_1col_slide(prs, s_spec, cfg, slide_num=idx)
        elif kind == "text_2col":
            slide = _render_text_2col_slide(prs, s_spec, cfg, slide_num=idx)
        elif kind == "table":
            slide = _render_table_slide(prs, s_spec, cfg, slide_num=idx)
        elif kind == "figure":
            slide = _render_figure_slide(prs, s_spec, cfg, base_dir, slide_num=idx)
        elif kind == "diagram":
            slide = _render_diagram_slide(prs, s_spec, cfg, base_dir, slide_num=idx)
        elif kind == "section":
            slide = _render_section_slide(prs, s_spec, cfg)
        elif kind == "closing":
            slide = _render_closing_slide(prs, s_spec, cfg)
        else:
            raise PresentationBuildError(f"Неподдерживаемый тип слайда: {kind}")

        _set_speaker_notes(slide, s_spec.speaker_notes)

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    return out


def build_sample_presentation_spec(
    *,
    language: str = "ru",
    institute_code: str = "i04",
    font_family: str = "Arial",
    title_theme: str = "white",
    round_image_corner: bool = True,
    image_path: str = "",
) -> PresentationSpec:
    """Встроенный демо-пресет со всеми 9 типами слайдов (для CLI ``--demo`` и тестов)."""
    if language == "en":
        cfg = PresentationConfig(
            title="Automated Report & Slide Generation System",
            subtitle="Graduation Project · Software Engineering",
            author="Ivanov I. I., Group 4231",
            supervisor="Supervisor: Assoc. Prof. Petrov P. P.",
            date_text="Saint Petersburg, 2026",
            institute_code=institute_code,
            language="en",
            font_family=font_family,
            title_theme=title_theme,
            round_image_corner=round_image_corner,
            footer_text="SUAI · GostGUAP Report",
        )
        slides = [
            SlideSpec(kind="title", speaker_notes="Introduce the topic, author, and supervisor."),
            SlideSpec(
                kind="goal_tasks",
                title="Goal and Objectives",
                goal_text="Develop an offline tool for generating GOST-compliant reports and branded SUAI presentations.",
                tasks=[
                    "Analyze SUAI brand book requirements and slide master layouts.",
                    "Implement a PySide6-free core engine for .pptx generation.",
                    "Support both RU/EN branding and 12 university institutes.",
                    "Verify output decks with automated unit and CLI tests.",
                ],
                speaker_notes="Highlight offline operation and brand compliance.",
            ),
            SlideSpec(
                kind="text_1col",
                title="Key Architectural Principles",
                subtitle="100% offline engine with zero GUI dependencies.",
                bullets=[
                    "Single presentation template cleaned from 17.17 MB to ~150 KB.",
                    "Rule of 3/4 text block width ensures clean visual rhythm.",
                    "Dynamic logo switching for RU/EN and light/dark backgrounds.",
                    "Full JSON round-trip contract ready for the future UI wizard.",
                ],
                speaker_notes="Explain the 3/4 width rule from the official brand template.",
            ),
            SlideSpec(
                kind="text_2col",
                title="Technology Stack & Comparison",
                left_heading="Core Engine",
                right_heading="Quality Assurance",
                bullets=[
                    "python-pptx 1.0.2 for native OOXML output.",
                    "Pillow for top-left rounded image masking.",
                    "Zero PySide6 imports inside core/.",
                ],
                right_bullets=[
                    "AST isolation checks for headless CLI.",
                    "Automated layout and media size validation.",
                    "Strict UTF-8 JSON validation with exit codes.",
                ],
            ),
            SlideSpec(
                kind="table",
                title="Template Optimization Summary",
                table_headers=["Metric", "Original", "Cleaned", "Reduction"],
                table_rows=[
                    ["File size", "17.17 MB", "0.15 MB", "−99.1%"],
                    ["Slides in template", "29", "0", "Instruction slides removed"],
                    ["Media files", "40+", "2", "Only bg + QR kept"],
                    ["Institute logos", "—", "24 PNG", "12 × (white + blue)"],
                ],
                table_caption="Table 1 – Comparison of source and runtime presentation templates.",
            ),
            SlideSpec(
                kind="section",
                subtitle="Part 2",
                title="Visual Content & Diagrams",
            ),
            SlideSpec(
                kind="figure",
                title="Sample Chart with Branded Framing",
                image_path=image_path,
                image_caption="Figure 1 – Example performance benchmark.",
                right_heading="Takeaways",
                bullets=[
                    "Images are fitted proportionally without distortion.",
                    "Top-left corner rounding is applied in memory via Pillow.",
                    "Original source files on disk remain untouched.",
                ],
            ),
            SlideSpec(
                kind="diagram",
                title="Module Architecture Diagram",
                image_path=image_path,
                image_caption="Diagrams keep sharp corners by default so UML/ER blocks stay intact.",
            ),
            SlideSpec(
                kind="closing",
                contacts=[
                    "Ivanov Ivan Ivanovich",
                    "Group 4231",
                    "Email: student@guap.ru",
                ],
                speaker_notes="Thank the committee and invite questions.",
            ),
        ]
        return PresentationSpec(config=cfg, slides=slides)

    cfg = PresentationConfig(
        title="Автоматизация оформления отчётов и презентаций ГУАП",
        subtitle="Демонстрация движка презентаций (этап 3.0-1)",
        author="Иванов И. И., гр. 4231",
        supervisor="Руководитель: доц. Петров П. П.",
        date_text="Санкт-Петербург, 2026",
        institute_code=institute_code,
        language="ru",
        font_family=font_family,
        title_theme=title_theme,
        round_image_corner=round_image_corner,
        footer_text="ГУАП · GostGUAP Report",
    )
    slides = [
        SlideSpec(kind="title", speaker_notes="Представить тему работы, автора и научного руководителя."),
        SlideSpec(
            kind="goal_tasks",
            title="Цель и задачи",
            goal_text="Создать автономный движок генерации фирменных презентаций ГУАП по брендбуку 2023 года без зависимости от GUI и MS Office.",
            tasks=[
                "Подготовить компактный очищенный шаблон guap_16_9.pptx без инструкционных слайдов.",
                "Реализовать 9 типовых макетов слайдов с динамическим выбором логотипов RU/EN.",
                "Добавить опцию фирменного скругления верхнего левого угла изображений через Pillow.",
                "Обеспечить работу через headless CLI и покрыть функциональность автотестами.",
            ],
            speaker_notes="Кратко перечислить цель и четыре ключевые задачи.",
        ),
        SlideSpec(
            kind="text_1col",
            title="Ключевые принципы оформления",
            subtitle="100% офлайн-работа и строгая совместимость с ГОСТ и брендбуком ГУАП.",
            bullets=[
                "Соблюдение правила ¾ ширины текстового блока на одноколоночных слайдах.",
                "Единая фирменная палитра (#005AAA, #00B8EE, #AB3A8D, #E4003A).",
                "Автоматический подбор белого или синего логотипа института под фон.",
                "Мягкое автоуменьшение кегля при длинных формулировках без переполнения.",
            ],
            speaker_notes="Обратить внимание на читаемость и правило ¾ ширины.",
        ),
        SlideSpec(
            kind="text_2col",
            title="Стек технологий и контроль качества",
            left_heading="Ядро генерации",
            right_heading="Верификация",
            bullets=[
                "python-pptx 1.0.2 — нативный OOXML без COM.",
                "Pillow — локальная маска скругления углов в памяти.",
                "Чистый core/ без единого импорта PySide6.",
            ],
            right_bullets=[
                "AST-проверки изоляции CLI и ядра.",
                "Контроль веса шаблона (< 3 МБ) и всех 24 PNG логотипов.",
                "Сквозные JSON round-trip и CLI-тесты.",
            ],
        ),
        SlideSpec(
            kind="table",
            title="Результаты оптимизации шаблона",
            table_headers=["Показатель", "Исходник", "Очищенный", "Эффект"],
            table_rows=[
                ["Вес файла", "17.17 МБ", "0.15 МБ", "−99.1%"],
                ["Инструкционных слайдов", "29", "0", "Удалены полностью"],
                ["Медиафайлов", "40+", "2", "Только фон и QR-код"],
                ["Логотипы институтов", "—", "24 PNG", "12 × (белый + синий)"],
            ],
            table_caption="Таблица 1 – Сравнение эталонного и рантайм-шаблона презентации ГУАП.",
        ),
        SlideSpec(
            kind="section",
            subtitle="Раздел 2",
            title="Графика, схемы и демонстрация",
        ),
        SlideSpec(
            kind="figure",
            title="Пример слайда с графиком и тезисами",
            image_path=image_path,
            image_caption="Рисунок 1 – Демонстрационная область графика.",
            right_heading="Основные выводы",
            bullets=[
                "Пропорции изображения сохраняются без искажений.",
                "Верхний левый угол скругляется через Pillow в памяти.",
                "Исходные файлы на диске не изменяются.",
            ],
        ),
        SlideSpec(
            kind="diagram",
            title="Схема архитектуры модуля",
            image_path=image_path,
            image_caption="Для диаграмм и блок-схем по умолчанию сохраняются прямые углы.",
        ),
        SlideSpec(
            kind="closing",
            contacts=[
                "Иванов Иван Иванович",
                "Группа 4231",
                "Email: student@guap.ru",
            ],
            speaker_notes="Поблагодарить комиссию и перейти к ответам на вопросы.",
        ),
    ]
    return PresentationSpec(config=cfg, slides=slides)
