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
GUAP_MUTED_TEXT = "#5A6577"
GUAP_LIGHT_BG = "#F2F6FA"
GUAP_ZEBRA_BG = "#F5F8FC"
GUAP_BORDER = "#CBD5E1"
GUAP_WHITE = "#FFFFFF"

DEFAULT_CORNER_RADIUS_RATIO = 0.12
SUPPORTED_LANGUAGES: tuple[str, ...] = ("ru", "en")
SUPPORTED_FONTS: tuple[str, ...] = ("Arial", "Roboto")
SUPPORTED_TITLE_THEMES: tuple[str, ...] = ("blue", "white")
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

# Базовые координаты рабочей области (16:9, 33.87 × 19.05 см)
CONTENT_LEFT_CM = 1.53
CONTENT_TOP_CM = 3.55
CONTENT_WIDTH_CM = 30.81
CONTENT_BOTTOM_CM = 17.65
CONTENT_HEIGHT_CM = CONTENT_BOTTOM_CM - CONTENT_TOP_CM  # 14.10 см
CONTENT_3Q_WIDTH_CM = 20.81  # нативная ширина ¾ колонки из L02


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
    title_theme: str = "blue"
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
        self.title_theme = (self.title_theme or "blue").strip().lower()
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
            title_theme=str(data.get("title_theme", "blue")),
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
    w_pt = max(box_width_cm * 28.3465, 60.0)
    h_pt = max(box_height_cm * 28.3465, 30.0)
    while pt > min_pt:
        chars_per_line = max(12.0, w_pt / (pt * 0.54))
        total_lines = 0
        for item in cleaned:
            for seg in item.splitlines() or [""]:
                total_lines += max(1, math.ceil(len(seg) / chars_per_line))
        est_height = total_lines * (pt * line_spacing) + max(0, len(cleaned) - 1) * space_after_pt
        if est_height <= h_pt * 0.94:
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


def _set_slide_title(slide, text: str, font_family: str, *, max_width_cm: float | None = None) -> None:
    ph = _get_placeholder(slide, 0)
    if ph is not None:
        if max_width_cm is not None:
            ph.width = Cm(max_width_cm)
        # Разрешаем многострочность для длинных заголовков без наезда на логотип
        ph.height = Cm(1.28)
        ph.top = Cm(0.95)
        tf = ph.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.clear()
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        pt = _fit_font_size([text], ph.width.cm, ph.height.cm, base_pt=22.0, min_pt=15.0, line_spacing=1.08, space_after_pt=0)
        run = p.add_run()
        run.text = text
        _set_run_font(run, font_family, pt, GUAP_BLUE, bold=True)
    elif text:
        _add_textbox(
            slide, CONTENT_LEFT_CM, 0.95, 25.0, 1.28, text,
            font_family=font_family, size_pt=22.0, color_hex=GUAP_BLUE, bold=True,
            anchor=MSO_ANCHOR.MIDDLE,
        )


def _decorate_content_chrome(slide, cfg: PresentationConfig) -> None:
    """Добавить правильный RU/EN логотип в правый верхний угол, футер и при необходимости скрыть номер."""
    # Логотип университета на белом фоне (правый верхний угол)
    logo = get_university_logo_path(language=cfg.language, on_dark=False, with_descriptor=False)
    if logo.is_file():
        if cfg.language == "en":
            _add_picture_fit(slide, logo, 27.65, 0.98, 4.68, 1.05, center_h=True, center_v=True)
        else:
            _add_picture_fit(slide, logo, 29.40, 0.95, 2.95, 1.08, center_h=True, center_v=True)

    # Небольшой нижний колонтитул слева (если задан)
    if cfg.footer_text.strip():
        _add_textbox(
            slide, CONTENT_LEFT_CM, 18.08, 22.0, 0.55, cfg.footer_text.strip(),
            font_family=cfg.font_family, size_pt=9.5, color_hex=GUAP_MUTED_TEXT,
            anchor=MSO_ANCHOR.MIDDLE,
        )

    # Если нумерация отключена, закрываем мастер-поле ‹#› белой плашкой
    if not cfg.show_slide_numbers:
        cover = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(25.4), Cm(17.95), Cm(7.2), Cm(0.85))
        cover.fill.solid()
        cover.fill.fore_color.rgb = _rgb(GUAP_WHITE)
        cover.line.fill.background()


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
    tf.clear()
    cleaned = [x.strip() for x in items if x and x.strip()]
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

def _render_title_slide(prs: Presentation, spec: SlideSpec, cfg: PresentationConfig) -> object:
    is_white = cfg.title_theme == "white"
    layout = _find_layout(prs, LAYOUT_BLANK if is_white else LAYOUT_TITLE)
    slide = prs.slides.add_slide(layout)

    title_text = spec.title.strip() or cfg.title.strip() or ("Заголовок презентации" if cfg.language == "ru" else "Presentation Title")
    subtitle_text = spec.subtitle.strip() or cfg.subtitle.strip()
    date_text = cfg.date_text.strip()

    meta_lines: list[str] = []
    if cfg.author.strip():
        meta_lines.append(cfg.author.strip())
    if cfg.supervisor.strip():
        meta_lines.append(cfg.supervisor.strip())
    if cfg.institute_code and cfg.institute_code in GUAP_INSTITUTES:
        meta_lines.append(GUAP_INSTITUTES[cfg.institute_code].display_name(cfg.language))

    on_dark = not is_white
    text_color = GUAP_WHITE if on_dark else GUAP_BLUE
    sub_color = "#DCEEFF" if on_dark else GUAP_DARK_TEXT
    meta_color = GUAP_WHITE if on_dark else GUAP_MUTED_TEXT

    # Логотип университета + логотип института (правильный вариант под фон!)
    uni_logo = get_university_logo_path(language=cfg.language, on_dark=on_dark, with_descriptor=True)
    if uni_logo.is_file():
        if on_dark:
            _add_picture_fit(slide, uni_logo, 1.53, 1.05, 5.4, 2.0, center_h=False, center_v=True)
        else:
            _add_picture_fit(slide, uni_logo, 1.53, 1.05, 11.8, 2.0, center_h=False, center_v=True)

    if cfg.institute_code and cfg.institute_code in GUAP_INSTITUTES:
        inst_logo = GUAP_INSTITUTES[cfg.institute_code].logo_path(on_dark=on_dark)
        if inst_logo.is_file():
            _add_picture_fit(slide, inst_logo, 24.4, 1.15, 7.9, 1.85, center_h=True, center_v=True)

    if is_white:
        # Фирменная градиентно-составная линейка (синий + фиолетовый + алый)
        _add_accent_bar(slide, 1.53, 3.65, 19.5, 0.10, GUAP_BLUE)
        _add_accent_bar(slide, 21.03, 3.65, 7.5, 0.10, GUAP_MAGENTA)
        _add_accent_bar(slide, 28.53, 3.65, 3.8, 0.10, GUAP_RED)

        title_pt = _fit_font_size([title_text], 27.0, 4.6, base_pt=38.0, min_pt=24.0, line_spacing=1.12)
        _add_textbox(
            slide, 1.53, 5.15, 27.5, 4.6, title_text,
            font_family=cfg.font_family, size_pt=title_pt, color_hex=text_color, bold=True, line_spacing=1.12,
        )
        if subtitle_text:
            _add_textbox(
                slide, 1.53, 10.1, 25.0, 1.8, subtitle_text,
                font_family=cfg.font_family, size_pt=20.0, color_hex=sub_color, line_spacing=1.2,
            )
        if meta_lines:
            _add_textbox(
                slide, 1.53, 12.9, 20.5, 3.6, "\n".join(meta_lines),
                font_family=cfg.font_family, size_pt=15.0, color_hex=meta_color, line_spacing=1.35,
            )
        if date_text:
            _add_textbox(
                slide, 22.65, 16.55, 9.69, 1.0, date_text,
                font_family=cfg.font_family, size_pt=15.0, color_hex=GUAP_BLUE,
                align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.BOTTOM,
            )
    else:
        ph_title = _get_placeholder(slide, 0)
        if ph_title is not None:
            ph_title.top = Cm(5.6)
            ph_title.height = Cm(4.3)
            ph_title.width = Cm(24.5)
            tf = ph_title.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.BOTTOM
            tf.clear()
            p = tf.paragraphs[0]
            title_pt = _fit_font_size([title_text], 24.5, 4.3, base_pt=36.0, min_pt=22.0, line_spacing=1.12)
            r = p.add_run()
            r.text = title_text
            _set_run_font(r, cfg.font_family, title_pt, text_color, bold=True)
        if subtitle_text:
            _add_accent_bar(slide, 1.53, 10.35, 3.2, 0.08, GUAP_CYAN)
            _add_textbox(
                slide, 1.53, 10.65, 22.5, 1.65, subtitle_text,
                font_family=cfg.font_family, size_pt=18.5, color_hex=sub_color, line_spacing=1.2,
            )
        ph_meta = _get_placeholder(slide, 10)
        if ph_meta is not None:
            ph_meta.top = Cm(12.75)
            ph_meta.height = Cm(3.7)
            ph_meta.width = Cm(20.0)
            tf = ph_meta.text_frame
            tf.word_wrap = True
            tf.clear()
            for idx, line in enumerate(meta_lines):
                p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
                p.space_after = Pt(4)
                p.line_spacing = 1.2
                r = p.add_run()
                r.text = line
                _set_run_font(r, cfg.font_family, 15.0, meta_color)
        ph_date = _get_placeholder(slide, 12)
        if ph_date is not None:
            tf = ph_date.text_frame
            tf.clear()
            if date_text:
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.RIGHT
                r = p.add_run()
                r.text = date_text
                _set_run_font(r, cfg.font_family, 15.0, GUAP_WHITE)

    return slide


def _render_goal_tasks_slide(prs: Presentation, spec: SlideSpec, cfg: PresentationConfig) -> object:
    slide = prs.slides.add_slide(_find_layout(prs, LAYOUT_BLANK_WITH_TITLE))
    max_title_w = 25.0 if cfg.language == "en" else 26.7
    default_title = "Цель и задачи" if cfg.language == "ru" else "Goal and Objectives"
    _set_slide_title(slide, spec.title.strip() or default_title, cfg.font_family, max_width_cm=max_title_w)
    _decorate_content_chrome(slide, cfg)

    goal_label = "ЦЕЛЬ РАБОТЫ" if cfg.language == "ru" else "GOAL"
    tasks_label = "ЗАДАЧИ" if cfg.language == "ru" else "OBJECTIVES"

    # Выделенный блок цели (левая синяя акцент-полоса + светлая плашка)
    goal_box_h = 3.85
    card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(CONTENT_LEFT_CM), Cm(CONTENT_TOP_CM), Cm(CONTENT_WIDTH_CM), Cm(goal_box_h))
    card.fill.solid()
    card.fill.fore_color.rgb = _rgb(GUAP_LIGHT_BG)
    card.line.color.rgb = _rgb(GUAP_BORDER)
    card.line.width = Pt(0.75)
    _add_accent_bar(slide, CONTENT_LEFT_CM, CONTENT_TOP_CM, 0.28, goal_box_h, GUAP_BLUE)
    _add_accent_bar(slide, CONTENT_LEFT_CM + 0.28, CONTENT_TOP_CM, 0.08, goal_box_h, GUAP_CYAN)

    _add_textbox(
        slide, CONTENT_LEFT_CM + 0.75, CONTENT_TOP_CM + 0.35, 12.0, 0.6, goal_label,
        font_family=cfg.font_family, size_pt=12.5, color_hex=GUAP_BLUE, bold=True,
    )
    goal_text = spec.goal_text.strip() or spec.subtitle.strip()
    goal_pt = _fit_font_size([goal_text], CONTENT_WIDTH_CM - 1.4, goal_box_h - 1.25, base_pt=19.0, min_pt=13.0)
    _add_textbox(
        slide, CONTENT_LEFT_CM + 0.75, CONTENT_TOP_CM + 1.0, CONTENT_WIDTH_CM - 1.4, goal_box_h - 1.25, goal_text,
        font_family=cfg.font_family, size_pt=goal_pt, color_hex=GUAP_DARK_TEXT, bold=False,
        anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.22,
    )

    # Блок задач
    tasks_top = CONTENT_TOP_CM + goal_box_h + 0.75
    _add_textbox(
        slide, CONTENT_LEFT_CM, tasks_top, 12.0, 0.65, tasks_label,
        font_family=cfg.font_family, size_pt=12.5, color_hex=GUAP_BLUE, bold=True,
    )
    items = spec.tasks if spec.tasks else spec.bullets
    tasks_box_top = tasks_top + 0.7
    tasks_box_h = CONTENT_BOTTOM_CM - tasks_box_top
    tb = slide.shapes.add_textbox(Cm(CONTENT_LEFT_CM), Cm(tasks_box_top), Cm(CONTENT_WIDTH_CM - 1.0), Cm(tasks_box_h))
    pt = _fit_font_size(items, CONTENT_WIDTH_CM - 1.5, tasks_box_h, base_pt=18.0, min_pt=12.0, space_after_pt=10.0)
    _fill_bullets_frame(
        tb.text_frame, items, font_family=cfg.font_family, size_pt=pt,
        space_after_pt=10.0, line_spacing=1.24, numbered=True,
    )
    return slide


def _render_text_1col_slide(prs: Presentation, spec: SlideSpec, cfg: PresentationConfig) -> object:
    slide = prs.slides.add_slide(_find_layout(prs, LAYOUT_TEXT_1COL))
    max_title_w = 25.0 if cfg.language == "en" else 26.7
    _set_slide_title(slide, spec.title.strip(), cfg.font_family, max_width_cm=max_title_w)
    _decorate_content_chrome(slide, cfg)

    # Правило ¾ ширины: используем нативный плейсхолдер L02 (w=20.81 см из 30.81 см)
    ph = _get_placeholder(slide, 12)
    items = spec.bullets if spec.bullets else ([spec.subtitle] if spec.subtitle.strip() else [])
    if ph is not None:
        ph.width = Cm(CONTENT_3Q_WIDTH_CM)
        pt = _fit_font_size(items, ph.width.cm, ph.height.cm, base_pt=18.0, min_pt=12.0, space_after_pt=10.0)
        _fill_bullets_frame(
            ph.text_frame, items, font_family=cfg.font_family, size_pt=pt,
            marker="–  ", space_after_pt=10.0, line_spacing=1.28,
        )

    # Если передан subtitle и отдельные bullets — показываем аккуратный callout справа (не нарушая ¾ текста!)
    if spec.subtitle.strip() and spec.bullets:
        c_left = CONTENT_LEFT_CM + CONTENT_3Q_WIDTH_CM + 1.25
        c_w = CONTENT_WIDTH_CM - CONTENT_3Q_WIDTH_CM - 1.25
        card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(c_left), Cm(3.73), Cm(c_w), Cm(6.5))
        card.fill.solid()
        card.fill.fore_color.rgb = _rgb(GUAP_LIGHT_BG)
        card.line.color.rgb = _rgb(GUAP_BORDER)
        card.line.width = Pt(0.75)
        _add_accent_bar(slide, c_left, 3.73, c_w, 0.14, GUAP_CYAN)
        sub_pt = _fit_font_size([spec.subtitle], c_w - 0.8, 5.7, base_pt=15.0, min_pt=11.0)
        _add_textbox(
            slide, c_left + 0.4, 4.15, c_w - 0.8, 5.7, spec.subtitle.strip(),
            font_family=cfg.font_family, size_pt=sub_pt, color_hex=GUAP_DARK_BLUE,
            anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.25,
        )
    return slide


def _render_text_2col_slide(prs: Presentation, spec: SlideSpec, cfg: PresentationConfig) -> object:
    slide = prs.slides.add_slide(_find_layout(prs, LAYOUT_TEXT_2COL))
    max_title_w = 25.0 if cfg.language == "en" else 26.7
    _set_slide_title(slide, spec.title.strip(), cfg.font_family, max_width_cm=max_title_w)
    _decorate_content_chrome(slide, cfg)

    left_ph = _get_placeholder(slide, 12)
    right_ph = _get_placeholder(slide, 13)
    col_w = 14.4
    top_shift = 0.0
    if spec.left_heading.strip() or spec.right_heading.strip():
        top_shift = 1.05
        if spec.left_heading.strip():
            _add_textbox(
                slide, CONTENT_LEFT_CM, 3.62, col_w, 0.8, spec.left_heading.strip(),
                font_family=cfg.font_family, size_pt=17.0, color_hex=GUAP_BLUE, bold=True,
            )
            _add_accent_bar(slide, CONTENT_LEFT_CM, 4.40, 3.4, 0.07, GUAP_CYAN)
        if spec.right_heading.strip():
            _add_textbox(
                slide, 17.93, 3.62, col_w, 0.8, spec.right_heading.strip(),
                font_family=cfg.font_family, size_pt=17.0, color_hex=GUAP_BLUE, bold=True,
            )
            _add_accent_bar(slide, 17.93, 4.40, 3.4, 0.07, GUAP_MAGENTA)

    # Тонкий вертикальный разделитель между колонками
    _add_accent_bar(slide, 16.92, 3.73, 0.03, 13.6, GUAP_BORDER)

    body_top = 3.73 + top_shift
    body_h = 14.0 - top_shift
    left_items = spec.bullets
    right_items = spec.right_bullets
    shared_pt = min(
        _fit_font_size(left_items, col_w, body_h, base_pt=17.5, min_pt=11.5, space_after_pt=8.0),
        _fit_font_size(right_items, col_w, body_h, base_pt=17.5, min_pt=11.5, space_after_pt=8.0),
    )

    if left_ph is not None:
        left_ph.top = Cm(body_top)
        left_ph.height = Cm(body_h)
        _fill_bullets_frame(left_ph.text_frame, left_items, font_family=cfg.font_family, size_pt=shared_pt, marker="–  ", space_after_pt=8.0)
    if right_ph is not None:
        right_ph.top = Cm(body_top)
        right_ph.height = Cm(body_h)
        _fill_bullets_frame(right_ph.text_frame, right_items, font_family=cfg.font_family, size_pt=shared_pt, marker="–  ", space_after_pt=8.0)
    return slide


def _render_table_slide(prs: Presentation, spec: SlideSpec, cfg: PresentationConfig) -> object:
    slide = prs.slides.add_slide(_find_layout(prs, LAYOUT_BLANK_WITH_TITLE))
    max_title_w = 25.0 if cfg.language == "en" else 26.7
    _set_slide_title(slide, spec.title.strip(), cfg.font_family, max_width_cm=max_title_w)
    _decorate_content_chrome(slide, cfg)

    headers = list(spec.table_headers)
    rows = [list(r) for r in spec.table_rows]
    n_cols = max([len(headers)] + [len(r) for r in rows] + [1])
    if not headers:
        headers = [f"Колонка {i + 1}" if cfg.language == "ru" else f"Column {i + 1}" for i in range(n_cols)]
    while len(headers) < n_cols:
        headers.append("")
    norm_rows = [r + [""] * (n_cols - len(r)) for r in rows]
    n_rows = 1 + len(norm_rows)

    caption_h = 1.05 if spec.table_caption.strip() else 0.0
    max_table_h = CONTENT_HEIGHT_CM - (caption_h + 0.35 if caption_h else 0.0)
    # Авторасчёт высоты таблицы без чрезмерного растягивания при 2–4 строках
    desired_row_h = 1.35 if n_rows <= 6 else (1.05 if n_rows <= 10 else 0.85)
    table_h = min(max_table_h, max(3.2, n_rows * desired_row_h))

    # Авторасчёт ширин столбцов пропорционально длине содержимого
    col_weights: list[float] = []
    for c in range(n_cols):
        lens = [len(headers[c])] + [len(r[c]) for r in norm_rows]
        col_weights.append(max(8.0, min(42.0, float(max(lens) if lens else 8))))
    weight_sum = sum(col_weights)
    col_widths = [CONTENT_WIDTH_CM * (w / weight_sum) for w in col_weights]

    # Кегль по правилу брендбука 14±2 пт с мягким уменьшением для плотных таблиц
    if n_rows <= 6 and n_cols <= 5:
        cell_pt = 14.5
    elif n_rows <= 9 and n_cols <= 6:
        cell_pt = 13.0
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
        cell.margin_left = Cm(0.22)
        cell.margin_right = Cm(0.22)
        cell.margin_top = Cm(0.12)
        cell.margin_bottom = Cm(0.12)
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
            cell.margin_left = Cm(0.22)
            cell.margin_right = Cm(0.22)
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

    if spec.table_caption.strip():
        cap_top = CONTENT_TOP_CM + table_h + 0.35
        _add_textbox(
            slide, CONTENT_LEFT_CM, cap_top, CONTENT_WIDTH_CM, caption_h, spec.table_caption.strip(),
            font_family=cfg.font_family, size_pt=13.5, color_hex=GUAP_MUTED_TEXT, italic=True,
        )
    return slide


def _render_figure_slide(
    prs: Presentation,
    spec: SlideSpec,
    cfg: PresentationConfig,
    base_dir: Path | None,
) -> object:
    slide = prs.slides.add_slide(_find_layout(prs, LAYOUT_BLANK_WITH_TITLE))
    max_title_w = 25.0 if cfg.language == "en" else 26.7
    _set_slide_title(slide, spec.title.strip(), cfg.font_family, max_width_cm=max_title_w)
    _decorate_content_chrome(slide, cfg)

    has_bullets = bool([b for b in spec.bullets if b.strip()])
    cap_h = 0.85 if spec.image_caption.strip() else 0.0
    ph_label = "Изображение / график" if cfg.language == "ru" else "Figure / Chart"

    if has_bullets:
        img_w = 19.2
        img_h = CONTENT_HEIGHT_CM - (cap_h + 0.25 if cap_h else 0.0)
        _place_slide_image(
            slide, spec, cfg,
            left_cm=CONTENT_LEFT_CM, top_cm=CONTENT_TOP_CM, width_cm=img_w, height_cm=img_h,
            default_round=cfg.round_image_corner, placeholder_label=ph_label, base_dir=base_dir,
        )
        if spec.image_caption.strip():
            _add_textbox(
                slide, CONTENT_LEFT_CM, CONTENT_TOP_CM + img_h + 0.18, img_w, cap_h,
                spec.image_caption.strip(),
                font_family=cfg.font_family, size_pt=12.5, color_hex=GUAP_MUTED_TEXT,
                italic=True, align=PP_ALIGN.CENTER,
            )
        side_left = CONTENT_LEFT_CM + img_w + 1.0
        side_w = CONTENT_WIDTH_CM - img_w - 1.0
        if spec.right_heading.strip():
            _add_textbox(
                slide, side_left, CONTENT_TOP_CM, side_w, 0.75, spec.right_heading.strip(),
                font_family=cfg.font_family, size_pt=16.5, color_hex=GUAP_BLUE, bold=True,
            )
            b_top = CONTENT_TOP_CM + 0.85
        else:
            b_top = CONTENT_TOP_CM + 0.2
        b_h = CONTENT_BOTTOM_CM - b_top
        tb = slide.shapes.add_textbox(Cm(side_left), Cm(b_top), Cm(side_w), Cm(b_h))
        pt = _fit_font_size(spec.bullets, side_w, b_h, base_pt=16.5, min_pt=11.5, space_after_pt=8.0)
        _fill_bullets_frame(tb.text_frame, spec.bullets, font_family=cfg.font_family, size_pt=pt, marker="–  ", space_after_pt=8.0)
    else:
        img_h = CONTENT_HEIGHT_CM - (cap_h + 0.25 if cap_h else 0.0)
        _place_slide_image(
            slide, spec, cfg,
            left_cm=CONTENT_LEFT_CM, top_cm=CONTENT_TOP_CM, width_cm=CONTENT_WIDTH_CM, height_cm=img_h,
            default_round=cfg.round_image_corner, placeholder_label=ph_label, base_dir=base_dir,
        )
        if spec.image_caption.strip():
            _add_textbox(
                slide, CONTENT_LEFT_CM, CONTENT_TOP_CM + img_h + 0.18, CONTENT_WIDTH_CM, cap_h,
                spec.image_caption.strip(),
                font_family=cfg.font_family, size_pt=13.0, color_hex=GUAP_MUTED_TEXT,
                italic=True, align=PP_ALIGN.CENTER,
            )
    return slide


def _render_diagram_slide(
    prs: Presentation,
    spec: SlideSpec,
    cfg: PresentationConfig,
    base_dir: Path | None,
) -> object:
    slide = prs.slides.add_slide(_find_layout(prs, LAYOUT_BLANK_WITH_TITLE))
    max_title_w = 25.0 if cfg.language == "en" else 26.7
    _set_slide_title(slide, spec.title.strip(), cfg.font_family, max_width_cm=max_title_w)
    _decorate_content_chrome(slide, cfg)

    # Для схем (UML/ER/gost-flow) по умолчанию прямые углы (round_top_left=False по решению 4а)
    footer_note = spec.image_caption.strip() or spec.subtitle.strip()
    note_h = 0.9 if footer_note else 0.0
    diag_h = CONTENT_HEIGHT_CM - (note_h + 0.25 if note_h else 0.0)
    ph_label = "Схема / блок-схема / UML / ER" if cfg.language == "ru" else "Diagram / Flowchart / UML / ER"

    _place_slide_image(
        slide, spec, cfg,
        left_cm=CONTENT_LEFT_CM, top_cm=CONTENT_TOP_CM, width_cm=CONTENT_WIDTH_CM, height_cm=diag_h,
        default_round=False, placeholder_label=ph_label, base_dir=base_dir,
    )
    if footer_note:
        _add_textbox(
            slide, CONTENT_LEFT_CM, CONTENT_TOP_CM + diag_h + 0.2, CONTENT_WIDTH_CM, note_h,
            footer_note,
            font_family=cfg.font_family, size_pt=13.5, color_hex=GUAP_DARK_BLUE,
            align=PP_ALIGN.CENTER,
        )
    return slide


def _render_section_slide(prs: Presentation, spec: SlideSpec, cfg: PresentationConfig) -> object:
    slide = prs.slides.add_slide(_find_layout(prs, LAYOUT_TITLE))
    uni_logo = get_university_logo_path(language=cfg.language, on_dark=True, with_descriptor=False)
    if uni_logo.is_file():
        _add_picture_fit(slide, uni_logo, 1.53, 1.05, 4.2, 1.5, center_h=False, center_v=True)

    # Скрываем нижние плейсхолдеры даты/исполнителя — разделитель минималистичен
    for idx in (10, 12):
        ph = _get_placeholder(slide, idx)
        if ph is not None:
            ph.text_frame.clear()

    if spec.subtitle.strip():
        _add_textbox(
            slide, 1.53, 6.2, 22.0, 1.0, spec.subtitle.strip().upper(),
            font_family=cfg.font_family, size_pt=14.0, color_hex=GUAP_CYAN, bold=True,
        )
    _add_accent_bar(slide, 1.53, 7.25, 3.6, 0.10, GUAP_CYAN)

    ph_title = _get_placeholder(slide, 0)
    if ph_title is not None:
        ph_title.top = Cm(7.65)
        ph_title.height = Cm(4.2)
        ph_title.width = Cm(25.5)
        tf = ph_title.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.TOP
        tf.clear()
        p = tf.paragraphs[0]
        pt = _fit_font_size([spec.title], 25.5, 4.2, base_pt=38.0, min_pt=24.0, line_spacing=1.12)
        r = p.add_run()
        r.text = spec.title.strip()
        _set_run_font(r, cfg.font_family, pt, GUAP_WHITE, bold=True)
    return slide


def _render_closing_slide(prs: Presentation, spec: SlideSpec, cfg: PresentationConfig) -> object:
    slide = prs.slides.add_slide(_find_layout(prs, LAYOUT_CLOSING_CONTACTS))

    # Динамический белый логотип ГУАП/SUAI + логотип института
    uni_logo = get_university_logo_path(language=cfg.language, on_dark=True, with_descriptor=False)
    if uni_logo.is_file():
        _add_picture_fit(slide, uni_logo, 1.53, 1.15, 4.4, 1.55, center_h=False, center_v=True)

    if cfg.institute_code and cfg.institute_code in GUAP_INSTITUTES:
        inst_logo = GUAP_INSTITUTES[cfg.institute_code].logo_path(on_dark=True)
        if inst_logo.is_file():
            _add_picture_fit(slide, inst_logo, 1.53, 14.95, 7.8, 1.85, center_h=False, center_v=True)

    default_thanks = "Спасибо за внимание!" if cfg.language == "ru" else "Thank you for your attention!"
    heading = spec.title.strip() or default_thanks
    h_pt = _fit_font_size([heading], 15.2, 4.2, base_pt=36.0, min_pt=24.0, line_spacing=1.12)
    _add_textbox(
        slide, 1.53, 6.9, 15.2, 4.2, heading,
        font_family=cfg.font_family, size_pt=h_pt, color_hex=GUAP_WHITE, bold=True, line_spacing=1.12,
    )
    if spec.subtitle.strip():
        _add_textbox(
            slide, 1.53, 11.15, 15.0, 2.0, spec.subtitle.strip(),
            font_family=cfg.font_family, size_pt=16.0, color_hex="#DCEEFF", line_spacing=1.25,
        )

    # Контакты в нативном плейсхолдере idx=10 макета L13 (x=17.93, y=9.10, w=14.40, h=5.55)
    ph_contacts = _get_placeholder(slide, 10)
    contact_lines = [c.strip() for c in spec.contacts if c and c.strip()]
    if not contact_lines:
        contact_lines = [x for x in (cfg.author.strip(), cfg.supervisor.strip()) if x]
    if ph_contacts is not None:
        tf = ph_contacts.text_frame
        tf.word_wrap = True
        tf.clear()
        hdr = "Контакты" if cfg.language == "ru" else "Contacts"
        p0 = tf.paragraphs[0]
        p0.space_after = Pt(8)
        r0 = p0.add_run()
        r0.text = hdr
        _set_run_font(r0, cfg.font_family, 18.0, GUAP_CYAN, bold=True)
        for line in contact_lines:
            p = tf.add_paragraph()
            p.space_after = Pt(5)
            p.line_spacing = 1.22
            r = p.add_run()
            r.text = line
            _set_run_font(r, cfg.font_family, 15.0, GUAP_WHITE)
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
    prs.core_properties.title = cfg.title or "GUAP Presentation"
    prs.core_properties.author = cfg.author or "GUAP"
    prs.core_properties.subject = cfg.subtitle or ""

    for s_spec in spec.slides:
        kind = s_spec.kind
        if kind == "title":
            slide = _render_title_slide(prs, s_spec, cfg)
        elif kind == "goal_tasks":
            slide = _render_goal_tasks_slide(prs, s_spec, cfg)
        elif kind == "text_1col":
            slide = _render_text_1col_slide(prs, s_spec, cfg)
        elif kind == "text_2col":
            slide = _render_text_2col_slide(prs, s_spec, cfg)
        elif kind == "table":
            slide = _render_table_slide(prs, s_spec, cfg)
        elif kind == "figure":
            slide = _render_figure_slide(prs, s_spec, cfg, base_dir)
        elif kind == "diagram":
            slide = _render_diagram_slide(prs, s_spec, cfg, base_dir)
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
    title_theme: str = "blue",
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
