"""Движок редактируемых JSON-профилей оформления (v2.0.0, без PySide6)."""

from __future__ import annotations

from dataclasses import dataclass, field
import hashlib
import json
from pathlib import Path
import re
import shutil
from typing import Any, Mapping

from core.models import (
    BODY_FONT_SIZES,
    BULLET_STYLES,
    CAPTION_DASHES,
    CONCLUSION_TITLES,
    DEFAULT_PROFILE_ID,
    DEFAULT_STYLE_NAMES,
    EM_DASH_MODES,
    NUMBERING_MODES,
    PROFILE_OVERRIDE_KEYS,
    REFERENCES_TITLES,
    TABLE_CAPTION_ALIGNS,
    TABLE_CONTINUATION_ALIGNS,
    ReportOptions,
)
from core.paths import get_app_data_dir, get_asset_path, get_data_path
from core.security import ZipSecurityError, validate_zip_archive

PROFILE_SCHEMA_VERSION = 1

CAPTION_DASH_CHOICES: tuple[str, ...] = CAPTION_DASHES
REFERENCES_TITLE_CHOICES: tuple[str, ...] = REFERENCES_TITLES

STYLE_ROLE_LABELS: tuple[tuple[str, str], ...] = (
    ("body", "Основной текст"),
    ("list_numbered", "Список нумерованный (с точкой)"),
    ("list_bulleted", "Список маркированный"),
    ("list_numbered_paren", "Список нумерованный со скобкой"),
    ("note", "Примечание"),
    ("structural_toc", "Структурный элемент (в содержании)"),
    ("structural_no_toc", "Структурный элемент (без содержания)"),
    ("heading_section", "Заголовок раздела (H1)"),
    ("heading_subsection", "Заголовок подраздела (H2)"),
    ("heading_item", "Заголовок пункта (H3)"),
    ("heading_appendix", "Заголовок приложения"),
    ("table_caption", "Подпись таблицы / объекта"),
    ("table", "Таблица"),
    ("figure", "Рисунок"),
    ("figure_caption", "Подрисуночный текст"),
    ("toc_1", "Оглавление 1 (встроенный Word)"),
    ("toc_2", "Оглавление 2 (встроенный Word)"),
    ("toc_3", "Оглавление 3 (встроенный Word)"),
)

_PROFILE_ID_RE = re.compile(r"^[a-zA-Z0-9][a-zA-Z0-9_-]{0,63}$")

_VALID_EM_DASH_MODES = {k for k, _ in EM_DASH_MODES}
_VALID_BULLET_STYLES = {k for k, _ in BULLET_STYLES}
_VALID_NUMBERING_MODES = {k for k, _ in NUMBERING_MODES}
_VALID_CAPTION_ALIGNS = {k for k, _ in TABLE_CAPTION_ALIGNS}
_VALID_CONTINUATION_ALIGNS = {k for k, _ in TABLE_CONTINUATION_ALIGNS}
_VALID_CONCLUSION_TITLES = set(CONCLUSION_TITLES)
_VALID_BODY_FONT_SIZES = set(BODY_FONT_SIZES)

# Поля StyleProfile, которые напрямую отображаются на ReportOptions
PROFILE_OPTION_FIELDS: tuple[str, ...] = PROFILE_OVERRIDE_KEYS


class ProfileError(ValueError):
    """Ошибка загрузки, валидации или изменения профиля оформления."""


def _sanitize_profile_id(raw_id: str) -> str:
    cleaned = re.sub(r"[^a-zA-Z0-9_-]+", "_", (raw_id or "").strip()).strip("_-")
    if not cleaned:
        cleaned = "custom_profile"
    if not cleaned[0].isalnum():
        cleaned = f"p_{cleaned}"
    return cleaned[:64]


def _require_number(
    data: Mapping[str, Any],
    key: str,
    default: float,
    min_val: float,
    max_val: float,
) -> float:
    raw = data.get(key, default)
    if isinstance(raw, bool):
        raise ProfileError(f"Поле «{key}» должно быть числом, получено bool.")
    try:
        val = float(raw)
    except (TypeError, ValueError) as exc:
        raise ProfileError(f"Поле «{key}» должно быть числом: {raw!r}") from exc
    if not (min_val <= val <= max_val):
        raise ProfileError(
            f"Поле «{key}» должно быть в диапазоне [{min_val}; {max_val}], получено {val}."
        )
    return val


def _require_int(
    data: Mapping[str, Any],
    key: str,
    default: int,
    min_val: int,
    max_val: int,
) -> int:
    raw = data.get(key, default)
    if isinstance(raw, bool):
        raise ProfileError(f"Поле «{key}» должно быть целым числом, получено bool.")
    try:
        val = int(raw)
    except (TypeError, ValueError) as exc:
        raise ProfileError(f"Поле «{key}» должно быть целым числом: {raw!r}") from exc
    if isinstance(raw, float) and raw != val:
        raise ProfileError(f"Поле «{key}» должно быть целым числом: {raw!r}")
    if not (min_val <= val <= max_val):
        raise ProfileError(
            f"Поле «{key}» должно быть в диапазоне [{min_val}; {max_val}], получено {val}."
        )
    return val


def _require_bool(data: Mapping[str, Any], key: str, default: bool) -> bool:
    raw = data.get(key, default)
    if not isinstance(raw, bool):
        raise ProfileError(f"Поле «{key}» должно быть логическим значением (true/false).")
    return raw


def _require_str(
    data: Mapping[str, Any],
    key: str,
    default: str,
    *,
    allow_empty: bool = False,
) -> str:
    raw = data.get(key, default)
    if not isinstance(raw, str):
        raise ProfileError(f"Поле «{key}» должно быть строкой: {raw!r}")
    val = raw.strip()
    if not allow_empty and not val:
        raise ProfileError(f"Поле «{key}» не может быть пустым.")
    return val


def _require_choice(
    data: Mapping[str, Any],
    key: str,
    default: str,
    valid: set[str],
) -> str:
    val = _require_str(data, key, default)
    if val not in valid:
        allowed = ", ".join(sorted(valid))
        raise ProfileError(
            f"Недопустимое значение «{val}» для поля «{key}». Допустимые: {allowed}."
        )
    return val


@dataclass
class StyleProfile:
    """Профиль оформления академического документа (.json)."""

    id: str = DEFAULT_PROFILE_ID
    name: str = "ГУАП — Лабораторная (12 пт)"
    description: str = ""
    builtin: bool = False
    schema_version: int = PROFILE_SCHEMA_VERSION

    # Страница A4
    margin_top_cm: float = 2.0
    margin_bottom_cm: float = 2.0
    margin_left_cm: float = 3.0
    margin_right_cm: float = 1.5

    # Текст и типографика
    font_name: str = "Times New Roman"
    body_font_size: int = 12
    line_spacing: float = 1.5
    first_line_indent_cm: float = 1.25
    em_dash_mode: str = "en_dash"
    caption_dash: str = "–"
    bullet_style: str = "hyphen"

    # Структура и заголовки
    use_guap_styles: bool = True
    section_page_breaks: bool = False
    suppress_heading_hyphens: bool = True
    conclusion_title: str = "Выводы"
    references_title: str = "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"

    # Объекты и код
    numbering_mode: str = "continuous"
    table_caption_align: str = "right"
    table_continuation: bool = False
    table_continuation_align: str = "left"
    code_font_name: str = "Courier New"
    code_font_size: int = 10
    auto_move_long_code_to_appendix: bool = False
    code_appendix_line_threshold: int = 60

    # Кастомный шаблон титульного листа (.docx) для других вузов (N10)
    custom_title_template: str = ""

    # Карта стилей Word
    style_names: dict[str, str] = field(default_factory=lambda: dict(DEFAULT_STYLE_NAMES))

    def validate(self) -> None:
        """Проверить корректность всех полей профиля; выбросить ProfileError при ошибке."""
        if not isinstance(self.id, str) or not _PROFILE_ID_RE.match(self.id):
            raise ProfileError(
                f"Некорректный идентификатор профиля {self.id!r} "
                "(допустимы латиница, цифры, '_' и '-', до 64 символов)."
            )
        if not isinstance(self.name, str) or not self.name.strip():
            raise ProfileError("Название профиля не может быть пустым.")
        if self.schema_version != PROFILE_SCHEMA_VERSION:
            raise ProfileError(
                f"Неподдерживаемая версия схемы профиля: {self.schema_version} "
                f"(ожидается {PROFILE_SCHEMA_VERSION})."
            )
        for margin_key in (
            "margin_top_cm",
            "margin_bottom_cm",
            "margin_left_cm",
            "margin_right_cm",
        ):
            val = float(getattr(self, margin_key))
            if not (0.5 <= val <= 6.0):
                raise ProfileError(f"Поле «{margin_key}» вне диапазона [0.5; 6.0]: {val}")
        if self.margin_left_cm + self.margin_right_cm >= 19.0:
            raise ProfileError("Сумма левого и правого полей слишком велика для листа A4.")
        if self.margin_top_cm + self.margin_bottom_cm >= 25.0:
            raise ProfileError("Сумма верхнего и нижнего полей слишком велика для листа A4.")
        if not self.font_name.strip():
            raise ProfileError("Имя шрифта основного текста не может быть пустым.")
        if self.body_font_size not in _VALID_BODY_FONT_SIZES:
            raise ProfileError(
                f"Недопустимый кегль основного текста: {self.body_font_size} (допустимы 12 или 14)."
            )
        if not (1.0 <= float(self.line_spacing) <= 2.5):
            raise ProfileError(
                f"Межстрочный интервал вне диапазона [1.0; 2.5]: {self.line_spacing}"
            )
        if not (0.0 <= float(self.first_line_indent_cm) <= 4.0):
            raise ProfileError(
                f"Красная строка вне диапазона [0.0; 4.0]: {self.first_line_indent_cm}"
            )
        if self.em_dash_mode not in _VALID_EM_DASH_MODES:
            raise ProfileError(f"Недопустимый em_dash_mode: {self.em_dash_mode!r}")
        if self.caption_dash not in CAPTION_DASH_CHOICES:
            raise ProfileError(f"Недопустимый caption_dash: {self.caption_dash!r}")
        if self.bullet_style not in _VALID_BULLET_STYLES:
            raise ProfileError(f"Недопустимый bullet_style: {self.bullet_style!r}")
        if self.numbering_mode not in _VALID_NUMBERING_MODES:
            raise ProfileError(f"Недопустимый numbering_mode: {self.numbering_mode!r}")
        if self.conclusion_title not in _VALID_CONCLUSION_TITLES:
            raise ProfileError(f"Недопустимый conclusion_title: {self.conclusion_title!r}")
        if not self.references_title.strip():
            raise ProfileError("Название списка источников не может быть пустым.")
        if self.table_caption_align not in _VALID_CAPTION_ALIGNS:
            raise ProfileError(
                f"Недопустимый table_caption_align: {self.table_caption_align!r}"
            )
        if self.table_continuation_align not in _VALID_CONTINUATION_ALIGNS:
            raise ProfileError(
                f"Недопустимый table_continuation_align: {self.table_continuation_align!r}"
            )
        if not self.code_font_name.strip():
            raise ProfileError("Имя шрифта кода не может быть пустым.")
        if not (6 <= int(self.code_font_size) <= 16):
            raise ProfileError(
                f"Кегль кода вне диапазона [6; 16]: {self.code_font_size}"
            )
        if not (10 <= int(self.code_appendix_line_threshold) <= 1000):
            raise ProfileError(
                "Порог переноса длинного кода в приложение должен быть в [10; 1000]: "
                f"{self.code_appendix_line_threshold}"
            )
        if not isinstance(self.custom_title_template, str):
            raise ProfileError("Поле «custom_title_template» должно быть строкой.")
        if "\x00" in self.custom_title_template:
            raise ProfileError("Поле «custom_title_template» содержит недопустимые символы.")
        if not isinstance(self.style_names, dict):
            raise ProfileError("Поле «style_names» должно быть объектом (dict).")
        for role, default_name in DEFAULT_STYLE_NAMES.items():
            val = self.style_names.get(role, default_name)
            if not isinstance(val, str) or not val.strip():
                raise ProfileError(f"Имя стиля Word для роли «{role}» не может быть пустым.")

    def to_dict(self) -> dict[str, Any]:
        merged_styles = dict(DEFAULT_STYLE_NAMES)
        merged_styles.update(self.style_names)
        return {
            "id": self.id,
            "name": self.name,
            "description": self.description,
            "builtin": self.builtin,
            "schema_version": self.schema_version,
            "margin_top_cm": self.margin_top_cm,
            "margin_bottom_cm": self.margin_bottom_cm,
            "margin_left_cm": self.margin_left_cm,
            "margin_right_cm": self.margin_right_cm,
            "font_name": self.font_name,
            "body_font_size": self.body_font_size,
            "line_spacing": self.line_spacing,
            "first_line_indent_cm": self.first_line_indent_cm,
            "em_dash_mode": self.em_dash_mode,
            "caption_dash": self.caption_dash,
            "bullet_style": self.bullet_style,
            "use_guap_styles": self.use_guap_styles,
            "section_page_breaks": self.section_page_breaks,
            "suppress_heading_hyphens": self.suppress_heading_hyphens,
            "conclusion_title": self.conclusion_title,
            "references_title": self.references_title,
            "numbering_mode": self.numbering_mode,
            "table_caption_align": self.table_caption_align,
            "table_continuation": self.table_continuation,
            "table_continuation_align": self.table_continuation_align,
            "code_font_name": self.code_font_name,
            "code_font_size": self.code_font_size,
            "auto_move_long_code_to_appendix": self.auto_move_long_code_to_appendix,
            "code_appendix_line_threshold": self.code_appendix_line_threshold,
            "custom_title_template": self.custom_title_template,
            "style_names": merged_styles,
        }

    @classmethod
    def from_dict(
        cls,
        data: Mapping[str, Any],
        *,
        force_builtin: bool | None = None,
    ) -> StyleProfile:
        if not isinstance(data, Mapping):
            raise ProfileError("JSON профиля должен быть объектом.")
        defaults = cls()
        raw_schema = _require_int(data, "schema_version", PROFILE_SCHEMA_VERSION, 1, 99)
        if raw_schema != PROFILE_SCHEMA_VERSION:
            raise ProfileError(
                f"Неподдерживаемая версия схемы профиля: {raw_schema} "
                f"(ожидается {PROFILE_SCHEMA_VERSION})."
            )

        raw_styles = data.get("style_names")
        if raw_styles is None:
            merged_styles = dict(DEFAULT_STYLE_NAMES)
        else:
            if not isinstance(raw_styles, Mapping):
                raise ProfileError("Поле «style_names» должно быть объектом.")
            merged_styles = dict(DEFAULT_STYLE_NAMES)
            for k, v in raw_styles.items():
                if not isinstance(v, str) or not v.strip():
                    raise ProfileError(f"Некорректное имя стиля для роли «{k}»: {v!r}")
                merged_styles[str(k)] = v.strip()

        raw_body_fs = _require_int(
            data, "body_font_size", defaults.body_font_size, 8, 24
        )
        if raw_body_fs not in _VALID_BODY_FONT_SIZES:
            raise ProfileError(
                f"Недопустимый кегль основного текста: {raw_body_fs} (допустимы 12 или 14)."
            )

        builtin = (
            bool(force_builtin)
            if force_builtin is not None
            else _require_bool(data, "builtin", False)
        )

        profile = cls(
            id=_require_str(data, "id", defaults.id),
            name=_require_str(data, "name", defaults.name),
            description=_require_str(data, "description", "", allow_empty=True),
            builtin=builtin,
            schema_version=raw_schema,
            margin_top_cm=_require_number(data, "margin_top_cm", 2.0, 0.5, 6.0),
            margin_bottom_cm=_require_number(data, "margin_bottom_cm", 2.0, 0.5, 6.0),
            margin_left_cm=_require_number(data, "margin_left_cm", 3.0, 0.5, 6.0),
            margin_right_cm=_require_number(data, "margin_right_cm", 1.5, 0.5, 6.0),
            font_name=_require_str(data, "font_name", defaults.font_name),
            body_font_size=raw_body_fs,
            line_spacing=_require_number(data, "line_spacing", 1.5, 1.0, 2.5),
            first_line_indent_cm=_require_number(
                data, "first_line_indent_cm", 1.25, 0.0, 4.0
            ),
            em_dash_mode=_require_choice(
                data, "em_dash_mode", defaults.em_dash_mode, _VALID_EM_DASH_MODES
            ),
            caption_dash=_require_choice(
                data, "caption_dash", defaults.caption_dash, set(CAPTION_DASH_CHOICES)
            ),
            bullet_style=_require_choice(
                data, "bullet_style", defaults.bullet_style, _VALID_BULLET_STYLES
            ),
            use_guap_styles=_require_bool(data, "use_guap_styles", True),
            section_page_breaks=_require_bool(data, "section_page_breaks", False),
            suppress_heading_hyphens=_require_bool(
                data, "suppress_heading_hyphens", True
            ),
            conclusion_title=_require_choice(
                data,
                "conclusion_title",
                defaults.conclusion_title,
                _VALID_CONCLUSION_TITLES,
            ),
            references_title=_require_str(
                data, "references_title", defaults.references_title
            ),
            numbering_mode=_require_choice(
                data,
                "numbering_mode",
                defaults.numbering_mode,
                _VALID_NUMBERING_MODES,
            ),
            table_caption_align=_require_choice(
                data,
                "table_caption_align",
                defaults.table_caption_align,
                _VALID_CAPTION_ALIGNS,
            ),
            table_continuation=_require_bool(data, "table_continuation", False),
            table_continuation_align=_require_choice(
                data,
                "table_continuation_align",
                defaults.table_continuation_align,
                _VALID_CONTINUATION_ALIGNS,
            ),
            code_font_name=_require_str(
                data, "code_font_name", defaults.code_font_name
            ),
            code_font_size=_require_int(data, "code_font_size", 10, 6, 16),
            auto_move_long_code_to_appendix=_require_bool(
                data, "auto_move_long_code_to_appendix", False
            ),
            code_appendix_line_threshold=_require_int(
                data, "code_appendix_line_threshold", 60, 10, 1000
            ),
            custom_title_template=_require_str(
                data, "custom_title_template", "", allow_empty=True
            ),
            style_names=merged_styles,
        )
        profile.validate()
        return profile

    def clone(
        self,
        new_id: str,
        new_name: str | None = None,
        *,
        description: str | None = None,
    ) -> StyleProfile:
        data = self.to_dict()
        data["id"] = new_id
        data["name"] = (new_name or f"{self.name} (копия)").strip()
        data["builtin"] = False
        if description is not None:
            data["description"] = description
        return StyleProfile.from_dict(data, force_builtin=False)

    def option_values(self) -> dict[str, Any]:
        """Вернуть только параметры оформления (без метаданных профиля)."""
        data = self.to_dict()
        return {key: data[key] for key in PROFILE_OPTION_FIELDS}

    def apply_to_options(
        self,
        base_options: ReportOptions | None = None,
        overrides: Mapping[str, Any] | None = None,
    ) -> ReportOptions:
        """Сформировать эффективные ReportOptions из профиля + локальных переопределений."""
        merged = (base_options.to_dict() if base_options is not None else ReportOptions().to_dict())
        merged.update(self.option_values())
        if overrides:
            for key, value in overrides.items():
                if key == "style_names" and isinstance(value, Mapping):
                    sn = dict(merged.get("style_names") or DEFAULT_STYLE_NAMES)
                    sn.update({str(k): str(v) for k, v in value.items()})
                    merged["style_names"] = sn
                elif key in merged:
                    merged[key] = value
        merged["profile_id"] = self.id
        merged["profile_overrides"] = dict(overrides) if overrides else {}
        return ReportOptions.from_dict(merged)

    def compute_overrides(self, options: ReportOptions) -> dict[str, Any]:
        """Вычислить словарь отличий options от значений этого профиля."""
        prof_vals = self.option_values()
        opt_dict = options.to_dict()
        overrides: dict[str, Any] = {}
        for key in PROFILE_OPTION_FIELDS:
            if key not in opt_dict:
                continue
            p_val = prof_vals[key]
            o_val = opt_dict[key]
            if isinstance(p_val, float) and isinstance(o_val, (int, float)):
                if abs(float(o_val) - p_val) > 1e-6:
                    overrides[key] = float(o_val)
            elif key == "style_names" and isinstance(o_val, dict):
                diff = {
                    role: name
                    for role, name in o_val.items()
                    if p_val.get(role) != name
                }
                if diff:
                    overrides[key] = diff
            elif o_val != p_val:
                overrides[key] = o_val
        return overrides


def default_builtin_profiles_dir() -> Path:
    return get_asset_path("profiles")


def default_user_profiles_dir() -> Path:
    return get_data_path("profiles")


def default_profile_templates_dir() -> Path:
    """Папка хранения пользовательских .docx-шаблонов титульных листов (N10)."""
    return get_data_path("profiles", "templates")


_SAFE_TPL_CHARS_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')
_TPL_WS_RE = re.compile(r"\s+")


def _sanitize_template_stem(name: str) -> str:
    stem = _SAFE_TPL_CHARS_RE.sub("_", Path(name).stem)
    stem = _TPL_WS_RE.sub("_", stem).strip("._ ")
    if not stem or stem in {".", ".."}:
        stem = "custom_title"
    return stem[:64].rstrip("._ ") or "custom_title"


def resolve_custom_title_template_path(
    template_ref: str | Path | None,
    *,
    data_dir: Path | str | None = None,
    profile_file: Path | str | None = None,
) -> Path | None:
    """Разрешить путь к пользовательскому .docx-шаблону титульного листа.

    Поддерживает абсолютные пути, относительные пути от ``data/`` (например,
    ``profiles/templates/spbu_title.docx``) и пути относительно файла профиля.
    """
    raw = str(template_ref or "").strip()
    if not raw:
        return None
    candidate = Path(raw)
    if candidate.is_absolute():
        return candidate

    if profile_file is not None:
        rel_to_prof = (Path(profile_file).resolve().parent / candidate)
        if rel_to_prof.is_file():
            return rel_to_prof

    base_data = Path(data_dir).resolve() if data_dir is not None else get_app_data_dir().resolve()
    from_data = base_data / candidate
    if from_data.is_file():
        return from_data

    in_templates = base_data / "profiles" / "templates" / candidate.name
    if in_templates.is_file():
        return in_templates

    return from_data


def import_custom_title_template(
    src_path: Path | str,
    *,
    templates_dir: Path | str | None = None,
    data_dir: Path | str | None = None,
) -> str:
    """Проверить и скопировать внешний .docx-титульник в ``data/profiles/templates/``.

    Обязательно прогоняет архив через ``validate_zip_archive`` (защита от Zip-Slip
    и zip-бомб). Возвращает путь относительно ``data/`` (с ``/``) или абсолютный
    путь, если целевая папка лежит вне ``data_dir``.
    """
    src = Path(src_path)
    if not src.is_file():
        raise ProfileError(f"Файл шаблона титульного листа не найден: {src}")
    if src.suffix.lower() != ".docx":
        raise ProfileError(
            f"Шаблон титульного листа должен иметь расширение .docx, получено: {src.suffix or '(нет)'}"
        )
    try:
        validate_zip_archive(src, archive_label="шаблоне титульного листа .docx")
    except (ZipSecurityError, FileNotFoundError) as exc:
        raise ProfileError(f"Шаблон титульного листа не прошёл проверку безопасности: {exc}") from exc

    dst_dir = (
        Path(templates_dir).resolve()
        if templates_dir is not None
        else default_profile_templates_dir().resolve()
    )
    dst_dir.mkdir(parents=True, exist_ok=True)

    src_hash = hashlib.sha256(src.read_bytes()).hexdigest()
    safe_stem = _sanitize_template_stem(src.name)

    dest = dst_dir / f"{safe_stem}.docx"
    if dest.is_file():
        try:
            same_file = dest.resolve() == src.resolve()
        except OSError:
            same_file = False
        if not same_file:
            existing_hash = hashlib.sha256(dest.read_bytes()).hexdigest()
            if existing_hash != src_hash:
                idx = 2
                while True:
                    cand = dst_dir / f"{safe_stem}_{idx}.docx"
                    if not cand.is_file():
                        dest = cand
                        break
                    if hashlib.sha256(cand.read_bytes()).hexdigest() == src_hash:
                        dest = cand
                        break
                    idx += 1

    if not dest.is_file() or dest.resolve() != src.resolve():
        shutil.copy2(src, dest)

    base_data = (
        Path(data_dir).resolve()
        if data_dir is not None
        else get_app_data_dir().resolve()
    )
    try:
        rel = dest.resolve().relative_to(base_data)
        return rel.as_posix()
    except ValueError:
        return str(dest.resolve())


class ProfileManager:
    """Загрузка, валидация, сохранение, импорт/экспорт профилей оформления."""

    def __init__(
        self,
        builtin_dir: Path | str | None = None,
        user_dir: Path | str | None = None,
    ) -> None:
        self.builtin_dir = (
            Path(builtin_dir) if builtin_dir is not None else default_builtin_profiles_dir()
        )
        self.user_dir = (
            Path(user_dir) if user_dir is not None else default_user_profiles_dir()
        )
        self.templates_dir = self.user_dir / "templates"
        self._builtin: dict[str, StyleProfile] = {}
        self._user: dict[str, StyleProfile] = {}
        self.load_errors: list[str] = []
        self.reload()

    def reload(self) -> None:
        """Перечитать встроенные и пользовательские профили с диска."""
        self._builtin.clear()
        self._user.clear()
        self.load_errors.clear()

        if self.builtin_dir.is_dir():
            for path in sorted(self.builtin_dir.glob("*.json")):
                try:
                    profile = self._load_file(path, force_builtin=True)
                    self._builtin[profile.id] = profile
                except (OSError, json.JSONDecodeError, ProfileError) as exc:
                    self.load_errors.append(f"{path.name}: {exc}")

        if self.user_dir.is_dir():
            for path in sorted(self.user_dir.glob("*.json")):
                try:
                    profile = self._load_file(path, force_builtin=False)
                    if profile.id in self._builtin:
                        self.load_errors.append(
                            f"{path.name}: id «{profile.id}» конфликтует со встроенным профилем."
                        )
                        continue
                    self._user[profile.id] = profile
                except (OSError, json.JSONDecodeError, ProfileError) as exc:
                    self.load_errors.append(f"{path.name}: {exc}")

    @staticmethod
    def _load_file(path: Path, *, force_builtin: bool | None = None) -> StyleProfile:
        try:
            raw_text = path.read_text(encoding="utf-8-sig")
        except OSError as exc:
            raise ProfileError(f"Не удалось прочитать файл профиля {path}: {exc}") from exc
        try:
            payload = json.loads(raw_text)
        except json.JSONDecodeError as exc:
            raise ProfileError(f"Некорректный JSON в файле {path.name}: {exc}") from exc
        return StyleProfile.from_dict(payload, force_builtin=force_builtin)

    def list_profiles(self) -> list[StyleProfile]:
        """Вернуть все профили: сначала встроенные, затем пользовательские."""
        builtin_order = ("guap_lab_12", "guap_gost_14", "guap_humanities_14")
        builtins = sorted(
            self._builtin.values(),
            key=lambda p: (
                builtin_order.index(p.id) if p.id in builtin_order else 99,
                p.name.lower(),
            ),
        )
        users = sorted(self._user.values(), key=lambda p: p.name.lower())
        return [*builtins, *users]

    def get(self, profile_id: str) -> StyleProfile | None:
        if profile_id in self._builtin:
            return self._builtin[profile_id]
        return self._user.get(profile_id)

    def get_default(self) -> StyleProfile:
        default = self.get(DEFAULT_PROFILE_ID)
        if default is not None:
            return default
        all_profiles = self.list_profiles()
        if all_profiles:
            return all_profiles[0]
        return StyleProfile(id=DEFAULT_PROFILE_ID, builtin=True)

    def get_or_default(self, profile_id: str | None) -> StyleProfile:
        if profile_id:
            found = self.get(profile_id)
            if found is not None:
                return found
        return self.get_default()

    def exists(self, profile_id: str) -> bool:
        return profile_id in self._builtin or profile_id in self._user

    def generate_unique_id(self, base: str) -> str:
        stem = _sanitize_profile_id(base)
        if not self.exists(stem):
            return stem
        idx = 2
        while True:
            suffix = f"_{idx}"
            candidate = f"{stem[: 64 - len(suffix)]}{suffix}"
            if not self.exists(candidate):
                return candidate
            idx += 1

    def save_profile(self, profile: StyleProfile) -> Path:
        """Сохранить пользовательский профиль в data/profiles/<id>.json."""
        if profile.builtin or profile.id in self._builtin:
            raise ProfileError(
                f"Встроенный профиль «{profile.name}» нельзя перезаписывать — "
                "сначала клонируйте его в пользовательский."
            )
        profile.builtin = False
        profile.validate()
        self.user_dir.mkdir(parents=True, exist_ok=True)
        dest = self.user_dir / f"{profile.id}.json"
        dest.write_text(
            json.dumps(profile.to_dict(), ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        self._user[profile.id] = profile
        return dest

    def clone_profile(
        self,
        source_id: str,
        *,
        new_id: str | None = None,
        new_name: str | None = None,
    ) -> StyleProfile:
        """Клонировать любой профиль (в т.ч. встроенный) в пользовательский и сохранить."""
        source = self.get(source_id)
        if source is None:
            raise ProfileError(f"Исходный профиль «{source_id}» не найден.")
        target_id = (
            _sanitize_profile_id(new_id)
            if new_id
            else self.generate_unique_id(f"{source.id}_custom")
        )
        if target_id in self._builtin:
            raise ProfileError(f"ID «{target_id}» занят встроенным профилем.")
        if target_id in self._user:
            raise ProfileError(f"Пользовательский профиль с ID «{target_id}» уже существует.")
        cloned = source.clone(target_id, new_name=new_name)
        self.save_profile(cloned)
        return cloned

    def delete_profile(self, profile_id: str) -> None:
        """Удалить пользовательский профиль. Встроенные профили защищены от удаления."""
        if profile_id in self._builtin:
            raise ProfileError("Встроенный профиль нельзя удалить.")
        if profile_id not in self._user:
            raise ProfileError(f"Пользовательский профиль «{profile_id}» не найден.")
        path = self.user_dir / f"{profile_id}.json"
        if path.is_file():
            path.unlink()
        del self._user[profile_id]

    def import_profile(self, path: Path | str) -> StyleProfile:
        """Импортировать профиль из JSON-файла в пользовательские профили."""
        src = Path(path)
        if not src.is_file():
            raise ProfileError(f"Файл профиля не найден: {src}")
        profile = self._load_file(src, force_builtin=False)
        if self.exists(profile.id):
            profile.id = self.generate_unique_id(profile.id)
        self.save_profile(profile)
        return profile

    def export_profile(self, profile_id: str, dest_path: Path | str) -> Path:
        """Экспортировать профиль (встроенный или пользовательский) в JSON-файл."""
        profile = self.get(profile_id)
        if profile is None:
            raise ProfileError(f"Профиль «{profile_id}» не найден.")
        dest = Path(dest_path)
        dest.parent.mkdir(parents=True, exist_ok=True)
        payload = profile.to_dict()
        dest.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        return dest

    def resolve_options(
        self,
        profile_id: str | None = None,
        overrides: Mapping[str, Any] | None = None,
        *,
        base_options: ReportOptions | None = None,
    ) -> ReportOptions:
        """Рассчитать эффективные ReportOptions: базовый профиль + локальные переопределения."""
        profile = self.get_or_default(profile_id)
        return profile.apply_to_options(base_options=base_options, overrides=overrides)

    def copy_title_template(self, src_path: Path | str) -> str:
        """Безопасно проверить и скопировать .docx-титульник в папку шаблонов профилей."""
        return import_custom_title_template(
            src_path,
            templates_dir=self.templates_dir,
            data_dir=self.user_dir.parent,
        )

    def resolve_title_template(self, template_ref: str | Path | None) -> Path | None:
        """Разрешить путь к пользовательскому .docx-титульнику относительно data/."""
        return resolve_custom_title_template_path(
            template_ref,
            data_dir=self.user_dir.parent,
        )
