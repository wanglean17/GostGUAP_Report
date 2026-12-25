"""Автономный движок библиографии по ГОСТ Р 7.0.100-2018 (только stdlib).

Поддерживает все 18 категорий источников из эталонных примеров ГУАП,
автосокращение городов, форматирование авторов/составителей/редакторов,
извлечение и проверку библиографических ссылок ``[N]`` в Markdown, а также
автоперенумерацию по порядку первого упоминания (п. 8.1 правил ГУАП).
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date
import html
from html.parser import HTMLParser
import json
import re
from typing import Any, Callable, Sequence
import urllib.error
import urllib.parse
import urllib.request

from core.security import UnsafeURLError, safe_urlopen
from core.version import APP_VERSION

# --------------------------------------------------------------------------
# Константы и справочники
# --------------------------------------------------------------------------

REFERENCES_HEADING_DEFAULT = "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"

_REFERENCES_TITLES = frozenset(
    {
        "список использованных источников",
        "список литературы",
        "список использованной литературы",
        "библиографический список",
        "использованные источники",
        "литература",
    }
)

_CITY_ABBR_MAP: dict[str, str] = {
    "москва": "М.",
    "м": "М.",
    "м.": "М.",
    "санкт-петербург": "СПб.",
    "санкт петербург": "СПб.",
    "спб": "СПб.",
    "спб.": "СПб.",
    "париж": "P.",
    "paris": "P.",
    "p": "P.",
    "p.": "P.",
    "лондон": "L.",
    "london": "L.",
    "l": "L.",
    "l.": "L.",
    "нью-йорк": "N. Y.",
    "нью йорк": "N. Y.",
    "new york": "N. Y.",
    "new-york": "N. Y.",
    "n. y.": "N. Y.",
    "n.y.": "N. Y.",
    "ny": "N. Y.",
}

_RUSSIAN_CITIES = frozenset({"москва", "м", "м.", "санкт-петербург", "санкт петербург", "спб", "спб."})

_HEADING_RE = re.compile(r"^(#{1,6})\s+(?:\d+(?:\.\d+)*\.?\s+)?(.+?)\s*$")
_LIST_ENTRY_RE = re.compile(r"^\s*(\d+)[.)]\s+(.+?)\s*$")
_DATE_RE = re.compile(r"^(\d{2})\.(\d{2})\.(\d{4})$")
_FENCE_RE = re.compile(r"^ {0,3}(`{3,}|~{3,})(.*)$")

_RANGE_DASH_CHARS = "-\u2013\u2014"

# Подтипы для комбинированных категорий
PART_SUBTYPES: tuple[tuple[str, str], ...] = (
    ("journal", "Статья из журнала"),
    ("collection", "Статья из сборника (с названием)"),
    ("untitled_collection", "Статья из сборника без названия"),
    ("collected_works", "Из собрания сочинений"),
    ("newspaper", "Статья из газеты"),
)

PATENT_SUBTYPES: tuple[tuple[str, str], ...] = (
    ("patent", "Патент"),
    ("author_cert", "Авторское свидетельство"),
)

ELECTRONIC_SUBTYPES: tuple[tuple[str, str], ...] = (
    ("web", "Веб-ресурс (сайт)"),
    ("disc", "Электронный носитель / диск"),
)

FOREIGN_SUBTYPES: tuple[tuple[str, str], ...] = (
    ("book", "Книга на иностранном языке"),
    ("article", "Статья из журнала / сборника"),
)


# --------------------------------------------------------------------------
# Dataclasses метаданных, парсинга и проверки
# --------------------------------------------------------------------------


@dataclass(frozen=True)
class FieldSpec:
    """Описание одного поля формы конструктора библиографии."""

    key: str
    label: str
    placeholder: str = ""
    required: bool = False
    widget: str = "line"  # line | multiline | combo | date_today | checkbox
    choices: tuple[tuple[str, str], ...] = ()
    subtypes: tuple[str, ...] | None = None
    default: str = ""


@dataclass(frozen=True)
class SubtypeSpec:
    """Подтип источника внутри одной из 18 категорий."""

    subtype_id: str
    label: str


@dataclass(frozen=True)
class SourceTypeSpec:
    """Метаданные категории источника по ГОСТ Р 7.0.100-2018."""

    order: int
    type_id: str
    label: str
    group: str
    fields: tuple[FieldSpec, ...]
    subtypes: tuple[SubtypeSpec, ...] = ()


@dataclass(frozen=True)
class ParsedAuthor:
    """Разобранное имя автора."""

    surname: str
    rest: str
    is_full_name: bool = False

    @property
    def heading_form(self) -> str:
        if not self.rest:
            return self.surname
        if self.is_full_name:
            # Для автореферата/диссертации после / нужно ФИО полностью,
            # а в заголовке обычно «Фамилия, И. О.»
            initials = _name_to_initials(self.rest)
            return f"{self.surname}, {initials}" if initials else self.surname
        return f"{self.surname}, {self.rest}"

    @property
    def resp_form(self) -> str:
        if not self.rest:
            return self.surname
        if self.is_full_name:
            return f"{self.surname} {self.rest}"
        return f"{self.rest} {self.surname}"

    @property
    def resp_initials_form(self) -> str:
        if not self.rest:
            return self.surname
        initials = _name_to_initials(self.rest) if self.is_full_name else self.rest
        return f"{initials} {self.surname}" if initials else self.surname


@dataclass(frozen=True)
class BibliographyEntry:
    """Запись в разделе «Список использованных источников»."""

    number: int
    text: str
    source_line: int  # 1-based номер строки в Markdown


@dataclass(frozen=True)
class BibliographySection:
    """Найденный раздел списка источников в Markdown."""

    heading_line: int | None = None  # 1-based
    heading_text: str = ""
    start_line: int | None = None  # 1-based (строка заголовка)
    end_line: int | None = None  # 1-based включительно
    entries: list[BibliographyEntry] = field(default_factory=list)

    @property
    def exists(self) -> bool:
        return self.heading_line is not None


@dataclass(frozen=True)
class CitationOccurrence:
    """Вхождение библиографической ссылки ``[...]`` в основном тексте."""

    numbers: list[int]
    raw: str
    source_line: int  # 1-based
    start_offset: int
    end_offset: int
    suffix: str = ""  # например ", с. 15"
    dash_char: str = "\u2013"


@dataclass(frozen=True)
class BibIssue:
    """Замечание проверки согласованности ссылок и списка источников."""

    kind: str  # dangling_citation | unused_source | citation_order | list_numbering
    severity: str  # warning | info
    message: str
    source_line: int | None = None
    number: int | None = None


# --------------------------------------------------------------------------
# Вспомогательные функции очистки и разбора имён / городов
# --------------------------------------------------------------------------


def _clean_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    text = re.sub(r"\s+", " ", text)
    return text


def _strip_trailing_punct(text: str, chars: str = ".,;:") -> str:
    return text.rstrip().rstrip(chars).rstrip()


def _normalize_pages(raw: str, *, foreign: bool = False) -> str:
    """Привести объём страниц к виду ``320 с.`` / ``165 p.``."""
    val = _clean_text(raw)
    if not val:
        return ""
    if re.search(r"(?:^|\s)(?:с|c|p|pp|л|стр)\.?$", val, re.IGNORECASE):
        # Заменяем латинскую 'c.' на кириллическую 'с.' для русскоязычных записей
        if not foreign:
            val = re.sub(r"\s+[cс]\.?$", " с.", val, flags=re.IGNORECASE)
        elif not val.endswith("."):
            val += "."
        return val
    # Только число
    return f"{val} p." if foreign else f"{val} с."


def _normalize_page_range(raw: str, *, foreign: bool = False) -> str:
    """Привести диапазон страниц к виду ``С. 11–16`` / ``P. 11–16``."""
    val = _clean_text(raw)
    if not val:
        return ""
    val = re.sub(r"\s*[-–—]\s*", "\u2013", val)
    if re.match(r"^(?:[СCсc]|pp?)\.?\s+", val):
        return _strip_trailing_punct(val, ".")
    prefix = "P." if foreign else "С."
    return f"{prefix} {_strip_trailing_punct(val, '.')}"


def _clean_dash_range(raw: str) -> str:
    return re.sub(r"\s*[-–—]\s*", "\u2013", _clean_text(raw))


def _finish_entry(parts: Sequence[str]) -> str:
    """Склеить области ГОСТ-записи через ``. – `` без мусорной пунктуации."""
    cleaned: list[str] = []
    for part in parts:
        p = _clean_text(part)
        if not p:
            continue
        p = re.sub(r"\s+([,.;:])", r"\1", p)
        p = p.strip(" \u2013\u2014-")
        if not p:
            continue
        cleaned.append(p)
    if not cleaned:
        return ""
    out = cleaned[0]
    for nxt in cleaned[1:]:
        out = out.rstrip()
        if out.endswith((".", "!", "?")):
            out = f"{out} \u2013 {nxt}"
        else:
            out = f"{out}. \u2013 {nxt}"
    # Финальная санитарная очистка
    out = re.sub(r"[ \t]{2,}", " ", out)
    out = re.sub(r"\s+([,.;:])", r"\1", out)
    out = re.sub(r"\.{2,}(?!\.)", ".", out)
    out = re.sub(r":\s*\.", ".", out)
    out = re.sub(r";\s*\.", ".", out)
    out = re.sub(r"\s+\u2013\s*\u2013\s+", " \u2013 ", out)
    out = out.strip()
    if out and not out.endswith((".", "!", "?")):
        out += "."
    return out


def abbreviate_city(city: str, foreign: bool = False) -> str:
    """Сократить город по ГОСТ Р 7.0.100-2018.

    ``Москва`` → ``М.``, ``Санкт-Петербург`` → ``СПб.``,
    ``Париж`` → ``P.``, ``Лондон`` → ``L.``, ``Нью-Йорк`` → ``N. Y.``.
    Остальные города возвращаются без сокращений.
    """
    cleaned = _clean_text(city)
    if not cleaned:
        return ""
    stripped = re.sub(r"^г\.\s*", "", cleaned, flags=re.IGNORECASE).strip()
    key = stripped.lower()
    if key in _CITY_ABBR_MAP:
        abbr = _CITY_ABBR_MAP[key]
        # Сохраняем канонические сокращения из спецификации
        if foreign and key in _RUSSIAN_CITIES:
            return abbr
        return abbr
    return stripped


def _format_initials_spacing(initials: str) -> str:
    """Нормализовать инициалы вида ``А.И.`` → ``А. И.`` (не трогая ``Дж.``)."""
    s = _clean_text(initials)
    if not s:
        return ""
    # Если точка вплотную к следующей букве (А.И. -> А. И.)
    s = re.sub(r"\.(?=[А-ЯЁA-Z])", ". ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _name_to_initials(given_and_patronymic: str) -> str:
    """Преобразовать ``Александр Игоревич`` → ``А. И.`` (сохраняя готовые инициалы)."""
    tokens = _clean_text(given_and_patronymic).split()
    out: list[str] = []
    for tok in tokens:
        if tok.endswith(".") and len(tok) <= 4:
            out.append(tok)
        elif len(tok) == 1:
            out.append(f"{tok}.")
        else:
            out.append(f"{tok[0]}.")
    return " ".join(out)


def _is_initial_token(token: str) -> bool:
    return bool(re.fullmatch(r"[А-ЯЁA-Zа-яёa-z]{1,2}\.?", token)) and (
        token.endswith(".") or len(token) == 1
    )


def parse_single_author(raw: str) -> ParsedAuthor | None:
    """Разобрать одного автора из ``Фамилия И. О.``, ``Фамилия, И. О.`` или ``И. О. Фамилия``."""
    s = _clean_text(raw).strip(",;")
    if not s:
        return None

    # Формат "Фамилия, Имя Отчество" или "Фамилия, И. О."
    if "," in s:
        surname, rest = s.split(",", 1)
        surname = _clean_text(surname)
        rest = _format_initials_spacing(_clean_text(rest))
        if not surname:
            return None
        tokens = rest.split()
        is_full = bool(tokens) and not all(_is_initial_token(t) for t in tokens)
        return ParsedAuthor(surname=surname, rest=rest, is_full_name=is_full)

    tokens = s.split()
    if len(tokens) == 1:
        return ParsedAuthor(surname=tokens[0], rest="", is_full_name=False)

    # Формат "А. И. Иванов" (инициалы сначала, фамилия последняя)
    if _is_initial_token(tokens[0]) and not _is_initial_token(tokens[-1]):
        rest = _format_initials_spacing(" ".join(tokens[:-1]))
        return ParsedAuthor(surname=tokens[-1], rest=rest, is_full_name=False)

    # Формат "Иванов А. И." или "Гусев Александр Игоревич"
    surname = tokens[0]
    rest_tokens = tokens[1:]
    if all(_is_initial_token(t) for t in rest_tokens):
        rest = _format_initials_spacing(" ".join(rest_tokens))
        return ParsedAuthor(surname=surname, rest=rest, is_full_name=False)
    rest = _clean_text(" ".join(rest_tokens))
    return ParsedAuthor(surname=surname, rest=rest, is_full_name=True)


def parse_authors(raw: str | Sequence[str] | None) -> list[ParsedAuthor]:
    """Разобрать список авторов (по одному в строке или через ``;``)."""
    if not raw:
        return []
    items: list[str] = []
    if isinstance(raw, str):
        for chunk in re.split(r"[\r\n;]+", raw):
            c = chunk.strip()
            if c:
                items.append(c)
    else:
        for entry in raw:
            for chunk in re.split(r"[\r\n;]+", str(entry)):
                c = chunk.strip()
                if c:
                    items.append(c)
    parsed: list[ParsedAuthor] = []
    for item in items:
        author = parse_single_author(item)
        if author is not None:
            parsed.append(author)
    return parsed


def format_authors(
    raw: str | Sequence[str] | None,
    *,
    foreign: bool = False,
    full_name_in_resp: bool = False,
) -> tuple[str, str]:
    """Сформировать заголовок автора и сведения об ответственности по ГОСТ.

    Возвращает ``(heading_author, responsibility_authors)``:
    - 1–3 автора: заголовок — 1-й автор ``Фамилия, И. О.``; после ``/`` — все 1–3 ``И. О. Фамилия``.
    - 4 автора: описание под заглавием (``""``); после ``/`` — все 4 ``И. О. Фамилия``.
    - 5+ авторов: описание под заглавием (``""``); после ``/`` — первые 3 + ``[и др.]`` / ``[et al.]``.
    """
    authors = parse_authors(raw)
    if not authors:
        return "", ""

    def _resp(a: ParsedAuthor) -> str:
        return a.resp_form if full_name_in_resp else a.resp_initials_form

    count = len(authors)
    if count <= 3:
        heading = authors[0].heading_form
        resp = ", ".join(_resp(a) for a in authors)
        return heading, resp
    if count == 4:
        return "", ", ".join(_resp(a) for a in authors)
    et_al = "[et al.]" if foreign else "[и др.]"
    first_three = ", ".join(_resp(a) for a in authors[:3])
    return "", f"{first_three} {et_al}"


def _format_compilers(raw: str) -> str:
    """Сформировать ``сост. ...`` (при 3+ составителях — 1-й + ``[и др.]``)."""
    compilers = parse_authors(raw)
    if not compilers:
        return ""
    if len(compilers) <= 2:
        return "сост. " + ", ".join(c.resp_initials_form for c in compilers)
    return f"сост. {compilers[0].resp_initials_form} [и др.]"


def _format_editor(raw: str, *, general: bool = True) -> str:
    val = _clean_text(raw)
    if not val:
        return ""
    low = val.lower()
    if low.startswith(("под общ. ред.", "под ред.", "под общей редакцией", "ред.")):
        return val
    prefix = "под общ. ред." if general else "под ред."
    return f"{prefix} {val}"


def _build_city_pub_year(
    city: str,
    publisher: str,
    year: str,
    *,
    foreign: bool = False,
    city2: str = "",
) -> str:
    c1 = abbreviate_city(city, foreign=foreign)
    c2 = abbreviate_city(city2, foreign=foreign)
    pub = _strip_trailing_punct(_clean_text(publisher), ".,;:")
    yr = _strip_trailing_punct(_clean_text(year), ".,;:")

    city_part = f"{c1}; {c2}" if (c1 and c2) else (c1 or c2)
    if city_part and pub:
        base = f"{city_part}: {pub}"
    elif city_part:
        base = city_part
    elif pub:
        base = pub
    else:
        base = ""

    if base and yr:
        return f"{base}, {yr}"
    return base or yr


def _ensure_title_with_subtitle(title: str, subtitle: str) -> str:
    t = _strip_trailing_punct(_clean_text(title), ".")
    sub = _strip_trailing_punct(_clean_text(subtitle), ".")
    if not t:
        return sub
    if not sub:
        return t
    return f"{t}: {sub}"


def _join_responsibility(parts: Sequence[str]) -> str:
    cleaned = [_strip_trailing_punct(_clean_text(p), ";,") for p in parts if _clean_text(p)]
    return "; ".join(cleaned)


def _with_heading_and_title(heading_author: str, title_part: str) -> str:
    if heading_author and title_part:
        return f"{heading_author} {title_part}"
    return heading_author or title_part


# --------------------------------------------------------------------------
# Реестр всех 18 категорий ГОСТ Р 7.0.100-2018
# --------------------------------------------------------------------------


SOURCE_TYPES: tuple[SourceTypeSpec, ...] = (
    SourceTypeSpec(
        order=1,
        type_id="book_author",
        label="1. Книга с индивидуальным автором",
        group="Книги и монографии",
        fields=(
            FieldSpec("authors", "Авторы (по одному в строке или через «;»)", "Иванов И. И.\nПетров П. П.", widget="multiline"),
            FieldSpec("title", "Название", "Мультимедиа в образовании", required=True),
            FieldSpec("subtitle", "Подзаголовок / тип издания", "учеб. пособие / монография"),
            FieldSpec("editor", "Редактор (если без авторов или доп.)", "В. В. Говдя"),
            FieldSpec("organization", "Издающая организация", "ГУАП"),
            FieldSpec("city", "Город", "Москва / Санкт-Петербург / Краснодар"),
            FieldSpec("publisher", "Издательство", "Издательский сервис"),
            FieldSpec("year", "Год", "2024", required=True),
            FieldSpec("pages", "Страниц", "320"),
            FieldSpec("doi", "DOI (опц.)", "10.1000/xyz123"),
        ),
    ),
    SourceTypeSpec(
        order=2,
        type_id="book_no_author",
        label="2. Книга без индивидуального автора",
        group="Книги и монографии",
        fields=(
            FieldSpec("title", "Название", "Государственный образовательный стандарт", required=True),
            FieldSpec("subtitle", "Подзаголовок / вид издания", "справочник"),
            FieldSpec("organization", "Организация", "М-во образования Рос. Федерации", required=True),
            FieldSpec("city", "Город", "Москва"),
            FieldSpec("publisher", "Издательство (опц.)", ""),
            FieldSpec("year", "Год", "2020", required=True),
            FieldSpec("pages", "Страниц (опц.)", "120"),
            FieldSpec("doi", "DOI (опц.)", "10.1000/xyz123"),
        ),
    ),
    SourceTypeSpec(
        order=3,
        type_id="book_translated",
        label="3. Переводное издание",
        group="Книги и монографии",
        fields=(
            FieldSpec("authors", "Авторы (опц., по одному в строке или «;»)", "Брёкерс М.\nШрайер П.", widget="multiline"),
            FieldSpec("title", "Название", "Мы хорошие", required=True),
            FieldSpec("subtitle", "Подзаголовок (опц.)", ""),
            FieldSpec("lang", "Язык оригинала", "нем. / англ. / польского"),
            FieldSpec("translator", "Переводчик (опц.)", "Я. М. Элькина"),
            FieldSpec("compilers", "Составители (опц., через «;» или построчно)", "Н. С. Беляев", widget="multiline"),
            FieldSpec("organization", "Организация (опц.)", "Библиотека Российской академии наук"),
            FieldSpec("city", "Город", "Москва"),
            FieldSpec("publisher", "Издательство (опц.)", "РОССПЭН"),
            FieldSpec("year", "Год", "2017", required=True),
            FieldSpec("pages", "Страниц (опц.)", "134"),
        ),
    ),
    SourceTypeSpec(
        order=4,
        type_id="book_two_cities",
        label="4. Книга с двумя местами издания",
        group="Книги и монографии",
        fields=(
            FieldSpec("authors", "Авторы (опц.)", "", widget="multiline"),
            FieldSpec("title", "Название", "Странные истории", required=True),
            FieldSpec("subtitle", "Подзаголовок / сведения о переводе", "перевод с английского И. Гуровой [и др.]"),
            FieldSpec("city", "Город 1", "Москва", required=True),
            FieldSpec("city2", "Город 2", "Тверь", required=True),
            FieldSpec("publisher", "Издательство", "Мартин"),
            FieldSpec("year", "Год", "2017", required=True),
            FieldSpec("pages", "Страниц", "381"),
        ),
    ),
    SourceTypeSpec(
        order=5,
        type_id="part_document",
        label="5. Составная часть документа (статья, глава)",
        group="Статьи и составные части",
        subtypes=tuple(SubtypeSpec(k, v) for k, v in PART_SUBTYPES),
        fields=(
            FieldSpec("authors", "Авторы статьи", "Гусев А. И.\nЗиатдинов С. И.", widget="multiline"),
            FieldSpec("title", "Название статьи / части", "Синтез оптимального измерителя", required=True),
            FieldSpec("container_title", "Название журнала / сборника / газеты", "Изв. вузов. Сер. Приборостроение", required=True, subtypes=("journal", "collection", "newspaper")),
            FieldSpec("container_subtitle", "Вид сборника (опц.)", "сб. ст.", subtypes=("collection", "untitled_collection")),
            FieldSpec("organization", "Организация / издающий орган", "Моск. гос. пед. ин-т", subtypes=("collection", "untitled_collection")),
            FieldSpec("editorial", "Редколлегия (опц.)", "А. И. Бастрыкин [и др.]", subtypes=("collection",)),
            FieldSpec("series", "Серия (опц.)", "Сер. 9", subtypes=("untitled_collection",)),
            FieldSpec("volumes_total", "Всего томов (для собр. соч.)", "3", subtypes=("collected_works",)),
            FieldSpec("city", "Город", "Санкт-Петербург", subtypes=("collected_works", "collection")),
            FieldSpec("publisher", "Издательство (опц.)", "ЮНИТИ-ДАНА", subtypes=("collection",)),
            FieldSpec("year", "Год", "2024", required=True),
            FieldSpec("volume", "Том (Т.)", "46", subtypes=("journal", "collected_works", "untitled_collection")),
            FieldSpec("issue", "Выпуск / часть (Вып.)", "8, ч. 2", subtypes=("collection", "untitled_collection")),
            FieldSpec("number", "Номер журнала (№)", "12", subtypes=("journal",)),
            FieldSpec("date", "Дата выхода газеты", "25 апреля", subtypes=("newspaper",)),
            FieldSpec("page_range", "Диапазон страниц", "11–16", subtypes=("journal", "collection", "untitled_collection", "collected_works")),
            FieldSpec("doi", "DOI (опц.)", "10.1000/xyz123"),
        ),
    ),
    SourceTypeSpec(
        order=6,
        type_id="patent",
        label="6. Патентный документ",
        group="Нормативные и патентные документы",
        subtypes=tuple(SubtypeSpec(k, v) for k, v in PATENT_SUBTYPES),
        fields=(
            FieldSpec("number", "Номер документа", "2638963", required=True),
            FieldSpec("country", "Страна", "Российская Федерация", required=True, default="Российская Федерация"),
            FieldSpec("classification", "МПК / МКИ", "МПК C08L 95/00, C04B 26/26"),
            FieldSpec("title", "Название изобретения", "Устройство для захвата деталей", required=True),
            FieldSpec("authors", "Авторы / заявители", "Белкин С. Г.\nДьяченко А. У.", widget="multiline"),
            FieldSpec("application_no", "Номер заявки (опц.)", "№ 3360585"),
            FieldSpec("bulletin", "Бюллетень / источник (опц.)", "Открытия. Изобретения"),
            FieldSpec("year", "Год", "2020", required=True),
            FieldSpec("issue_no", "№ бюллетеня (опц.)", "12"),
            FieldSpec("pages", "Страниц (опц.)", "7"),
        ),
    ),
    SourceTypeSpec(
        order=7,
        type_id="gost",
        label="7. ГОСТ / стандарт",
        group="Нормативные и патентные документы",
        fields=(
            FieldSpec("designation", "Обозначение стандарта", "ГОСТ 8.457-2015", required=True),
            FieldSpec("title", "Название", "Государственная система обеспечения единства измерений", required=True),
            FieldSpec("city", "Город", "Москва", default="Москва"),
            FieldSpec("publisher", "Издательство", "Стандартинформ", default="Стандартинформ"),
            FieldSpec("year", "Год", "2019", required=True),
            FieldSpec("pages", "Страниц", "6"),
        ),
    ),
    SourceTypeSpec(
        order=8,
        type_id="autoref",
        label="8. Автореферат диссертации",
        group="Диссертации и НИР",
        fields=(
            FieldSpec("authors", "Автор", "Гусев А. И.", required=True),
            FieldSpec("title", "Название", "Повышение помехоустойчивости системы", required=True),
            FieldSpec("degree", "Учёная степень / отрасль наук", "канд. техн. наук", required=True),
            FieldSpec("specialty_or_date", "Шифр специальности / дата", "19.05.2020"),
            FieldSpec("full_name", "ФИО полностью (после /)", "Гусев Александр Игоревич", required=True),
            FieldSpec("city", "Город", "Санкт-Петербург", required=True),
            FieldSpec("year", "Год", "2020", required=True),
            FieldSpec("pages", "Страниц", "18"),
        ),
    ),
    SourceTypeSpec(
        order=9,
        type_id="dissertation",
        label="9. Диссертация",
        group="Диссертации и НИР",
        fields=(
            FieldSpec("authors", "Автор", "Гусев А. И.", required=True),
            FieldSpec("title", "Название", "Повышение помехоустойчивости системы", required=True),
            FieldSpec("degree", "Учёная степень / отрасль наук", "канд. техн. наук", required=True),
            FieldSpec("defended_date", "Дата защиты", "20.06.2020"),
            FieldSpec("approved_date", "Дата утверждения", "25.11.2020"),
            FieldSpec("full_name", "ФИО полностью (после /)", "Гусев Александр Игоревич", required=True),
            FieldSpec("city", "Город", "Санкт-Петербург", required=True),
            FieldSpec("year", "Год", "2020", required=True),
            FieldSpec("pages", "Страниц", "112"),
        ),
    ),
    SourceTypeSpec(
        order=10,
        type_id="nir_report",
        label="10. Отчёт о НИР",
        group="Диссертации и НИР",
        fields=(
            FieldSpec("title", "Название работы", "Проведение испытания теплотехнических свойств камеры", required=True),
            FieldSpec("report_kind", "Вид отчёта", "промежуточ. / заключит.", default="промежуточ."),
            FieldSpec("organization", "Организация", "ГУАП", required=True),
            FieldSpec("supervisor", "Руководитель (рук.)", "В. М. Шавра"),
            FieldSpec("reg_number", "№ ГР", "80057138"),
            FieldSpec("inv_number", "Инв. №", "Б119699"),
            FieldSpec("city", "Город", "Москва"),
            FieldSpec("year", "Год", "2024", required=True),
            FieldSpec("pages", "Страниц", "90"),
        ),
    ),
    SourceTypeSpec(
        order=11,
        type_id="deposited",
        label="11. Депонированная научная работа",
        group="Диссертации и НИР",
        fields=(
            FieldSpec("authors", "Авторы", "Лабынцев Н. Т.\nШароватова Е. А.", widget="multiline"),
            FieldSpec("title", "Название", "Профессионально-общественная аккредитация", required=True),
            FieldSpec("organization", "Организация", "Ростовский государственный экономический университет (РИНХ)"),
            FieldSpec("city", "Город", "Ростов-на-Дону"),
            FieldSpec("year", "Год", "2017", required=True),
            FieldSpec("pages", "Страниц", "305"),
            FieldSpec("deposited_in", "Место депонирования", "ВИНИТИ РАН", required=True),
            FieldSpec("deposit_date", "Дата депонирования", "10.01.2017"),
            FieldSpec("deposit_no", "Номер депонирования", "1-В2017", required=True),
        ),
    ),
    SourceTypeSpec(
        order=12,
        type_id="conference",
        label="12. Материалы совещаний и конференций",
        group="Статьи и составные части",
        fields=(
            FieldSpec("authors", "Авторы доклада", "Бочаров А. А.", widget="multiline"),
            FieldSpec("title", "Название доклада", "Моделирование искусственных нейронных сетей", required=True),
            FieldSpec("conf_title", "Сборник докладов / конференция", "Сб. докл. Шестой научной сессии ГУАП", required=True),
            FieldSpec("organization", "Организация (опц.)", "ГУАП"),
            FieldSpec("city", "Город", "Санкт-Петербург"),
            FieldSpec("year", "Год", "2024", required=True),
            FieldSpec("page_range", "Диапазон страниц (опц.)", "45–49"),
            FieldSpec("doi", "DOI (опц.)", "10.1000/xyz123"),
        ),
    ),
    SourceTypeSpec(
        order=13,
        type_id="electronic",
        label="13. Электронный ресурс",
        group="Электронные ресурсы и ПО",
        subtypes=tuple(SubtypeSpec(k, v) for k, v in ELECTRONIC_SUBTYPES),
        fields=(
            FieldSpec("authors", "Автор (опц.)", "", widget="multiline", subtypes=("web", "disc")),
            FieldSpec("title", "Название страницы / ресурса", "Документация Python 3", required=True),
            FieldSpec("subtitle", "Подзаголовок / тип ресурса (опц.)", "интерактив. учеб.", subtypes=("web", "disc")),
            FieldSpec("site_name", "Название сайта (опц.)", "docs.python.org", subtypes=("web",)),
            FieldSpec("url", "URL (ссылка)", "https://docs.python.org/3/", required=True, subtypes=("web",)),
            FieldSpec("access_date", "Дата обращения (ДД.ММ.ГГГГ)", "22.12.2026", required=True, widget="date_today", subtypes=("web",)),
            FieldSpec("media_info", "Данные о носителе", "1 электрон. опт. диск", default="1 электрон. опт. диск", subtypes=("disc",)),
            FieldSpec("city", "Город (опц.)", "Москва", subtypes=("disc",)),
            FieldSpec("publisher", "Издатель (опц.)", "МПром", subtypes=("disc",)),
            FieldSpec("year", "Год (опц.)", "2025", subtypes=("disc",)),
        ),
    ),
    SourceTypeSpec(
        order=14,
        type_id="catalog",
        label="14. Промышленный каталог",
        group="Прочие материалы",
        fields=(
            FieldSpec("title", "Название изделия / каталога", "Подъёмник электрический промышленный ПП 122 А", required=True),
            FieldSpec("developer", "Разработчик и изготовитель", "Моск. з-д электрич. изделий", required=True),
            FieldSpec("city", "Город", "Москва"),
            FieldSpec("year", "Год", "2020", required=True),
            FieldSpec("pages", "Страниц", "5"),
        ),
    ),
    SourceTypeSpec(
        order=15,
        type_id="software",
        label="15. Программный продукт",
        group="Электронные ресурсы и ПО",
        fields=(
            FieldSpec("title", "Название программы", "Программа для расчёта параметров Бесселева пучка", required=True),
            FieldSpec("authors", "Авторы", "Казаков В. И.\nСердюк К. В.\nШакин О. В.", required=True, widget="multiline"),
            FieldSpec("reg_number", "№ свидетельства о регистрации ЭВМ", "2025693338", required=True),
            FieldSpec("year", "Год", "2025", required=True),
        ),
    ),
    SourceTypeSpec(
        order=16,
        type_id="law",
        label="16. Законодательные материалы",
        group="Нормативные и патентные документы",
        fields=(
            FieldSpec("country", "Государство / орган", "Российская Федерация", default="Российская Федерация"),
            FieldSpec("title", "Название закона / кодекса", "О воинской обязанности и военной службе", required=True),
            FieldSpec("doc_kind", "Вид документа (опц.)", "федер. закон"),
            FieldSpec("edition", "Издание (опц.)", "4-е изд."),
            FieldSpec("city", "Город", "Москва"),
            FieldSpec("publisher", "Издательство", "Ось-89"),
            FieldSpec("year", "Год", "2024", required=True),
            FieldSpec("pages", "Страниц", "46"),
        ),
    ),
    SourceTypeSpec(
        order=17,
        type_id="rules",
        label="17. Правила / РД",
        group="Нормативные и патентные документы",
        fields=(
            FieldSpec("title", "Название правил", "Правила безопасности при обслуживании гидротехнических сооружений", required=True),
            FieldSpec("designation", "Обозначение (РД)", "РД 153-34.0-03.205", required=True),
            FieldSpec("doc_year", "Год документа (если отдельно)", "2001"),
            FieldSpec("city", "Город", "Москва"),
            FieldSpec("publisher", "Издательство", "ЭНАС"),
            FieldSpec("year", "Год издания", "2001", required=True),
            FieldSpec("pages", "Страниц", "158"),
        ),
    ),
    SourceTypeSpec(
        order=18,
        type_id="foreign",
        label="18. Иностранный источник",
        group="Прочие материалы",
        subtypes=tuple(SubtypeSpec(k, v) for k, v in FOREIGN_SUBTYPES),
        fields=(
            FieldSpec("authors", "Авторы (латиница)", "Flanaut J.\nSubbarac E. C.", widget="multiline"),
            FieldSpec("title", "Title", "Les elements des terres rares", required=True),
            FieldSpec("container_title", "Journal / Book title", "IEEE Transactions", subtypes=("article",)),
            FieldSpec("city", "City (Paris, London, New York...)", "Paris"),
            FieldSpec("publisher", "Publisher", "Masson", subtypes=("book",)),
            FieldSpec("year", "Year", "2005", required=True),
            FieldSpec("volume", "Volume (Vol.)", "12", subtypes=("article",)),
            FieldSpec("number", "Issue (No.)", "4", subtypes=("article",)),
            FieldSpec("pages", "Total pages", "165", subtypes=("book",)),
            FieldSpec("page_range", "Page range", "10–18", subtypes=("article",)),
            FieldSpec("doi", "DOI (опц.)", "10.1000/xyz123"),
        ),
    ),
)

SOURCE_TYPE_MAP: dict[str, SourceTypeSpec] = {spec.type_id: spec for spec in SOURCE_TYPES}


def get_source_type_spec(source_type: str) -> SourceTypeSpec:
    """Получить описание категории источника по ``type_id``."""
    spec = SOURCE_TYPE_MAP.get(source_type)
    if spec is None:
        raise ValueError(f"Неизвестный тип источника: {source_type!r}")
    return spec


# --------------------------------------------------------------------------
# Валидация полей записи
# --------------------------------------------------------------------------


def _is_valid_date_ddmmyyyy(value: str) -> bool:
    m = _DATE_RE.match(value)
    if not m:
        return False
    day, month, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
    return 1 <= month <= 12 and 1 <= day <= 31 and 1900 <= year <= 2100


def validate_source_fields(source_type: str, data: dict[str, Any]) -> list[str]:
    """Проверить поля формы источника и вернуть список понятных предупреждений."""
    spec = SOURCE_TYPE_MAP.get(source_type)
    if spec is None:
        return [f"Неизвестный тип источника: {source_type}"]

    subtype = _clean_text(data.get("subtype"))
    if not subtype and spec.subtypes:
        subtype = spec.subtypes[0].subtype_id

    warnings: list[str] = []
    for fld in spec.fields:
        if fld.subtypes is not None and subtype and subtype not in fld.subtypes:
            continue
        val = _clean_text(data.get(fld.key))
        if fld.required and not val:
            warnings.append(f"Не заполнено обязательное поле «{fld.label}».")

    if source_type == "electronic" and subtype == "web":
        url = _clean_text(data.get("url"))
        if url and not re.match(r"^(?:https?://|www\.)", url, re.IGNORECASE):
            warnings.append("URL должен начинаться с https://, http:// или www.")
        access_date = _clean_text(data.get("access_date"))
        if access_date and not _is_valid_date_ddmmyyyy(access_date):
            warnings.append("Дата обращения должна быть в формате ДД.ММ.ГГГГ (например, 22.12.2026).")

    year = _clean_text(data.get("year"))
    if year and not re.fullmatch(r"\d{4}", year):
        warnings.append("Год рекомендуется указывать четырьмя цифрами (например, 2025).")

    if source_type == "deposited":
        dep_date = _clean_text(data.get("deposit_date"))
        if dep_date and not _is_valid_date_ddmmyyyy(dep_date):
            warnings.append("Дата депонирования должна быть в формате ДД.ММ.ГГГГ.")

    return warnings


# --------------------------------------------------------------------------
# Форматирование записей по всем 18 категориям ГОСТ Р 7.0.100-2018
# --------------------------------------------------------------------------


def format_bibliography_entry(source_type: str, data: dict[str, Any]) -> str:
    """Сформировать каноническую библиографическую запись ГОСТ Р 7.0.100-2018."""
    spec = get_source_type_spec(source_type)
    d = {k: _clean_text(v) if k not in ("authors", "compilers") else v for k, v in data.items()}
    subtype = _clean_text(d.get("subtype"))
    if not subtype and spec.subtypes:
        subtype = spec.subtypes[0].subtype_id

    if source_type == "book_author":
        return _fmt_book_author(d)
    if source_type == "book_no_author":
        return _fmt_book_no_author(d)
    if source_type == "book_translated":
        return _fmt_book_translated(d)
    if source_type == "book_two_cities":
        return _fmt_book_two_cities(d)
    if source_type == "part_document":
        return _fmt_part_document(d, subtype)
    if source_type == "patent":
        return _fmt_patent(d, subtype)
    if source_type == "gost":
        return _fmt_gost(d)
    if source_type == "autoref":
        return _fmt_autoref(d)
    if source_type == "dissertation":
        return _fmt_dissertation(d)
    if source_type == "nir_report":
        return _fmt_nir_report(d)
    if source_type == "deposited":
        return _fmt_deposited(d)
    if source_type == "conference":
        return _fmt_conference(d)
    if source_type == "electronic":
        return _fmt_electronic(d, subtype)
    if source_type == "catalog":
        return _fmt_catalog(d)
    if source_type == "software":
        return _fmt_software(d)
    if source_type == "law":
        return _fmt_law(d)
    if source_type == "rules":
        return _fmt_rules(d)
    if source_type == "foreign":
        return _fmt_foreign(d, subtype)
    raise ValueError(f"Неподдерживаемый тип источника: {source_type!r}")


def _append_doi(entry: str, raw_doi: Any) -> str:
    """Добавить ``DOI: <doi>.`` в конец записи, если поле DOI заполнено."""
    doi = _clean_text(raw_doi)
    if not doi or not entry:
        return entry
    norm = extract_doi(doi) or doi.strip().rstrip(".")
    base = entry.rstrip()
    if f"doi: {norm}".lower() in base.lower():
        return base
    if not base.endswith("."):
        base += "."
    return f"{base} DOI: {norm}."


def _fmt_book_author(d: dict[str, Any]) -> str:
    heading, resp_authors = format_authors(d.get("authors"))
    title_part = _ensure_title_with_subtitle(d.get("title", ""), d.get("subtitle", ""))
    editor_raw = _clean_text(d.get("editor"))
    org = _clean_text(d.get("organization"))

    resp_items: list[str] = []
    if resp_authors:
        resp_items.append(resp_authors)
    if editor_raw:
        resp_items.append(_format_editor(editor_raw, general=True))
    if org:
        resp_items.append(org)

    # Если нет авторов, но есть редактор — описание под заглавием
    head = _with_heading_and_title(heading if resp_authors else "", title_part)
    resp = _join_responsibility(resp_items)
    first_area = f"{head} / {resp}" if (head and resp) else (head or resp)
    pub_area = _build_city_pub_year(d.get("city", ""), d.get("publisher", ""), d.get("year", ""))
    pages_area = _normalize_pages(d.get("pages", ""))
    return _append_doi(_finish_entry([first_area, pub_area, pages_area]), d.get("doi"))


def _fmt_book_no_author(d: dict[str, Any]) -> str:
    title_part = _ensure_title_with_subtitle(d.get("title", ""), d.get("subtitle", ""))
    org = _clean_text(d.get("organization"))
    first_area = f"{title_part} / {org}" if (title_part and org) else (title_part or org)
    pub_area = _build_city_pub_year(d.get("city", ""), d.get("publisher", ""), d.get("year", ""))
    pages_area = _normalize_pages(d.get("pages", ""))
    return _append_doi(_finish_entry([first_area, pub_area, pages_area]), d.get("doi"))


def _fmt_book_translated(d: dict[str, Any]) -> str:
    heading, resp_authors = format_authors(d.get("authors"))
    title_part = _ensure_title_with_subtitle(d.get("title", ""), d.get("subtitle", ""))
    lang = _clean_text(d.get("lang"))
    translator = _clean_text(d.get("translator"))
    compilers_str = _format_compilers(str(d.get("compilers") or ""))
    org = _clean_text(d.get("organization"))

    if lang and not translator and not re.search(r"перевод", title_part, re.IGNORECASE):
        if lang.endswith(("ого", "его")):
            title_part = _ensure_title_with_subtitle(title_part, f"перевод с {lang}")
        else:
            title_part = _ensure_title_with_subtitle(title_part, f"пер. с {lang}")

    resp_items: list[str] = []
    if resp_authors:
        resp_items.append(resp_authors)
    if compilers_str:
        resp_items.append(compilers_str)
    if translator:
        if lang:
            if lang.endswith(("ого", "его")):
                resp_items.append(f"перевод с {lang} {translator}")
            else:
                resp_items.append(f"пер. с {lang} {translator}")
        else:
            resp_items.append(f"пер. {translator}")
    if org:
        resp_items.append(org)

    head = _with_heading_and_title(heading, title_part)
    resp = _join_responsibility(resp_items)
    first_area = f"{head} / {resp}" if (head and resp) else (head or resp)
    pub_area = _build_city_pub_year(d.get("city", ""), d.get("publisher", ""), d.get("year", ""))
    pages_area = _normalize_pages(d.get("pages", ""))
    return _finish_entry([first_area, pub_area, pages_area])


def _fmt_book_two_cities(d: dict[str, Any]) -> str:
    heading, resp_authors = format_authors(d.get("authors"))
    title_part = _ensure_title_with_subtitle(d.get("title", ""), d.get("subtitle", ""))
    head = _with_heading_and_title(heading, title_part)
    first_area = f"{head} / {resp_authors}" if (head and resp_authors) else (head or resp_authors)
    pub_area = _build_city_pub_year(
        d.get("city", ""),
        d.get("publisher", ""),
        d.get("year", ""),
        city2=d.get("city2", ""),
    )
    pages_area = _normalize_pages(d.get("pages", ""))
    return _finish_entry([first_area, pub_area, pages_area])


def _fmt_part_document(d: dict[str, Any], subtype: str) -> str:
    heading, resp_authors = format_authors(d.get("authors"))
    title = _strip_trailing_punct(_clean_text(d.get("title")), ".")
    head = _with_heading_and_title(heading, title)
    left = f"{head} / {resp_authors}" if (head and resp_authors) else (head or resp_authors)

    container = _strip_trailing_punct(_clean_text(d.get("container_title")), ".")
    container_sub = _clean_text(d.get("container_subtitle"))
    org = _clean_text(d.get("organization"))
    editorial = _clean_text(d.get("editorial"))
    series = _clean_text(d.get("series"))
    volumes_total = _clean_text(d.get("volumes_total"))
    city = _clean_text(d.get("city"))
    publisher = _clean_text(d.get("publisher"))
    year = _clean_text(d.get("year"))
    volume = _clean_text(d.get("volume"))
    issue = _clean_text(d.get("issue"))
    number = _clean_text(d.get("number"))
    date = _clean_text(d.get("date"))
    page_range = _normalize_page_range(d.get("page_range", ""))

    if subtype == "collected_works":
        c_head = f"Собр. соч.: в {volumes_total} т." if volumes_total else "Собр. соч."
        pub = _build_city_pub_year(city, publisher, year)
        vol_area = f"Т. {volume}" if volume else ""
        right = _finish_entry([c_head, pub, vol_area, page_range])
    elif subtype == "untitled_collection":
        c_base = container_sub or "Сб. тр."
        if series:
            c_base = f"{c_base} {series}"
        c_head = f"{c_base} / {org}" if org else c_base
        year_issue = year
        if issue and not volume:
            year_issue = f"{year}. Вып. {issue}" if year else f"Вып. {issue}"
        vol_issue_parts: list[str] = []
        if volume:
            vol_issue_parts.append(f"Т. {volume}")
            if issue:
                vol_issue_parts.append(f"Вып. {issue}")
        vol_area = ". ".join(vol_issue_parts)
        right = _finish_entry([c_head, year_issue, vol_area, page_range])
    elif subtype == "collection":
        c_head = _ensure_title_with_subtitle(container, container_sub)
        resp_items = [p for p in (org, f"редколлегия: {editorial}" if editorial else "") if p]
        if resp_items:
            c_head = f"{c_head} / {_join_responsibility(resp_items)}"
        pub = _build_city_pub_year(city, publisher, year)
        if issue:
            pub = f"{pub}. Вып. {issue}" if pub else f"Вып. {issue}"
        right = _finish_entry([c_head, pub, page_range])
    elif subtype == "newspaper":
        right = _finish_entry([container, year, date])
    else:  # journal
        num_parts: list[str] = []
        if volume:
            num_parts.append(f"Т. {volume}")
        if number:
            num_parts.append(f"№ {number}")
        num_area = ". ".join(num_parts)
        right = _finish_entry([container, year, num_area, page_range])

    if left and right:
        return _append_doi(f"{left} // {right}", d.get("doi"))
    return _append_doi(left or right, d.get("doi"))


def _fmt_patent(d: dict[str, Any], subtype: str) -> str:
    number = _clean_text(d.get("number")).lstrip("№").strip()
    country = _clean_text(d.get("country"))
    classification = _clean_text(d.get("classification"))
    title = _strip_trailing_punct(_clean_text(d.get("title")), ".")
    authors_list = parse_authors(d.get("authors"))
    authors_str = ", ".join(a.resp_initials_form for a in authors_list)
    app_no = _clean_text(d.get("application_no"))
    bulletin = _strip_trailing_punct(_clean_text(d.get("bulletin")), ".")
    year = _clean_text(d.get("year"))
    issue_no = _clean_text(d.get("issue_no")).lstrip("№").strip()
    pages_area = _normalize_pages(d.get("pages", ""))

    prefix = "А. с." if subtype == "author_cert" else "Патент №"
    header = f"{prefix} {number}".strip()
    if country:
        header = f"{header} {country}"
    if classification:
        header = f"{header}, {classification}"

    body = title
    if authors_str:
        body = f"{body} / {authors_str}" if body else authors_str
    if app_no:
        app_label = app_no if app_no.startswith("№") else f"№ {app_no}"
        body = f"{body}. {app_label}" if body else app_label

    first_area = _finish_entry([header, body]).rstrip(".") if header and body else (header or body)
    if header and body:
        first_area = f"{header}. {body}"

    if bulletin:
        yr_issue = f"{year}. № {issue_no}" if (year and issue_no) else (year or (f"№ {issue_no}" if issue_no else ""))
        tail = _finish_entry([bulletin, yr_issue, pages_area])
        return f"{first_area} // {tail}" if first_area else tail

    yr_issue = f"{year}. № {issue_no}" if (year and issue_no) else year
    return _finish_entry([first_area, yr_issue, pages_area])


def _fmt_gost(d: dict[str, Any]) -> str:
    desig = _strip_trailing_punct(_clean_text(d.get("designation")), ".")
    title = _strip_trailing_punct(_clean_text(d.get("title")), ".")
    first_area = f"{desig}. {title}" if (desig and title) else (desig or title)
    pub_area = _build_city_pub_year(d.get("city", ""), d.get("publisher", ""), d.get("year", ""))
    pages_area = _normalize_pages(d.get("pages", ""))
    return _finish_entry([first_area, pub_area, pages_area])


def _fmt_autoref(d: dict[str, Any]) -> str:
    heading, _ = format_authors(d.get("authors"))
    title = _strip_trailing_punct(_clean_text(d.get("title")), ".")
    degree = _clean_text(d.get("degree"))
    spec_date = _clean_text(d.get("specialty_or_date"))
    full_name = _clean_text(d.get("full_name"))
    if not full_name:
        parsed = parse_authors(d.get("authors"))
        if parsed:
            full_name = parsed[0].resp_form

    sub = f"автореф. дис. … {degree}" if degree else "автореф. дис."
    if spec_date:
        sub = f"{sub}: {spec_date}"
    head = _with_heading_and_title(heading, _ensure_title_with_subtitle(title, sub))
    first_area = f"{head} / {full_name}" if (head and full_name) else (head or full_name)
    pub_area = _build_city_pub_year(d.get("city", ""), "", d.get("year", ""))
    pages_area = _normalize_pages(d.get("pages", ""))
    return _finish_entry([first_area, pub_area, pages_area])


def _fmt_dissertation(d: dict[str, Any]) -> str:
    heading, _ = format_authors(d.get("authors"))
    title = _strip_trailing_punct(_clean_text(d.get("title")), ".")
    degree = _clean_text(d.get("degree"))
    defended = _clean_text(d.get("defended_date"))
    approved = _clean_text(d.get("approved_date"))
    full_name = _clean_text(d.get("full_name"))
    if not full_name:
        parsed = parse_authors(d.get("authors"))
        if parsed:
            full_name = parsed[0].resp_form

    sub = f"дис. … {degree}" if degree else "дис."
    if defended:
        sub = f"{sub}: защищена {defended}"
    if approved:
        sub = f"{sub}: утв. {approved}"
    head = _with_heading_and_title(heading, _ensure_title_with_subtitle(title, sub))
    first_area = f"{head} / {full_name}" if (head and full_name) else (head or full_name)
    pub_area = _build_city_pub_year(d.get("city", ""), "", d.get("year", ""))
    pages_area = _normalize_pages(d.get("pages", ""))
    return _finish_entry([first_area, pub_area, pages_area])


def _fmt_nir_report(d: dict[str, Any]) -> str:
    title = _strip_trailing_punct(_clean_text(d.get("title")), ".")
    kind = _clean_text(d.get("report_kind"))
    nir_sub = f"отчёт о НИР ({kind})" if kind else "отчёт о НИР"
    head = _ensure_title_with_subtitle(title, nir_sub)

    resp_items: list[str] = []
    if d.get("organization"):
        resp_items.append(d["organization"])
    if d.get("supervisor"):
        sup = d["supervisor"]
        resp_items.append(sup if sup.lower().startswith("рук.") else f"рук. {sup}")
    if d.get("reg_number"):
        reg = d["reg_number"]
        resp_items.append(reg if "гр" in reg.lower() else f"№ ГР {reg}")

    resp = _join_responsibility(resp_items)
    first_area = f"{head} / {resp}" if (head and resp) else (head or resp)
    inv_area = ""
    if d.get("inv_number"):
        inv = d["inv_number"]
        inv_area = inv if inv.lower().startswith("инв.") else f"Инв. № {inv}"
    pub_area = _build_city_pub_year(d.get("city", ""), "", d.get("year", ""))
    pages_area = _normalize_pages(d.get("pages", ""))
    return _finish_entry([first_area, inv_area, pub_area, pages_area])


def _fmt_deposited(d: dict[str, Any]) -> str:
    heading, resp_authors = format_authors(d.get("authors"))
    title = _strip_trailing_punct(_clean_text(d.get("title")), ".")
    org = _clean_text(d.get("organization"))
    resp = _join_responsibility([resp_authors, org])
    head = _with_heading_and_title(heading, title)
    first_area = f"{head} / {resp}" if (head and resp) else (head or resp)
    pub_area = _build_city_pub_year(d.get("city", ""), "", d.get("year", ""))
    pages_area = _normalize_pages(d.get("pages", ""))

    dep_parts: list[str] = []
    if d.get("deposited_in"):
        dep_parts.append(f"Деп. в {d['deposited_in']}")
    if d.get("deposit_date"):
        dep_parts.append(d["deposit_date"])
    if d.get("deposit_no"):
        no = d["deposit_no"]
        dep_parts.append(no if no.startswith("№") else f"№ {no}")
    dep_area = " ".join(dep_parts)
    return _finish_entry([first_area, pub_area, pages_area, dep_area])


def _fmt_conference(d: dict[str, Any]) -> str:
    heading, resp_authors = format_authors(d.get("authors"))
    title = _strip_trailing_punct(_clean_text(d.get("title")), ".")
    head = _with_heading_and_title(heading, title)
    left = f"{head} / {resp_authors}" if (head and resp_authors) else (head or resp_authors)

    conf_title = _strip_trailing_punct(_clean_text(d.get("conf_title")), ".")
    org = _clean_text(d.get("organization"))
    c_head = f"{conf_title} / {org}" if (conf_title and org) else (conf_title or org)
    pub_area = _build_city_pub_year(d.get("city", ""), "", d.get("year", ""))
    page_range = _normalize_page_range(d.get("page_range", ""))
    right = _finish_entry([c_head, pub_area, page_range])
    if left and right:
        return _append_doi(f"{left} // {right}", d.get("doi"))
    return _append_doi(left or right, d.get("doi"))


def _fmt_electronic(d: dict[str, Any], subtype: str) -> str:
    heading, resp_authors = format_authors(d.get("authors"))
    title_part = _ensure_title_with_subtitle(d.get("title", ""), d.get("subtitle", ""))
    site_name = _clean_text(d.get("site_name"))
    head = _with_heading_and_title(heading, title_part)

    if subtype == "disc":
        first_area = f"{head} / {resp_authors}" if (head and resp_authors) else (head or resp_authors)
        pub_area = _build_city_pub_year(d.get("city", ""), d.get("publisher", ""), d.get("year", ""))
        media = _clean_text(d.get("media_info")) or "1 электрон. опт. диск"
        return _finish_entry([first_area, "Электрон. дан. и прогр.", pub_area, media, "Загл. с экрана"])

    # Веб-ресурс
    if resp_authors:
        head = f"{head} / {resp_authors}"
    if site_name and site_name.lower() not in head.lower():
        head = f"{head} // {site_name}" if head else site_name

    url = _clean_text(d.get("url"))
    access_date = _clean_text(d.get("access_date"))
    url_area = ""
    if url:
        url_area = f"URL: {url}"
        if access_date:
            url_area = f"{url_area} (дата обращения: {access_date})"
    elif access_date:
        url_area = f"(дата обращения: {access_date})"

    return _finish_entry([head, url_area, "Текст: электронный"])


def _fmt_catalog(d: dict[str, Any]) -> str:
    title = _strip_trailing_punct(_clean_text(d.get("title")), ".")
    developer = _clean_text(d.get("developer"))
    sub = "листок-каталог"
    if developer:
        sub = f"{sub}: разработчик и изготовитель {developer}"
    first_area = _ensure_title_with_subtitle(title, sub)
    pub_area = _build_city_pub_year(d.get("city", ""), "", d.get("year", ""))
    pages_area = _normalize_pages(d.get("pages", ""))
    return _finish_entry([first_area, pub_area, pages_area])


def _fmt_software(d: dict[str, Any]) -> str:
    title = _strip_trailing_punct(_clean_text(d.get("title")), ".")
    authors = parse_authors(d.get("authors"))
    if len(authors) > 4:
        authors_str = ", ".join(a.resp_initials_form for a in authors[:3]) + " [и др.]"
    else:
        authors_str = ", ".join(a.resp_initials_form for a in authors)
    left = f"{title} / {authors_str}" if (title and authors_str) else (title or authors_str)

    reg_no = _clean_text(d.get("reg_number")).lstrip("№").strip()
    year = _clean_text(d.get("year"))
    cert_parts: list[str] = []
    if reg_no:
        cert_parts.append(f"Свидетельство о регистрации программы для ЭВМ № {reg_no}")
    else:
        cert_parts.append("Свидетельство о регистрации программы для ЭВМ")
    if year:
        cert_parts.append(f"{year} г.")
    right = ", ".join(cert_parts)
    if left and right:
        return _finish_entry([f"{left} // {right}"])
    return _finish_entry([left or right])


def _fmt_law(d: dict[str, Any]) -> str:
    country = _strip_trailing_punct(_clean_text(d.get("country")) or "Российская Федерация", ".")
    title = _strip_trailing_punct(_clean_text(d.get("title")), ".")
    doc_kind = _strip_trailing_punct(_clean_text(d.get("doc_kind")), ".")
    edition = _strip_trailing_punct(_clean_text(d.get("edition")), ".")

    title_full = _ensure_title_with_subtitle(title, doc_kind)
    first_area = f"{country}. Законы. {title_full}" if title_full else f"{country}. Законы"
    pub_area = _build_city_pub_year(d.get("city", ""), d.get("publisher", ""), d.get("year", ""))
    pages_area = _normalize_pages(d.get("pages", ""))
    return _finish_entry([first_area, edition, pub_area, pages_area])


def _fmt_rules(d: dict[str, Any]) -> str:
    title = _strip_trailing_punct(_clean_text(d.get("title")), ".")
    desig = _strip_trailing_punct(_clean_text(d.get("designation")), ".")
    doc_year = _clean_text(d.get("doc_year"))
    first_area = _ensure_title_with_subtitle(title, desig)
    pub_area = _build_city_pub_year(d.get("city", ""), d.get("publisher", ""), d.get("year", ""))
    pages_area = _normalize_pages(d.get("pages", ""))
    return _finish_entry([first_area, doc_year, pub_area, pages_area])


def _fmt_foreign(d: dict[str, Any], subtype: str) -> str:
    heading, resp_authors = format_authors(d.get("authors"), foreign=True)
    title = _strip_trailing_punct(_clean_text(d.get("title")), ".")
    head = _with_heading_and_title(heading, title)
    left = f"{head} / {resp_authors}" if (head and resp_authors) else (head or resp_authors)

    if subtype == "article":
        container = _strip_trailing_punct(_clean_text(d.get("container_title")), ".")
        vol = _clean_text(d.get("volume"))
        num = _clean_text(d.get("number"))
        yr = _clean_text(d.get("year"))
        pr = _normalize_page_range(d.get("page_range", ""), foreign=True)
        num_parts = []
        if vol:
            num_parts.append(f"Vol. {vol}")
        if num:
            num_parts.append(f"No. {num}")
        right = _finish_entry([container, yr, ". ".join(num_parts), pr])
        return _append_doi(f"{left} // {right}" if (left and right) else (left or right), d.get("doi"))

    pub_area = _build_city_pub_year(
        d.get("city", ""),
        d.get("publisher", ""),
        d.get("year", ""),
        foreign=True,
    )
    pages_area = _normalize_pages(d.get("pages", ""), foreign=True)
    return _append_doi(_finish_entry([left, pub_area, pages_area]), d.get("doi"))


# --------------------------------------------------------------------------
# Защищённые зоны Markdown (чтобы не ломать код, LaTeX и ссылки)
# --------------------------------------------------------------------------


def _find_protected_spans(text: str) -> list[tuple[int, int]]:
    """Найти диапазоны ``[start, end)`` в Markdown, где запрещён поиск ``[N]``."""
    spans: list[tuple[int, int]] = []
    n = len(text)
    pos = 0
    in_fence = False
    fence_char = ""
    fence_len = 0
    fence_start = 0

    # 1. Fenced code blocks + reference link definitions `[id]: url`
    for line in text.splitlines(keepends=True):
        line_start = pos
        line_end = pos + len(line)
        stripped = line.rstrip("\r\n")
        if in_fence:
            close_m = re.match(rf"^ {{0,3}}{re.escape(fence_char)}{{{fence_len},}}\s*$", stripped)
            if close_m:
                spans.append((fence_start, line_end))
                in_fence = False
        else:
            fm = _FENCE_RE.match(stripped)
            if fm:
                in_fence = True
                fence_char = fm.group(1)[0]
                fence_len = len(fm.group(1))
                fence_start = line_start
            elif re.match(r"^ {0,3}\[[^\]]+\]:\s+\S+", stripped):
                spans.append((line_start, line_end))
        pos = line_end

    if in_fence:
        spans.append((fence_start, n))

    # Helper to test if offset is already inside a fenced span
    fenced_spans = list(spans)

    def _in_fenced(idx: int) -> bool:
        for s, e in fenced_spans:
            if s <= idx < e:
                return True
        return False

    # 2. Inline code `...` (outside fenced blocks)
    i = 0
    while i < n:
        if _in_fenced(i):
            i += 1
            continue
        if text[i] == "`":
            j = i
            while j < n and text[j] == "`":
                j += 1
            tick_len = j - i
            close = text.find("`" * tick_len, j)
            if close != -1 and not _in_fenced(close):
                spans.append((i, close + tick_len))
                i = close + tick_len
                continue
            i = j
            continue
        i += 1

    # 3. Display math $$...$$ and inline math $...$
    for m in re.finditer(r"\$\$[\s\S]*?\$\$", text):
        if not _in_fenced(m.start()):
            spans.append((m.start(), m.end()))
    for m in re.finditer(r"(?<!\$)\$(?!\$)(?!\s)[^$\n]+?(?<!\s)\$(?!\$)", text):
        if not _in_fenced(m.start()):
            spans.append((m.start(), m.end()))

    # 4. Placeholder markers [ВСТАВИТЬ ...]
    for m in re.finditer(r"\[ВСТАВИТЬ[^\]]*\]", text, re.IGNORECASE):
        spans.append((m.start(), m.end()))

    # 5. Markdown inline links [text](url) and reference links [text][id]
    for m in re.finditer(r"!?\[[^\]]*\]\([^)\n]*\)", text):
        spans.append((m.start(), m.end()))
    for m in re.finditer(r"\[[^\]]*\]\[[^\]]*\]", text):
        spans.append((m.start(), m.end()))

    # Объединить перекрывающиеся диапазоны
    if not spans:
        return []
    spans.sort()
    merged: list[tuple[int, int]] = [spans[0]]
    for s, e in spans[1:]:
        ls, le = merged[-1]
        if s <= le:
            merged[-1] = (ls, max(le, e))
        else:
            merged.append((s, e))
    return merged


def _is_offset_protected(pos: int, end: int, spans: list[tuple[int, int]]) -> bool:
    for s, e in spans:
        if s <= pos < e or s < end <= e or (pos <= s and e <= end):
            return True
        if s > end:
            break
    return False


# --------------------------------------------------------------------------
# Разбор раздела источников в Markdown
# --------------------------------------------------------------------------


def parse_bibliography_section(markdown_text: str) -> BibliographySection:
    """Найти и разобрать раздел списка использованных источников в Markdown."""
    if not markdown_text:
        return BibliographySection()

    lines = markdown_text.splitlines()
    in_fence = False
    fence_char = ""
    fence_len = 0

    heading_idx: int | None = None
    heading_level = 0
    heading_text = ""

    for idx, line in enumerate(lines):
        fm = _FENCE_RE.match(line)
        if in_fence:
            if fm and fm.group(1)[0] == fence_char and len(fm.group(1)) >= fence_len and not fm.group(2).strip():
                in_fence = False
            continue
        if fm:
            in_fence = True
            fence_char = fm.group(1)[0]
            fence_len = len(fm.group(1))
            continue

        hm = _HEADING_RE.match(line)
        if hm:
            lvl = len(hm.group(1))
            title = hm.group(2).strip().rstrip(".")
            if heading_idx is None:
                if title.lower() in _REFERENCES_TITLES:
                    heading_idx = idx
                    heading_level = lvl
                    heading_text = line.rstrip()
            else:
                if lvl <= heading_level:
                    end_idx = idx - 1
                    break
    else:
        end_idx = len(lines) - 1 if heading_idx is not None else -1

    if heading_idx is None:
        return BibliographySection()

    entries: list[BibliographyEntry] = []
    for idx in range(heading_idx + 1, end_idx + 1):
        raw_line = lines[idx]
        if not raw_line.strip():
            continue
        em = _LIST_ENTRY_RE.match(raw_line)
        if em:
            entries.append(
                BibliographyEntry(
                    number=int(em.group(1)),
                    text=em.group(2).strip(),
                    source_line=idx + 1,
                )
            )
        elif entries:
            # Многострочное продолжение предыдущей записи
            prev = entries[-1]
            entries[-1] = BibliographyEntry(
                number=prev.number,
                text=f"{prev.text} {raw_line.strip()}",
                source_line=prev.source_line,
            )

    return BibliographySection(
        heading_line=heading_idx + 1,
        heading_text=heading_text,
        start_line=heading_idx + 1,
        end_line=end_idx + 1,
        entries=entries,
    )


# --------------------------------------------------------------------------
# Извлечение ссылок [N] из основного текста
# --------------------------------------------------------------------------

_CITATION_INNER_RE = re.compile(
    r"^\s*"
    r"(?P<nums>\d+(?:\s*(?:[-–—]\s*\d+|,\s*\d+))*)"
    r"(?P<suffix>\s*,\s*(?:с|c|стр|pp?|т|вып|разд|гл)\.?\s*[\d\s\-–—,]+)?\s*$",
    re.IGNORECASE,
)
_BRACKET_RE = re.compile(r"\[([^\]\n]+)\]")


def _parse_number_sequence(nums_str: str) -> tuple[list[int], str]:
    """Разобрать ``1, 3–5`` → ``([1, 3, 4, 5], '–')``."""
    nums: list[int] = []
    dash_used = "\u2013"
    for part in nums_str.split(","):
        p = part.strip()
        if not p:
            continue
        rm = re.fullmatch(r"(\d+)\s*([-–—])\s*(\d+)", p)
        if rm:
            a, dash_used, b = int(rm.group(1)), rm.group(2), int(rm.group(3))
            if a <= b and b - a <= 200:
                nums.extend(range(a, b + 1))
            else:
                nums.extend([a, b])
        elif p.isdigit():
            nums.append(int(p))
    return nums, dash_used


def extract_text_citations(markdown_text: str) -> list[CitationOccurrence]:
    """Извлечь все библиографические ссылки ``[N]`` из текста ДО раздела источников."""
    if not markdown_text:
        return []

    section = parse_bibliography_section(markdown_text)
    if section.exists and section.start_line is not None:
        lines = markdown_text.splitlines(keepends=True)
        cutoff = sum(len(line) for line in lines[: section.start_line - 1])
        body_text = markdown_text[:cutoff]
    else:
        body_text = markdown_text

    protected = _find_protected_spans(body_text)
    occurrences: list[CitationOccurrence] = []

    for m in _BRACKET_RE.finditer(body_text):
        start, end = m.start(), m.end()
        if _is_offset_protected(start, end, protected):
            continue
        # Не принимать markdown-изображения/ссылки вида `[1](...)` или `[1][...]`
        if end < len(body_text) and body_text[end] in ("(", "["):
            continue
        if start > 0 and body_text[start - 1] == "]":
            continue
        inner = m.group(1)
        cm = _CITATION_INNER_RE.match(inner)
        if not cm:
            continue
        nums, dash_char = _parse_number_sequence(cm.group("nums"))
        if not nums or any(v <= 0 for v in nums):
            continue
        suffix = cm.group("suffix") or ""
        source_line = body_text.count("\n", 0, start) + 1
        occurrences.append(
            CitationOccurrence(
                numbers=nums,
                raw=m.group(0),
                source_line=source_line,
                start_offset=start,
                end_offset=end,
                suffix=suffix,
                dash_char=dash_char,
            )
        )
    return occurrences


# --------------------------------------------------------------------------
# Проверка согласованности и автоперенумерация (п. 8.1 правил ГУАП)
# --------------------------------------------------------------------------


def check_bibliography_consistency(markdown_text: str) -> list[BibIssue]:
    """Проверить согласованность ссылок ``[N]`` в тексте и списка источников."""
    section = parse_bibliography_section(markdown_text)
    citations = extract_text_citations(markdown_text)

    if not section.exists and not citations:
        return []

    issues: list[BibIssue] = []

    # 1. Нумерация записей в списке (дубликаты и пропуски)
    seen_entry_nums: set[int] = set()
    entry_map: dict[int, BibliographyEntry] = {}
    prev_num = 0
    for entry in section.entries:
        if entry.number in seen_entry_nums:
            issues.append(
                BibIssue(
                    kind="list_numbering",
                    severity="warning",
                    message=f"Дублируется номер источника № {entry.number} в списке литературы.",
                    source_line=entry.source_line,
                    number=entry.number,
                )
            )
        else:
            seen_entry_nums.add(entry.number)
            entry_map[entry.number] = entry
        if entry.number != prev_num + 1 and entry.number not in (prev_num,):
            issues.append(
                BibIssue(
                    kind="list_numbering",
                    severity="warning",
                    message=f"Нарушена нумерация списка источников: после № {prev_num} идёт № {entry.number}.",
                    source_line=entry.source_line,
                    number=entry.number,
                )
            )
        prev_num = entry.number

    # 2. Висячие ссылки [N], которых нет в списке
    cited_order: list[int] = []
    first_seen_line: dict[int, int] = {}
    for occ in citations:
        for num in occ.numbers:
            if num not in first_seen_line:
                first_seen_line[num] = occ.source_line
                cited_order.append(num)
            if num not in entry_map:
                issues.append(
                    BibIssue(
                        kind="dangling_citation",
                        severity="warning",
                        message=f"Ссылка [{num}] в тексте не найдена в списке использованных источников.",
                        source_line=occ.source_line,
                        number=num,
                    )
                )

    # 3. Неиспользованные источники из списка
    cited_set = set(cited_order)
    for entry in section.entries:
        if entry.number not in cited_set:
            issues.append(
                BibIssue(
                    kind="unused_source",
                    severity="info",
                    message=f"Источник № {entry.number} есть в списке, но ни разу не упомянут в тексте.",
                    source_line=entry.source_line,
                    number=entry.number,
                )
            )

    # 4. Порядок первого упоминания (п. 8.1 правил ГУАП)
    valid_cited_order = [n for n in cited_order if n in entry_map]
    max_so_far = 0
    for n in valid_cited_order:
        if n < max_so_far:
            issues.append(
                BibIssue(
                    kind="citation_order",
                    severity="info",
                    message=(
                        f"Нарушен порядок упоминания источников (п. 8.1): ссылка [{n}] "
                        f"впервые встречается после [{max_so_far}]. Используйте «Упорядочить по ссылкам»."
                    ),
                    source_line=first_seen_line.get(n),
                    number=n,
                )
            )
            break
        max_so_far = n

    return issues


def _format_citation_numbers(numbers: list[int], dash_char: str = "\u2013") -> str:
    """Свернуть отсортированные номера ``[1, 2, 3, 5]`` → ``1–3, 5``."""
    if not numbers:
        return ""
    unique_sorted = sorted(set(numbers))
    groups: list[str] = []
    start = prev = unique_sorted[0]
    for n in unique_sorted[1:]:
        if n == prev + 1:
            prev = n
        else:
            groups.append(_fmt_num_run(start, prev, dash_char))
            start = prev = n
    groups.append(_fmt_num_run(start, prev, dash_char))
    return ", ".join(groups)


def _fmt_num_run(start: int, end: int, dash_char: str) -> str:
    if start == end:
        return str(start)
    if end == start + 1:
        return f"{start}, {end}"
    return f"{start}{dash_char}{end}"


def reorder_bibliography_by_citations(markdown_text: str) -> tuple[str, dict[str, Any]]:
    """Перенумеровать список источников и ссылки ``[N]`` по порядку первого упоминания.

    Неиспользованные источники переносятся в конец с сохранением их относительного порядка.
    """
    section = parse_bibliography_section(markdown_text)
    if not section.exists or not section.entries:
        return markdown_text, {
            "reordered": False,
            "mapping": {},
            "updated_citations": 0,
            "unused_count": 0,
        }

    citations = extract_text_citations(markdown_text)
    entry_by_num: dict[int, BibliographyEntry] = {}
    for entry in section.entries:
        if entry.number not in entry_by_num:
            entry_by_num[entry.number] = entry

    # Определяем новый порядок: сначала упомянутые по первому появлению, потом неиспользованные
    new_order_old_nums: list[int] = []
    seen: set[int] = set()
    for occ in citations:
        for num in occ.numbers:
            if num in entry_by_num and num not in seen:
                seen.add(num)
                new_order_old_nums.append(num)

    unused_old_nums = [entry.number for entry in section.entries if entry.number not in seen]
    # Убираем возможные дубликаты в unused, сохраняя порядок
    unused_unique: list[int] = []
    for n in unused_old_nums:
        if n not in seen:
            seen.add(n)
            unused_unique.append(n)

    full_order = new_order_old_nums + unused_unique
    mapping: dict[int, int] = {old_num: idx for idx, old_num in enumerate(full_order, start=1)}

    # Переписываем ссылки в основном тексте (с конца к началу, чтобы не сбивать смещения)
    updated_citations = 0
    new_text = markdown_text
    for occ in sorted(citations, key=lambda o: o.start_offset, reverse=True):
        mapped_nums = [mapping.get(n, n) for n in occ.numbers]
        formatted_nums = _format_citation_numbers(mapped_nums, dash_char=occ.dash_char)
        replacement = f"[{formatted_nums}{occ.suffix}]"
        if replacement != occ.raw:
            new_text = new_text[: occ.start_offset] + replacement + new_text[occ.end_offset :]
            updated_citations += 1

    # Пересобираем раздел источников
    new_entries = [entry_by_num[old_num].text for old_num in full_order]
    final_text = upsert_bibliography_section(new_text, new_entries)
    reordered = final_text != markdown_text or any(k != v for k, v in mapping.items())

    return final_text, {
        "reordered": reordered,
        "mapping": mapping,
        "updated_citations": updated_citations,
        "unused_count": len(unused_unique),
    }


def upsert_bibliography_section(markdown_text: str, entries: Sequence[str]) -> str:
    """Обновить существующий раздел источников или добавить его в конец документа."""
    cleaned_entries = [e.strip() for e in entries if e and e.strip()]
    section = parse_bibliography_section(markdown_text)

    numbered_lines = [f"{idx}. {text}" for idx, text in enumerate(cleaned_entries, start=1)]

    if section.exists and section.start_line is not None and section.end_line is not None:
        lines = markdown_text.splitlines()
        heading = section.heading_text or REFERENCES_HEADING_DEFAULT
        before = lines[: section.start_line - 1]
        after = lines[section.end_line :]

        if not cleaned_entries:
            # Если записей не осталось — аккуратно удаляем сам раздел
            result_lines = before + after
        else:
            block_lines = [heading, *numbered_lines]
            if after and after[0].strip():
                block_lines.append("")
            result_lines = before + block_lines + after
        result = "\n".join(result_lines)
        if markdown_text.endswith("\n") and not result.endswith("\n"):
            result += "\n"
        return result

    if not cleaned_entries:
        return markdown_text

    base = markdown_text.rstrip()
    block = "\n".join([REFERENCES_HEADING_DEFAULT, *numbered_lines])
    if not base:
        return block + "\n"
    return f"{base}\n\n{block}\n"


# --------------------------------------------------------------------------
# Автозаполнение метаданных по DOI (Crossref) и URL (HTML meta) — строго по клику
# --------------------------------------------------------------------------

DEFAULT_FETCH_TIMEOUT_S = 12.0
DEFAULT_FETCH_MAX_BYTES = 2 * 1024 * 1024  # 2 МБ

_DOI_RE = re.compile(r"\b(10\.\d{4,9}/[^\s\"'<>\]}]+)", re.IGNORECASE)
_CYRILLIC_CHECK_RE = re.compile(r"[А-ЯЁа-яё]")
_YEAR_4D_RE = re.compile(r"\b(19\d{2}|20\d{2})\b")
_CHARSET_HEADER_RE = re.compile(r"charset\s*=\s*['\"]?([A-Za-z0-9_\-]+)", re.IGNORECASE)
_CHARSET_META_RE = re.compile(
    rb"<meta[^>]+charset\s*=\s*['\"]?([A-Za-z0-9_\-]+)",
    re.IGNORECASE,
)


class BibliographyFetchError(Exception):
    """Ошибка загрузки или разбора библиографических метаданных по URL / DOI."""


@dataclass
class FetchedSourceMetadata:
    """Нормализованные метаданные источника для подстановки в форму конструктора."""

    source_type: str
    subtype: str = ""
    fields: dict[str, str] = field(default_factory=dict)
    resolved_from: str = ""  # "crossref" | "url" | "url->crossref"
    doi: str = ""
    url: str = ""


def extract_doi(raw: str) -> str:
    """Извлечь чистый DOI из строки ``10.xxxx/...``, ``doi:...`` или ``https://doi.org/...``."""
    text = (raw or "").strip()
    if not text:
        return ""
    text = re.sub(r"^(?:doi\s*:\s*)", "", text, flags=re.IGNORECASE).strip()
    if re.match(r"^https?://(?:dx\.)?doi\.org/", text, re.IGNORECASE):
        text = urllib.parse.unquote(re.sub(r"^https?://(?:dx\.)?doi\.org/", "", text, flags=re.IGNORECASE))
    m = _DOI_RE.search(text)
    if not m:
        return ""
    doi = m.group(1).rstrip(".,;:)]}>")
    return doi


def _has_cyrillic(*parts: str) -> bool:
    return any(_CYRILLIC_CHECK_RE.search(p or "") for p in parts)


def _format_crossref_authors(raw_authors: Any, *, foreign: bool) -> str:
    if not isinstance(raw_authors, list):
        return ""
    out: list[str] = []
    for item in raw_authors:
        if not isinstance(item, dict):
            continue
        family = str(item.get("family") or "").strip()
        given = str(item.get("given") or "").strip()
        if not family and not given:
            name = str(item.get("name") or "").strip()
            if name:
                out.append(name)
            continue
        if given:
            parts = [p for p in re.split(r"[\s.]+", given) if p]
            initials = " ".join(f"{p[0].upper()}." for p in parts if p)
            out.append(f"{family} {initials}".strip())
        else:
            out.append(family)
    return "\n".join(out)


def _extract_crossref_year(msg: dict[str, Any]) -> str:
    for key in ("published-print", "published-online", "issued", "created"):
        block = msg.get(key)
        if not isinstance(block, dict):
            continue
        date_parts = block.get("date-parts")
        if isinstance(date_parts, list) and date_parts and isinstance(date_parts[0], list) and date_parts[0]:
            yr = str(date_parts[0][0]).strip()
            if re.fullmatch(r"\d{4}", yr):
                return yr
    return ""


def parse_crossref_message(
    msg: dict[str, Any],
    *,
    doi_fallback: str = "",
) -> FetchedSourceMetadata:
    """Преобразовать ``message`` из Crossref REST API в категорию ГОСТ Р 7.0.100-2018."""
    if not isinstance(msg, dict):
        raise BibliographyFetchError("Некорректный формат ответа Crossref API.")

    titles = msg.get("title") or []
    title = html.unescape(str(titles[0]).strip()) if isinstance(titles, list) and titles else ""
    if not title:
        raise BibliographyFetchError("В ответе Crossref отсутствует название публикации.")

    containers = msg.get("container-title") or []
    container = html.unescape(str(containers[0]).strip()) if isinstance(containers, list) and containers else ""

    raw_authors = msg.get("author") or []
    authors_preview = " ".join(
        f"{a.get('family', '')} {a.get('given', '')}"
        for a in raw_authors
        if isinstance(a, dict)
    )
    is_ru = _has_cyrillic(title, container, authors_preview)
    authors_str = _format_crossref_authors(raw_authors, foreign=not is_ru)

    doi = extract_doi(str(msg.get("DOI") or doi_fallback or "")) or (doi_fallback or "").strip()
    year = _extract_crossref_year(msg)
    volume = str(msg.get("volume") or "").strip()
    issue = str(msg.get("issue") or "").strip()
    page_raw = str(msg.get("page") or "").strip()
    page_range = re.sub(r"\s*-\s*", "–", page_raw) if page_raw else ""
    publisher = html.unescape(str(msg.get("publisher") or "").strip())
    location = html.unescape(str(msg.get("publisher-location") or "").strip())
    city = location.split(",", 1)[0].strip() if location else ""
    cr_type = str(msg.get("type") or "").strip().lower()

    fields: dict[str, str] = {}
    if authors_str:
        fields["authors"] = authors_str
    fields["title"] = title
    if year:
        fields["year"] = year
    if doi:
        fields["doi"] = doi

    if is_ru:
        if cr_type == "proceedings-article":
            source_type = "conference"
            subtype = ""
            if container:
                fields["conf_title"] = container
            if city:
                fields["city"] = city
            if page_range:
                fields["page_range"] = page_range
        elif cr_type == "book-chapter":
            source_type = "part_document"
            subtype = "collection"
            if container:
                fields["container_title"] = container
            if city:
                fields["city"] = city
            if publisher:
                fields["publisher"] = publisher
            if issue:
                fields["issue"] = issue
            if page_range:
                fields["page_range"] = page_range
        elif cr_type in ("book", "monograph", "edited-book", "reference-book"):
            source_type = "book_author" if authors_str else "book_no_author"
            subtype = ""
            if city:
                fields["city"] = city
            if publisher:
                fields["publisher"] = publisher
            if page_raw.isdigit():
                fields["pages"] = page_raw
        else:
            source_type = "part_document"
            subtype = "journal"
            if container:
                fields["container_title"] = container
            if volume:
                fields["volume"] = volume
            if issue:
                fields["number"] = issue
            if page_range:
                fields["page_range"] = page_range
    else:
        source_type = "foreign"
        if cr_type in ("book", "monograph", "edited-book", "reference-book"):
            subtype = "book"
            if city:
                fields["city"] = city
            if publisher:
                fields["publisher"] = publisher
            if page_raw.isdigit():
                fields["pages"] = page_raw
        else:
            subtype = "article"
            if container:
                fields["container_title"] = container
            if volume:
                fields["volume"] = volume
            if issue:
                fields["number"] = issue
            if page_range:
                fields["page_range"] = page_range

    return FetchedSourceMetadata(
        source_type=source_type,
        subtype=subtype,
        fields=fields,
        resolved_from="crossref",
        doi=doi,
    )


class _MetaHTMLParser(HTMLParser):
    """Лёгкий stdlib-парсер ``<title>`` и ``<meta>`` тегов HTML-страницы."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self._in_title = False
        self.title_parts: list[str] = []
        self.meta: dict[str, list[str]] = {}

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        tag_l = tag.lower()
        if tag_l == "title":
            self._in_title = True
            return
        if tag_l != "meta":
            return
        attr_map = {(k or "").lower(): (v or "").strip() for k, v in attrs}
        content = attr_map.get("content", "")
        if not content:
            return
        key = (attr_map.get("property") or attr_map.get("name") or "").strip().lower()
        if key:
            self.meta.setdefault(key, []).append(content)

    def handle_endtag(self, tag: str) -> None:
        if tag.lower() == "title":
            self._in_title = False

    def handle_data(self, data: str) -> None:
        if self._in_title and data:
            self.title_parts.append(data)


def _decode_html_bytes(raw: bytes, content_type: str = "") -> str:
    """Корректно декодировать HTML-байты (UTF-8 / Windows-1251 / KOI8-R)."""
    candidates: list[str] = []
    m_hdr = _CHARSET_HEADER_RE.search(content_type or "")
    if m_hdr:
        candidates.append(m_hdr.group(1))
    m_meta = _CHARSET_META_RE.search(raw[:4096])
    if m_meta:
        try:
            candidates.append(m_meta.group(1).decode("ascii"))
        except UnicodeDecodeError:
            pass
    for enc in (*candidates, "utf-8", "windows-1251", "koi8-r"):
        norm_enc = enc.strip().lower()
        if not norm_enc:
            continue
        try:
            return raw.decode(norm_enc)
        except (LookupError, UnicodeDecodeError):
            continue
    return raw.decode("utf-8", errors="replace")


def extract_doi_from_html(html_text: str) -> str:
    """Найти DOI в мета-тегах HTML-страницы (``citation_doi``, ``dc.identifier``, ``prism.doi``)."""
    if not html_text:
        return ""
    parser = _MetaHTMLParser()
    try:
        parser.feed(html_text)
    except Exception:
        return ""
    for key in ("citation_doi", "bepress_citation_doi", "prism.doi", "dc.identifier", "dcterms.identifier"):
        for val in parser.meta.get(key, ()):
            doi = extract_doi(val)
            if doi:
                return doi
    return ""


def parse_html_metadata(
    html_text: str,
    url: str,
    *,
    access_date: str = "",
) -> FetchedSourceMetadata:
    """Извлечь метаданные веб-ресурса из HTML для категории ``electronic`` (ГОСТ Р 7.0.100-2018)."""
    parser = _MetaHTMLParser()
    try:
        parser.feed(html_text or "")
    except Exception:
        pass

    def _first(*keys: str) -> str:
        for k in keys:
            vals = parser.meta.get(k)
            if vals and vals[0].strip():
                return re.sub(r"\s+", " ", html.unescape(vals[0])).strip()
        return ""

    page_title = re.sub(r"\s+", " ", html.unescape("".join(parser.title_parts))).strip()
    title = _first("og:title", "twitter:title", "citation_title", "dc.title") or page_title
    domain = urllib.parse.urlsplit(url).hostname or ""
    if domain.startswith("www."):
        domain = domain[4:]
    site_name = _first("og:site_name", "application-name", "citation_journal_title") or domain

    authors_list: list[str] = []
    for k in ("citation_author", "author", "article:author", "dc.creator"):
        for val in parser.meta.get(k, ()):
            cleaned = re.sub(r"\s+", " ", html.unescape(val)).strip()
            if cleaned and not cleaned.lower().startswith(("http://", "https://")) and cleaned not in authors_list:
                authors_list.append(cleaned)
    authors_str = "\n".join(authors_list)

    year = ""
    for k in (
        "citation_publication_date",
        "citation_online_date",
        "article:published_time",
        "dc.date",
        "dcterms.issued",
        "date",
    ):
        val = _first(k)
        if val:
            ym = _YEAR_4D_RE.search(val)
            if ym:
                year = ym.group(1)
                break

    eff_access_date = (access_date or "").strip() or date.today().strftime("%d.%m.%Y")
    fields: dict[str, str] = {
        "title": title or site_name or url,
        "site_name": site_name,
        "url": url,
        "access_date": eff_access_date,
    }
    if authors_str:
        fields["authors"] = authors_str
    if year:
        fields["year"] = year

    return FetchedSourceMetadata(
        source_type="electronic",
        subtype="web",
        fields=fields,
        resolved_from="url",
        url=url,
    )


def _read_url_bytes(
    url: str,
    *,
    accept: str,
    timeout: float,
    max_bytes: int,
    opener: Callable[..., Any] | None = None,
) -> tuple[bytes, str]:
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": f"GostGUAP-Report/{APP_VERSION} (+https://github.com/wanglean17/GostGUAP_Report)",
            "Accept": accept,
        },
        method="GET",
    )
    open_fn = opener if opener is not None else safe_urlopen
    try:
        resp = open_fn(req, timeout=timeout, allow_local=False)
    except UnsafeURLError as exc:
        raise BibliographyFetchError(f"URL заблокирован политикой безопасности: {exc}") from exc
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            raise BibliographyFetchError(f"Ресурс не найден (HTTP 404): {url}") from exc
        if exc.code >= 500:
            raise BibliographyFetchError(f"Ошибка сервера (HTTP {exc.code}): {url}") from exc
        raise BibliographyFetchError(f"Ошибка HTTP {exc.code} при обращении к {url}") from exc
    except (TimeoutError, urllib.error.URLError, OSError) as exc:
        msg = str(exc)
        if isinstance(exc, TimeoutError) or "timed out" in msg.lower():
            raise BibliographyFetchError(f"Превышено время ожидания ({timeout:.0f} с): {url}") from exc
        raise BibliographyFetchError(f"Не удалось выполнить запрос к {url}: {exc}") from exc

    try:
        with resp:
            headers = getattr(resp, "headers", None)
            content_type = ""
            if headers is not None:
                content_type = str(headers.get("Content-Type") or "")
            raw = resp.read(max_bytes + 1)
    except TimeoutError as exc:
        raise BibliographyFetchError(f"Превышено время ожидания ({timeout:.0f} с): {url}") from exc
    except OSError as exc:
        raise BibliographyFetchError(f"Ошибка чтения ответа от {url}: {exc}") from exc

    if len(raw) > max_bytes:
        limit_mb = max_bytes / (1024 * 1024)
        raise BibliographyFetchError(
            f"Ответ сервера превышает допустимый размер ({limit_mb:.1f} МБ)."
        )
    return raw, content_type


def _fetch_crossref_by_doi(
    doi: str,
    *,
    timeout: float,
    max_bytes: int,
    opener: Callable[..., Any] | None = None,
) -> FetchedSourceMetadata:
    encoded = urllib.parse.quote(doi, safe="")
    api_url = f"https://api.crossref.org/works/{encoded}"
    raw, _ctype = _read_url_bytes(
        api_url,
        accept="application/json",
        timeout=timeout,
        max_bytes=max_bytes,
        opener=opener,
    )
    try:
        payload = json.loads(raw.decode("utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise BibliographyFetchError(f"Некорректный JSON от Crossref для DOI {doi}.") from exc
    msg = payload.get("message") if isinstance(payload, dict) else None
    if not isinstance(msg, dict):
        raise BibliographyFetchError(f"Crossref вернул пустые метаданные для DOI {doi}.")
    return parse_crossref_message(msg, doi_fallback=doi)


def fetch_url_or_doi_metadata(
    query: str,
    *,
    timeout: float = DEFAULT_FETCH_TIMEOUT_S,
    max_bytes: int = DEFAULT_FETCH_MAX_BYTES,
    access_date: str = "",
    opener: Callable[..., Any] | None = None,
) -> FetchedSourceMetadata:
    """Загрузить метаданные источника по DOI или URL (строго по явному вызову).

    Для URL дополнительно проверяются мета-теги страницы на наличие DOI; если
    DOI найден, выполняется попытка обогащения через Crossref с мягким fallback
    на метаданные HTML.
    """
    raw_query = (query or "").strip()
    if not raw_query:
        raise BibliographyFetchError("Введите URL (http/https) или DOI (10.xxxx/...).")

    # 1. Прямой DOI (10.xxxx/..., doi:10.xxxx/..., https://doi.org/10.xxxx/...)
    is_doi_url = bool(re.match(r"^https?://(?:dx\.)?doi\.org/", raw_query, re.IGNORECASE))
    is_http_url = bool(re.match(r"^https?://", raw_query, re.IGNORECASE))
    if not is_http_url or is_doi_url:
        doi = extract_doi(raw_query)
        if doi:
            return _fetch_crossref_by_doi(
                doi,
                timeout=timeout,
                max_bytes=max_bytes,
                opener=opener,
            )
        if not is_http_url:
            # Передаём в проверку безопасности для понятной ошибки о запрещённой схеме, если это URL
            if "://" in raw_query:
                _read_url_bytes(raw_query, accept="text/html", timeout=timeout, max_bytes=max_bytes, opener=opener)
            raise BibliographyFetchError(
                "Не удалось распознать URL или DOI. Укажите https://... или 10.xxxx/..."
            )

    # 2. HTTP/HTTPS URL -> HTML + автоматическая проверка DOI в meta-тегах
    raw_html, content_type = _read_url_bytes(
        raw_query,
        accept="text/html,application/xhtml+xml;q=0.9,*/*;q=0.5",
        timeout=timeout,
        max_bytes=max_bytes,
        opener=opener,
    )
    html_text = _decode_html_bytes(raw_html, content_type)
    embedded_doi = extract_doi_from_html(html_text)
    if embedded_doi:
        try:
            cr_meta = _fetch_crossref_by_doi(
                embedded_doi,
                timeout=timeout,
                max_bytes=max_bytes,
                opener=opener,
            )
            cr_meta.resolved_from = "url->crossref"
            cr_meta.url = raw_query
            return cr_meta
        except BibliographyFetchError:
            # Мягкий fallback на HTML-метаданные, если Crossref недоступен или DOI не найден
            pass
    return parse_html_metadata(html_text, raw_query, access_date=access_date)
