"""Академический линтер и безопасный автофикс типографики (без PySide6)."""

from __future__ import annotations

from dataclasses import dataclass
import re

NBSP = "\u00A0"


@dataclass
class LintIssue:
    """Единичное замечание академического линтера или проверки типографики."""

    rule_id: str  # "nbsp" | "first_person" | "tautology" | "typography" | "raw_latex" | "guap_brand"
    severity: str  # "warning" | "info"
    message: str
    source_line: int  # 1-based номер строки в исходном Markdown
    snippet: str
    auto_fixable: bool = False

    def __str__(self) -> str:
        prefix = "⚠" if self.severity == "warning" else "ℹ"
        return f"{prefix} {self.message} (стр. {self.source_line})"


# --------------------------------------------------------------------------
# Паттерны структуры и защищённых зон
# --------------------------------------------------------------------------

_FENCE_OPEN_RE = re.compile(r"^\s*(?P<fence>`{3,}|~{3,})")
_TITLE_PAGE_RE = re.compile(r"^##\s+Титульный\s+лист\b", re.IGNORECASE)
_SECTION_H2_RE = re.compile(r"^##(?!#)\s+")
_MEMO_RE = re.compile(r"^#{1,6}\s+.*памятк", re.IGNORECASE)
_HR_RE = re.compile(r"^\s*(?:-{3,}|\*{3,}|_{3,})\s*$")
_HINT_RE = re.compile(
    r"^[\s*_>-]*Что\s+должно\s+быть\s+на\s+скриншоте\s*[:：]?",
    re.IGNORECASE,
)
_INSTR_RE = re.compile(r"^[\s*_>-]*Инструкция\s*[:：]", re.IGNORECASE)
_TABLE_SEP_RE = re.compile(r"^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)+\|?\s*$")

# Защищённые инлайн-участки (нельзя изменять автофиксом и нельзя анализировать)
_PROTECTED_INLINE_RE = re.compile(
    r"""
    (?P<marker>\[ВСТАВИТЬ\s+[^\]\n]+\])
  | (?P<anchor>\{\#[A-Za-z0-9_-]+\})
  | (?P<xref>\[(?:рис|табл|лист|форм|прил|разд):[A-Za-z0-9_-]+\])
  | (?P<footnote>\[\^[A-Za-zА-ЯЁа-яё0-9_-]+\]:?)
  | (?P<block_math>\$\$[^$\n]*\$\$)
  | (?P<inline_math>(?<![\\$])\$(?!\$)[^$\n]+?(?<!\\)\$(?!\$))
  | (?P<code>`[^`\n]+`)
  | (?P<mdlink>\[[^\]\n]+\]\([^)\s]+\))
  | (?P<url>https?://[^\s<>\]]+)
    """,
    re.VERBOSE | re.IGNORECASE,
)

# --------------------------------------------------------------------------
# Паттерны правил
# --------------------------------------------------------------------------

_NBSP_REPORT_REF_RE = re.compile(
    r"(?<![А-ЯЁа-яёA-Za-z0-9_])"
    r"(?P<kw>"
    r"рисунк[а-яё]*|рисунок|рис\.|"
    r"таблиц[а-яё]*|таблица|табл\.|"
    r"листинг[а-яё]*|листинг|"
    r"формул[а-яё]*|формула|"
    r"приложени[а-яё]*|приложение|"
    r"ГОСТ\s+Р|ГОСТ"
    r")"
    r" +(?=\d|[А-ЯЁA-Z]\b)",
    re.IGNORECASE,
)

_NBSP_GOST_R_RE = re.compile(
    r"(?<![А-ЯЁа-яёA-Za-z0-9_])(ГОСТ) +(Р)(?=[\s\u00A0]+\d)"
)

_NBSP_NUM_UNIT_RE = re.compile(
    r"(?<![А-ЯЁа-яёA-Za-z0-9_])"
    r"(?P<num>\d+(?:[.,]\d+)?)"
    r" +(?P<unit>"
    r"пт|см|мм|км|м|DPI|dpi|px|МБ|КБ|ГБ|ТБ|Б|%|"
    r"мс|мин|сек|с|ч|Гц|кГц|МГц|ГГц|Вт|Ом|В|А|"
    r"г\.|г|шт\.|руб\.|экз\.|°C|℃"
    r")(?![А-ЯЁа-яёA-Za-z0-9_])"
)

_NBSP_INITIALS_FULL_RE = re.compile(
    r"(?<![А-ЯЁа-яёA-Za-z])(?P<i1>[А-ЯЁ]\.) +(?P<i2>[А-ЯЁ]\.) +(?P<sur>[А-ЯЁ][а-яё]+)"
)
_NBSP_INITIALS_SINGLE_RE = re.compile(
    r"(?<![А-ЯЁа-яёA-Za-z])(?P<i1>[А-ЯЁ]\.) +(?P<sur>[А-ЯЁ][а-яё]+)"
)
_NBSP_INITIALS_PAIR_RE = re.compile(
    r"(?<![А-ЯЁа-яёA-Za-z])(?P<i1>[А-ЯЁ]\.) +(?P<i2>[А-ЯЁ]\.)(?=[\u00A0\s]+[А-ЯЁ][а-яё]+)"
)

# Короткие предлоги и союзы перед словом
_NBSP_PREP_RE = re.compile(
    r"(?:(?<=^)|(?<=[\s\u00A0(«\"—–]))"
    r"(?P<prep>[вксуоиаВКСУОИА])"
    r" +(?=[А-ЯЁа-яёA-Za-z0-9«\"(])"
)

_SPACE_BEFORE_PUNCT_RE = re.compile(
    r"(?<=\S) +([,;:!?]|\.(?![A-Za-z][A-Za-z0-9_-]*|\.\.))",
)
_MULTI_SPACE_RE = re.compile(r"(?<=\S) {2,}(?=\S)")
_REFS_HEADING_RE = re.compile(
    r"^\s{0,3}#{1,2}\s+(?:\d+(?:\.\d+)*\.?\s+)?"
    r"(?:список\s+использованных\s+источников|"
    r"библиографический\s+список|"
    r"список\s+литературы)"
    r"\s*:?\s*$",
    re.IGNORECASE,
)
_H1_H2_HEADING_RE = re.compile(r"^\s{0,3}#{1,2}(?!#)\s+")
_STRAIGHT_QUOTES_RE = re.compile(
    r'(?:(?<=^)|(?<=[\s\u00A0(\[«—–\-]))"(?P<inner>[^"\n]+)"(?=$|[\s\u00A0),.;:!?\]»—–\-])'
)
_CYRILLIC_RE = re.compile(r"[А-ЯЁа-яё]")

_FIRST_PERSON_PRONOUNS_RE = re.compile(
    r"(?<![А-ЯЁа-яёA-Za-z0-9_])"
    r"(?:я|мы|мной|мною|нами|мой|моя|моё|мое|мои|моего|моей|моих|моим|моими|"
    r"наш|наша|наше|наши|нашего|нашей|наших|нашим|нашими)"
    r"(?![А-ЯЁа-яёA-Za-z0-9_])",
    re.IGNORECASE,
)

_FIRST_PERSON_VERBS_RE = re.compile(
    r"(?<![А-ЯЁа-яёA-Za-z0-9_])"
    r"(?:сделал[аи]?|получил[аи]?|написал[аи]?|реализовал[аи]?|рассмотрел[аи]?|"
    r"выполнил[аи]?|разработал[аи]?|создал[аи]?|изучил[аи]?|проверил[аи]?|"
    r"исследовал[аи]?|запустил[аи]?|добавил[аи]?|изменил[аи]?|построил[аи]?|"
    r"убедил(?:ся|ась|ись)|проанализировал[аи]?|сравнил[аи]?|определил[аи]?|"
    r"настроил[аи]?|установил[аи]?|протестировал[аи]?|вывел[аи]?)"
    r"(?![А-ЯЁа-яёA-Za-z0-9_])",
    re.IGNORECASE,
)

_CYRILLIC_WORD_RE = re.compile(r"[А-ЯЁа-яё]{5,}")
_SENTENCE_SPLIT_RE = re.compile(r"(?<!\bт\.е)(?<!\bт\.д)(?<!\bт\.п)(?<!\bрис)(?<!\bтабл)(?<!\bсм)[.!?]+(?:\s+|$)")

# Правило брендбука ГУАП: запрет тавтологии «Университет ГУАП» и склонения аббревиатуры
_GUAP_TAUTOLOGY_RE = re.compile(
    r"(?<![А-ЯЁа-яёA-Za-z0-9_])"
    r"университет(?:а|у|ом|е|ы|ов|ам|ами|ах)?"
    r"[\s\u00A0]+«?ГУАП»?(?![А-ЯЁа-яёA-Za-z0-9_])",
    re.IGNORECASE,
)
_GUAP_INFLECTED_RE = re.compile(
    r"(?<![А-ЯЁа-яёA-Za-z0-9_])"
    r"ГУАП(?:а|у|ом|е|ы|ов|ам|ами|ах|А|У|ОМ|Е|Ы|ОВ|АМ|АМИ|АХ)"
    r"(?![А-ЯЁа-яёA-Za-z0-9_])"
)

# Детектор утечек сырого LaTeX вне формульных узлов, кода и URL
_LATEX_CMD_NAMES = (
    "frac|dfrac|tfrac|sqrt|sum|int|iint|oint|prod|lim|limsup|liminf|"
    "alpha|beta|gamma|delta|epsilon|varepsilon|zeta|eta|theta|vartheta|"
    "iota|kappa|lambda|mu|nu|xi|pi|rho|sigma|tau|upsilon|phi|varphi|chi|psi|omega|"
    "Gamma|Delta|Theta|Lambda|Xi|Pi|Sigma|Upsilon|Phi|Psi|Omega|"
    "leq|le|geq|ge|neq|ne|approx|equiv|sim|simeq|propto|cdot|times|div|pm|mp|infty|"
    "in|notin|subset|subseteq|supset|supseteq|cup|cap|setminus|emptyset|"
    "forall|exists|neg|land|lor|rightarrow|leftarrow|leftrightarrow|Rightarrow|Leftarrow|Leftrightarrow|"
    "left|right|text|mathrm|mathbf|mathit|mathbb|mathcal|overline|underline|hat|bar|vec|tilde|"
    "ldots|cdots|dots|vdots|ddots|tag|qquad|quad|begin|end|log|ln|sin|cos|tan|exp"
)
_RAW_LATEX_CMD_RE = re.compile(
    rf"(?<![A-Za-z0-9_:\\])\\(?:{_LATEX_CMD_NAMES})(?![A-Za-z])"
)
_RAW_LATEX_BRACED_RE = re.compile(
    r"(?<![A-Za-z0-9_\\])[A-Za-z0-9)]+[\^_]\{[^}\n]+\}"
)
_RAW_LATEX_UNCLOSED_DOLLAR_RE = re.compile(
    r"(?<![\\$])\$(?=[A-Za-z\\])"
)
_RAW_LATEX_DOLLAR_IN_PLAIN_RE = re.compile(
    r"(?<![\\$])\$(?!\$)(?P<body>[^$\n]+?)(?<!\\)\$(?!\$)"
)
_CAPTION_LINE_RE = re.compile(
    r"^[\s*_]*(?:Таблица|Листинг|Рисунок)\s+\d+(?:\.\d+)*\s*[–—-]",
    re.IGNORECASE,
)


def _find_raw_latex_leaks(
    raw_line: str,
    segments: list[tuple[str, bool]],
    *,
    is_heading: bool,
    is_caption: bool,
) -> list[str]:
    """Вернуть уникальные фрагменты сырого LaTeX, утёкшие в обычный текст."""
    leaks: list[str] = []

    def _add(tok: str) -> None:
        t = tok.strip()
        if t and t not in leaks:
            leaks.append(t)

    if is_heading or is_caption:
        # Заголовки и подписи рисунков/таблиц/листингов не рендерятся как формулы —
        # даже парный $x$ в них останется литеральным текстом.
        no_code = re.sub(r"`[^`\n]+`", " ", raw_line)
        for m in _RAW_LATEX_DOLLAR_IN_PLAIN_RE.finditer(no_code):
            _add(m.group(0))

    for frag, is_prot in segments:
        if is_prot:
            continue
        for m in _RAW_LATEX_CMD_RE.finditer(frag):
            _add(m.group(0))
        for m in _RAW_LATEX_BRACED_RE.finditer(frag):
            _add(m.group(0))
        for m in _RAW_LATEX_UNCLOSED_DOLLAR_RE.finditer(frag):
            tail = frag[m.start() : m.start() + 12].split()[0]
            _add(tail)
    return leaks

# Стоп-лист для тавтологий (служебные слова + частые технические термины отчётов)
_TAUTOLOGY_STOPWORDS: frozenset[str] = frozenset(
    {
        # Частые термины из спецификации
        "таблица", "рисунок", "листинг", "файл", "данные", "система", "метод",
        "алгоритм", "программа", "значение", "функция", "строка", "элемент",
        "результат", "работа", "отчёт", "отчет",
        # Служебные и общеакадемические слова
        "который", "которая", "которое", "которые", "которого", "которой",
        "которых", "которым", "которыми", "поэтому", "потому", "также", "между",
        "после", "перед", "через", "чтобы", "однако", "причем", "причём",
        "данный", "данная", "данное", "данных", "данного", "данной", "данным",
        "является", "являются", "являлся", "являлась", "может", "могут",
        "будет", "будут", "нужно", "можно", "необходимо", "следует",
        "представлен", "представлена", "представлено", "представлены",
        "показан", "показана", "показано", "показаны",
        "приведен", "приведена", "приведено", "приведены",
        "приведён", "приведена", "приведены",
        "выполнен", "выполнена", "выполнено", "выполнены",
        "лабораторная", "лабораторной", "практическая", "практической",
        "число", "количество", "время", "параметр", "переменная",
        "модуль", "класс", "объект", "массив", "список", "запрос", "ответ",
        "ошибка", "проверка", "пример", "номер", "часть", "уровень",
        "схема", "график", "диаграмма", "формула", "раздел", "подраздел",
        "пункт", "приложение", "источник", "дисциплина",
    }
)

_RU_SUFFIXES: tuple[str, ...] = (
    "иями", "ями", "ами", "ией", "ого", "его", "ому", "ему", "ыми", "ими",
    "ать", "ять", "еть", "ить", "оть", "уть", "ется", "ются", "иться", "аться",
    "ения", "ению", "ении", "ания", "анию", "ании", "ости", "ость",
    "ая", "яя", "ое", "ее", "ые", "ие", "ой", "ей", "ый", "ий", "ом", "ем",
    "ам", "ям", "ах", "ях", "ов", "ев", "ию", "ия", "ии", "ие", "у", "ю",
    "а", "я", "о", "е", "ы", "и", "ь", "й",
)


def _stem_ru(word: str) -> str:
    w = word.lower().replace("ё", "е")
    if len(w) <= 5:
        return w
    for suf in _RU_SUFFIXES:
        if w.endswith(suf) and len(w) - len(suf) >= 5:
            return w[: -len(suf)]
    return w


_TAUTOLOGY_STOP_STEMS: frozenset[str] = frozenset(
    {_stem_ru(w) for w in _TAUTOLOGY_STOPWORDS}
)


def _make_snippet(line: str, max_len: int = 90) -> str:
    s = line.strip()
    if len(s) <= max_len:
        return s
    return s[: max_len - 1].rstrip() + "…"


def _split_line_segments(line: str) -> list[tuple[str, bool]]:
    """Разбить строку на пары ``(fragment, is_protected)``."""
    segments: list[tuple[str, bool]] = []
    pos = 0
    for m in _PROTECTED_INLINE_RE.finditer(line):
        if m.start() > pos:
            segments.append((line[pos : m.start()], False))
        segments.append((m.group(0), True))
        pos = m.end()
    if pos < len(line):
        segments.append((line[pos:], False))
    return segments


def _iter_active_lines(markdown_text: str) -> list[tuple[int, str, bool]]:
    """Вернуть список ``(source_line_1based, raw_line, is_active)`` с учётом исключённых зон."""
    lines = markdown_text.splitlines()
    result: list[tuple[int, str, bool]] = []

    in_fence = False
    fence_char = ""
    fence_len = 0
    in_math_block = False
    in_title_section = False
    in_memo = False

    for idx, line in enumerate(lines, start=1):
        stripped = line.strip()

        if in_memo:
            result.append((idx, line, False))
            continue

        if in_fence:
            result.append((idx, line, False))
            close_re = re.compile(rf"^\s*{re.escape(fence_char)}{{{fence_len},}}\s*$")
            if close_re.match(line):
                in_fence = False
            continue

        if in_math_block:
            result.append((idx, line, False))
            if "$$" in line:
                in_math_block = False
            continue

        # Открытие fenced code block (включая gost-flow и mermaid)
        fence_match = _FENCE_OPEN_RE.match(line)
        if fence_match:
            fence_token = fence_match.group("fence")
            in_fence = True
            fence_char = fence_token[0]
            fence_len = len(fence_token)
            result.append((idx, line, False))
            continue

        # Многострочный блок LaTeX $$...$$
        if stripped.startswith("$$"):
            if stripped.count("$$") == 1 or (len(stripped) > 2 and not stripped.endswith("$$")):
                in_math_block = True
            result.append((idx, line, False))
            continue

        # Блок ## Титульный лист (пропускаем до следующего ## )
        if _TITLE_PAGE_RE.match(stripped):
            in_title_section = True
            result.append((idx, line, False))
            continue
        if in_title_section:
            if _SECTION_H2_RE.match(stripped):
                in_title_section = False
            else:
                result.append((idx, line, False))
                continue

        # Финальные памятки ИИ и всё после них
        if _MEMO_RE.match(stripped):
            in_memo = True
            result.append((idx, line, False))
            continue

        # Разделители --- и строки подсказок ИИ
        if _HR_RE.match(line) or _HINT_RE.match(line) or _INSTR_RE.match(line):
            result.append((idx, line, False))
            continue

        # Разделительная строка Markdown-таблицы
        if _TABLE_SEP_RE.match(line):
            result.append((idx, line, False))
            continue

        result.append((idx, line, True))

    return result


def _is_table_row(line: str) -> bool:
    s = line.strip()
    return s.startswith("|") and s.endswith("|") and s.count("|") >= 2


def _is_heading_line(line: str) -> bool:
    return bool(re.match(r"^\s{0,3}#{1,6}\s+", line))


def _fix_nbsp_segment(text: str) -> tuple[str, int]:
    count = 0

    def _sub_count(pattern: re.Pattern[str], repl: str | callable, s: str) -> str:
        nonlocal count
        new_s, n = pattern.subn(repl, s)
        count += n
        return new_s

    # 1. ГОСТ Р 7.0.100 -> ГОСТ\u00A0Р\u00A07.0.100
    text = _sub_count(_NBSP_GOST_R_RE, lambda m: f"{m.group(1)}{NBSP}{m.group(2)}", text)
    # 2. Ссылки на элементы отчёта
    text = _sub_count(_NBSP_REPORT_REF_RE, lambda m: f"{m.group('kw')}{NBSP}", text)
    # 3. Числа с единицами измерения и годами
    text = _sub_count(
        _NBSP_NUM_UNIT_RE,
        lambda m: f"{m.group('num')}{NBSP}{m.group('unit')}",
        text,
    )
    # 4. Инициалы с фамилией
    def _init_full(m: re.Match[str]) -> str:
        nonlocal count
        count += 2
        return f"{m.group('i1')}{NBSP}{m.group('i2')}{NBSP}{m.group('sur')}"

    text = _NBSP_INITIALS_FULL_RE.sub(_init_full, text)
    text = _sub_count(
        _NBSP_INITIALS_PAIR_RE,
        lambda m: f"{m.group('i1')}{NBSP}{m.group('i2')}",
        text,
    )
    text = _sub_count(
        _NBSP_INITIALS_SINGLE_RE,
        lambda m: f"{m.group('i1')}{NBSP}{m.group('sur')}",
        text,
    )
    # 5. Короткие предлоги / союзы перед словом
    text = _sub_count(_NBSP_PREP_RE, lambda m: f"{m.group('prep')}{NBSP}", text)
    return text, count


def _fix_spaces_segment(
    text: str,
    *,
    is_table: bool = False,
    in_references: bool = False,
) -> tuple[str, int]:
    count = 0
    # Пробел перед знаками препинания (в списке источников по ГОСТ Р 7.0.100-2018 допускаются `М. :`, `СПб. :`, ` :`, ` ;`)
    if not in_references:
        text, n1 = _SPACE_BEFORE_PUNCT_RE.subn(r"\1", text)
        count += n1
    # Множественные пробелы подряд внутри строки (не трогаем выравнивание в таблицах)
    if not is_table:
        text, n2 = _MULTI_SPACE_RE.subn(" ", text)
        count += n2
    return text, count


def _fix_quotes_segment(text: str, *, line_has_cyrillic: bool) -> tuple[str, int]:
    if not line_has_cyrillic:
        return text, 0

    count = 0

    def _repl(m: re.Match[str]) -> str:
        nonlocal count
        inner = m.group("inner")
        # Не трогаем пустые кавычки или явно техническую строку вроде key=val
        if not inner.strip():
            return m.group(0)
        count += 1
        return f"«{inner}»"

    new_text = _STRAIGHT_QUOTES_RE.sub(_repl, text)
    return new_text, count


def _strip_leading_list_or_heading(line: str) -> tuple[str, str]:
    """Отделить маркер списка или `#`-префикс заголовка, чтобы не трогать отступы."""
    m = re.match(r"^(\s*(?:#{1,6}\s+|[-*+•]\s+|\d+[.)]\s+))(.*)$", line)
    if m:
        return m.group(1), m.group(2)
    return "", line


def _extract_unprotected_text(line: str) -> str:
    """Склеить только незащищённые сегменты строки (для анализа 1-го лица и тавтологий)."""
    parts = [frag if not prot else " " for frag, prot in _split_line_segments(line)]
    return "".join(parts)


# --------------------------------------------------------------------------
# Публичный API
# --------------------------------------------------------------------------


def lint_markdown_report(markdown_text: str) -> list[LintIssue]:
    """Проверить Markdown-текст отчёта на типографику и академический стиль."""
    if not markdown_text:
        return []

    issues: list[LintIssue] = []
    active_lines = _iter_active_lines(markdown_text)

    # Для проверки тавтологий собираем абзацы: список [(source_line, clean_text)]
    paragraphs: list[list[tuple[int, str]]] = []
    current_para: list[tuple[int, str]] = []

    def _flush_para() -> None:
        nonlocal current_para
        if current_para:
            paragraphs.append(current_para)
            current_para = []

    in_references = False

    for line_no, raw_line, is_active in active_lines:
        if not is_active:
            _flush_para()
            continue

        stripped = raw_line.strip()
        if not stripped:
            _flush_para()
            continue

        if _REFS_HEADING_RE.match(stripped):
            _flush_para()
            in_references = True
        elif in_references and _H1_H2_HEADING_RE.match(stripped):
            in_references = False

        is_table = _is_table_row(raw_line)
        is_heading = _is_heading_line(raw_line)
        line_has_cyrillic = bool(_CYRILLIC_RE.search(raw_line))

        prefix, body = _strip_leading_list_or_heading(raw_line)
        segments = _split_line_segments(body)

        nbsp_count = 0
        space_count = 0
        quote_count = 0

        for frag, is_prot in segments:
            if is_prot:
                continue
            _, n_nbsp = _fix_nbsp_segment(frag)
            _, n_sp = _fix_spaces_segment(frag, is_table=is_table, in_references=in_references)
            _, n_q = _fix_quotes_segment(frag, line_has_cyrillic=line_has_cyrillic)
            nbsp_count += n_nbsp
            space_count += n_sp
            quote_count += n_q

        if nbsp_count > 0:
            msg = (
                f"Неразрывные пробелы (NBSP): найдено мест — {nbsp_count} "
                f"(ссылки, числа с единицами, инициалы, предлоги)."
            )
            issues.append(
                LintIssue(
                    rule_id="nbsp",
                    severity="info",
                    message=msg,
                    source_line=line_no,
                    snippet=_make_snippet(raw_line),
                    auto_fixable=True,
                )
            )

        if space_count > 0 or quote_count > 0:
            parts: list[str] = []
            if space_count > 0:
                parts.append(f"лишние пробелы / пробел перед знаком препинания ({space_count})")
            if quote_count > 0:
                parts.append(f"прямые кавычки вместо «ёлочек» ({quote_count})")
            issues.append(
                LintIssue(
                    rule_id="typography",
                    severity="warning",
                    message="Типографика: " + "; ".join(parts) + ".",
                    source_line=line_no,
                    snippet=_make_snippet(raw_line),
                    auto_fixable=True,
                )
            )

        # Детектор утечек сырого LaTeX вне формульных узлов, кода и URL
        is_caption = bool(_CAPTION_LINE_RE.match(stripped))
        latex_leaks = _find_raw_latex_leaks(
            raw_line,
            segments,
            is_heading=is_heading,
            is_caption=is_caption,
        )
        if latex_leaks:
            sample = ", ".join(f"«{tok}»" for tok in latex_leaks[:4])
            issues.append(
                LintIssue(
                    rule_id="raw_latex",
                    severity="warning",
                    message=(
                        f"Обнаружен необработанный LaTeX в тексте ({sample}). "
                        "Оформите выражение как формулу `$...$` (в основном тексте) "
                        "или замените Unicode-символами (в заголовках и подписях)."
                    ),
                    source_line=line_no,
                    snippet=_make_snippet(raw_line),
                    auto_fixable=False,
                )
            )

        # Правило брендбука ГУАП (вне кода, LaTeX, URL и списка использованных источников)
        if not in_references:
            clean_guap_line = _extract_unprotected_text(raw_line)
            guap_hits: list[str] = []
            for m in _GUAP_TAUTOLOGY_RE.finditer(clean_guap_line):
                phrase = m.group(0)
                if phrase not in guap_hits:
                    guap_hits.append(phrase)
            if guap_hits:
                sample = ", ".join(f"«{p}»" for p in guap_hits[:3])
                issues.append(
                    LintIssue(
                        rule_id="guap_brand",
                        severity="warning",
                        message=(
                            f"Тавтология брендбука ГУАП ({sample}): аббревиатура уже содержит "
                            "слово «университет». Используйте просто «ГУАП»."
                        ),
                        source_line=line_no,
                        snippet=_make_snippet(raw_line),
                        auto_fixable=False,
                    )
                )
            inflected_hits: list[str] = []
            for m in _GUAP_INFLECTED_RE.finditer(clean_guap_line):
                word = m.group(0)
                if word not in inflected_hits:
                    inflected_hits.append(word)
            if inflected_hits:
                sample = ", ".join(f"«{w}»" for w in inflected_hits[:3])
                issues.append(
                    LintIssue(
                        rule_id="guap_brand",
                        severity="warning",
                        message=(
                            f"Некорректное склонение аббревиатуры ГУАП ({sample}). "
                            "По правилам русского языка и брендбука используйте неизменяемую форму «ГУАП» "
                            "(например, «в ГУАП», «из ГУАП»)."
                        ),
                        source_line=line_no,
                        snippet=_make_snippet(raw_line),
                        auto_fixable=False,
                    )
                )

        # Проверка 1-го лица (кроме заголовков)
        if not is_heading:
            clean_body = _extract_unprotected_text(body)
            found_fp: list[str] = []
            for m in _FIRST_PERSON_PRONOUNS_RE.finditer(clean_body):
                w = m.group(0).lower()
                if w not in found_fp:
                    found_fp.append(w)
            for m in _FIRST_PERSON_VERBS_RE.finditer(clean_body):
                w = m.group(0).lower()
                if w not in found_fp:
                    found_fp.append(w)
            if found_fp:
                sample = ", ".join(f"«{w}»" for w in found_fp[:4])
                issues.append(
                    LintIssue(
                        rule_id="first_person",
                        severity="warning",
                        message=(
                            f"Неакадемическое 1-е лицо ({sample}). Рекомендуется безличная "
                            "или страдательная форма («получено…», «реализован алгоритм…»)."
                        ),
                        source_line=line_no,
                        snippet=_make_snippet(raw_line),
                        auto_fixable=False,
                    )
                )

        # Накопление абзацев для проверки тавтологий (список источников исключён)
        if is_heading or is_table or in_references:
            _flush_para()
        elif prefix.lstrip().startswith(("-", "*", "+", "•")) or re.match(r"^\s*\d+[.)]\s+", prefix):
            _flush_para()
            clean_body = _extract_unprotected_text(body)
            paragraphs.append([(line_no, clean_body)])
        else:
            clean_body = _extract_unprotected_text(body)
            current_para.append((line_no, clean_body))

    _flush_para()

    # Проверка тавтологий внутри предложения и в двух соседних предложениях абзаца
    for para in paragraphs:
        sentences: list[tuple[int, str]] = []
        for line_no, text in para:
            chunks = _SENTENCE_SPLIT_RE.split(text)
            for chunk in chunks:
                ch = chunk.strip()
                if ch:
                    sentences.append((line_no, ch))

        seen_pairs: set[tuple[int, str]] = set()
        for idx, (line_no, sent) in enumerate(sentences):
            stems_in_sent: dict[str, str] = {}
            for m in _CYRILLIC_WORD_RE.finditer(sent):
                word = m.group(0)
                wlow = word.lower().replace("ё", "е")
                stem = _stem_ru(word)
                if len(stem) < 5 or wlow in _TAUTOLOGY_STOPWORDS or stem in _TAUTOLOGY_STOP_STEMS:
                    continue
                if stem in stems_in_sent:
                    key = (line_no, stem)
                    if key not in seen_pairs:
                        seen_pairs.add(key)
                        issues.append(
                            LintIssue(
                                rule_id="tautology",
                                severity="info",
                                message=(
                                    f"Возможная тавтология в предложении: "
                                    f"«{stems_in_sent[stem]}» / «{word}»."
                                ),
                                source_line=line_no,
                                snippet=_make_snippet(sent),
                                auto_fixable=False,
                            )
                        )
                else:
                    stems_in_sent[stem] = word

            # Сравнение с предыдущим предложением того же абзаца
            if idx > 0:
                prev_line_no, prev_sent = sentences[idx - 1]
                prev_stems: dict[str, str] = {}
                for m in _CYRILLIC_WORD_RE.finditer(prev_sent):
                    pw = m.group(0)
                    pwlow = pw.lower().replace("ё", "е")
                    pstem = _stem_ru(pw)
                    if len(pstem) >= 5 and pwlow not in _TAUTOLOGY_STOPWORDS and pstem not in _TAUTOLOGY_STOP_STEMS:
                        prev_stems.setdefault(pstem, pw)
                for stem, word in stems_in_sent.items():
                    if stem in prev_stems:
                        key = (line_no, stem)
                        if key not in seen_pairs:
                            seen_pairs.add(key)
                            issues.append(
                                LintIssue(
                                    rule_id="tautology",
                                    severity="info",
                                    message=(
                                        f"Повтор слова в соседних предложениях: "
                                        f"«{prev_stems[stem]}» (стр. {prev_line_no}) / «{word}»."
                                    ),
                                    source_line=line_no,
                                    snippet=_make_snippet(sent),
                                    auto_fixable=False,
                                )
                            )

    issues.sort(key=lambda item: (item.source_line, item.rule_id))
    return issues


def apply_safe_typography_fixes(markdown_text: str) -> tuple[str, dict[str, int]]:
    """Идемпотентно применить безопасные правки типографики вне защищённых зон.

    Исправляет только:
    - неразрывные пробелы (``nbsp``),
    - лишние пробелы и пробелы перед знаками препинания (``spaces``),
    - парные прямые кавычки ``"..."`` -> ``«...»`` в русском тексте (``quotes``).

    НИКОГДА не меняет 1-е лицо и тавтологии.
    """
    stats = {"nbsp": 0, "quotes": 0, "spaces": 0, "total": 0}
    if not markdown_text:
        return markdown_text, stats

    had_trailing_newline = markdown_text.endswith("\n")
    line_ending = "\r\n" if "\r\n" in markdown_text else "\n"
    active_lines = _iter_active_lines(markdown_text)
    out_lines: list[str] = []
    in_references = False

    for _line_no, raw_line, is_active in active_lines:
        if not is_active or not raw_line.strip():
            out_lines.append(raw_line)
            continue

        stripped = raw_line.strip()
        if _REFS_HEADING_RE.match(stripped):
            in_references = True
        elif in_references and _H1_H2_HEADING_RE.match(stripped):
            in_references = False

        is_table = _is_table_row(raw_line)
        line_has_cyrillic = bool(_CYRILLIC_RE.search(raw_line))
        prefix, body = _strip_leading_list_or_heading(raw_line)
        segments = _split_line_segments(body)

        new_parts: list[str] = [prefix]
        for frag, is_prot in segments:
            if is_prot:
                new_parts.append(frag)
                continue
            fixed, n_sp = _fix_spaces_segment(frag, is_table=is_table, in_references=in_references)
            fixed, n_q = _fix_quotes_segment(fixed, line_has_cyrillic=line_has_cyrillic)
            fixed, n_nbsp = _fix_nbsp_segment(fixed)
            stats["spaces"] += n_sp
            stats["quotes"] += n_q
            stats["nbsp"] += n_nbsp
            new_parts.append(fixed)

        out_lines.append("".join(new_parts))

    stats["total"] = stats["nbsp"] + stats["quotes"] + stats["spaces"]
    result = line_ending.join(out_lines)
    if had_trailing_newline:
        result += line_ending
    return result, stats
