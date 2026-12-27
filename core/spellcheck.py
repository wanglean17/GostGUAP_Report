"""Лёгкая 100% офлайн-проверка орфографии и повторов слов (без PySide6 и без внешних пакетов).

Проверяет:
- встроенный словарь частых русских/академических/IT-опечаток (``assets/ru_spell_typos.json``);
- повторы одинаковых слов подряд (``в в``, ``что что``);
- орфо-эвристики (``жи/ши``, ``ча/ща``, ``чу/щу`` с исключениями).

Строго игнорирует блоки кода, инлайн-код, LaTeX, URL, ``{#id}``, ``[тип:id]``,
маркеры ``[ВСТАВИТЬ ...]`` и имена файлов.
"""

from __future__ import annotations

import json
import os
import re
import tempfile
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path

from core.paths import get_asset_path, get_data_path

DEFAULT_USER_DICT_PATH = get_data_path("user_dict.json")

_FENCE_RE = re.compile(r"^\s*(?P<fence>`{3,}|~{3,})")

# Защищённые зоны внутри строки (не проверяются).
_PROTECTED_RE = re.compile(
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
  | (?P<filename>\b[A-Za-zА-ЯЁа-яё0-9_-]+\.(?:py|js|ts|tsx|jsx|java|cpp|c|h|cs|go|rs|json|yaml|yml|toml|xml|html|css|md|txt|csv|xlsx|docx|pdf|png|jpg|jpeg|ipynb|gostrep)\b)
    """,
    re.VERBOSE | re.IGNORECASE,
)

_WORD_RE = re.compile(r"[A-Za-zА-ЯЁа-яё]+(?:-[A-Za-zА-ЯЁа-яё]+)?")
_REPEAT_RE = re.compile(
    r"(?<![A-Za-zА-ЯЁа-яё])(?P<w1>[A-Za-zА-ЯЁа-яё]{2,})[ \t]+(?P<w2>(?P=w1))(?![A-Za-zА-ЯЁа-яё])",
    re.IGNORECASE,
)
_JI_SHI_RE = re.compile(r"(?:ж|ш)ы|(?:ч|щ)я|(?:ч|щ)ю", re.IGNORECASE)


@dataclass(frozen=True)
class SpellIssue:
    word: str
    start: int  # 0-based индекс внутри строки
    end: int
    line: int  # 1-based номер строки в документе
    kind: str  # "typo" | "repeat" | "rule"
    suggestion: str = ""
    message: str = ""


@lru_cache(maxsize=1)
def _load_builtin_resources() -> tuple[dict[str, str], frozenset[str], frozenset[str]]:
    path = get_asset_path("ru_spell_typos.json")
    typos: dict[str, str] = {}
    repeat_wl: set[str] = set()
    exceptions: set[str] = set()
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(raw, dict):
            raw_typos = raw.get("typos")
            if isinstance(raw_typos, dict):
                for k, v in raw_typos.items():
                    ks = str(k).strip().lower()
                    vs = str(v).strip()
                    # Отбрасываем identity-записи и слишком короткие аббревиатуры
                    if ks and vs and ks != vs.lower() and len(ks) >= 3:
                        typos[ks] = vs
            for item in raw.get("repeat_whitelist", []):
                repeat_wl.add(str(item).strip().lower())
            for item in raw.get("ji_shi_exceptions", []):
                exceptions.add(str(item).strip().lower())
    except (OSError, json.JSONDecodeError, UnicodeDecodeError):
        pass
    return typos, frozenset(repeat_wl), frozenset(exceptions)


def load_user_dict(path: Path | str = DEFAULT_USER_DICT_PATH) -> set[str]:
    """Загрузить пользовательский словарь исключений (в нижнем регистре)."""
    target = Path(path)
    try:
        if not target.is_file():
            return set()
        raw = json.loads(target.read_text(encoding="utf-8"))
        if isinstance(raw, list):
            return {str(w).strip().lower() for w in raw if str(w).strip()}
        if isinstance(raw, dict) and isinstance(raw.get("words"), list):
            return {str(w).strip().lower() for w in raw["words"] if str(w).strip()}
    except (OSError, json.JSONDecodeError, UnicodeDecodeError):
        pass
    return set()


def _save_user_dict(words: set[str], path: Path | str = DEFAULT_USER_DICT_PATH) -> None:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{target.name}.", suffix=".tmp", dir=str(target.parent))
    tmp_path = Path(tmp_name)
    try:
        payload = {"words": sorted(words)}
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            json.dump(payload, fh, ensure_ascii=False, indent=2)
        os.replace(tmp_path, target)
    except BaseException:
        tmp_path.unlink(missing_ok=True)
        raise


def add_to_user_dict(word: str, path: Path | str = DEFAULT_USER_DICT_PATH) -> set[str]:
    clean = (word or "").strip().lower()
    words = load_user_dict(path)
    if clean:
        words.add(clean)
        _save_user_dict(words, path)
    return words


def remove_from_user_dict(word: str, path: Path | str = DEFAULT_USER_DICT_PATH) -> set[str]:
    clean = (word or "").strip().lower()
    words = load_user_dict(path)
    if clean in words:
        words.discard(clean)
        _save_user_dict(words, path)
    return words


def _protected_spans(line: str) -> list[tuple[int, int]]:
    return [(m.start(), m.end()) for m in _PROTECTED_RE.finditer(line)]


def _in_spans(start: int, end: int, spans: list[tuple[int, int]]) -> bool:
    for s, e in spans:
        if start < e and end > s:
            return True
    return False


def check_line(
    line: str,
    *,
    line_number: int = 1,
    user_dict: set[str] | frozenset[str] | None = None,
) -> list[SpellIssue]:
    """Проверить одну строку Markdown (без состояния fence-блоков)."""
    if not line or not line.strip():
        return []
    typos, repeat_wl, ji_shi_exc = _load_builtin_resources()
    ignored = user_dict or frozenset()
    spans = _protected_spans(line)
    issues: list[SpellIssue] = []

    # 1. Словарные опечатки и эвристики жи/ши, ча/ща, чу/щу
    for m in _WORD_RE.finditer(line):
        start, end = m.start(), m.end()
        if _in_spans(start, end, spans):
            continue
        word = m.group(0)
        low = word.lower()
        if low in ignored:
            continue

        if low in typos:
            sug = typos[low]
            if word[0].isupper() and sug and sug[0].islower():
                sug = sug[0].upper() + sug[1:]
            issues.append(
                SpellIssue(
                    word=word,
                    start=start,
                    end=end,
                    line=line_number,
                    kind="typo",
                    suggestion=sug,
                    message=f"Возможная опечатка «{word}» → «{sug}»",
                )
            )
            continue

        if len(low) >= 4 and low not in ji_shi_exc and _JI_SHI_RE.search(low):
            issues.append(
                SpellIssue(
                    word=word,
                    start=start,
                    end=end,
                    line=line_number,
                    kind="rule",
                    suggestion="",
                    message=f"Проверьте написание жи/ши, ча/ща, чу/щу: «{word}»",
                )
            )

    # 2. Повторы слов подряд
    for m in _REPEAT_RE.finditer(line):
        start, end = m.start("w2"), m.end("w2")
        if _in_spans(m.start("w1"), end, spans):
            continue
        w2 = m.group("w2")
        low = w2.lower()
        if low in repeat_wl or low in ignored:
            continue
        issues.append(
            SpellIssue(
                word=w2,
                start=start,
                end=end,
                line=line_number,
                kind="repeat",
                suggestion="",
                message=f"Повтор слова «{w2}»",
            )
        )

    issues.sort(key=lambda it: it.start)
    return issues


def check_text(
    markdown_text: str,
    *,
    user_dict: set[str] | frozenset[str] | None = None,
) -> list[SpellIssue]:
    """Проверить весь Markdown-документ с пропуском fenced-блоков и display-формул."""
    if not markdown_text:
        return []
    ignored = user_dict if user_dict is not None else load_user_dict()
    in_fence = False
    fence_char = ""
    fence_len = 0
    in_display_math = False
    all_issues: list[SpellIssue] = []

    for line_no, line in enumerate(markdown_text.splitlines(), start=1):
        stripped = line.strip()
        if in_fence:
            if stripped.startswith(fence_char * fence_len) and stripped.strip(fence_char) == "":
                in_fence = False
            continue
        fm = _FENCE_RE.match(line)
        if fm:
            marker = fm.group("fence")
            fence_char = marker[0]
            fence_len = len(marker)
            in_fence = True
            continue
        if stripped == "$$":
            in_display_math = not in_display_math
            continue
        if in_display_math:
            continue
        all_issues.extend(check_line(line, line_number=line_no, user_dict=ignored))

    return all_issues
