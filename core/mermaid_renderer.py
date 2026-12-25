"""Опциональный онлайн-рендер диаграмм Mermaid в PNG (без API-ключей и без PySide6).

Используется для UML-диаграмм классов, ER-схем БД и архитектурных схем.
Сначала проверяется локальный/проектный кэш по SHA-256 от кода диаграммы;
если кэша нет, выполняется запрос к ``kroki.io`` с мягким fallback на ``mermaid.ink``.
"""

from __future__ import annotations

import base64
import hashlib
import os
from pathlib import Path
import re
import tempfile
from typing import Sequence
import urllib.error
import urllib.request

from core.paths import get_data_path
from core.security import safe_urlopen

KROKI_MERMAID_PNG_URL = "https://kroki.io/mermaid/png"
MERMAID_INK_IMG_BASE = "https://mermaid.ink/img/"
DEFAULT_MERMAID_CACHE_DIR = get_data_path("mermaid_cache")

_PNG_SIGNATURE = b"\x89PNG\r\n\x1a\n"
_INIT_DIRECTIVE_RE = re.compile(r"^\s*%%\{.*\}%%", re.DOTALL)
_MERMAID_FLOWCHART_RE = re.compile(r"^\s*(?:flowchart|graph)\b", re.IGNORECASE)
_MERMAID_FENCE_RE = re.compile(
    r"^\s*```\s*mermaid\b[^\n]*\n(.*?)^\s*```\s*$",
    re.IGNORECASE | re.MULTILINE | re.DOTALL,
)


class MermaidRenderError(RuntimeError):
    """Ошибка рендеринга Mermaid (нет сети, недоступен сервис или некорректный ответ)."""


def normalize_mermaid_code(code: str) -> str:
    """Нормализовать переводы строк и края кода Mermaid для стабильного кэширования."""
    return code.replace("\r\n", "\n").replace("\r", "\n").strip()


def mermaid_cache_key(code: str) -> str:
    """SHA-256 hex digest от нормализованного кода диаграммы Mermaid."""
    normalized = normalize_mermaid_code(code)
    return hashlib.sha256(normalized.encode("utf-8")).hexdigest()


def is_mermaid_flowchart_code(code: str) -> bool:
    """True, если Mermaid-блок описывает блок-схему алгоритма (``flowchart`` / ``graph``)."""
    for raw in code.replace("\r\n", "\n").split("\n"):
        line = raw.strip()
        if not line or line.startswith("%%"):
            continue
        return bool(_MERMAID_FLOWCHART_RE.match(line))
    return False


def extract_mermaid_blocks_from_markdown(markdown: str) -> list[str]:
    """Извлечь все кодовые блоки ```` ```mermaid ```` из текста Markdown."""
    blocks: list[str] = []
    for m in _MERMAID_FENCE_RE.finditer(markdown.replace("\r\n", "\n")):
        body = m.group(1).strip()
        if body:
            blocks.append(body)
    return blocks


def find_cached_mermaid_png(
    code: str,
    cache_dirs: Sequence[Path | str],
) -> Path | None:
    """Найти кэшированный PNG диаграммы по SHA-256 в списке директорий кэша."""
    key = mermaid_cache_key(code)
    filename = f"{key}.png"
    for raw_dir in cache_dirs:
        if not raw_dir:
            continue
        candidate = Path(raw_dir) / filename
        if candidate.is_file() and candidate.stat().st_size > 8:
            try:
                with candidate.open("rb") as fh:
                    if fh.read(8) == _PNG_SIGNATURE:
                        return candidate
            except OSError:
                continue
    return None


def _prepare_neutral_mermaid(code: str) -> str:
    """Добавить ч/б нейтральную тему ``neutral``, если тема не задана явно."""
    normalized = normalize_mermaid_code(code)
    if _INIT_DIRECTIVE_RE.match(normalized):
        return normalized
    return "%%{init: {'theme': 'neutral'}}%%\n" + normalized


def _fetch_via_kroki(prepared_code: str, timeout: float) -> bytes:
    payload = prepared_code.encode("utf-8")
    req = urllib.request.Request(
        KROKI_MERMAID_PNG_URL,
        data=payload,
        method="POST",
        headers={
            "Content-Type": "text/plain; charset=utf-8",
            "Accept": "image/png",
            "User-Agent": "GostGUAP-Report/1.2",
        },
    )
    with safe_urlopen(req, timeout=timeout, allow_local=False) as resp:
        data = resp.read()
    if not data.startswith(_PNG_SIGNATURE):
        raise MermaidRenderError("Сервис kroki.io вернул некорректный PNG.")
    return data


def _fetch_via_mermaid_ink(prepared_code: str, timeout: float) -> bytes:
    encoded = base64.urlsafe_b64encode(prepared_code.encode("utf-8")).decode("ascii")
    url = f"{MERMAID_INK_IMG_BASE}{encoded}?type=png&bgColor=white"
    req = urllib.request.Request(
        url,
        method="GET",
        headers={
            "Accept": "image/png",
            "User-Agent": "GostGUAP-Report/1.2",
        },
    )
    with safe_urlopen(req, timeout=timeout, allow_local=False) as resp:
        data = resp.read()
    if not data.startswith(_PNG_SIGNATURE):
        raise MermaidRenderError("Сервис mermaid.ink вернул некорректный PNG.")
    return data


def _write_bytes_atomic(path: Path, data: bytes) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{path.name}.", suffix=".tmp", dir=str(path.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        tmp_path.write_bytes(data)
        os.replace(tmp_path, path)
    except BaseException:
        tmp_path.unlink(missing_ok=True)
        raise


def render_mermaid_to_png(
    code: str,
    cache_dir: Path | str = DEFAULT_MERMAID_CACHE_DIR,
    timeout: float = 15.0,
    *,
    fallback_cache_dirs: Sequence[Path | str] = (),
) -> Path:
    """Отрендерить Mermaid-код в PNG с кэшированием по SHA-256 (kroki.io -> mermaid.ink).

    Если PNG уже есть в ``cache_dir`` или ``fallback_cache_dirs``, сетевые запросы
    не выполняются.
    """
    normalized = normalize_mermaid_code(code)
    if not normalized:
        raise MermaidRenderError("Пустой код диаграммы Mermaid.")

    cache_root = Path(cache_dir)
    search_dirs: list[Path | str] = [cache_root, *fallback_cache_dirs]
    cached = find_cached_mermaid_png(normalized, search_dirs)
    if cached is not None:
        return cached

    prepared = _prepare_neutral_mermaid(normalized)
    errors: list[str] = []

    png_bytes: bytes | None = None
    for name, fetcher in (
        ("kroki.io", _fetch_via_kroki),
        ("mermaid.ink", _fetch_via_mermaid_ink),
    ):
        try:
            png_bytes = fetcher(prepared, timeout)
            break
        except (urllib.error.URLError, TimeoutError, OSError, MermaidRenderError) as exc:
            errors.append(f"{name}: {exc}")

    if png_bytes is None:
        details = "; ".join(errors) if errors else "неизвестная ошибка"
        raise MermaidRenderError(
            f"Не удалось отрендерить диаграмму Mermaid онлайн ({details})."
        )

    out_path = cache_root / f"{mermaid_cache_key(normalized)}.png"
    _write_bytes_atomic(out_path, png_bytes)
    return out_path
