"""Импорт таблиц из xlsx, csv, Google Sheets и буфера обмена.

Все функции возвращают ``list[list[str]]`` (первая строка — шапка).
"""

from __future__ import annotations

import csv
import datetime as _dt
import io
import re
import urllib.error
import urllib.request
from pathlib import Path
from typing import Callable

from core.security import UnsafeURLError, safe_urlopen

Table = list[list[str]]


class TableImportError(Exception):
    """Понятная пользователю ошибка импорта таблицы."""


def _cell_to_str(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return repr(value).rstrip("0") if "e" not in repr(value) else repr(value)
    if isinstance(value, _dt.datetime):
        if value.time() == _dt.time(0, 0):
            return value.strftime("%d.%m.%Y")
        return value.strftime("%d.%m.%Y %H:%M:%S")
    if isinstance(value, _dt.date):
        return value.strftime("%d.%m.%Y")
    return str(value).strip()


def _normalize(rows: list[list[str]]) -> Table:
    """Обрезать пустые хвосты строк/столбцов и выровнять ширину."""
    rows = [[c.strip() for c in r] for r in rows]
    while rows and not any(rows[-1]):
        rows.pop()
    if not rows:
        return []
    width = max((max((i for i, c in enumerate(r) if c), default=-1) + 1) for r in rows)
    width = max(width, 1)
    return [(r + [""] * width)[:width] for r in rows]


def load_table_from_xlsx(path: str | Path, sheet_name: str | None = None) -> Table:
    from openpyxl import load_workbook

    try:
        wb = load_workbook(str(path), data_only=True, read_only=True)
    except Exception as exc:  # noqa: BLE001
        raise TableImportError(f"Не удалось открыть Excel-файл: {exc}") from exc
    try:
        if sheet_name is None:
            ws = wb.active
        elif sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            raise TableImportError(
                f"Лист «{sheet_name}» не найден. Доступны: {', '.join(wb.sheetnames)}"
            )
        rows = [[_cell_to_str(c) for c in row] for row in ws.iter_rows(values_only=True)]
    finally:
        wb.close()
    return _normalize(rows)


def _decode(data: bytes) -> str:
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError:
        return data.decode("cp1251", errors="replace")


def _detect_delimiter(sample: str) -> str:
    lines = [ln for ln in sample.splitlines() if ln.strip()][:20]
    best, best_score = ",", -1
    for d in (";", ",", "\t"):
        counts = [ln.count(d) for ln in lines]
        if not counts or counts[0] == 0:
            continue
        consistent = sum(1 for c in counts if c == counts[0])
        score = consistent * 100 + counts[0]
        if score > best_score:
            best, best_score = d, score
    return best


def _parse_delimited(text: str, delimiter: str | None = None) -> Table:
    delim = delimiter or _detect_delimiter(text)
    reader = csv.reader(io.StringIO(text), delimiter=delim)
    return _normalize([list(r) for r in reader])


def load_table_from_csv(path: str | Path) -> Table:
    try:
        data = Path(path).read_bytes()
    except OSError as exc:
        raise TableImportError(f"Не удалось прочитать CSV-файл: {exc}") from exc
    return _parse_delimited(_decode(data))


_GS_ID_RE = re.compile(r"/spreadsheets/d/([A-Za-z0-9_-]+)")
_GS_GID_RE = re.compile(r"[#&?]gid=(\d+)")


def build_google_sheets_export_url(url: str) -> str:
    m = _GS_ID_RE.search(url)
    if not m:
        raise TableImportError("Не похоже на ссылку Google Таблиц (нет /spreadsheets/d/<id>).")
    g = _GS_GID_RE.search(url)
    gid = g.group(1) if g else "0"
    return f"https://docs.google.com/spreadsheets/d/{m.group(1)}/export?format=csv&gid={gid}"


def _default_fetch(url: str, timeout: float) -> tuple[bytes, str]:
    req = urllib.request.Request(url, headers={"User-Agent": "GostGUAP-Report/1.0"})
    with safe_urlopen(req, timeout=timeout, allow_local=False) as resp:
        return resp.read(), resp.headers.get("Content-Type", "")


def load_table_from_google_sheets(
    url: str,
    timeout: float = 15.0,
    fetch: Callable[[str, float], tuple[bytes, str]] | None = None,
) -> Table:
    export_url = build_google_sheets_export_url(url)
    access_msg = (
        "Нет доступа к таблице. Откройте доступ «Все, у кого есть ссылка — читатель» "
        "и повторите."
    )
    try:
        data, ctype = (fetch or _default_fetch)(export_url, timeout)
    except UnsafeURLError as exc:
        raise TableImportError(f"Заблокирован небезопасный URL: {exc}") from exc
    except urllib.error.HTTPError as exc:
        if exc.code in (401, 403, 404):
            raise TableImportError(access_msg) from exc
        raise TableImportError(f"Google Таблицы вернули ошибку HTTP {exc.code}.") from exc
    except (urllib.error.URLError, TimeoutError, OSError) as exc:
        raise TableImportError(f"Не удалось загрузить таблицу (сеть/таймаут): {exc}") from exc
    if "text/html" in ctype.lower() or data.lstrip()[:15].lower().startswith(b"<!doctype html"):
        raise TableImportError(access_msg)
    return _parse_delimited(_decode(data), delimiter=",")


def load_table_from_clipboard_text(text: str) -> Table:
    text = text.replace("\r\n", "\n").replace("\r", "\n").strip("\n")
    if not text.strip():
        return []
    if "\t" in text:
        return _parse_delimited(text, delimiter="\t")
    lines = [ln for ln in text.split("\n") if ln.strip()]
    if all(re.search(r"\S {2,}\S", ln) for ln in lines):
        return _normalize([re.split(r" {2,}", ln.strip()) for ln in lines])
    if len(lines) > 1 and any(d in lines[0] for d in (";", ",")):
        return _parse_delimited(text)
    return _normalize([[ln.strip()] for ln in lines])
