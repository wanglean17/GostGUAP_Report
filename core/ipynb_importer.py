"""Импорт Jupyter Notebook (.ipynb) в ГОСТ-разметку Markdown (без PySide6).

Поддерживает nbformat 3 и 4, безопасный разбор JSON с лимитом размера,
конвертацию HTML-таблиц pandas (stdlib ``html.parser``), извлечение
base64 PNG/JPEG графиков с проверкой через Pillow.
"""

from __future__ import annotations

import base64
import binascii
import hashlib
import io
import json
import re
from dataclasses import dataclass, field
from html.parser import HTMLParser
from pathlib import Path
from typing import Any

from PIL import Image, UnidentifiedImageError

from core.paths import get_data_path

MAX_IPYNB_BYTES = 25 * 1024 * 1024  # 25 МБ
MAX_IMAGE_BYTES = 10 * 1024 * 1024  # 10 МБ на один график
MAX_TEXT_OUTPUT_CHARS = 2500

DEFAULT_IMPORTED_IMAGES_DIR = get_data_path("imported_images")

_LEADING_HEADING_RE = re.compile(r"^(#{1,6})\s+(.*)$")


@dataclass
class IpynbImportOptions:
    include_text_outputs: bool = True
    include_images: bool = True
    include_html_tables: bool = True
    max_text_output_chars: int = MAX_TEXT_OUTPUT_CHARS


@dataclass
class IpynbImportResult:
    markdown: str
    image_paths: dict[str, str] = field(default_factory=dict)  # slot_caption -> saved path
    code_cells_count: int = 0
    markdown_cells_count: int = 0
    tables_count: int = 0
    images_count: int = 0
    warnings: list[str] = field(default_factory=list)
    language: str = "python"


class _HtmlTableParser(HTMLParser):
    """Извлекает простые таблицы (``<table><tr><th>/<td>``) из HTML-вывода pandas."""

    def __init__(self) -> None:
        super().__init__()
        self.tables: list[list[list[str]]] = []
        self._table_depth = 0
        self._current_table: list[list[str]] = []
        self._current_row: list[str] | None = None
        self._current_cell: list[str] | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        if t == "table":
            self._table_depth += 1
            if self._table_depth == 1:
                self._current_table = []
        elif self._table_depth == 1 and t == "tr":
            self._current_row = []
        elif self._table_depth == 1 and t in ("td", "th") and self._current_row is not None:
            self._current_cell = []

    def handle_data(self, data: str) -> None:
        if self._current_cell is not None:
            self._current_cell.append(data)

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if self._table_depth == 1 and t in ("td", "th") and self._current_cell is not None:
            cell_text = " ".join("".join(self._current_cell).split())
            if self._current_row is not None:
                self._current_row.append(cell_text)
            self._current_cell = None
        elif self._table_depth == 1 and t == "tr" and self._current_row is not None:
            if any(c for c in self._current_row):
                self._current_table.append(self._current_row)
            self._current_row = None
        elif t == "table":
            if self._table_depth == 1 and self._current_table:
                self.tables.append(self._current_table)
                self._current_table = []
            self._table_depth = max(0, self._table_depth - 1)


def _join_source(source: Any) -> str:
    if isinstance(source, list):
        return "".join(str(x) for x in source)
    if isinstance(source, str):
        return source
    return ""


def _html_table_to_markdown(html_text: str) -> list[str]:
    """Преобразовать HTML-таблицы (pandas DataFrame) в список Markdown-таблиц."""
    if "<table" not in html_text.lower():
        return []
    parser = _HtmlTableParser()
    try:
        parser.feed(html_text)
    except Exception:
        return []

    md_tables: list[str] = []
    for rows in parser.tables:
        if not rows:
            continue
        col_count = max(len(r) for r in rows)
        if col_count == 0:
            continue
        norm_rows = [
            [c.replace("|", "\\|") for c in (r + [""] * (col_count - len(r)))]
            for r in rows
        ]
        header = norm_rows[0]
        sep = ["---"] * col_count
        lines = [
            "| " + " | ".join(header) + " |",
            "| " + " | ".join(sep) + " |",
        ]
        for body_row in norm_rows[1:]:
            lines.append("| " + " | ".join(body_row) + " |")
        md_tables.append("\n".join(lines))
    return md_tables


def _map_markdown_headings(text: str) -> str:
    """Аккуратно сместить заголовки Markdown-ячейки под структуру ГОСТ (## / ### / ####)."""
    lines = text.splitlines()
    out: list[str] = []
    in_fence = False
    for line in lines:
        stripped = line.lstrip()
        if stripped.startswith(("```", "~~~")):
            in_fence = not in_fence
            out.append(line)
            continue
        if in_fence:
            out.append(line)
            continue
        m = _LEADING_HEADING_RE.match(line)
        if m:
            hashes, rest = m.group(1), m.group(2).strip()
            level = len(hashes)
            # # Title -> ## Title, ## Sub -> ### Sub, ###+ Item -> #### Item
            target_level = min(4, max(2, level + 1)) if level <= 2 else 4
            out.append(f"{'#' * target_level} {rest}")
        else:
            out.append(line)
    return "\n".join(out).strip()


def _detect_language(nb: dict[str, Any]) -> str:
    meta = nb.get("metadata")
    if isinstance(meta, dict):
        ks = meta.get("kernelspec")
        if isinstance(ks, dict):
            lang = str(ks.get("language") or "").strip().lower()
            if lang and re.fullmatch(r"[a-z0-9_+-]+", lang):
                return lang
        lang_info = meta.get("language_info")
        if isinstance(lang_info, dict):
            lang = str(lang_info.get("name") or "").strip().lower()
            if lang and re.fullmatch(r"[a-z0-9_+-]+", lang):
                return lang
    return "python"


def _extract_cells(nb: dict[str, Any]) -> list[dict[str, Any]]:
    nbformat_major = int(nb.get("nbformat", 4) or 4)
    if nbformat_major <= 3:
        worksheets = nb.get("worksheets")
        if isinstance(worksheets, list):
            collected: list[dict[str, Any]] = []
            for ws in worksheets:
                if isinstance(ws, dict) and isinstance(ws.get("cells"), list):
                    collected.extend(c for c in ws["cells"] if isinstance(c, dict))
            return collected
    cells = nb.get("cells")
    if isinstance(cells, list):
        return [c for c in cells if isinstance(c, dict)]
    return []


def _save_base64_image(
    b64_data: Any,
    mime_type: str,
    images_dir: Path,
    stem_prefix: str,
) -> Path | None:
    raw_b64 = _join_source(b64_data).strip()
    if not raw_b64:
        return None
    try:
        img_bytes = base64.b64decode(raw_b64, validate=False)
    except (binascii.Error, ValueError):
        return None
    if not img_bytes or len(img_bytes) > MAX_IMAGE_BYTES:
        return None
    try:
        with Image.open(io.BytesIO(img_bytes)) as img:
            img.verify()
        with Image.open(io.BytesIO(img_bytes)) as img:
            fmt = (img.format or "PNG").upper()
            ext = ".jpg" if fmt in ("JPEG", "JPG") or "jpeg" in mime_type else ".png"
    except (UnidentifiedImageError, OSError, ValueError):
        return None

    images_dir.mkdir(parents=True, exist_ok=True)
    digest = hashlib.sha256(img_bytes).hexdigest()[:10]
    safe_prefix = re.sub(r"[^A-Za-z0-9_-]+", "_", stem_prefix).strip("_") or "ipynb"
    out_path = images_dir / f"{safe_prefix}_{digest}{ext}"
    if not out_path.exists():
        out_path.write_bytes(img_bytes)
    return out_path


def _extract_image_from_data(
    data: dict[str, Any],
    images_dir: Path,
    stem_prefix: str,
) -> Path | None:
    for mime in ("image/png", "image/jpeg"):
        if mime in data:
            saved = _save_base64_image(data[mime], mime, images_dir, stem_prefix)
            if saved is not None:
                return saved
    return None


def import_ipynb_data(
    raw_notebook: dict[str, Any],
    *,
    options: IpynbImportOptions | None = None,
    images_dir: Path | str = DEFAULT_IMPORTED_IMAGES_DIR,
    source_stem: str = "notebook",
) -> IpynbImportResult:
    """Преобразовать разобранный JSON ``.ipynb`` в Markdown ГОСТ и извлечь графики."""
    if not isinstance(raw_notebook, dict):
        raise ValueError("Файл .ipynb должен содержать корневой JSON-объект.")
    cells = _extract_cells(raw_notebook)
    if not cells:
        raise ValueError("В ноутбуке .ipynb не найдено ни одной ячейки (cells).")

    opts = options or IpynbImportOptions()
    out_dir = Path(images_dir)
    lang = _detect_language(raw_notebook)
    parts: list[str] = []
    image_paths: dict[str, str] = {}
    warnings: list[str] = []
    code_idx = 0
    md_idx = 0
    table_idx = 0
    img_idx = 0

    for cell_num, cell in enumerate(cells, start=1):
        ctype = str(cell.get("cell_type") or "").strip().lower()
        if ctype == "markdown":
            src = _join_source(cell.get("source")).strip()
            if not src:
                continue
            md_idx += 1
            parts.append(_map_markdown_headings(src))
            continue

        if ctype == "heading":
            # Поддержка nbformat v3 heading-ячеек
            src = _join_source(cell.get("source")).strip()
            if not src:
                continue
            lvl = int(cell.get("level", 1) or 1)
            target_lvl = min(4, max(2, lvl + 1)) if lvl <= 2 else 4
            md_idx += 1
            parts.append(f"{'#' * target_lvl} {src}")
            continue

        if ctype != "code":
            continue

        src = _join_source(cell.get("source") if "source" in cell else cell.get("input"))
        src = src.rstrip()
        if src:
            code_idx += 1
            caption = f"Листинг – Фрагмент кода {code_idx}"
            fence = "````" if "```" in src else "```"
            parts.append(f"{caption}\n{fence}{lang}\n{src}\n{fence}")

        outputs = cell.get("outputs")
        if not isinstance(outputs, list):
            continue

        for out in outputs:
            if not isinstance(out, dict):
                continue
            otype = str(out.get("output_type") or "").strip().lower()

            if otype == "stream" and opts.include_text_outputs:
                txt = _join_source(out.get("text")).strip()
                if txt:
                    if len(txt) > opts.max_text_output_chars:
                        txt = txt[: opts.max_text_output_chars].rstrip() + "\n... [вывод усечён]"
                    parts.append(f"Результат выполнения кода:\n```text\n{txt}\n```")
                continue

            if otype in ("execute_result", "display_data"):
                data = out.get("data")
                if not isinstance(data, dict):
                    # nbformat v3 fallback
                    data = {}
                    for k in ("image/png", "image/jpeg", "text/html", "text/plain"):
                        if k in out:
                            data[k] = out[k]

                # 1. Изображение
                if opts.include_images and ("image/png" in data or "image/jpeg" in data):
                    saved = _extract_image_from_data(
                        data, out_dir, f"{source_stem}_cell{cell_num}"
                    )
                    if saved is not None:
                        img_idx += 1
                        label = f"Рисунок из ячейки {cell_num}"
                        if label in image_paths:
                            label = f"Рисунок из ячейки {cell_num} ({img_idx})"
                        image_paths[label] = str(saved)
                        parts.append(f"[ВСТАВИТЬ СКРИНШОТ: {label}]")
                    else:
                        warnings.append(f"Ячейка {cell_num}: не удалось декодировать встроенное изображение.")

                # 2. HTML-таблица pandas
                has_html_table = False
                if opts.include_html_tables and "text/html" in data:
                    html_src = _join_source(data["text/html"])
                    md_tables = _html_table_to_markdown(html_src)
                    for tbl_md in md_tables:
                        has_html_table = True
                        table_idx += 1
                        parts.append(f"Таблица – Результат ячейки {cell_num}\n\n{tbl_md}")

                # 3. Текстовый вывод (если нет HTML-таблицы)
                if opts.include_text_outputs and not has_html_table and "text/plain" in data:
                    txt = _join_source(data["text/plain"]).strip()
                    # Пропускаем бесполезные repr объектов matplotlib вроде <Figure size ...>
                    if txt and not (txt.startswith("<") and "Figure" in txt):
                        if len(txt) > opts.max_text_output_chars:
                            txt = txt[: opts.max_text_output_chars].rstrip() + "\n... [вывод усечён]"
                        parts.append(f"Результат выполнения:\n```text\n{txt}\n```")

    markdown = "\n\n".join(p for p in parts if p.strip()).strip()
    if markdown:
        markdown += "\n"
    return IpynbImportResult(
        markdown=markdown,
        image_paths=image_paths,
        code_cells_count=code_idx,
        markdown_cells_count=md_idx,
        tables_count=table_idx,
        images_count=img_idx,
        warnings=warnings,
        language=lang,
    )


def import_ipynb_file(
    path: Path | str,
    *,
    options: IpynbImportOptions | None = None,
    images_dir: Path | str = DEFAULT_IMPORTED_IMAGES_DIR,
) -> IpynbImportResult:
    """Прочитать и импортировать файл ``.ipynb`` с проверкой лимита размера."""
    file_path = Path(path)
    if not file_path.is_file():
        raise FileNotFoundError(f"Файл не найден: {file_path}")
    size = file_path.stat().st_size
    if size > MAX_IPYNB_BYTES:
        raise ValueError(
            f"Файл .ipynb слишком большой ({size // (1024 * 1024)} МБ; лимит {MAX_IPYNB_BYTES // (1024 * 1024)} МБ)."
        )
    try:
        raw = json.loads(file_path.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, UnicodeDecodeError) as exc:
        raise ValueError(f"Некорректный JSON в файле .ipynb: {exc}") from exc
    return import_ipynb_data(
        raw,
        options=options,
        images_dir=images_dir,
        source_stem=file_path.stem,
    )
