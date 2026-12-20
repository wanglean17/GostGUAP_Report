"""Автономный офлайн PDF-экстрактор методичек и конвертер PDF -> DOCX.

Модуль не зависит от PySide6 и полностью работает без интернета и без OCR.

Движок конвертации ``PDF -> DOCX``:
- Основной движок: ``pdf2docx`` (устанавливается на Python 3.15 + PyMuPDF 1.28.x
  без даунгрейда ``pymupdf``).
- Резервный (нативный) движок: прямой перенос структуры документа средствами
  ``PyMuPDF`` (``pymupdf``) + ``python-docx`` (абзацы, заголовки, начертания,
  таблицы ``page.find_tables()``, встроенные изображения и сканы), автоматически
  задействуется, если ``pdf2docx`` недоступен или завершился ошибкой.
"""

from __future__ import annotations

from dataclasses import dataclass, field
import hashlib
import io
from pathlib import Path
import re
from statistics import median
from typing import Any, Callable, Sequence

from docx import Document as DocxDocument
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt


SCAN_PAGE_MIN_CHARS = 30
HEADER_FOOTER_MARGIN_RATIO = 0.07
MIN_IMAGE_DIMENSION_PX = 32
DEFAULT_SCAN_RENDER_DPI = 200

ProgressCallback = Callable[[int, int, str], None]

# Частые русские и заимствованные дефисные префиксы, в которых дефис на переносе
# является частью орфографии слова, а не искусственным разрывом переноса.
_HYPHEN_KEEP_PREFIXES: frozenset[str] = frozenset(
    {
        "по",
        "во",
        "в",
        "из",
        "кое",
        "веб",
        "онлайн",
        "офлайн",
        "оффлайн",
        "интернет",
        "мини",
        "макси",
        "микро",
        "макро",
        "супер",
        "гипер",
        "ультра",
        "экстра",
        "авто",
        "видео",
        "аудио",
        "радио",
        "фото",
        "теле",
        "кибер",
        "медиа",
        "мульти",
        "псевдо",
        "квази",
        "полу",
        "пол",
        "экс",
        "вице",
        "контр",
        "анти",
        "кросс",
        "клиент",
        "сервер",
        "блок",
        "бизнес",
        "тест",
        "топ",
    }
)

_HYPHEN_KEEP_SUFFIXES: frozenset[str] = frozenset(
    {"то", "либо", "нибудь", "таки", "ка", "де", "с"}
)

_ISOLATED_PAGE_NUM_RE = re.compile(
    r"^\s*(?:[-–—]\s*)?(?:(?:стр\.?|с\.?|page|p\.?)\s*)?\d{1,4}"
    r"(?:\s*/\s*\d{1,4})?(?:\s*[-–—])?\s*$",
    re.IGNORECASE,
)

_BULLET_LINE_RE = re.compile(r"^\s*(?:[•▪◦●■□‣⁃]|[-–—]\s+|\*\s+)(.*)$")
_ORDERED_LINE_RE = re.compile(r"^\s*(\d{1,3}[.)]|[а-яa-z]\))\s+(.*)$", re.IGNORECASE)
_TRAILING_HYPHEN_WORD_RE = re.compile(r"([A-Za-zА-Яа-яЁё]{2,})[-\u00ad]$")
_LEADING_WORD_RE = re.compile(r"^([a-zа-яё]+)")


def _import_pymupdf() -> Any:
    """Импортировать PyMuPDF без deprecation-предупреждения."""
    try:
        import pymupdf  # type: ignore[import-not-found]

        return pymupdf
    except ImportError:
        try:
            import fitz  # type: ignore[import-not-found]

            return fitz
        except ImportError as exc:
            raise RuntimeError("Пакет PyMuPDF (pymupdf) не установлен.") from exc


def _import_pdf2docx_converter() -> Any | None:
    """Вернуть класс ``pdf2docx.Converter`` либо ``None``, если пакет не установлен."""
    try:
        from pdf2docx import Converter  # type: ignore[import-not-found]

        return Converter
    except Exception:  # noqa: BLE001
        return None


def is_pdf2docx_available() -> bool:
    """Проверить доступность пакета ``pdf2docx`` в текущем окружении."""
    return _import_pdf2docx_converter() is not None


@dataclass
class ExtractedImage:
    """Встроенное растровое изображение, извлечённое из PDF."""

    index: int
    page_number: int  # 1-based
    width: int
    height: int
    filename: str
    png_bytes: bytes
    sha256: str


@dataclass
class PdfMarkdownResult:
    """Результат извлечения Markdown, таблиц и изображений из PDF."""

    markdown: str
    images: list[ExtractedImage] = field(default_factory=list)
    total_pages: int = 0
    processed_pages: list[int] = field(default_factory=list)  # 1-based
    scan_pages: list[int] = field(default_factory=list)  # 1-based
    tables_count: int = 0
    warnings: list[str] = field(default_factory=list)


@dataclass
class PdfDocxResult:
    """Результат конвертации PDF -> DOCX."""

    docx_path: Path
    total_pages: int = 0
    processed_pages: list[int] = field(default_factory=list)  # 1-based
    scan_pages: list[int] = field(default_factory=list)  # 1-based
    engine: str = "pdf2docx"  # "pdf2docx" | "pymupdf_native"
    warnings: list[str] = field(default_factory=list)


def get_pdf_page_count(pdf_path: Path | str) -> int:
    """Вернуть количество страниц PDF-файла."""
    p = Path(pdf_path)
    if not p.is_file():
        raise FileNotFoundError(f"PDF-файл не найден: {p}")
    fitz = _import_pymupdf()
    with fitz.open(str(p)) as doc:
        return int(len(doc))


def parse_page_range(spec: str, total_pages: int) -> list[int]:
    """Разобрать диапазон страниц вида ``'1-3, 14, 20-22'`` в отсортированный 0-based список.

    Пустая строка означает все страницы документа.
    Обратные диапазоны (например, ``'5-3'``) и дубликаты нормализуются.
    При синтаксической ошибке или выходе за границы ``1..total_pages``
    выбрасывается ``ValueError`` с понятным описанием.
    """
    if total_pages <= 0:
        raise ValueError("В PDF-документе нет страниц.")

    raw = (spec or "").strip()
    if not raw:
        return list(range(total_pages))

    normalized = raw.replace(";", ",").replace("–", "-").replace("—", "-")
    parts = [part.strip() for part in normalized.split(",")]
    if any(part == "" for part in parts):
        raise ValueError(
            "Некорректный формат диапазона страниц: обнаружена пустая часть рядом с запятой."
        )

    pages: set[int] = set()
    for part in parts:
        if "-" in part:
            bounds = [b.strip() for b in part.split("-")]
            if len(bounds) != 2 or not bounds[0].isdigit() or not bounds[1].isdigit():
                raise ValueError(
                    f"Некорректный диапазон страниц «{part}». "
                    "Используйте формат вроде «1-3, 14, 20-22»."
                )
            start = int(bounds[0])
            end = int(bounds[1])
            if start < 1 or end < 1 or start > total_pages or end > total_pages:
                raise ValueError(
                    f"Диапазон «{part}» выходит за пределы документа (всего страниц: {total_pages})."
                )
            if start > end:
                start, end = end, start
            for page_num in range(start, end + 1):
                pages.add(page_num - 1)
        else:
            if not part.isdigit():
                raise ValueError(
                    f"Некорректный номер страницы «{part}». "
                    "Ожидается целое число или диапазон вида «1-3»."
                )
            page_num = int(part)
            if page_num < 1 or page_num > total_pages:
                raise ValueError(
                    f"Страница {page_num} выходит за пределы документа (всего страниц: {total_pages})."
                )
            pages.add(page_num - 1)

    if not pages:
        raise ValueError("Не выбрано ни одной страницы.")
    return sorted(pages)


def _resolve_pages(
    pages: str | Sequence[int] | None,
    total_pages: int,
) -> list[int]:
    """Привести параметр ``pages`` к валидному 0-based списку индексов."""
    if pages is None:
        return list(range(total_pages))
    if isinstance(pages, str):
        return parse_page_range(pages, total_pages)
    indices: set[int] = set()
    for idx in pages:
        i = int(idx)
        if i < 0 or i >= total_pages:
            raise ValueError(
                f"Индекс страницы {i + 1} выходит за пределы документа (всего страниц: {total_pages})."
            )
        indices.add(i)
    if not indices:
        raise ValueError("Не выбрано ни одной страницы.")
    return sorted(indices)


_NBSP_RE = re.compile(r"[\u00a0\u2009\u202f\u2007]")


def _normalize_pdf_text(text: str) -> str:
    """Заменить неразрывные пробелы и мягкие переносы PDF на обычные символы."""
    return _NBSP_RE.sub(" ", text).replace("\u00ad", "-")


def _get_page_text_dict(page: Any, fitz: Any) -> dict[str, Any]:
    """Получить структуру текста страницы без авто-удаления дефисов PyMuPDF."""
    flags = getattr(fitz, "TEXTFLAGS_DICT", 0)
    dehyph = getattr(fitz, "TEXT_DEHYPHENATE", 0)
    if flags and dehyph:
        flags = flags & ~dehyph
        return page.get_text("dict", flags=flags)
    return page.get_text("dict")


def _is_scan_page(page: Any) -> bool:
    """Определить, является ли страница сканом (практически без текстового слоя)."""
    text = page.get_text("text") or ""
    non_ws = re.sub(r"\s+", "", text)
    return len(non_ws) < SCAN_PAGE_MIN_CHARS


def _is_header_or_footer_block(
    bbox: tuple[float, float, float, float],
    text: str,
    page_height: float,
    line_count: int,
) -> bool:
    """Определить, является ли текстовый блок колонтитулом или номером страницы."""
    if page_height <= 0:
        return False
    _, y0, _, y1 = bbox
    top_limit = page_height * HEADER_FOOTER_MARGIN_RATIO
    bottom_limit = page_height * (1.0 - HEADER_FOOTER_MARGIN_RATIO)

    if y1 <= top_limit * 1.15:
        return True
    if y0 >= page_height - top_limit * 1.15:
        return True

    # Короткий (1-2 строки) блок, начинающийся в верхних 7% или заканчивающийся в нижних 7%
    if line_count <= 2:
        if y0 <= top_limit and y1 <= page_height * 0.095:
            return True
        if y1 >= bottom_limit and y0 >= page_height * 0.905:
            return True

    # Изолированный номер страницы в расширенной зоне колонтитулов (12%)
    stripped = text.strip()
    if stripped and _ISOLATED_PAGE_NUM_RE.match(stripped):
        if y1 <= page_height * 0.12 or y0 >= page_height * 0.88:
            return True

    return False


def _rect_inside_any(
    bbox: tuple[float, float, float, float],
    table_rects: list[tuple[float, float, float, float]],
    pad: float = 2.0,
) -> bool:
    """Проверить, попадает ли строка/блок внутрь bounding box любой таблицы."""
    x0, y0, x1, y1 = bbox
    cx = (x0 + x1) * 0.5
    cy = (y0 + y1) * 0.5
    area = max(1e-6, (x1 - x0) * (y1 - y0))

    for tx0, ty0, tx1, ty1 in table_rects:
        if (tx0 - pad) <= cx <= (tx1 + pad) and (ty0 - pad) <= cy <= (ty1 + pad):
            return True
        ix0 = max(x0, tx0 - pad)
        iy0 = max(y0, ty0 - pad)
        ix1 = min(x1, tx1 + pad)
        iy1 = min(y1, ty1 + pad)
        if ix1 > ix0 and iy1 > iy0:
            inter = (ix1 - ix0) * (iy1 - iy0)
            if inter / area >= 0.45:
                return True
    return False


def _clean_table_cell(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).replace("\r\n", "\n").replace("\r", "\n")
    lines = [ln.strip() for ln in text.split("\n") if ln.strip()]
    joined = join_wrapped_lines(lines) if lines else ""
    return joined.replace("|", "\\|").strip()


def _format_markdown_table(rows: list[list[Any]]) -> str:
    """Преобразовать матрицу ячеек таблицы в аккуратную Markdown-таблицу."""
    cleaned_rows: list[list[str]] = []
    max_cols = 0
    for row in rows:
        cleaned = [_clean_table_cell(cell) for cell in row]
        if any(cleaned):
            cleaned_rows.append(cleaned)
            max_cols = max(max_cols, len(cleaned))

    if not cleaned_rows or max_cols == 0:
        return ""
    # Игнорируем вырожденную рамку 1x1 (часто используется как декоративный блок)
    if len(cleaned_rows) == 1 and max_cols == 1:
        return ""

    padded = [r + [""] * (max_cols - len(r)) for r in cleaned_rows]
    header = padded[0]
    sep = ["---"] * max_cols
    lines = [
        "| " + " | ".join(header) + " |",
        "| " + " | ".join(sep) + " |",
    ]
    for r in padded[1:]:
        lines.append("| " + " | ".join(r) + " |")
    return "\n".join(lines)


def _should_merge_hyphen(prev_line: str, next_line: str) -> tuple[bool, bool]:
    """Определить, как склеивать перенос с дефисом на стыке двух строк.

    Возвращает кортеж ``(is_hyphen_break, keep_hyphen)``:
    - ``(True, False)`` -> склеить без дефиса (``алго-`` + ``ритм`` -> ``алгоритм``);
    - ``(True, True)`` -> склеить с сохранением дефиса (``веб-`` + ``приложение`` -> ``веб-приложение``);
    - ``(False, False)`` -> обычный стык строк (через пробел).
    """
    prev = prev_line.rstrip()
    nxt = next_line.lstrip()
    if not prev or not nxt:
        return False, False

    if not prev.endswith(("-", "\u00ad")):
        return False, False

    # Если перед дефисом пробел или ещё один дефис — это тире, не перенос
    if len(prev) >= 2 and (prev[-2].isspace() or prev[-2] in "-–—\u00ad"):
        return False, False

    # Следующая строка не должна начинаться с элемента списка или заглавной буквы
    if _BULLET_LINE_RE.match(nxt) or _ORDERED_LINE_RE.match(nxt):
        return False, False
    if not nxt[0].islower():
        return False, False

    m_prev = _TRAILING_HYPHEN_WORD_RE.search(prev)
    if not m_prev:
        return False, False

    prefix_word = m_prev.group(1).lower()
    m_next = _LEADING_WORD_RE.match(nxt)
    next_word = m_next.group(1).lower() if m_next else ""

    if prefix_word in _HYPHEN_KEEP_PREFIXES or next_word in _HYPHEN_KEEP_SUFFIXES:
        return True, True

    return True, False


def _is_list_start(line: str) -> bool:
    s = line.lstrip()
    return bool(_BULLET_LINE_RE.match(s) or _ORDERED_LINE_RE.match(s))


def _normalize_list_line(line: str) -> str:
    s = line.strip()
    m_bullet = _BULLET_LINE_RE.match(s)
    if m_bullet:
        body = m_bullet.group(1).strip()
        return f"- {body}" if body else "-"
    return s


def join_wrapped_lines(lines: Sequence[str]) -> str:
    """Склеить перенесённые строки одного абзаца, сохраняя списки и дефисные слова."""
    cleaned = [ln.strip() for ln in lines if ln and ln.strip()]
    if not cleaned:
        return ""

    out_lines: list[str] = [_normalize_list_line(cleaned[0])]
    for nxt in cleaned[1:]:
        if _is_list_start(nxt):
            out_lines.append(_normalize_list_line(nxt))
            continue

        prev = out_lines[-1]
        is_hyphen, keep_hyphen = _should_merge_hyphen(prev, nxt)
        if is_hyphen:
            if keep_hyphen:
                out_lines[-1] = prev[:-1] + "-" + nxt
            else:
                out_lines[-1] = prev[:-1] + nxt
        else:
            out_lines[-1] = prev + " " + nxt

    return "\n".join(out_lines)


def _compute_body_font_size(doc: Any, page_indices: Sequence[int]) -> float:
    """Оценить базовый (медианный) размер шрифта основного текста документа."""
    samples: list[float] = []
    for idx in page_indices:
        page = doc.load_page(idx)
        page_h = float(page.rect.height)
        page_dict = _get_page_text_dict(page, _import_pymupdf())
        for block in page_dict.get("blocks", []):
            if block.get("type") != 0:
                continue
            bbox = tuple(block.get("bbox", (0, 0, 0, 0)))
            lines = block.get("lines", [])
            block_text = " ".join(
                "".join(sp.get("text", "") for sp in ln.get("spans", []))
                for ln in lines
            )
            if _is_header_or_footer_block(bbox, block_text, page_h, len(lines)):
                continue
            for ln in lines:
                for sp in ln.get("spans", []):
                    t = (sp.get("text") or "").strip()
                    sz = float(sp.get("size") or 0.0)
                    if t and sz >= 6.0:
                        weight = min(20, max(1, len(t) // 5))
                        samples.extend([round(sz, 1)] * weight)
    if not samples:
        return 12.0
    return float(median(samples))


def _extract_image_as_png(doc: Any, fitz: Any, xref: int) -> tuple[bytes, int, int] | None:
    """Извлечь растровое изображение по ``xref`` в PNG-байты."""
    try:
        info = doc.extract_image(xref)
    except Exception:  # noqa: BLE001
        return None
    if not info or not info.get("image"):
        return None

    width = int(info.get("width") or 0)
    height = int(info.get("height") or 0)
    if width < MIN_IMAGE_DIMENSION_PX or height < MIN_IMAGE_DIMENSION_PX:
        return None

    ext = str(info.get("ext") or "").lower()
    raw_bytes = bytes(info["image"])
    smask = int(info.get("smask") or 0)

    if ext == "png" and smask == 0:
        return raw_bytes, width, height

    try:
        pix = fitz.Pixmap(doc, xref)
        if smask > 0:
            mask = fitz.Pixmap(doc, smask)
            pix = fitz.Pixmap(pix, mask)
        if pix.n - pix.alpha >= 4:  # CMYK -> RGB
            pix = fitz.Pixmap(fitz.csRGB, pix)
        png_bytes = bytes(pix.tobytes("png"))
        return png_bytes, int(pix.width), int(pix.height)
    except Exception:  # noqa: BLE001
        if ext == "png":
            return raw_bytes, width, height
        return None


def _extract_page_tables(page: Any) -> list[tuple[tuple[float, float, float, float], list[list[Any]], str]]:
    """Извлечь таблицы со страницы через ``page.find_tables()``."""
    results: list[tuple[tuple[float, float, float, float], list[list[Any]], str]] = []
    if not hasattr(page, "find_tables"):
        return results
    try:
        finder = page.find_tables()
    except Exception:  # noqa: BLE001
        return results

    tables = getattr(finder, "tables", None) or []
    for tbl in tables:
        try:
            rows = tbl.extract()
        except Exception:  # noqa: BLE001
            continue
        if not rows:
            continue
        md = _format_markdown_table(rows)
        if not md:
            continue
        bbox = tuple(float(v) for v in tbl.bbox)
        results.append((bbox, rows, md))
    return results


def _classify_heading_level(
    text: str,
    max_font_size: float,
    is_bold: bool,
    body_font_size: float,
    line_count: int,
) -> int:
    """Определить уровень заголовка (2 -> ``##``, 3 -> ``###``, 0 -> обычный абзац)."""
    clean = text.strip()
    if not clean or len(clean) > 150 or line_count > 2:
        return 0
    if _is_list_start(clean):
        return 0
    if clean.endswith((".", ",", ";", ":")):
        return 0
    if max_font_size >= body_font_size * 1.35:
        return 2
    if max_font_size >= body_font_size * 1.15:
        return 3
    if is_bold and max_font_size >= body_font_size * 1.05 and len(clean) <= 100:
        return 3
    return 0


def extract_pdf_to_markdown(
    pdf_path: Path | str,
    *,
    pages: str | Sequence[int] | None = None,
    strip_headers_footers: bool = True,
    extract_tables: bool = True,
    extract_images: bool = True,
    progress_callback: ProgressCallback | None = None,
) -> PdfMarkdownResult:
    """Извлечь очищенный Markdown, таблицы и встроенные изображения из PDF."""
    p = Path(pdf_path)
    if not p.is_file():
        raise FileNotFoundError(f"PDF-файл не найден: {p}")

    fitz = _import_pymupdf()
    with fitz.open(str(p)) as doc:
        total_pages = int(len(doc))
        page_indices = _resolve_pages(pages, total_pages)
        body_font_size = _compute_body_font_size(doc, page_indices)

        result = PdfMarkdownResult(
            markdown="",
            total_pages=total_pages,
            processed_pages=[i + 1 for i in page_indices],
        )

        seen_xrefs: set[int] = set()
        seen_hashes: set[str] = set()
        image_counter = 0
        page_sections: list[str] = []
        total_selected = len(page_indices)

        for step_idx, page_idx in enumerate(page_indices, 1):
            page_num = page_idx + 1
            if progress_callback is not None:
                progress_callback(
                    step_idx - 1,
                    total_selected,
                    f"Анализ страницы {page_num} ({step_idx}/{total_selected})...",
                )

            page = doc.load_page(page_idx)
            page_h = float(page.rect.height)

            if _is_scan_page(page):
                result.scan_pages.append(page_num)

            # 1. Таблицы
            table_items: list[tuple[tuple[float, float, float, float], list[list[Any]], str]] = []
            if extract_tables:
                table_items = _extract_page_tables(page)
                result.tables_count += len(table_items)
            table_rects = [bbox for bbox, _, _ in table_items]

            # Собираем элементы страницы с вертикальной позицией y0 для правильного порядка
            flow_items: list[tuple[float, float, str]] = []
            for bbox, _, md_table in table_items:
                flow_items.append((bbox[1], bbox[0], md_table))

            # 2. Текстовые блоки
            page_dict = _get_page_text_dict(page, fitz)
            for block in page_dict.get("blocks", []):
                if block.get("type") != 0:
                    continue
                bbox = tuple(float(v) for v in block.get("bbox", (0, 0, 0, 0)))
                raw_lines = block.get("lines", [])
                if not raw_lines:
                    continue

                full_block_text = " ".join(
                    "".join(sp.get("text", "") for sp in ln.get("spans", []))
                    for ln in raw_lines
                )
                if strip_headers_footers and _is_header_or_footer_block(
                    bbox, full_block_text, page_h, len(raw_lines)
                ):
                    continue

                kept_lines: list[str] = []
                max_font = 0.0
                bold_chars = 0
                total_chars = 0
                first_y0: float | None = None
                first_x0: float = bbox[0]

                for ln in raw_lines:
                    ln_bbox = tuple(float(v) for v in ln.get("bbox", bbox))
                    if table_rects and _rect_inside_any(ln_bbox, table_rects):
                        continue
                    ln_text_parts: list[str] = []
                    for sp in ln.get("spans", []):
                        txt = _normalize_pdf_text(sp.get("text") or "")
                        if not txt:
                            continue
                        ln_text_parts.append(txt)
                        stripped = txt.strip()
                        if stripped:
                            sz = float(sp.get("size") or 0.0)
                            if sz > max_font:
                                max_font = sz
                            flags = int(sp.get("flags") or 0)
                            font_name = str(sp.get("font") or "").lower()
                            is_span_bold = bool(flags & 16) or ("bold" in font_name)
                            total_chars += len(stripped)
                            if is_span_bold:
                                bold_chars += len(stripped)

                    ln_text = "".join(ln_text_parts).strip()
                    if ln_text:
                        if first_y0 is None:
                            first_y0 = ln_bbox[1]
                            first_x0 = ln_bbox[0]
                        kept_lines.append(ln_text)

                if not kept_lines:
                    continue

                merged = join_wrapped_lines(kept_lines)
                if not merged:
                    continue

                is_block_bold = total_chars > 0 and (bold_chars / total_chars) >= 0.7
                heading_lvl = _classify_heading_level(
                    merged,
                    max_font_size=max_font or body_font_size,
                    is_bold=is_block_bold,
                    body_font_size=body_font_size,
                    line_count=len(kept_lines),
                )
                if heading_lvl == 2:
                    rendered = f"## {merged}"
                elif heading_lvl == 3:
                    rendered = f"### {merged}"
                else:
                    rendered = merged

                flow_items.append((first_y0 if first_y0 is not None else bbox[1], first_x0, rendered))

            # 3. Встроенные изображения
            if extract_images:
                page_img_idx = 0
                for img_info in page.get_images(full=True):
                    xref = int(img_info[0])
                    if xref in seen_xrefs:
                        continue
                    extracted = _extract_image_as_png(doc, fitz, xref)
                    if extracted is None:
                        continue
                    png_bytes, width, height = extracted
                    digest = hashlib.sha256(png_bytes).hexdigest()
                    seen_xrefs.add(xref)
                    if digest in seen_hashes:
                        continue
                    seen_hashes.add(digest)

                    image_counter += 1
                    page_img_idx += 1
                    filename = f"page_{page_num:03d}_img_{page_img_idx:02d}.png"
                    result.images.append(
                        ExtractedImage(
                            index=image_counter,
                            page_number=page_num,
                            width=width,
                            height=height,
                            filename=filename,
                            png_bytes=png_bytes,
                            sha256=digest,
                        )
                    )

                    y_pos = page_h
                    x_pos = 0.0
                    try:
                        rects = page.get_image_rects(xref)
                        if rects:
                            y_pos = float(rects[0].y0)
                            x_pos = float(rects[0].x0)
                    except Exception:  # noqa: BLE001
                        pass

                    marker = (
                        f"![Изображение {image_counter} (стр. {page_num})]"
                        f"(images/{filename})"
                    )
                    flow_items.append((y_pos, x_pos, marker))

            flow_items.sort(key=lambda item: (round(item[0], 1), round(item[1], 1)))
            if flow_items:
                page_sections.append("\n\n".join(item[2] for item in flow_items))
            elif page_num in result.scan_pages:
                page_sections.append(
                    f"<!-- Страница {page_num}: текстовый слой отсутствует (скан) -->"
                )

            if progress_callback is not None:
                progress_callback(
                    step_idx,
                    total_selected,
                    f"Обработана страница {page_num} ({step_idx}/{total_selected})",
                )

        result.markdown = "\n\n".join(s for s in page_sections if s.strip()).strip()
        if result.scan_pages:
            pages_str = ", ".join(str(n) for n in result.scan_pages)
            result.warnings.append(
                f"Обнаружены страницы-сканы без текстового слоя (стр. {pages_str}). "
                "Вы можете сохранить их в PNG (200 DPI) для просмотра или отправки в мультимодальный ИИ."
            )
        return result


def render_scan_pages_to_png(
    pdf_path: Path | str,
    pages_1based: Sequence[int],
    output_dir: Path | str,
    *,
    dpi: int = DEFAULT_SCAN_RENDER_DPI,
) -> list[Path]:
    """Отрендерить указанные страницы (1-based) PDF в PNG-файлы заданного DPI."""
    p = Path(pdf_path)
    if not p.is_file():
        raise FileNotFoundError(f"PDF-файл не найден: {p}")

    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    fitz = _import_pymupdf()

    saved: list[Path] = []
    with fitz.open(str(p)) as doc:
        total = int(len(doc))
        for page_num in sorted(set(int(x) for x in pages_1based)):
            if page_num < 1 or page_num > total:
                raise ValueError(
                    f"Страница {page_num} выходит за пределы документа (всего страниц: {total})."
                )
            page = doc.load_page(page_num - 1)
            pix = page.get_pixmap(dpi=int(dpi), alpha=False)
            out_path = out_dir / f"{p.stem}_scan_page_{page_num:03d}.png"
            out_path.write_bytes(bytes(pix.tobytes("png")))
            saved.append(out_path)
    return saved


def save_markdown_and_images(
    result: PdfMarkdownResult,
    md_path: Path | str,
) -> tuple[Path, Path | None]:
    """Сохранить очищенный Markdown в ``md_path`` и картинки рядом в ``<stem>_images/``."""
    target_md = Path(md_path)
    target_md.parent.mkdir(parents=True, exist_ok=True)

    markdown_text = result.markdown
    images_dir: Path | None = None

    if result.images:
        images_dir = target_md.parent / f"{target_md.stem}_images"
        images_dir.mkdir(parents=True, exist_ok=True)
        for img in result.images:
            (images_dir / img.filename).write_bytes(img.png_bytes)
        markdown_text = markdown_text.replace(
            "](images/",
            f"]({images_dir.name}/",
        )

    target_md.write_text(markdown_text, encoding="utf-8")
    return target_md, images_dir


def _set_table_borders(table: Any) -> None:
    """Добавить тонкие чёрные границы ячейкам таблицы DOCX."""
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "444444")
        borders.append(el)
    tbl_pr.append(borders)


def _convert_pdf_to_docx_native(
    pdf_path: Path,
    output_path: Path,
    page_indices: list[int],
    progress_callback: ProgressCallback | None = None,
) -> None:
    """Нативный конвертер PDF -> DOCX на базе PyMuPDF + python-docx.

    Максимально сохраняет структуру исходного PDF (заголовки, жирный/курсив,
    кегль, выравнивание, таблицы из ``find_tables()`` и встроенные изображения).
    """
    fitz = _import_pymupdf()
    word_doc = DocxDocument()

    with fitz.open(str(pdf_path)) as doc:
        body_font_size = _compute_body_font_size(doc, page_indices)
        total = len(page_indices)

        for step_idx, page_idx in enumerate(page_indices, 1):
            page_num = page_idx + 1
            if progress_callback is not None:
                progress_callback(
                    step_idx - 1,
                    total,
                    f"Конвертация страницы {page_num} ({step_idx}/{total})...",
                )

            if step_idx > 1:
                word_doc.add_page_break()

            page = doc.load_page(page_idx)
            page_w = float(page.rect.width) or 595.0
            page_h = float(page.rect.height) or 842.0
            max_img_width_in = 6.2

            raw_non_ws = re.sub(r"\s+", "", page.get_text("text") or "")
            if _is_scan_page(page) and (len(raw_non_ws) == 0 or bool(page.get_images())):
                pix = page.get_pixmap(dpi=150, alpha=False)
                p = word_doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.add_run().add_picture(
                    io.BytesIO(bytes(pix.tobytes("png"))),
                    width=Inches(max_img_width_in),
                )
                if progress_callback is not None:
                    progress_callback(
                        step_idx,
                        total,
                        f"Сконвертирована страница-скан {page_num} ({step_idx}/{total})",
                    )
                continue

            table_items = _extract_page_tables(page)
            table_rects = [bbox for bbox, _, _ in table_items]

            elements: list[tuple[float, float, str, Any]] = []
            for bbox, rows, _ in table_items:
                elements.append((bbox[1], bbox[0], "table", rows))

            page_dict = _get_page_text_dict(page, fitz)
            for block in page_dict.get("blocks", []):
                if block.get("type") != 0:
                    continue
                bbox = tuple(float(v) for v in block.get("bbox", (0, 0, 0, 0)))
                lines = block.get("lines", [])
                if not lines:
                    continue
                kept_lines = [
                    ln
                    for ln in lines
                    if not (
                        table_rects
                        and _rect_inside_any(
                            tuple(float(v) for v in ln.get("bbox", bbox)),
                            table_rects,
                        )
                    )
                ]
                if not kept_lines:
                    continue
                elements.append((bbox[1], bbox[0], "text", (bbox, kept_lines)))

            seen_page_xrefs: set[int] = set()
            for img_info in page.get_images(full=True):
                xref = int(img_info[0])
                if xref in seen_page_xrefs:
                    continue
                seen_page_xrefs.add(xref)
                extracted = _extract_image_as_png(doc, fitz, xref)
                if extracted is None:
                    continue
                png_bytes, width, height = extracted
                y_pos = page_h
                x_pos = 0.0
                target_w_in = min(max_img_width_in, width / 96.0)
                try:
                    rects = page.get_image_rects(xref)
                    if rects:
                        y_pos = float(rects[0].y0)
                        x_pos = float(rects[0].x0)
                        rect_w_in = float(rects[0].width) / 72.0
                        if rect_w_in > 0.2:
                            target_w_in = min(max_img_width_in, rect_w_in)
                except Exception:  # noqa: BLE001
                    pass
                elements.append((y_pos, x_pos, "image", (png_bytes, target_w_in)))

            elements.sort(key=lambda item: (round(item[0], 1), round(item[1], 1)))

            for _, _, kind, payload in elements:
                if kind == "table":
                    rows: list[list[Any]] = payload
                    max_cols = max((len(r) for r in rows), default=0)
                    if not rows or max_cols == 0:
                        continue
                    tbl = word_doc.add_table(rows=len(rows), cols=max_cols)
                    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                    _set_table_borders(tbl)
                    for r_idx, row in enumerate(rows):
                        for c_idx in range(max_cols):
                            cell_val = row[c_idx] if c_idx < len(row) else ""
                            cell_text = _clean_table_cell(cell_val).replace("\\|", "|")
                            tbl.cell(r_idx, c_idx).text = cell_text
                elif kind == "image":
                    png_bytes, target_w_in = payload
                    p = word_doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.add_run().add_picture(
                        io.BytesIO(png_bytes),
                        width=Inches(max(0.5, target_w_in)),
                    )
                elif kind == "text":
                    bbox, kept_lines = payload
                    spans_flat: list[tuple[str, float, bool, bool]] = []
                    max_sz = 0.0
                    bold_chars = 0
                    total_chars = 0
                    line_texts: list[str] = []

                    for ln in kept_lines:
                        ln_str = "".join(sp.get("text") or "" for sp in ln.get("spans", [])).strip()
                        if ln_str:
                            line_texts.append(ln_str)
                        for sp in ln.get("spans", []):
                            txt = _normalize_pdf_text(sp.get("text") or "")
                            if not txt:
                                continue
                            sz = float(sp.get("size") or body_font_size)
                            flags = int(sp.get("flags") or 0)
                            fname = str(sp.get("font") or "").lower()
                            is_b = bool(flags & 16) or ("bold" in fname)
                            is_i = bool(flags & 2) or ("italic" in fname) or ("oblique" in fname)
                            if txt.strip():
                                max_sz = max(max_sz, sz)
                                total_chars += len(txt.strip())
                                if is_b:
                                    bold_chars += len(txt.strip())
                            spans_flat.append((txt, sz, is_b, is_i))
                        spans_flat.append((" ", body_font_size, False, False))

                    merged_plain = join_wrapped_lines(line_texts)
                    if not merged_plain:
                        continue

                    is_block_bold = total_chars > 0 and (bold_chars / total_chars) >= 0.7
                    heading_lvl = _classify_heading_level(
                        merged_plain,
                        max_font_size=max_sz or body_font_size,
                        is_bold=is_block_bold,
                        body_font_size=body_font_size,
                        line_count=len(kept_lines),
                    )
                    if heading_lvl > 0:
                        p = word_doc.add_heading(merged_plain, level=heading_lvl)
                    else:
                        p = word_doc.add_paragraph()
                        for txt, sz, is_b, is_i in spans_flat:
                            run = p.add_run(txt)
                            run.bold = is_b
                            run.italic = is_i
                            if sz >= 6.0:
                                run.font.size = Pt(round(sz, 1))

                    # Приближённое выравнивание по геометрии блока на странице
                    x0, _, x1, _ = bbox
                    left_margin = x0
                    right_margin = max(0.0, page_w - x1)
                    if (x1 - x0) < page_w * 0.65:
                        if abs(left_margin - right_margin) <= page_w * 0.08 and left_margin > page_w * 0.15:
                            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        elif left_margin > page_w * 0.45 and right_margin < page_w * 0.2:
                            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT

            if progress_callback is not None:
                progress_callback(
                    step_idx,
                    total,
                    f"Сконвертирована страница {page_num} ({step_idx}/{total})",
                )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    word_doc.save(str(output_path))


def convert_pdf_to_docx(
    pdf_path: Path | str,
    output_path: Path | str,
    *,
    pages: str | Sequence[int] | None = None,
    progress_callback: ProgressCallback | None = None,
    prefer_native: bool = False,
) -> PdfDocxResult:
    """Конвертировать PDF (целиком или выбранные страницы) в редактируемый ``.docx``."""
    src = Path(pdf_path)
    if not src.is_file():
        raise FileNotFoundError(f"PDF-файл не найден: {src}")
    dst = Path(output_path)
    dst.parent.mkdir(parents=True, exist_ok=True)

    fitz = _import_pymupdf()
    with fitz.open(str(src)) as doc:
        total_pages = int(len(doc))
        page_indices = _resolve_pages(pages, total_pages)
        scan_pages = [i + 1 for i in page_indices if _is_scan_page(doc.load_page(i))]

    warnings: list[str] = []
    if scan_pages:
        pages_str = ", ".join(str(n) for n in scan_pages)
        warnings.append(
            f"Страницы {pages_str} не содержат текстового слоя (сканы) — "
            "в .docx они будут перенесены как изображения."
        )

    converter_cls = None if prefer_native else _import_pdf2docx_converter()
    engine = "pymupdf_native"

    if converter_cls is not None:
        if progress_callback is not None:
            progress_callback(0, len(page_indices), "Запуск конвертера pdf2docx...")
        cv = None
        try:
            cv = converter_cls(str(src))
            cv.convert(str(dst), pages=page_indices)
            engine = "pdf2docx"
            if progress_callback is not None:
                progress_callback(
                    len(page_indices),
                    len(page_indices),
                    f"Конвертация завершена ({len(page_indices)} стр.)",
                )
        except Exception as exc:  # noqa: BLE001
            warnings.append(
                f"Основной движок pdf2docx завершился с ошибкой ({exc}); "
                "применён резервный нативный конвертер PyMuPDF + python-docx."
            )
            _convert_pdf_to_docx_native(
                src, dst, page_indices, progress_callback=progress_callback
            )
            engine = "pymupdf_native"
        finally:
            if cv is not None:
                try:
                    cv.close()
                except Exception:  # noqa: BLE001
                    pass
    else:
        _convert_pdf_to_docx_native(
            src, dst, page_indices, progress_callback=progress_callback
        )
        engine = "pymupdf_native"

    return PdfDocxResult(
        docx_path=dst,
        total_pages=total_pages,
        processed_pages=[i + 1 for i in page_indices],
        scan_pages=scan_pages,
        engine=engine,
        warnings=warnings,
    )
