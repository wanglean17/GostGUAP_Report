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
HEADER_FOOTER_MARGIN_RATIO = 0.08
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

_BULLET_LINE_RE = re.compile(
    r"^\s*(?:[\uf000-\uf0ff•▪▫◦●■□‣⁃∙❖➢➤►▸◆◇○]\s*|[-–—]\s+|\*\s+)(.*)$"
)
_ORDERED_LINE_RE = re.compile(
    r"^\s*(?:\d{1,3}(?:\.\d{1,3})*[.)]|[IVXLCDM]{1,4}\.|[а-яА-Яa-zA-Z]\))\s+(.*)$"
)
_CAPTION_START_RE = re.compile(
    r"^\s*(?:рисунок|рис\.|таблица|табл\.|листинг|формула|приложение)(?:\s+|[№\d])",
    re.IGNORECASE,
)
_TRAILING_HYPHEN_WORD_RE = re.compile(r"([0-9A-Za-zА-Яа-яЁё]+)[-\u00ad]$")
_LEADING_WORD_RE = re.compile(r"^([a-zа-яё]+)")
_SENTENCE_END_RE = re.compile(r'[.!?:…][»"\'\)\]]*\s*$')
_CROSS_PAGE_SENTENCE_END_RE = re.compile(r'[.!?:;…][»"\'\)\]]*\s*$')
_HEADING_END_PUNCT_RE = re.compile(r'[.!?:][»"\'\)\]]*\s*$')
_SECTION_NUM_START_RE = re.compile(
    r"^\s*(?:[IVXLCDM]{1,4}\.|\d{1,3}(?:\.\d{1,3})+\.?|\d{1,3}[.)])\s+"
)
_NOTE_PREFIX_RE = re.compile(
    r"^\s*(?:примечание|подсказка|внимание|важно|совет)\s*[:.]",
    re.IGNORECASE,
)
_LIST_MARKER_ONLY_RE = re.compile(
    r"^(?:[\uf000-\uf0ff•▪▫◦●■□‣⁃∙❖➢➤►▸◆◇○*–—-]"
    r"|\d{1,3}(?:\.\d{1,3})*[.)]"
    r"|[IVXLCDM]{1,4}\."
    r"|[а-яА-Яa-zA-Z]\))$"
)
_LATIN_CHAR_RE = re.compile(r"[A-Za-z]")
_CYRILLIC_CHAR_RE = re.compile(r"[А-Яа-яЁё]")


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


def _normalize_edge_text(text: str) -> str:
    """Нормализовать текст краевой зоны (без цифр) для поиска повторяющихся колонтитулов."""
    s = _normalize_pdf_text(text)
    s = re.sub(r"\d+", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    s = s.strip("-–—|/•·.,:;()[] ")
    return s.lower()


def _get_edge_zone(
    bbox: tuple[float, float, float, float],
    page_height: float,
) -> str | None:
    """Вернуть ``'top'``, ``'bottom'`` или ``None``, если элемент вне краевой зоны (~8%)."""
    if page_height <= 0:
        return None
    _, y0, _, y1 = bbox
    top_edge = page_height * HEADER_FOOTER_MARGIN_RATIO
    bottom_edge = page_height * (1.0 - HEADER_FOOTER_MARGIN_RATIO)
    if y0 <= top_edge and y1 <= page_height * 0.12:
        return "top"
    if y1 >= bottom_edge and y0 >= page_height * 0.88:
        return "bottom"
    return None


def _is_isolated_page_number(
    bbox: tuple[float, float, float, float],
    text: str,
    page_height: float,
) -> bool:
    """Проверить, является ли однострочный элемент изолированным номером страницы."""
    if page_height <= 0:
        return False
    stripped = text.strip()
    if not stripped or len(stripped) > 24 or "\n" in stripped:
        return False
    if not _ISOLATED_PAGE_NUM_RE.match(stripped):
        return False
    _, y0, _, y1 = bbox
    return y1 <= page_height * 0.12 or y0 >= page_height * 0.88


def _is_repeating_edge_line(
    bbox: tuple[float, float, float, float],
    text: str,
    page_height: float,
    edge_occurrences: dict[tuple[str, str], list[tuple[int, float]]],
) -> bool:
    """Проверить, является ли строка повторяющимся колонтитулом на 2+ страницах."""
    zone = _get_edge_zone(bbox, page_height)
    if zone is None or page_height <= 0:
        return False
    norm = _normalize_edge_text(text)
    if not norm:
        return False
    entries = edge_occurrences.get((zone, norm))
    if not entries:
        return False
    y_mid_ratio = ((bbox[1] + bbox[3]) * 0.5) / page_height
    matching_pages = {
        p_idx for p_idx, other_y in entries if abs(other_y - y_mid_ratio) <= 0.025
    }
    return len(matching_pages) >= 2


def _is_header_or_footer_line(
    bbox: tuple[float, float, float, float],
    text: str,
    page_height: float,
    edge_occurrences: dict[tuple[str, str], list[tuple[int, float]]] | None = None,
) -> bool:
    """Определить, нужно ли удалить строку как номер страницы или повторяющийся колонтитул."""
    if _is_isolated_page_number(bbox, text, page_height):
        return True
    if edge_occurrences and _is_repeating_edge_line(bbox, text, page_height, edge_occurrences):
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


def _normalize_table_matrix(
    rows: list[list[Any]],
    cell_bboxes: list[list[tuple[float, float, float, float] | None]] | None = None,
) -> list[list[str]]:
    """Очистить матрицу таблицы от пустых и «фантомных» узких столбцов.

    При наличии ``cell_bboxes`` непустые значения из фантомных столбцов
    (без заголовка в строке шапки) переносятся в ближайший корректный столбец
    по X-координате центра ячейки.
    """
    cleaned_rows: list[list[str]] = []
    aligned_bboxes: list[list[tuple[float, float, float, float] | None]] = []
    max_cols = 0

    use_bboxes = cell_bboxes is not None and len(cell_bboxes) == len(rows)
    for r_idx, row in enumerate(rows):
        cleaned = [_clean_table_cell(cell) for cell in row]
        if any(cleaned):
            cleaned_rows.append(cleaned)
            max_cols = max(max_cols, len(cleaned))
            if use_bboxes and cell_bboxes is not None:
                aligned_bboxes.append(list(cell_bboxes[r_idx]))

    if not cleaned_rows or max_cols == 0:
        return []

    matrix = [r + [""] * (max_cols - len(r)) for r in cleaned_rows]
    if use_bboxes:
        bbox_grid: list[list[tuple[float, float, float, float] | None]] | None = [
            b + [None] * (max_cols - len(b)) for b in aligned_bboxes
        ]
    else:
        bbox_grid = None

    # 1. Удаляем полностью пустые столбцы
    non_empty_cols = [
        c for c in range(max_cols) if any(row[c] != "" for row in matrix)
    ]
    if not non_empty_cols:
        return []
    matrix = [[row[c] for c in non_empty_cols] for row in matrix]
    if bbox_grid is not None:
        bbox_grid = [[row[c] for c in non_empty_cols] for row in bbox_grid]

    n_cols = len(matrix[0])
    if n_cols <= 2 or len(matrix) < 2:
        return matrix

    # 2. Вычисляем геометрию каждого столбца (по узким не-colspan ячейкам)
    col_x0: list[float] = [0.0] * n_cols
    col_x1: list[float] = [0.0] * n_cols
    col_cx: list[float] = [0.0] * n_cols
    col_w: list[float] = [0.0] * n_cols
    has_geom = False

    if bbox_grid is not None:
        for c in range(n_cols):
            rects = [
                (float(b[0]), float(b[2]))
                for r in range(len(bbox_grid))
                if (b := bbox_grid[r][c]) is not None and float(b[2]) > float(b[0])
            ]
            if not rects:
                continue
            has_geom = True
            widths = sorted(x1 - x0 for x0, x1 in rects)
            min_w = widths[0]
            # Отсекаем colspan-ячейки, которые намного шире базовой ширины столбца
            narrow_rects = [pair for pair in rects if (pair[1] - pair[0]) <= max(min_w * 1.6, min_w + 4.0)]
            sample = narrow_rects or rects
            x0_med = float(median([p[0] for p in sample]))
            x1_med = float(median([p[1] for p in sample]))
            col_x0[c] = x0_med
            col_x1[c] = x1_med
            col_cx[c] = 0.5 * (x0_med + x1_med)
            col_w[c] = max(0.0, x1_med - x0_med)

    # 3. Ищем строку шапки (обычно 0; если 0 — общая colspan-шапка из 1 ячейки, проверяем строку 1)
    header_row_idx = 0
    non_empty_row0 = sum(1 for cell in matrix[0] if cell != "")
    if non_empty_row0 <= 1 and len(matrix) >= 2:
        non_empty_row1 = sum(1 for cell in matrix[1] if cell != "")
        if non_empty_row1 >= 2:
            header_row_idx = 1

    header_cols = [c for c in range(n_cols) if matrix[header_row_idx][c] != ""]
    if len(header_cols) < 2 or len(header_cols) == n_cols:
        return matrix

    header_widths = [col_w[c] for c in header_cols if col_w[c] > 0]
    median_header_w = float(median(header_widths)) if header_widths else 0.0

    # 4. Определяем фантомные столбцы (пустая шапка + узкий или безконфликтный сдвиг рядом с шапкой)
    phantom_cols: list[int] = []
    for c in range(n_cols):
        if c in header_cols:
            continue
        non_empty_rows_c = [
            r for r in range(len(matrix)) if r != header_row_idx and matrix[r][c] != ""
        ]
        # Не трогаем первый столбец, если он выглядит как широкий столбец подписей строк
        if c == 0 and non_empty_rows_c:
            avg_len = sum(len(matrix[r][0]) for r in non_empty_rows_c) / len(non_empty_rows_c)
            is_wide_first = (not has_geom) or (median_header_w <= 0) or (col_w[0] >= median_header_w * 0.7)
            if is_wide_first and avg_len >= 3.0 and len(non_empty_rows_c) >= max(2, len(matrix) // 3):
                continue

        is_narrow = has_geom and median_header_w > 0 and 0 < col_w[c] <= max(14.0, median_header_w * 0.75)

        # Проверяем, насколько хорошо значения этого столбца ложатся в соседний header-столбец без конфликта
        adj_headers = [h for h in header_cols if abs(h - c) == 1]
        if not adj_headers:
            adj_headers = [min(header_cols, key=lambda h: abs(h - c))]

        conflicts = 0
        for r in non_empty_rows_c:
            if all(matrix[r][h] != "" and matrix[r][h] != matrix[r][c] for h in adj_headers):
                conflicts += 1
        low_conflict = (not non_empty_rows_c) or (conflicts / len(non_empty_rows_c) <= 0.25)

        if is_narrow or low_conflict:
            phantom_cols.append(c)

    if not phantom_cols:
        return matrix

    phantom_set = set(phantom_cols)
    valid_cols = [c for c in range(n_cols) if c not in phantom_set]
    if not valid_cols:
        return matrix

    # 5. Сливаем значения из фантомных столбцов в ближайший корректный столбец по X-координате центра
    for c in phantom_cols:
        for r in range(len(matrix)):
            val = matrix[r][c]
            if not val:
                continue

            target_col: int
            cell_b = bbox_grid[r][c] if bbox_grid is not None else None
            if has_geom and cell_b is not None:
                cx = 0.5 * (float(cell_b[0]) + float(cell_b[2]))
                scored: list[tuple[float, float, int]] = []
                for t in valid_cols:
                    if col_x0[t] <= cx <= col_x1[t]:
                        edge_dist = 0.0
                    else:
                        edge_dist = min(abs(cx - col_x0[t]), abs(cx - col_x1[t]))
                    center_dist = abs(cx - col_cx[t])
                    scored.append((edge_dist, center_dist, t))
                scored.sort(key=lambda item: (item[0], item[1]))
                target_col = scored[0][2]
                # Если два столбца почти равноудалены, предпочитаем пустую ячейку в этой строке
                if len(scored) >= 2 and abs(scored[1][1] - scored[0][1]) <= 3.5:
                    if matrix[r][target_col] != "" and matrix[r][scored[1][2]] == "":
                        target_col = scored[1][2]
            else:
                candidates = sorted(valid_cols, key=lambda t: abs(t - c))
                target_col = candidates[0]
                if len(candidates) >= 2 and abs(candidates[1] - c) == abs(candidates[0] - c):
                    if matrix[r][target_col] != "" and matrix[r][candidates[1]] == "":
                        target_col = candidates[1]

            if matrix[r][target_col] == "":
                matrix[r][target_col] = val
            elif matrix[r][target_col] != val:
                matrix[r][target_col] = f"{matrix[r][target_col]} {val}"

    matrix = [[row[c] for c in valid_cols] for row in matrix]
    # Финальная зачистка полностью пустых столбцов (на случай вырожденных строк)
    final_cols = [c for c in range(len(matrix[0])) if any(row[c] != "" for row in matrix)]
    return [[row[c] for c in final_cols] for row in matrix] if final_cols else []


def _format_markdown_table(
    rows: list[list[Any]],
    cell_bboxes: list[list[tuple[float, float, float, float] | None]] | None = None,
) -> str:
    """Преобразовать матрицу ячеек таблицы в аккуратную Markdown-таблицу."""
    padded = _normalize_table_matrix(rows, cell_bboxes=cell_bboxes)
    if not padded:
        return ""
    max_cols = len(padded[0])
    # Игнорируем вырожденную рамку 1x1 (часто используется как декоративный блок)
    if len(padded) == 1 and max_cols == 1:
        return ""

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

    raw_token = m_prev.group(1)
    prefix_word = raw_token.lower()
    m_next = _LEADING_WORD_RE.match(nxt)
    next_word = m_next.group(1).lower() if m_next else ""

    # Сохраняем дефис для сложных слов: цифры (3D-), латиница перед кириллицей (CAD-),
    # аббревиатуры (IT-, USB-), однобуквенные префиксы (в-, C-) и словарные приставки/суффиксы.
    has_digit = any(ch.isdigit() for ch in raw_token)
    has_latin = bool(_LATIN_CHAR_RE.search(raw_token))
    next_is_cyrillic = bool(_CYRILLIC_CHAR_RE.match(nxt[0]))
    is_acronym = len(raw_token) >= 2 and raw_token.isupper()
    if (
        has_digit
        or (has_latin and next_is_cyrillic)
        or is_acronym
        or len(raw_token) == 1
        or prefix_word in _HYPHEN_KEEP_PREFIXES
        or next_word in _HYPHEN_KEEP_SUFFIXES
    ):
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


def _join_two_lines(prev: str, nxt: str) -> str:
    """Склеить две строки с учётом переноса по дефису."""
    prev_clean = prev.rstrip()
    nxt_clean = nxt.lstrip()
    if not prev_clean:
        return nxt_clean.rstrip()
    if not nxt_clean:
        return prev_clean
    is_hyphen, keep_hyphen = _should_merge_hyphen(prev_clean, nxt_clean)
    if is_hyphen:
        if keep_hyphen:
            return prev_clean[:-1] + "-" + nxt_clean.rstrip()
        return prev_clean[:-1] + nxt_clean.rstrip()
    return prev_clean + " " + nxt_clean.rstrip()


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

        out_lines[-1] = _join_two_lines(out_lines[-1], nxt)

    return "\n".join(out_lines)


def _compute_body_font_size(doc: Any, page_indices: Sequence[int]) -> float:
    """Оценить базовый (медианный) размер шрифта основного текста документа."""
    samples: list[float] = []
    fitz = _import_pymupdf()
    for idx in page_indices:
        page = doc.load_page(idx)
        page_h = float(page.rect.height)
        page_dict = _get_page_text_dict(page, fitz)
        for block in page_dict.get("blocks", []):
            if block.get("type") != 0:
                continue
            bbox = tuple(float(v) for v in block.get("bbox", (0, 0, 0, 0)))
            lines = block.get("lines", [])
            block_text = " ".join(
                "".join(sp.get("text", "") for sp in ln.get("spans", []))
                for ln in lines
            )
            if _is_isolated_page_number(bbox, block_text, page_h):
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
    """Извлечь растровое изображение по ``xref`` в PNG-байты с устойчивой обработкой smask."""
    if xref <= 0:
        return None
    try:
        info = doc.extract_image(xref)
    except Exception:  # noqa: BLE001
        info = None

    width = int(info.get("width") or 0) if info else 0
    height = int(info.get("height") or 0) if info else 0
    ext = str(info.get("ext") or "").lower() if info else ""
    raw_bytes = bytes(info["image"]) if (info and info.get("image")) else b""
    smask = int(info.get("smask") or 0) if info else 0

    if info and (width < MIN_IMAGE_DIMENSION_PX or height < MIN_IMAGE_DIMENSION_PX):
        return None

    if raw_bytes and ext == "png" and smask == 0:
        return raw_bytes, width, height

    try:
        pix = fitz.Pixmap(doc, xref)
        if pix.width < MIN_IMAGE_DIMENSION_PX or pix.height < MIN_IMAGE_DIMENSION_PX:
            return None
        if pix.colorspace is None or (pix.n - pix.alpha) >= 4:
            pix = fitz.Pixmap(fitz.csRGB, pix)
        if smask > 0:
            try:
                mask = fitz.Pixmap(doc, smask)
                if pix.alpha:
                    pix = fitz.Pixmap(pix, 0)
                if mask.width == pix.width and mask.height == pix.height:
                    pix = fitz.Pixmap(pix, mask)
            except Exception:  # noqa: BLE001
                # При несовместимой альфа-маске сохраняем RGB-изображение вместо его потери
                pass
        png_bytes = bytes(pix.tobytes("png"))
        return png_bytes, int(pix.width), int(pix.height)
    except Exception:  # noqa: BLE001
        pass

    if raw_bytes:
        if ext == "png":
            return raw_bytes, width, height
        try:
            from PIL import Image

            with Image.open(io.BytesIO(raw_bytes)) as im:
                if im.width < MIN_IMAGE_DIMENSION_PX or im.height < MIN_IMAGE_DIMENSION_PX:
                    return None
                buf = io.BytesIO()
                mode = "RGBA" if im.mode in ("RGBA", "LA", "P") else "RGB"
                im.convert(mode).save(buf, format="PNG")
                return buf.getvalue(), int(im.width), int(im.height)
        except Exception:  # noqa: BLE001
            pass

    return None


def _render_bbox_as_png(
    page: Any,
    fitz: Any,
    bbox: tuple[float, float, float, float],
    dpi: int = 150,
) -> tuple[bytes, int, int] | None:
    """Отрендерить область изображения со страницы в PNG (fallback при xref=0 или ошибке extract_image)."""
    try:
        clip = fitz.Rect(bbox) & page.rect
        if clip.is_empty or clip.width < 24.0 or clip.height < 24.0:
            return None
        pix = page.get_pixmap(clip=clip, dpi=dpi, alpha=False)
        if pix.width < MIN_IMAGE_DIMENSION_PX or pix.height < MIN_IMAGE_DIMENSION_PX:
            return None
        return bytes(pix.tobytes("png")), int(pix.width), int(pix.height)
    except Exception:  # noqa: BLE001
        return None


def _extract_page_images(
    doc: Any,
    page: Any,
    fitz: Any,
    seen_xrefs: set[int],
    seen_hashes: set[str],
) -> list[tuple[float, float, int, int, bytes, str]]:
    """Извлечь все растровые изображения со страницы (включая Form XObject, smask и xref=0)."""
    page_h = float(page.rect.height)
    candidates: list[tuple[int, tuple[float, float, float, float] | None]] = []
    info_xrefs: set[int] = set()

    if hasattr(page, "get_image_info"):
        try:
            for info in page.get_image_info(xrefs=True) or []:
                xref = int(info.get("xref") or 0)
                raw_bbox = info.get("bbox")
                bbox = (
                    tuple(float(v) for v in raw_bbox)
                    if raw_bbox and len(raw_bbox) == 4
                    else None
                )
                candidates.append((xref, bbox))
                if xref > 0:
                    info_xrefs.add(xref)
        except Exception:  # noqa: BLE001
            pass

    try:
        for img_info in page.get_images(full=True) or []:
            xref = int(img_info[0])
            if xref > 0 and xref in info_xrefs:
                continue
            bbox = None
            try:
                rects = page.get_image_rects(xref)
                if rects:
                    r0 = rects[0]
                    bbox = (float(r0.x0), float(r0.y0), float(r0.x1), float(r0.y1))
            except Exception:  # noqa: BLE001
                pass
            candidates.append((xref, bbox))
    except Exception:  # noqa: BLE001
        pass

    extracted_items: list[tuple[float, float, int, int, bytes, str]] = []
    for xref, bbox in candidates:
        if xref > 0 and xref in seen_xrefs:
            continue

        extracted = _extract_image_as_png(doc, fitz, xref) if xref > 0 else None
        if extracted is None and bbox is not None:
            extracted = _render_bbox_as_png(page, fitz, bbox)
        if extracted is None:
            continue

        png_bytes, width, height = extracted
        digest = hashlib.sha256(png_bytes).hexdigest()
        if xref > 0:
            seen_xrefs.add(xref)
        if digest in seen_hashes:
            continue
        seen_hashes.add(digest)

        y_pos = float(bbox[1]) if bbox is not None else page_h
        x_pos = float(bbox[0]) if bbox is not None else 0.0
        extracted_items.append((y_pos, x_pos, width, height, png_bytes, digest))

    return extracted_items


def _extract_page_tables(page: Any) -> list[tuple[tuple[float, float, float, float], list[list[Any]], str]]:
    """Извлечь и нормализовать таблицы со страницы через ``page.find_tables()``."""
    results: list[tuple[tuple[float, float, float, float], list[list[Any]], str]] = []
    if not hasattr(page, "find_tables"):
        return results
    try:
        finder = page.find_tables(snap_x_tolerance=4, join_x_tolerance=4)
    except TypeError:
        try:
            finder = page.find_tables()
        except Exception:  # noqa: BLE001
            return results
    except Exception:  # noqa: BLE001
        return results

    tables = getattr(finder, "tables", None) or []
    for tbl in tables:
        try:
            raw_rows = tbl.extract()
        except Exception:  # noqa: BLE001
            continue
        if not raw_rows:
            continue

        cell_bboxes: list[list[tuple[float, float, float, float] | None]] | None = None
        tbl_rows = getattr(tbl, "rows", None)
        if tbl_rows and len(tbl_rows) == len(raw_rows):
            cell_bboxes = [list(getattr(r, "cells", []) or []) for r in tbl_rows]

        norm_rows = _normalize_table_matrix(raw_rows, cell_bboxes=cell_bboxes)
        if not norm_rows:
            continue
        md = _format_markdown_table(norm_rows)
        if not md:
            continue
        bbox = tuple(float(v) for v in tbl.bbox)
        results.append((bbox, norm_rows, md))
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


@dataclass
class _VisualLine:
    """Визуальная строка текста на странице PDF."""

    text: str
    bbox: tuple[float, float, float, float]
    font_size: float
    max_font_size: float
    is_bold: bool
    char_count: int
    first_span_bold: bool = False
    last_span_bold: bool = False


@dataclass
class _PageFlowBlock:
    """Логический блок потока документа (абзац, заголовок, список, таблица, картинка)."""

    kind: str  # "paragraph" | "heading" | "list" | "table" | "image" | "scan_comment"
    text: str
    font_size: float = 12.0
    is_bold: bool = False


def _is_pua_or_bullet_only(text: str) -> bool:
    """Проверить, состоит ли фрагмент только из символа-маркера списка."""
    s = text.strip()
    if len(s) != 1:
        return False
    code = ord(s)
    return (0xF000 <= code <= 0xF0FF) or s in "•▪▫◦●■□‣⁃∙❖➢➤►▸◆◇○–—-*"


def _extract_visual_lines(
    page_dict: dict[str, Any],
    table_rects: list[tuple[float, float, float, float]],
    body_font_size: float,
) -> list[_VisualLine]:
    """Извлечь визуальные строки страницы, склеивая фрагменты на одной горизонтали."""
    raw_frags: list[_VisualLine] = []

    for block in page_dict.get("blocks", []):
        if block.get("type") != 0:
            continue
        block_bbox = tuple(float(v) for v in block.get("bbox", (0, 0, 0, 0)))
        for ln in block.get("lines", []):
            ln_bbox = tuple(float(v) for v in ln.get("bbox", block_bbox))
            if table_rects and _rect_inside_any(ln_bbox, table_rects):
                continue

            parts: list[str] = []
            max_font = 0.0
            bold_chars = 0
            total_chars = 0
            weighted_sizes: list[tuple[float, int]] = []
            first_span_bold: bool | None = None
            last_span_bold = False

            for sp in ln.get("spans", []):
                txt = _normalize_pdf_text(sp.get("text") or "")
                if not txt:
                    continue
                parts.append(txt)
                stripped = txt.strip()
                if stripped:
                    sz = float(sp.get("size") or 0.0)
                    flags = int(sp.get("flags") or 0)
                    font_name = str(sp.get("font") or "").lower()
                    is_span_bold = bool(flags & 16) or ("bold" in font_name)
                    if not _is_pua_or_bullet_only(stripped):
                        if sz > max_font:
                            max_font = sz
                        if sz >= 4.0:
                            weighted_sizes.append((sz, len(stripped)))
                        total_chars += len(stripped)
                        if is_span_bold:
                            bold_chars += len(stripped)
                        if first_span_bold is None:
                            first_span_bold = is_span_bold
                        last_span_bold = is_span_bold
                    elif max_font == 0.0 and sz >= 4.0:
                        max_font = sz

            ln_text = "".join(parts).strip()
            if not ln_text:
                continue

            if weighted_sizes:
                w_sum = sum(w for _, w in weighted_sizes)
                dom_size = sum(sz * w for sz, w in weighted_sizes) / max(1, w_sum)
            else:
                dom_size = max_font or body_font_size

            is_bold = total_chars > 0 and (bold_chars / total_chars) >= 0.7
            raw_frags.append(
                _VisualLine(
                    text=ln_text,
                    bbox=ln_bbox,
                    font_size=dom_size,
                    max_font_size=max_font or dom_size,
                    is_bold=is_bold,
                    char_count=max(1, total_chars),
                    first_span_bold=bool(first_span_bold),
                    last_span_bold=last_span_bold,
                )
            )

    if not raw_frags:
        return []

    raw_frags.sort(key=lambda item: (round(item.bbox[1], 1), round(item.bbox[0], 1)))

    # Склеиваем фрагменты, лежащие на одной визуальной строке (например, маркер Symbol + текст)
    rows: list[list[_VisualLine]] = []
    for frag in raw_frags:
        placed = False
        fy0, fy1 = frag.bbox[1], frag.bbox[3]
        fh = max(1.0, fy1 - fy0)
        f_mid = 0.5 * (fy0 + fy1)
        for row in reversed(rows[-4:]):
            ref = row[0]
            ry0, ry1 = ref.bbox[1], ref.bbox[3]
            rh = max(1.0, ry1 - ry0)
            r_mid = 0.5 * (ry0 + ry1)
            y_overlap = min(fy1, ry1) - max(fy0, ry0)
            min_h = min(fh, rh)
            if y_overlap >= 0.45 * min_h or abs(f_mid - r_mid) <= 0.35 * min_h:
                row.append(frag)
                placed = True
                break
        if not placed:
            rows.append([frag])

    merged_lines: list[_VisualLine] = []
    for row in rows:
        row.sort(key=lambda item: item.bbox[0])
        if len(row) == 1:
            merged_lines.append(row[0])
            continue

        text_acc = row[0].text
        prev_x1 = row[0].bbox[2]
        for frag in row[1:]:
            gap_x = frag.bbox[0] - prev_x1
            if gap_x > 1.5 and not text_acc.endswith(" ") and not frag.text.startswith(" "):
                text_acc += " " + frag.text
            else:
                text_acc += frag.text
            prev_x1 = max(prev_x1, frag.bbox[2])

        x0 = min(f.bbox[0] for f in row)
        y0 = min(f.bbox[1] for f in row)
        x1 = max(f.bbox[2] for f in row)
        y1 = max(f.bbox[3] for f in row)

        non_bullet = [f for f in row if not _is_pua_or_bullet_only(f.text)]
        style_src = non_bullet or row
        total_c = sum(f.char_count for f in style_src)
        dom_sz = sum(f.font_size * f.char_count for f in style_src) / max(1, total_c)
        max_sz = max(f.max_font_size for f in style_src)
        bold_c = sum(f.char_count for f in style_src if f.is_bold)
        merged_lines.append(
            _VisualLine(
                text=text_acc.strip(),
                bbox=(x0, y0, x1, y1),
                font_size=dom_sz,
                max_font_size=max_sz,
                is_bold=total_c > 0 and (bold_c / total_c) >= 0.7,
                char_count=total_c,
                first_span_bold=style_src[0].first_span_bold,
                last_span_bold=style_src[-1].last_span_bold,
            )
        )

    merged_lines.sort(key=lambda item: (round(item.bbox[1], 1), round(item.bbox[0], 1)))
    return merged_lines


def _collect_edge_occurrences(
    doc: Any,
    page_indices: Sequence[int],
    fitz: Any,
    body_font_size: float,
) -> dict[tuple[str, str], list[tuple[int, float]]]:
    """Собрать кандидатов на повторяющиеся колонтитулы в краевых зонах (верх/низ ~8%)."""
    occurrences: dict[tuple[str, str], list[tuple[int, float]]] = {}
    if len(page_indices) < 2:
        return occurrences

    for page_idx in page_indices:
        page = doc.load_page(page_idx)
        page_h = float(page.rect.height)
        if page_h <= 0:
            continue
        page_dict = _get_page_text_dict(page, fitz)
        vlines = _extract_visual_lines(page_dict, [], body_font_size)
        for ln in vlines:
            zone = _get_edge_zone(ln.bbox, page_h)
            if zone is None:
                continue
            norm = _normalize_edge_text(ln.text)
            if not norm:
                continue
            y_mid_ratio = ((ln.bbox[1] + ln.bbox[3]) * 0.5) / page_h
            occurrences.setdefault((zone, norm), []).append((page_idx, y_mid_ratio))

    return occurrences


def _starts_with_lowercase(text: str) -> bool:
    """Проверить, начинается ли строка со строчной буквы (с учётом открывающих скобок/кавычек)."""
    s = text.lstrip().lstrip('«"\'([')
    return bool(s) and s[0].islower()


def _should_merge_visual_lines(
    para_lines: list[_VisualLine],
    cur: _VisualLine,
    *,
    body_font_size: float,
    page_left_margin: float,
    page_right_edge: float,
    typical_gap_ratio: float | None = None,
) -> bool:
    """Определить, принадлежит ли ``cur`` тому же абзацу, что и ``para_lines``."""
    prev = para_lines[-1]

    avg_h = max(
        6.0,
        0.5 * ((prev.bbox[3] - prev.bbox[1]) + (cur.bbox[3] - cur.bbox[1])),
    )
    gap = cur.bbox[1] - prev.bbox[3]
    if gap < -0.35 * avg_h:
        return False

    # Разный кегль -> новый блок
    if abs(cur.font_size - prev.font_size) > max(1.2, 0.12 * prev.font_size):
        return False

    # Заголовки: склеиваем подряд идущие строки заголовков одного уровня
    # независимо от сдвига x0 (центрированные заголовки), если нет финальной
    # пунктуации и следующая строка не начинает новый номер раздела.
    prev_heading_lvl = _classify_heading_level(
        prev.text, prev.max_font_size, prev.is_bold, body_font_size, 1
    )
    cur_heading_lvl = _classify_heading_level(
        cur.text, cur.max_font_size, cur.is_bold, body_font_size, 1
    )
    if prev_heading_lvl > 0 or cur_heading_lvl > 0:
        if prev_heading_lvl != cur_heading_lvl:
            return False
        if prev.is_bold != cur.is_bold:
            return False
        if gap > 0.9 * avg_h:
            return False
        if _HEADING_END_PUNCT_RE.search(prev.text):
            return False
        if _SECTION_NUM_START_RE.match(cur.text):
            return False
        return True

    # Новая строка начинается с маркера списка, нумерации или подписи рисунка/таблицы
    if _is_list_start(cur.text) or _CAPTION_START_RE.match(cur.text):
        return False

    is_in_list = _is_list_start(para_lines[0].text)
    prev_has_final_punct = bool(_CROSS_PAGE_SENTENCE_END_RE.search(prev.text))
    cur_starts_lower = _starts_with_lowercase(cur.text)

    # Допустимый межстрочный зазор с учётом 1.5-интервала, списков и встроенных иконок на строке
    if typical_gap_ratio is not None and typical_gap_ratio > 0.45:
        max_gap_ratio = min(0.85, max(0.65, typical_gap_ratio + 0.15))
    else:
        max_gap_ratio = 0.65
    if is_in_list and not prev_has_final_punct:
        max_gap_ratio = max(max_gap_ratio, 0.85)
    if not prev_has_final_punct and cur_starts_lower:
        max_gap_ratio = max(max_gap_ratio, 1.35)
    if gap > max_gap_ratio * avg_h:
        return False

    if prev.is_bold != cur.is_bold:
        same_boundary_bold = prev.last_span_bold == cur.first_span_bold
        mid_sentence_continuation = (
            same_boundary_bold
            or cur_starts_lower
            or (not prev_has_final_punct and (is_in_list or not prev.is_bold))
        )
        if not mid_sentence_continuation:
            if (
                prev.is_bold
                and len(para_lines) <= 2
                and not prev.text.rstrip().endswith((",", "-", "\u00ad"))
            ):
                return False
            if (
                cur.is_bold
                and not _is_list_start(cur.text)
                and len(cur.text) <= 100
                and not cur.text.endswith(".")
            ):
                return False

    # Для пунктов списка не разрываем продолжение из-за сдвига x0 (висячий/первый отступ)
    if not is_in_list:
        # Красная строка (заметный сдвиг x0 вправо относительно левого поля абзаца)
        para_min_x0 = min(ln.bbox[0] for ln in para_lines)
        indent_threshold = max(8.0, 0.75 * cur.font_size)
        if cur.bbox[0] - para_min_x0 >= indent_threshold:
            return False

        # Два последовательных однострочных абзаца с одинаковой красной строкой
        if (
            len(para_lines) == 1
            and (cur.bbox[0] - page_left_margin) >= indent_threshold
            and abs(cur.bbox[0] - prev.bbox[0]) <= 4.0
            and _SENTENCE_END_RE.search(prev.text)
        ):
            return False

    # Короткая завершённая строка с финальной пунктуацией
    text_width = max(100.0, page_right_edge - page_left_margin)
    short_margin = max(35.0, 0.12 * text_width)
    if _SENTENCE_END_RE.search(prev.text) and prev.bbox[2] < (page_right_edge - short_margin):
        return False
    if prev.text.rstrip().endswith(":"):
        return False

    return True


def _assemble_text_segment(
    lines: list[_VisualLine],
    *,
    body_font_size: float,
    page_left_margin: float,
    page_right_edge: float,
) -> list[_PageFlowBlock]:
    """Собрать последовательность визуальных строк в логические абзацы, списки и заголовки."""
    if not lines:
        return []

    gap_ratios: list[float] = []
    for prev_ln, cur_ln in zip(lines, lines[1:]):
        if abs(cur_ln.font_size - prev_ln.font_size) > max(1.2, 0.12 * prev_ln.font_size):
            continue
        ah = max(
            6.0,
            0.5 * ((prev_ln.bbox[3] - prev_ln.bbox[1]) + (cur_ln.bbox[3] - cur_ln.bbox[1])),
        )
        g = cur_ln.bbox[1] - prev_ln.bbox[3]
        if -0.2 * ah <= g <= 1.0 * ah:
            gap_ratios.append(g / ah)
    typical_gap_ratio = float(median(gap_ratios)) if gap_ratios else None

    groups: list[list[_VisualLine]] = [[lines[0]]]
    for cur in lines[1:]:
        if _should_merge_visual_lines(
            groups[-1],
            cur,
            body_font_size=body_font_size,
            page_left_margin=page_left_margin,
            page_right_edge=page_right_edge,
            typical_gap_ratio=typical_gap_ratio,
        ):
            groups[-1].append(cur)
        else:
            groups.append([cur])

    blocks: list[_PageFlowBlock] = []
    for grp in groups:
        merged = join_wrapped_lines([ln.text for ln in grp])
        if not merged:
            continue

        total_c = sum(ln.char_count for ln in grp)
        dom_sz = sum(ln.font_size * ln.char_count for ln in grp) / max(1, total_c)
        max_sz = max(ln.max_font_size for ln in grp)
        bold_c = sum(ln.char_count for ln in grp if ln.is_bold)
        is_bold = total_c > 0 and (bold_c / total_c) >= 0.7

        if _is_list_start(grp[0].text):
            blocks.append(
                _PageFlowBlock(
                    kind="list",
                    text=merged,
                    font_size=dom_sz,
                    is_bold=is_bold,
                )
            )
            continue

        heading_lvl = _classify_heading_level(
            merged,
            max_font_size=max_sz or body_font_size,
            is_bold=is_bold,
            body_font_size=body_font_size,
            line_count=len(grp),
        )
        if heading_lvl == 0 and len(grp) >= 2:
            per_line_levels = {
                _classify_heading_level(
                    ln.text, ln.max_font_size, ln.is_bold, body_font_size, 1
                )
                for ln in grp
            }
            if len(per_line_levels) == 1:
                only_lvl = next(iter(per_line_levels))
                if only_lvl > 0:
                    heading_lvl = only_lvl
        if heading_lvl == 2:
            blocks.append(
                _PageFlowBlock(
                    kind="heading",
                    text=f"## {merged}",
                    font_size=max_sz,
                    is_bold=is_bold,
                )
            )
        elif heading_lvl == 3:
            blocks.append(
                _PageFlowBlock(
                    kind="heading",
                    text=f"### {merged}",
                    font_size=max_sz,
                    is_bold=is_bold,
                )
            )
        else:
            blocks.append(
                _PageFlowBlock(
                    kind="paragraph",
                    text=merged,
                    font_size=dom_sz,
                    is_bold=is_bold,
                )
            )

    return blocks


def _can_merge_across_pages(prev: _PageFlowBlock, nxt: _PageFlowBlock) -> bool:
    """Проверить, является ли ``nxt`` продолжением абзаца ``prev`` через границу страницы."""
    if prev.kind != "paragraph" or nxt.kind != "paragraph":
        return False
    prev_text = prev.text.rstrip()
    nxt_text = nxt.text.lstrip()
    if not prev_text or not nxt_text:
        return False
    if _CROSS_PAGE_SENTENCE_END_RE.search(prev_text):
        return False
    if (
        _is_list_start(nxt_text)
        or _CAPTION_START_RE.match(nxt_text)
        or _NOTE_PREFIX_RE.match(nxt_text)
    ):
        return False
    if abs(prev.font_size - nxt.font_size) > max(1.2, 0.12 * prev.font_size):
        return False
    if prev.is_bold != nxt.is_bold:
        return False
    return True


def _render_flow_blocks(blocks: list[_PageFlowBlock]) -> str:
    """Собрать список блоков документа в итоговый Markdown (списки — через ``\\n``, блоки — через ``\\n\\n``)."""
    if not blocks:
        return ""
    parts: list[str] = [blocks[0].text]
    prev_kind = blocks[0].kind
    for blk in blocks[1:]:
        if prev_kind == "list" and blk.kind == "list":
            parts.append("\n" + blk.text)
        else:
            parts.append("\n\n" + blk.text)
        prev_kind = blk.kind
    raw_md = "".join(parts).strip()
    return "\n".join(line.rstrip() for line in raw_md.splitlines())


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
        edge_occurrences = (
            _collect_edge_occurrences(doc, page_indices, fitz, body_font_size)
            if strip_headers_footers
            else {}
        )

        result = PdfMarkdownResult(
            markdown="",
            total_pages=total_pages,
            processed_pages=[i + 1 for i in page_indices],
        )

        seen_xrefs: set[int] = set()
        seen_hashes: set[str] = set()
        image_counter = 0
        all_blocks: list[_PageFlowBlock] = []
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

            # Собираем элементы страницы с координатами (y0, x0) для сохранения порядка потока
            raw_flow: list[tuple[float, float, str, Any]] = []
            for bbox, _, md_table in table_items:
                raw_flow.append((bbox[1], bbox[0], "table", md_table))

            # 2. Визуальные строки текста
            page_dict = _get_page_text_dict(page, fitz)
            vlines = _extract_visual_lines(page_dict, table_rects, body_font_size)
            if strip_headers_footers:
                vlines = [
                    ln
                    for ln in vlines
                    if not _is_header_or_footer_line(
                        ln.bbox, ln.text, page_h, edge_occurrences
                    )
                ]

            if vlines:
                x0s = sorted(ln.bbox[0] for ln in vlines)
                x1s = sorted(ln.bbox[2] for ln in vlines)
                page_left_margin = x0s[len(x0s) // 6] if len(x0s) >= 4 else x0s[0]
                page_right_edge = x1s[int(len(x1s) * 0.9)] if len(x1s) >= 4 else x1s[-1]
            else:
                page_left_margin = 0.0
                page_right_edge = float(page.rect.width)

            for ln in vlines:
                raw_flow.append((ln.bbox[1], ln.bbox[0], "line", ln))

            # 3. Встроенные изображения (фильтр колонтитулов к изображениям не применяется)
            if extract_images:
                page_img_idx = 0
                for y_pos, x_pos, width, height, png_bytes, digest in _extract_page_images(
                    doc, page, fitz, seen_xrefs, seen_hashes
                ):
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
                    marker = (
                        f"![Изображение {image_counter} (стр. {page_num})]"
                        f"(images/{filename})"
                    )
                    raw_flow.append((y_pos, x_pos, "image", marker))

            raw_flow.sort(key=lambda item: (round(item[0], 1), round(item[1], 1)))

            # Группируем последовательные визуальные строки между таблицами/картинками в абзацы
            page_blocks: list[_PageFlowBlock] = []
            pending_lines: list[_VisualLine] = []

            def _flush_pending() -> None:
                if not pending_lines:
                    return
                page_blocks.extend(
                    _assemble_text_segment(
                        pending_lines,
                        body_font_size=body_font_size,
                        page_left_margin=page_left_margin,
                        page_right_edge=page_right_edge,
                    )
                )
                pending_lines.clear()

            for _, _, kind, payload in raw_flow:
                if kind == "line":
                    pending_lines.append(payload)
                else:
                    _flush_pending()
                    page_blocks.append(_PageFlowBlock(kind=kind, text=str(payload)))
            _flush_pending()

            if not page_blocks and page_num in result.scan_pages:
                page_blocks.append(
                    _PageFlowBlock(
                        kind="scan_comment",
                        text=f"<!-- Страница {page_num}: текстовый слой отсутствует (скан) -->",
                    )
                )

            # Аккуратная склейка абзаца, разорванного границей страницы
            if all_blocks and page_blocks and _can_merge_across_pages(all_blocks[-1], page_blocks[0]):
                all_blocks[-1].text = _join_two_lines(all_blocks[-1].text, page_blocks[0].text)
                page_blocks = page_blocks[1:]

            all_blocks.extend(page_blocks)

            if progress_callback is not None:
                progress_callback(
                    step_idx,
                    total_selected,
                    f"Обработана страница {page_num} ({step_idx}/{total_selected})",
                )

        result.markdown = _render_flow_blocks(all_blocks)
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


def _is_tab_allowed_after_prefix(prefix_text: str) -> bool:
    """Проверить, является ли табуляция ведущим отступом или табом после маркера списка."""
    stripped = prefix_text.strip()
    if not stripped:
        return True
    return bool(_LIST_MARKER_ONLY_RE.match(stripped))


def _iter_paragraph_inline_nodes(p_el: Any) -> list[Any]:
    """Собрать элементы ``w:t`` и ``w:tab`` внутри прямых runs абзаца (включая гиперссылки)."""
    w_r = qn("w:r")
    w_hyperlink = qn("w:hyperlink")
    w_t = qn("w:t")
    w_tab = qn("w:tab")
    nodes: list[Any] = []

    def _collect_from_run(run_el: Any) -> None:
        for child in run_el:
            if child.tag == w_t or child.tag == w_tab:
                nodes.append(child)

    for child in p_el:
        if child.tag == w_r:
            _collect_from_run(child)
        elif child.tag == w_hyperlink:
            for sub in child:
                if sub.tag == w_r:
                    _collect_from_run(sub)
    return nodes


def _next_text_char(nodes: list[Any], start_idx: int) -> str:
    """Найти первый символ следующего текстового узла ``w:t`` после ``start_idx``."""
    w_t = qn("w:t")
    for el in nodes[start_idx:]:
        if el.tag == w_t:
            txt = el.text or ""
            if txt:
                return txt[0]
    return ""


def _iter_all_paragraphs(container: Any, seen_p: set[int] | None = None) -> list[Any]:
    """Собрать все абзацы контейнера, включая ячейки таблиц и вложенных таблиц (без дублей)."""
    if seen_p is None:
        seen_p = set()
    result: list[Any] = []
    for paragraph in container.paragraphs:
        pid = id(paragraph._p)
        if pid not in seen_p:
            seen_p.add(pid)
            result.append(paragraph)
    for tbl in container.tables:
        for row in tbl.rows:
            for cell in row.cells:
                result.extend(_iter_all_paragraphs(cell, seen_p))
    return result


_IGNORED_PARAGRAPH_CHILD_TAGS: frozenset[str] = frozenset(
    {
        qn("w:pPr"),
        qn("w:bookmarkStart"),
        qn("w:bookmarkEnd"),
        qn("w:proofErr"),
        qn("w:permStart"),
        qn("w:permEnd"),
        qn("w:commentRangeStart"),
        qn("w:commentRangeEnd"),
    }
)


def _strip_run_trailing_spaces(run_el: Any) -> tuple[bool, bool]:
    """Обрезать хвостовые пробелы (``' '``, ``'\\u00a0'``) с конца одного ``w:r``.

    Возвращает ``(modified, should_stop)``: ``should_stop=True``, если встретился
    непробельный текст либо нетекстовый элемент (``w:drawing``, ``w:pict``, ``w:br``, ``w:tab`` и др.).
    """
    w_rpr = qn("w:rPr")
    w_t = qn("w:t")
    xml_space = qn("xml:space")
    modified = False

    for child in reversed(list(run_el)):
        if child.tag == w_rpr:
            continue
        if child.tag == w_t:
            raw = child.text or ""
            trimmed = raw.rstrip(" \u00a0")
            if trimmed != raw:
                child.text = trimmed
                modified = True
                if trimmed and (trimmed[0].isspace() or trimmed[-1].isspace()):
                    child.set(xml_space, "preserve")
                elif xml_space in child.attrib:
                    del child.attrib[xml_space]
            if trimmed:
                return modified, True
            continue
        # Любой нетекстовый инлайн-элемент (w:drawing, w:pict, w:br, w:tab и т.д.)
        return modified, True

    return modified, False


def _strip_container_trailing_spaces(container_el: Any) -> tuple[bool, bool]:
    """Обойти с конца runs абзаца (включая ``w:hyperlink``) и обрезать замыкающие пробелы."""
    w_r = qn("w:r")
    w_hyperlink = qn("w:hyperlink")
    modified = False

    for child in reversed(list(container_el)):
        if child.tag in _IGNORED_PARAGRAPH_CHILD_TAGS:
            continue
        if child.tag == w_r:
            r_mod, should_stop = _strip_run_trailing_spaces(child)
            if r_mod:
                modified = True
            if should_stop:
                return modified, True
            continue
        if child.tag == w_hyperlink:
            h_mod, should_stop = _strip_container_trailing_spaces(child)
            if h_mod:
                modified = True
            if should_stop:
                return modified, True
            continue
        return modified, True

    return modified, False


def _strip_paragraph_trailing_spaces(p_el: Any) -> bool:
    """Удалить хвостовые пробелы (``' '``, ``'\\u00a0'``) в конце абзаца ``w:p``."""
    modified, _ = _strip_container_trailing_spaces(p_el)
    return modified


def _cleanup_converted_docx(docx_path: Path | str) -> bool:
    """Пост-обработка готового DOCX после конвертации из PDF.

    1. Удаляет паразитные ``<w:tab/>`` / ``\\t`` посреди предложений в абзацах вне таблиц
       (сохраняя ведущие табы и табы сразу после маркеров списков).
    2. Удаляет хвостовые пробелы (``' '``, ``'\\u00a0'``) в конце всех абзацев документа,
       включая ячейки таблиц, не повреждая иллюстрации и разрывы (``w:drawing``, ``w:pict``, ``w:br``).
    """
    path = Path(docx_path)
    word_doc = DocxDocument(str(path))
    w_t = qn("w:t")
    w_tab = qn("w:tab")
    xml_space = qn("xml:space")
    modified = False

    for paragraph in word_doc.paragraphs:
        nodes = _iter_paragraph_inline_nodes(paragraph._p)
        if not nodes:
            continue

        prefix_text = ""
        for idx, el in enumerate(nodes):
            if el.tag == w_t:
                raw = el.text or ""
                if "\t" in raw:
                    parts = raw.split("\t")
                    rebuilt: list[str] = [parts[0]]
                    local_prefix = prefix_text + parts[0]
                    for part in parts[1:]:
                        if _is_tab_allowed_after_prefix(local_prefix):
                            rebuilt.append("\t")
                            local_prefix += "\t"
                        else:
                            if part:
                                nxt_ch = part[0]
                            else:
                                nxt_ch = _next_text_char(nodes, idx + 1)
                            if nxt_ch and not local_prefix.endswith(" ") and not nxt_ch.isspace():
                                rebuilt.append(" ")
                                local_prefix += " "
                            modified = True
                        rebuilt.append(part)
                        local_prefix += part
                    new_raw = "".join(rebuilt)
                    if new_raw != raw:
                        el.text = new_raw
                        if new_raw.startswith(" ") or new_raw.endswith(" "):
                            el.set(xml_space, "preserve")
                    prefix_text = local_prefix
                else:
                    prefix_text += raw
            elif el.tag == w_tab:
                if _is_tab_allowed_after_prefix(prefix_text):
                    prefix_text += "\t"
                    continue

                nxt_ch = _next_text_char(nodes, idx + 1)
                need_space = bool(nxt_ch) and not prefix_text.endswith(" ") and not nxt_ch.isspace()
                parent = el.getparent()
                if parent is not None:
                    if need_space:
                        t_el = OxmlElement("w:t")
                        t_el.set(xml_space, "preserve")
                        t_el.text = " "
                        parent.replace(el, t_el)
                        prefix_text += " "
                    else:
                        parent.remove(el)
                    modified = True

    for paragraph in _iter_all_paragraphs(word_doc):
        if _strip_paragraph_trailing_spaces(paragraph._p):
            modified = True

    if modified:
        word_doc.save(str(path))
    return modified


def _cleanup_docx_inline_tabs(docx_path: Path | str) -> bool:
    """Совместимый алиас пост-обработки DOCX (табуляции и хвостовые пробелы)."""
    return _cleanup_converted_docx(docx_path)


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
        if engine == "pdf2docx":
            try:
                _cleanup_converted_docx(dst)
            except Exception as exc:  # noqa: BLE001
                warnings.append(f"Пост-обработка DOCX пропущена ({exc}).")
            if progress_callback is not None:
                progress_callback(
                    len(page_indices),
                    len(page_indices),
                    f"Конвертация завершена ({len(page_indices)} стр.)",
                )
        else:
            try:
                _cleanup_converted_docx(dst)
            except Exception:  # noqa: BLE001
                pass
    else:
        _convert_pdf_to_docx_native(
            src, dst, page_indices, progress_callback=progress_callback
        )
        engine = "pymupdf_native"
        try:
            _cleanup_converted_docx(dst)
        except Exception:  # noqa: BLE001
            pass

    return PdfDocxResult(
        docx_path=dst,
        total_pages=total_pages,
        processed_pages=[i + 1 for i in page_indices],
        scan_pages=scan_pages,
        engine=engine,
        warnings=warnings,
    )
