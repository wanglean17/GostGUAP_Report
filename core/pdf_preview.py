"""Рендеринг страниц PDF в PNG-изображения для предпросмотра (PyMuPDF / fitz).

Модуль не зависит от PySide6. При отсутствии PyMuPDF деградирует мягко.
"""

from __future__ import annotations

import shutil
import tempfile
from pathlib import Path
from typing import Any


DEFAULT_THUMBNAIL_DPI = 72
DEFAULT_VIEWER_DPI = 144
MIN_DPI = 36
MAX_DPI = 300


def _import_fitz() -> Any | None:
    try:
        import pymupdf as fitz  # type: ignore[import-not-found]
    except ImportError:
        try:
            import fitz  # type: ignore[import-not-found,no-redef]
        except Exception:  # noqa: BLE001
            return None
    except Exception:  # noqa: BLE001
        return None
    return fitz


def is_pymupdf_available() -> bool:
    """Проверить, установлен ли PyMuPDF (fitz)."""
    return _import_fitz() is not None


def create_preview_temp_dir() -> Path:
    """Создать временный каталог для PDF-предпросмотра."""
    return Path(tempfile.mkdtemp(prefix="gostguap_pdf_"))


def cleanup_preview_path(path: Path | str | None) -> None:
    """Безопасно удалить временный PDF-файл или временный каталог предпросмотра."""
    if path is None:
        return
    p = Path(path)
    try:
        if p.is_dir():
            shutil.rmtree(p, ignore_errors=True)
        elif p.exists():
            p.unlink(missing_ok=True)
    except OSError:
        pass


class PdfPreviewRenderer:
    """Кэширующий рендерер страниц PDF в PNG-байты на базе PyMuPDF."""

    def __init__(
        self,
        source: Path | str | bytes,
        *,
        max_cache_entries: int = 64,
    ) -> None:
        fitz = _import_fitz()
        if fitz is None:
            raise RuntimeError("Пакет PyMuPDF (pymupdf) не установлен.")

        self._cache: dict[tuple[int, int], bytes] = {}
        self._max_cache_entries = max(4, int(max_cache_entries))
        self._source_path: Path | None = None

        if isinstance(source, (bytes, bytearray)):
            self._doc = fitz.open(stream=bytes(source), filetype="pdf")
        else:
            p = Path(source)
            if not p.is_file():
                raise FileNotFoundError(f"PDF-файл не найден: {p}")
            self._source_path = p
            self._doc = fitz.open(str(p))

    @property
    def source_path(self) -> Path | None:
        return self._source_path

    @property
    def is_closed(self) -> bool:
        return self._doc is None or bool(getattr(self._doc, "is_closed", False))

    def page_count(self) -> int:
        if self.is_closed:
            return 0
        return int(len(self._doc))

    def render_page_png(
        self,
        page_index: int,
        dpi: int = DEFAULT_VIEWER_DPI,
    ) -> bytes:
        """Отрендерить страницу ``page_index`` (0-based) в PNG-байты с кэшированием."""
        if self.is_closed:
            raise RuntimeError("PDF-документ уже закрыт.")
        count = self.page_count()
        if page_index < 0 or page_index >= count:
            raise IndexError(f"Индекс страницы вне диапазона: {page_index} (всего {count}).")

        clamped_dpi = max(MIN_DPI, min(MAX_DPI, int(dpi)))
        key = (page_index, clamped_dpi)
        cached = self._cache.get(key)
        if cached is not None:
            return cached

        page = self._doc.load_page(page_index)
        pix = page.get_pixmap(dpi=clamped_dpi, alpha=False)
        png_bytes = bytes(pix.tobytes("png"))

        if len(self._cache) >= self._max_cache_entries:
            oldest_key = next(iter(self._cache))
            self._cache.pop(oldest_key, None)
        self._cache[key] = png_bytes
        return png_bytes

    def render_thumbnails(self, dpi: int = DEFAULT_THUMBNAIL_DPI) -> list[bytes]:
        """Отрендерить миниатюры всех страниц документа."""
        return [self.render_page_png(i, dpi=dpi) for i in range(self.page_count())]

    def clear_cache(self) -> None:
        self._cache.clear()

    def close(self) -> None:
        self._cache.clear()
        if self._doc is not None:
            try:
                if not getattr(self._doc, "is_closed", False):
                    self._doc.close()
            except Exception:  # noqa: BLE001
                pass
            self._doc = None

    def __enter__(self) -> PdfPreviewRenderer:
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        self.close()
