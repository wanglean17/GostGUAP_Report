"""Headless-сборщик составных рисунков ГОСТ с подписями «а)», «б)», «в)», «г)».

Работает на базе Pillow, строго без импортов PySide6.
Целевой кегль подписей подрисунков масштабируется под ширину вёрстки (по умолчанию 16,5 см)
так, чтобы в итоговом .docx буквы совпадали с ``body_font_size`` профиля (12 или 14 пт).
"""

from __future__ import annotations

from dataclasses import dataclass
import io
import os
from pathlib import Path
from typing import Sequence

from PIL import Image, ImageDraw, ImageFont, ImageOps

SUBFIGURE_LETTERS: tuple[str, ...] = ("а", "б", "в", "г")
SUPPORTED_LAYOUTS: tuple[str, ...] = ("auto", "2x1", "1x2", "2x2", "3x1")
MIN_SUBFIGURES = 2
MAX_SUBFIGURES = 4

DEFAULT_TARGET_WIDTH_CM = 16.5
DEFAULT_MIN_CANVAS_WIDTH_PX = 1650  # ~254 dpi при 16,5 см — чёткий текст и границы


class ImageComposeError(ValueError):
    """Ошибка входных данных или параметров склейки составного рисунка."""


@dataclass(frozen=True)
class CompositeFigureOptions:
    """Параметры компоновки составного рисунка."""

    layout: str = "auto"  # "auto" | "2x1" | "1x2" | "2x2" | "3x1"
    sub_captions: tuple[str, ...] = ()
    gap_px: int = 24
    margin_px: int = 16
    draw_border: bool = True
    border_color: str = "#808080"
    border_width_pt: float = 0.5
    label_font_pt: float = 12.0
    target_width_cm: float = DEFAULT_TARGET_WIDTH_CM
    min_canvas_width_px: int = DEFAULT_MIN_CANVAS_WIDTH_PX


def resolve_times_font_path() -> str | None:
    """Найти системный шрифт Times New Roman (или академический fallback)."""
    win_dir = os.environ.get("WINDIR", r"C:\Windows")
    candidates = [
        Path(win_dir) / "Fonts" / "times.ttf",
        Path(win_dir) / "Fonts" / "TIMES.TTF",
        Path(win_dir) / "Fonts" / "arial.ttf",
        Path(win_dir) / "Fonts" / "ARIAL.TTF",
        Path("/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf"),
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf"),
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
    ]
    for path in candidates:
        if path.is_file():
            return str(path)
    return None


def _load_font(size_px: int) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    font_path = resolve_times_font_path()
    px = max(10, int(size_px))
    if font_path:
        try:
            return ImageFont.truetype(font_path, size=px)
        except OSError:
            pass
    try:
        return ImageFont.load_default(size=px)
    except TypeError:
        return ImageFont.load_default()


def compute_label_font_px(
    canvas_width_px: int,
    label_font_pt: float,
    target_width_cm: float = DEFAULT_TARGET_WIDTH_CM,
) -> int:
    """Пересчитать целевой кегль в пунктах (при ширине ``target_width_cm``) в пиксели."""
    width_in = max(1.0, float(target_width_cm)) / 2.54
    effective_dpi = max(72.0, float(canvas_width_px) / width_in)
    return max(12, int(round(float(label_font_pt) * effective_dpi / 72.0)))


def choose_grid_layout(count: int, layout: str = "auto") -> tuple[int, int]:
    """Вернуть ``(cols, rows)`` для заданного числа подрисунков (2–4)."""
    if count < MIN_SUBFIGURES or count > MAX_SUBFIGURES:
        raise ImageComposeError(
            f"Для составного рисунка нужно от {MIN_SUBFIGURES} до {MAX_SUBFIGURES} изображений (получено: {count})."
        )
    key = (layout or "auto").strip().lower()
    if key == "2x1":
        return (2, 1) if count == 2 else ((2, 2) if count > 2 else (2, 1))
    if key == "1x2":
        return (1, count)
    if key == "2x2":
        return (2, 2)
    if key == "3x1":
        return (min(3, count), 1 if count <= 3 else 2)
    # auto
    if count == 2:
        return (2, 1)
    if count == 3:
        return (2, 2)
    return (2, 2)


def _open_rgb_image(item: str | Path | Image.Image) -> Image.Image:
    if isinstance(item, Image.Image):
        img = item
    else:
        p = Path(item)
        if not p.is_file():
            raise ImageComposeError(f"Файл изображения не найден: {p}")
        with Image.open(p) as opened:
            img = ImageOps.exif_transpose(opened).copy()
    if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
        rgba = img.convert("RGBA")
        bg = Image.new("RGB", rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[3])
        return bg
    return img.convert("RGB")


def _wrap_text(
    draw: ImageDraw.ImageDraw,
    text: str,
    font: ImageFont.FreeTypeFont | ImageFont.ImageFont,
    max_width: int,
) -> list[str]:
    clean = " ".join((text or "").split())
    if not clean:
        return []
    bbox = draw.textbbox((0, 0), clean, font=font)
    if (bbox[2] - bbox[0]) <= max_width:
        return [clean]
    words = clean.split(" ")
    lines: list[str] = []
    cur = ""
    for w in words:
        cand = f"{cur} {w}".strip()
        cb = draw.textbbox((0, 0), cand, font=font)
        if cur and (cb[2] - cb[0]) > max_width:
            lines.append(cur)
            cur = w
        else:
            cur = cand
    if cur:
        lines.append(cur)
    return lines[:3]


def format_subfigure_label(index: int, extra_caption: str = "") -> str:
    """Сформировать подпись вида ``а)`` или ``а) до оптимизации``."""
    letter = SUBFIGURE_LETTERS[index] if 0 <= index < len(SUBFIGURE_LETTERS) else str(index + 1)
    clean = (extra_caption or "").strip()
    return f"{letter}) {clean}" if clean else f"{letter})"


def compose_figures(
    images: Sequence[str | Path | Image.Image],
    options: CompositeFigureOptions | None = None,
) -> Image.Image:
    """Склеить 2–4 изображения в единый составной рисунок ГОСТ на белом фоне."""
    opts = options or CompositeFigureOptions()
    count = len(images)
    if count < MIN_SUBFIGURES or count > MAX_SUBFIGURES:
        raise ImageComposeError(
            f"Для составного рисунка требуется от {MIN_SUBFIGURES} до {MAX_SUBFIGURES} изображений (получено: {count})."
        )

    pil_images = [_open_rgb_image(it) for it in images]
    cols, rows = choose_grid_layout(count, opts.layout)

    # Расчёт размера ячейки, чтобы все подрисунки имели единый аккуратный масштаб
    gap = max(8, int(opts.gap_px))
    margin = max(8, int(opts.margin_px))
    min_canvas_w = max(600, int(opts.min_canvas_width_px))

    natural_cell_w = max(img.width for img in pil_images)
    natural_cell_h = max(img.height for img in pil_images)
    aspect = max(0.35, min(3.5, natural_cell_w / max(1, natural_cell_h)))

    min_cell_w_for_canvas = (min_canvas_w - 2 * margin - (cols - 1) * gap) // cols
    cell_w = max(natural_cell_w, min_cell_w_for_canvas, 320)
    cell_h = max(240, int(round(cell_w / aspect)))
    # Ограничиваем чрезмерно гигантские полотна для 4K-скриншотов (но сохраняем высокое качество ~300 dpi).
    max_canvas_w = 2800
    est_canvas_w = 2 * margin + cols * cell_w + (cols - 1) * gap
    if est_canvas_w > max_canvas_w:
        scale = (max_canvas_w - 2 * margin - (cols - 1) * gap) / max(1, cols * cell_w)
        cell_w = max(300, int(round(cell_w * scale)))
        cell_h = max(220, int(round(cell_h * scale)))

    canvas_w = 2 * margin + cols * cell_w + (cols - 1) * gap
    font_px = compute_label_font_px(canvas_w, opts.label_font_pt, opts.target_width_cm)
    font = _load_font(font_px)

    border_px = 0
    if opts.draw_border:
        width_in = max(1.0, float(opts.target_width_cm)) / 2.54
        effective_dpi = max(72.0, float(canvas_w) / width_in)
        border_px = max(1, int(round(float(opts.border_width_pt) * effective_dpi / 72.0)))

    # Предварительно замеряем высоту подписей по каждой строке
    probe = Image.new("RGB", (canvas_w, 64), (255, 255, 255))
    probe_draw = ImageDraw.Draw(probe)
    line_step = int(round(font_px * 1.25))
    label_pad_top = max(8, int(round(font_px * 0.35)))
    label_pad_bottom = max(6, int(round(font_px * 0.2)))

    wrapped_labels: list[list[str]] = []
    for idx in range(count):
        extra = opts.sub_captions[idx] if idx < len(opts.sub_captions) else ""
        full_lbl = format_subfigure_label(idx, extra)
        wrapped_labels.append(_wrap_text(probe_draw, full_lbl, font, max(80, cell_w - 8)))

    row_label_heights: list[int] = []
    for r in range(rows):
        max_lines = 1
        for c in range(cols):
            idx = r * cols + c
            if idx < count:
                max_lines = max(max_lines, len(wrapped_labels[idx]))
        row_label_heights.append(label_pad_top + max_lines * line_step + label_pad_bottom)

    canvas_h = (
        2 * margin
        + rows * cell_h
        + sum(row_label_heights)
        + max(0, rows - 1) * gap
    )

    canvas = Image.new("RGB", (canvas_w, canvas_h), (255, 255, 255))
    draw = ImageDraw.Draw(canvas)

    resampling = getattr(getattr(Image, "Resampling", Image), "LANCZOS", Image.BICUBIC)
    y_cursor = margin
    for r in range(rows):
        # Центрируем неполную последнюю строку (например 3 картинки в сетке 2×2).
        items_in_row = min(cols, count - r * cols)
        if items_in_row <= 0:
            break
        row_width = items_in_row * cell_w + (items_in_row - 1) * gap
        x_start = (canvas_w - row_width) // 2
        for local_c in range(items_in_row):
            idx = r * cols + local_c
            x = x_start + local_c * (cell_w + gap)
            y = y_cursor

            img = pil_images[idx]
            inner_pad = border_px
            avail_w = max(16, cell_w - 2 * inner_pad)
            avail_h = max(16, cell_h - 2 * inner_pad)
            scale = min(avail_w / max(1, img.width), avail_h / max(1, img.height))
            new_w = max(1, int(round(img.width * scale)))
            new_h = max(1, int(round(img.height * scale)))
            resized = img.resize((new_w, new_h), resampling)

            paste_x = x + (cell_w - new_w) // 2
            paste_y = y + (cell_h - new_h) // 2
            canvas.paste(resized, (paste_x, paste_y))

            if opts.draw_border and border_px > 0:
                draw.rectangle(
                    [paste_x - border_px, paste_y - border_px, paste_x + new_w + border_px - 1, paste_y + new_h + border_px - 1],
                    outline=opts.border_color,
                    width=border_px,
                )

            # Центрированная подпись под картинкой (ровно на уровне низа ячейки)
            text_y = y + cell_h + label_pad_top
            for line_text in wrapped_labels[idx]:
                tb = draw.textbbox((0, 0), line_text, font=font)
                tw = tb[2] - tb[0]
                tx = x + (cell_w - tw) // 2
                draw.text((tx, text_y), line_text, fill=(0, 0, 0), font=font)
                text_y += line_step

        y_cursor += cell_h + row_label_heights[r] + gap

    return canvas


def compose_figures_to_png_bytes(
    images: Sequence[str | Path | Image.Image],
    options: CompositeFigureOptions | None = None,
) -> bytes:
    """Склеить изображения и вернуть PNG-байты."""
    img = compose_figures(images, options)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def compose_figures_to_png(
    images: Sequence[str | Path | Image.Image],
    output_path: str | Path,
    options: CompositeFigureOptions | None = None,
) -> Path:
    """Склеить изображения и сохранить результат в PNG-файл."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    img = compose_figures(images, options)
    img.save(out, format="PNG")
    return out
