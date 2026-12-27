"""Встроенный быстрый редактор скриншотов для GostGUAP Report (PySide6 + QPainter)."""

from __future__ import annotations

from dataclasses import dataclass
import math
from pathlib import Path
from typing import Sequence

from PySide6.QtCore import QPointF, QRect, QRectF, QSize, Qt, Signal
from PySide6.QtGui import (
    QColor,
    QImage,
    QKeyEvent,
    QKeySequence,
    QMouseEvent,
    QPainter,
    QPainterPath,
    QPaintEvent,
    QPen,
    QPolygonF,
    QShortcut,
)
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from ui.theme import theme_colors

# Цвета редактора (согласованы с тёмной темой и требованиями ГОСТ)
ANNOTATION_COLOR_HEX = "#D92D20"
BORDER_COLOR_HEX = "#808080"
CANVAS_BG_HEX = "#20242D"
CANVAS_BORDER_HEX = "#323A4A"
CROP_ACCENT_HEX = "#5893FF"

# Ширина печатной области A4 по ГОСТ (16.5 см = 165 мм ≈ 467.7165 pt)
PRINT_WIDTH_PT = 16.5 / 2.54 * 72.0
BORDER_WIDTH_PT = 0.5

THICKNESS_OPTIONS: tuple[tuple[str, str], ...] = (
    ("thin", "Тонкая"),
    ("medium", "Средняя"),
    ("thick", "Толстая"),
)

_THICKNESS_FACTORS: dict[str, tuple[float, float]] = {
    # (минимальная толщина в px, доля от max(w, h))
    "thin": (2.0, 0.0025),
    "medium": (3.0, 0.0042),
    "thick": (5.0, 0.0068),
}

_HANDLE_SIZE_PX = 8.0
_HANDLE_HIT_RADIUS_PX = 10.0
_MIN_CROP_SIZE_PX = 8


@dataclass(frozen=True)
class Annotation:
    """Векторная аннотация в пиксельных координатах текущего изображения."""

    kind: str  # "rect" | "arrow"
    p1: QPointF
    p2: QPointF
    thickness: str = "medium"
    color: str = ANNOTATION_COLOR_HEX


@dataclass
class _EditorSnapshot:
    """Снимок состояния редактора для стека отмены (Undo)."""

    image: QImage
    annotations: list[Annotation]
    border_enabled: bool


def compute_border_px(image_width: int) -> int:
    """Вычислить толщину тонкой серой рамки (~0.5 pt при ширине рисунка 16.5 см), минимум 1 px."""
    if image_width <= 0:
        return 1
    px = int(round(image_width * (BORDER_WIDTH_PT / PRINT_WIDTH_PT)))
    return max(1, px)


def compute_stroke_px(image_width: int, image_height: int, preset: str = "medium") -> float:
    """Вычислить читаемую толщину линии аннотации относительно размеров изображения."""
    min_px, factor = _THICKNESS_FACTORS.get(preset, _THICKNESS_FACTORS["medium"])
    base = max(1, image_width, image_height)
    return max(min_px, base * factor)


def clamp_crop_rect(rect: QRect, image_size: QSize) -> QRect:
    """Нормализовать и ограничить прямоугольник обрезки границами изображения."""
    w = image_size.width()
    h = image_size.height()
    if w <= 0 or h <= 0:
        return QRect()
    norm = rect.normalized()
    left = max(0, min(norm.left(), w - 1))
    top = max(0, min(norm.top(), h - 1))
    right = max(left, min(norm.right(), w - 1))
    bottom = max(top, min(norm.bottom(), h - 1))
    return QRect(left, top, right - left + 1, bottom - top + 1)


def apply_crop(image: QImage, rect: QRect) -> QImage:
    """Обрезать QImage по прямоугольнику (в координатах изображения)."""
    if image.isNull():
        return QImage()
    clamped = clamp_crop_rect(rect, image.size())
    if clamped.width() <= 0 or clamped.height() <= 0:
        return image.copy()
    return image.copy(clamped)


def _draw_annotation(
    painter: QPainter,
    ann: Annotation,
    image_width: int,
    image_height: int,
) -> None:
    color = QColor(ann.color)
    stroke = compute_stroke_px(image_width, image_height, ann.thickness)

    if ann.kind == "rect":
        pen = QPen(color, stroke, Qt.PenStyle.SolidLine, Qt.PenCapStyle.SquareCap, Qt.PenJoinStyle.MiterJoin)
        painter.setPen(pen)
        painter.setBrush(Qt.BrushStyle.NoBrush)
        rect = QRectF(ann.p1, ann.p2).normalized()
        painter.drawRect(rect)
        return

    if ann.kind == "arrow":
        dx = ann.p2.x() - ann.p1.x()
        dy = ann.p2.y() - ann.p1.y()
        length = math.hypot(dx, dy)
        if length < 1e-3:
            return

        angle = math.atan2(dy, dx)
        head_len = min(length * 0.45, max(12.0, stroke * 4.2))
        head_angle = math.radians(26.0)

        # Останавливаем стержень чуть до острия, чтобы кончик стрелки оставался острым
        shaft_end = QPointF(
            ann.p2.x() - math.cos(angle) * (head_len * 0.65),
            ann.p2.y() - math.sin(angle) * (head_len * 0.65),
        )
        pen = QPen(color, stroke, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)
        painter.setPen(pen)
        painter.drawLine(ann.p1, shaft_end)

        left_wing = QPointF(
            ann.p2.x() - head_len * math.cos(angle - head_angle),
            ann.p2.y() - head_len * math.sin(angle - head_angle),
        )
        right_wing = QPointF(
            ann.p2.x() - head_len * math.cos(angle + head_angle),
            ann.p2.y() - head_len * math.sin(angle + head_angle),
        )
        head_poly = QPolygonF([ann.p2, left_wing, right_wing])
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(color)
        painter.drawPolygon(head_poly)


def _draw_outer_border(painter: QPainter, width: int, height: int, border_px: int) -> None:
    if width <= 0 or height <= 0 or border_px <= 0:
        return
    t = min(border_px, max(1, min(width, height) // 2))
    color = QColor(BORDER_COLOR_HEX)
    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, False)
    painter.fillRect(0, 0, width, t, color)
    painter.fillRect(0, height - t, width, t, color)
    painter.fillRect(0, t, t, max(0, height - 2 * t), color)
    painter.fillRect(width - t, t, t, max(0, height - 2 * t), color)
    painter.restore()


def render_edited_image(
    base_image: QImage,
    annotations: Sequence[Annotation],
    *,
    border_enabled: bool = False,
) -> QImage:
    """Сформировать итоговый QImage в исходном разрешении с аннотациями и рамкой."""
    if base_image.isNull():
        return QImage()

    result = base_image.convertToFormat(QImage.Format.Format_ARGB32)
    painter = QPainter(result)
    try:
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        w = result.width()
        h = result.height()
        for ann in annotations:
            _draw_annotation(painter, ann, w, h)
        if border_enabled:
            _draw_outer_border(painter, w, h, compute_border_px(w))
    finally:
        painter.end()
    return result


class ScreenshotCanvas(QWidget):
    """Интерактивный канвас с авто-подгонкой (Fit), точным пересчётом координат и инструментами."""

    state_changed = Signal()
    crop_selection_changed = Signal(bool)

    _PADDING = 18.0

    def __init__(self, image: QImage, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setMouseTracking(True)
        self.setMinimumSize(480, 320)

        self._original_image: QImage = image.convertToFormat(QImage.Format.Format_ARGB32)
        self._base_image: QImage = self._original_image.copy()
        self._annotations: list[Annotation] = []
        self._border_enabled: bool = False
        self._undo_stack: list[_EditorSnapshot] = []

        self._tool: str = "rect"  # "crop" | "rect" | "arrow"
        self._thickness: str = "medium"

        # Состояние активного рисования аннотации
        self._draft_annotation: Annotation | None = None
        self._drawing_active: bool = False

        # Состояние выделения обрезки (в координатах текущего _base_image)
        self._crop_rect: QRectF | None = None
        self._crop_mode: str | None = None  # "new" | "move" | handle name ("tl", "t", ...)
        self._crop_drag_start_img: QPointF = QPointF()
        self._crop_rect_at_drag_start: QRectF = QRectF()

        self._cached_preview: QImage | None = None
        self._update_cursor()

    # ------------------------------------------------------------------
    # Состояние и операции
    # ------------------------------------------------------------------

    @property
    def image_size(self) -> QSize:
        return self._base_image.size()

    @property
    def tool(self) -> str:
        return self._tool

    def set_tool(self, tool: str) -> None:
        if tool not in ("crop", "rect", "arrow"):
            return
        self._tool = tool
        self._draft_annotation = None
        self._drawing_active = False
        if tool != "crop" and self._crop_rect is not None:
            self._crop_rect = None
            self._crop_mode = None
            self.crop_selection_changed.emit(False)
        self._update_cursor()
        self.update()

    def set_thickness(self, preset: str) -> None:
        if preset in _THICKNESS_FACTORS:
            self._thickness = preset

    def border_enabled(self) -> bool:
        return self._border_enabled

    def set_border_enabled(self, enabled: bool, *, record_undo: bool = True) -> None:
        if self._border_enabled == enabled:
            return
        if record_undo:
            self._push_undo()
        self._border_enabled = enabled
        self._invalidate_preview()
        self.state_changed.emit()
        self.update()

    def replace_base_image(self, image: QImage) -> None:
        """Заменить базовое изображение (например, на собранный составной рисунок) с сохранением undo."""
        self._push_undo()
        self._base_image = image.convertToFormat(QImage.Format.Format_ARGB32)
        self._annotations.clear()
        self._crop_rect = None
        self._crop_mode = None
        self._invalidate_preview()
        self.crop_selection_changed.emit(False)
        self.state_changed.emit()
        self.update()

    def can_undo(self) -> bool:
        return bool(self._undo_stack)

    def has_crop_selection(self) -> bool:
        return self._crop_rect is not None and self._crop_rect.width() >= _MIN_CROP_SIZE_PX and self._crop_rect.height() >= _MIN_CROP_SIZE_PX

    def has_changes(self) -> bool:
        return (
            bool(self._annotations)
            or self._border_enabled
            or self._base_image.size() != self._original_image.size()
            or self._base_image != self._original_image
        )

    def _push_undo(self) -> None:
        self._undo_stack.append(
            _EditorSnapshot(
                image=self._base_image.copy(),
                annotations=list(self._annotations),
                border_enabled=self._border_enabled,
            )
        )

    def _invalidate_preview(self) -> None:
        self._cached_preview = None

    def _get_preview_image(self) -> QImage:
        if self._cached_preview is None:
            self._cached_preview = render_edited_image(
                self._base_image,
                self._annotations,
                border_enabled=self._border_enabled,
            )
        return self._cached_preview

    def result_image(self) -> QImage:
        return render_edited_image(
            self._base_image,
            self._annotations,
            border_enabled=self._border_enabled,
        )

    def add_annotation(self, ann: Annotation) -> None:
        self._push_undo()
        self._annotations.append(ann)
        self._invalidate_preview()
        self.state_changed.emit()
        self.update()

    def apply_crop_rect(self, rect: QRect | QRectF | None = None) -> bool:
        target = rect if rect is not None else self._crop_rect
        if target is None:
            return False
        qrect = target.toAlignedRect() if isinstance(target, QRectF) else QRect(target)
        clamped = clamp_crop_rect(qrect, self._base_image.size())
        if clamped.width() < _MIN_CROP_SIZE_PX or clamped.height() < _MIN_CROP_SIZE_PX:
            return False

        # Перед обрезкой запекаем текущие аннотации в базовое изображение, чтобы они не сместились
        self._push_undo()
        baked = render_edited_image(self._base_image, self._annotations, border_enabled=False)
        self._base_image = apply_crop(baked, clamped)
        self._annotations.clear()
        self._crop_rect = None
        self._crop_mode = None
        self._invalidate_preview()
        self.crop_selection_changed.emit(False)
        self.state_changed.emit()
        self.update()
        return True

    def cancel_crop_selection(self) -> None:
        if self._crop_rect is None:
            return
        self._crop_rect = None
        self._crop_mode = None
        self.crop_selection_changed.emit(False)
        self.update()

    def undo(self) -> bool:
        if not self._undo_stack:
            return False
        snap = self._undo_stack.pop()
        self._base_image = snap.image
        self._annotations = snap.annotations
        self._border_enabled = snap.border_enabled
        self._crop_rect = None
        self._crop_mode = None
        self._draft_annotation = None
        self._drawing_active = False
        self._invalidate_preview()
        self.crop_selection_changed.emit(False)
        self.state_changed.emit()
        self.update()
        return True

    def reset_all(self) -> None:
        if not self.has_changes() and self._crop_rect is None:
            return
        self._push_undo()
        self._base_image = self._original_image.copy()
        self._annotations.clear()
        self._border_enabled = False
        self._crop_rect = None
        self._crop_mode = None
        self._draft_annotation = None
        self._drawing_active = False
        self._invalidate_preview()
        self.crop_selection_changed.emit(False)
        self.state_changed.emit()
        self.update()

    # ------------------------------------------------------------------
    # Геометрия отображения и пересчёт координат (Fit + HiDPI-safe)
    # ------------------------------------------------------------------

    def image_display_rect(self) -> QRectF:
        """Прямоугольник отображения изображения в логических координатах виджета."""
        img_w = self._base_image.width()
        img_h = self._base_image.height()
        if img_w <= 0 or img_h <= 0:
            return QRectF()

        avail_w = max(1.0, float(self.width()) - 2.0 * self._PADDING)
        avail_h = max(1.0, float(self.height()) - 2.0 * self._PADDING)
        scale = min(avail_w / img_w, avail_h / img_h)
        disp_w = img_w * scale
        disp_h = img_h * scale
        left = (self.width() - disp_w) / 2.0
        top = (self.height() - disp_h) / 2.0
        return QRectF(left, top, disp_w, disp_h)

    def widget_to_image(self, pos: QPointF, *, clamp: bool = True) -> QPointF:
        """Перевести логические координаты виджета в пиксельные координаты исходного QImage."""
        disp = self.image_display_rect()
        if disp.width() <= 0 or disp.height() <= 0:
            return QPointF(0.0, 0.0)
        x = (pos.x() - disp.left()) * (self._base_image.width() / disp.width())
        y = (pos.y() - disp.top()) * (self._base_image.height() / disp.height())
        if clamp:
            x = max(0.0, min(x, float(self._base_image.width())))
            y = max(0.0, min(y, float(self._base_image.height())))
        return QPointF(x, y)

    def image_to_widget(self, pos: QPointF) -> QPointF:
        """Перевести пиксельные координаты QImage в логические координаты виджета."""
        disp = self.image_display_rect()
        img_w = self._base_image.width()
        img_h = self._base_image.height()
        if img_w <= 0 or img_h <= 0 or disp.width() <= 0 or disp.height() <= 0:
            return QPointF(0.0, 0.0)
        x = disp.left() + pos.x() * (disp.width() / img_w)
        y = disp.top() + pos.y() * (disp.height() / img_h)
        return QPointF(x, y)

    def _image_rect_to_widget(self, rect: QRectF) -> QRectF:
        tl = self.image_to_widget(rect.topLeft())
        br = self.image_to_widget(rect.bottomRight())
        return QRectF(tl, br).normalized()

    # ------------------------------------------------------------------
    # Ручки обрезки (Crop)
    # ------------------------------------------------------------------

    def _crop_handles_widget(self) -> dict[str, QPointF]:
        if self._crop_rect is None:
            return {}
        r = self._image_rect_to_widget(self._crop_rect)
        cx = (r.left() + r.right()) / 2.0
        cy = (r.top() + r.bottom()) / 2.0
        return {
            "tl": r.topLeft(),
            "t": QPointF(cx, r.top()),
            "tr": r.topRight(),
            "r": QPointF(r.right(), cy),
            "br": r.bottomRight(),
            "b": QPointF(cx, r.bottom()),
            "bl": r.bottomLeft(),
            "l": QPointF(r.left(), cy),
        }

    def _hit_test_crop(self, widget_pos: QPointF) -> str | None:
        if self._crop_rect is None:
            return None
        for name, pt in self._crop_handles_widget().items():
            if math.hypot(widget_pos.x() - pt.x(), widget_pos.y() - pt.y()) <= _HANDLE_HIT_RADIUS_PX:
                return name
        r = self._image_rect_to_widget(self._crop_rect)
        if r.contains(widget_pos):
            return "move"
        return None

    def _update_cursor(self, widget_pos: QPointF | None = None) -> None:
        if self._tool != "crop":
            self.setCursor(Qt.CursorShape.CrossCursor)
            return
        hit = self._hit_test_crop(widget_pos) if widget_pos is not None else None
        cursor_map = {
            "tl": Qt.CursorShape.SizeFDiagCursor,
            "br": Qt.CursorShape.SizeFDiagCursor,
            "tr": Qt.CursorShape.SizeBDiagCursor,
            "bl": Qt.CursorShape.SizeBDiagCursor,
            "t": Qt.CursorShape.SizeVerCursor,
            "b": Qt.CursorShape.SizeVerCursor,
            "l": Qt.CursorShape.SizeHorCursor,
            "r": Qt.CursorShape.SizeHorCursor,
            "move": Qt.CursorShape.SizeAllCursor,
        }
        self.setCursor(cursor_map.get(hit, Qt.CursorShape.CrossCursor))

    # ------------------------------------------------------------------
    # События мыши
    # ------------------------------------------------------------------

    def mousePressEvent(self, event: QMouseEvent) -> None:
        if event.button() != Qt.MouseButton.LeftButton:
            super().mousePressEvent(event)
            return

        pos = event.position()
        disp = self.image_display_rect()

        if self._tool == "crop":
            hit = self._hit_test_crop(pos)
            img_pos = self.widget_to_image(pos, clamp=True)
            if hit is not None and self._crop_rect is not None:
                self._crop_mode = hit
                self._crop_drag_start_img = img_pos
                self._crop_rect_at_drag_start = QRectF(self._crop_rect)
            elif disp.contains(pos):
                self._crop_mode = "new"
                self._crop_drag_start_img = img_pos
                self._crop_rect = QRectF(img_pos, img_pos)
                self.crop_selection_changed.emit(False)
            self.update()
            return

        if not disp.contains(pos):
            return

        img_pos = self.widget_to_image(pos, clamp=True)
        self._drawing_active = True
        self._draft_annotation = Annotation(
            kind=self._tool,
            p1=img_pos,
            p2=img_pos,
            thickness=self._thickness,
        )
        self.update()

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        pos = event.position()

        if self._tool == "crop":
            if self._crop_mode is None:
                self._update_cursor(pos)
                return

            img_pos = self.widget_to_image(pos, clamp=True)
            img_w = float(self._base_image.width())
            img_h = float(self._base_image.height())

            if self._crop_mode == "new":
                self._crop_rect = QRectF(self._crop_drag_start_img, img_pos).normalized()
            elif self._crop_mode == "move":
                dx = img_pos.x() - self._crop_drag_start_img.x()
                dy = img_pos.y() - self._crop_drag_start_img.y()
                r = QRectF(self._crop_rect_at_drag_start)
                dx = max(-r.left(), min(dx, img_w - r.right()))
                dy = max(-r.top(), min(dy, img_h - r.bottom()))
                r.translate(dx, dy)
                self._crop_rect = r
            else:
                r = QRectF(self._crop_rect_at_drag_start)
                if "l" in self._crop_mode:
                    r.setLeft(min(img_pos.x(), r.right() - _MIN_CROP_SIZE_PX))
                if "r" in self._crop_mode:
                    r.setRight(max(img_pos.x(), r.left() + _MIN_CROP_SIZE_PX))
                if "t" in self._crop_mode:
                    r.setTop(min(img_pos.y(), r.bottom() - _MIN_CROP_SIZE_PX))
                if "b" in self._crop_mode:
                    r.setBottom(max(img_pos.y(), r.top() + _MIN_CROP_SIZE_PX))
                self._crop_rect = r.normalized()

            self.crop_selection_changed.emit(self.has_crop_selection())
            self.update()
            return

        if self._drawing_active and self._draft_annotation is not None:
            img_pos = self.widget_to_image(pos, clamp=True)
            self._draft_annotation = Annotation(
                kind=self._draft_annotation.kind,
                p1=self._draft_annotation.p1,
                p2=img_pos,
                thickness=self._draft_annotation.thickness,
                color=self._draft_annotation.color,
            )
            self.update()

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        if event.button() != Qt.MouseButton.LeftButton:
            super().mouseReleaseEvent(event)
            return

        if self._tool == "crop":
            self._crop_mode = None
            if self._crop_rect is not None and not self.has_crop_selection():
                self._crop_rect = None
            self.crop_selection_changed.emit(self.has_crop_selection())
            self._update_cursor(event.position())
            self.update()
            return

        if self._drawing_active and self._draft_annotation is not None:
            ann = self._draft_annotation
            self._drawing_active = False
            self._draft_annotation = None

            if ann.kind == "rect":
                r = QRectF(ann.p1, ann.p2).normalized()
                if r.width() >= 3.0 and r.height() >= 3.0:
                    self.add_annotation(ann)
            elif ann.kind == "arrow":
                length = math.hypot(ann.p2.x() - ann.p1.x(), ann.p2.y() - ann.p1.y())
                if length >= 5.0:
                    self.add_annotation(ann)
            self.update()

    # ------------------------------------------------------------------
    # Отрисовка канваса
    # ------------------------------------------------------------------

    def paintEvent(self, event: QPaintEvent) -> None:  # noqa: N802
        painter = QPainter(self)
        try:
            # Спокойный тёмно-нейтральный фон подложки вокруг скриншота
            colors = theme_colors()
            painter.fillRect(self.rect(), QColor(colors["canvas_bg"]))

            disp = self.image_display_rect()
            if disp.isEmpty():
                return

            # Тонкий контур подложки за пределами изображения для визуального отделения
            painter.setPen(QPen(QColor(theme_colors()["canvas_border"]), 1.0))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRect(disp.adjusted(-1.0, -1.0, 1.0, 1.0))

            # Изображение (если идёт живое рисование аннотации — рендерим поверх)
            preview = self._get_preview_image()
            painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
            painter.drawImage(disp, preview)

            if self._draft_annotation is not None:
                # Рисуем незавершённую аннотацию в системе координат изображения
                painter.save()
                painter.setClipRect(disp)
                painter.translate(disp.topLeft())
                painter.scale(
                    disp.width() / max(1, self._base_image.width()),
                    disp.height() / max(1, self._base_image.height()),
                )
                painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
                _draw_annotation(
                    painter,
                    self._draft_annotation,
                    self._base_image.width(),
                    self._base_image.height(),
                )
                painter.restore()

            # Оверлей обрезки (Crop)
            if self._tool == "crop" and self._crop_rect is not None:
                crop_w = self._image_rect_to_widget(self._crop_rect)
                dim_path = QPainterPath()
                dim_path.addRect(disp)
                dim_path.addRect(crop_w)
                dim_path.setFillRule(Qt.FillRule.OddEvenFill)
                painter.fillPath(dim_path, QColor(0, 0, 0, 145))

                painter.setRenderHint(QPainter.RenderHint.Antialiasing, False)
                painter.setPen(QPen(QColor(CROP_ACCENT_HEX), 1.5, Qt.PenStyle.SolidLine))
                painter.setBrush(Qt.BrushStyle.NoBrush)
                painter.drawRect(crop_w)

                # Ручки по углам и сторонам
                half = _HANDLE_SIZE_PX / 2.0
                painter.setPen(QPen(QColor("#13161C"), 1.0))
                painter.setBrush(QColor("#F4F7FC"))
                for pt in self._crop_handles_widget().values():
                    painter.drawRect(
                        QRectF(pt.x() - half, pt.y() - half, _HANDLE_SIZE_PX, _HANDLE_SIZE_PX)
                    )
        finally:
            painter.end()


class ScreenshotEditorDialog(QDialog):
    """Модальное окно быстрого редактирования скриншотов для вставки в отчёт."""

    def __init__(
        self,
        image: QImage | Path | str,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Редактор скриншота — GostGUAP Report")
        self.setModal(True)
        self.setMinimumSize(860, 580)
        self.resize(1040, 720)

        if isinstance(image, QImage):
            loaded = image.copy()
        else:
            loaded = QImage(str(image))

        if loaded.isNull():
            raise ValueError("Не удалось загрузить изображение для редактирования.")

        self._build_ui(loaded)

    def _build_ui(self, image: QImage) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # Верхняя панель инструментов
        toolbar = QFrame()
        toolbar.setObjectName("EditorToolbar")
        tb_layout = QHBoxLayout(toolbar)
        tb_layout.setContentsMargins(12, 8, 12, 8)
        tb_layout.setSpacing(8)

        self.crop_btn = QPushButton("✂ Обрезка")
        self.crop_btn.setCheckable(True)
        self.crop_btn.setProperty("tool", "true")

        self.rect_btn = QPushButton("▭ Прямоугольник")
        self.rect_btn.setCheckable(True)
        self.rect_btn.setProperty("tool", "true")
        self.rect_btn.setChecked(True)

        self.arrow_btn = QPushButton("↗ Стрелка")
        self.arrow_btn.setCheckable(True)
        self.arrow_btn.setProperty("tool", "true")

        self._tool_group = QButtonGroup(self)
        self._tool_group.setExclusive(True)
        self._tool_group.addButton(self.crop_btn)
        self._tool_group.addButton(self.rect_btn)
        self._tool_group.addButton(self.arrow_btn)

        self.crop_btn.clicked.connect(lambda: self.set_tool("crop"))
        self.rect_btn.clicked.connect(lambda: self.set_tool("rect"))
        self.arrow_btn.clicked.connect(lambda: self.set_tool("arrow"))

        self.apply_crop_btn = QPushButton("Применить обрезку")
        self.apply_crop_btn.setProperty("variant", "primary")
        self.apply_crop_btn.setVisible(False)
        self.apply_crop_btn.setEnabled(False)
        self.apply_crop_btn.clicked.connect(self._on_apply_crop)

        self.cancel_crop_btn = QPushButton("Снять выделение")
        self.cancel_crop_btn.setVisible(False)
        self.cancel_crop_btn.setEnabled(False)
        self.cancel_crop_btn.clicked.connect(self._on_cancel_crop)

        thickness_lbl = QLabel("Толщина:")
        thickness_lbl.setObjectName("MutedLabel")
        self.thickness_combo = QComboBox()
        for value, label in THICKNESS_OPTIONS:
            self.thickness_combo.addItem(label, value)
        self.thickness_combo.setCurrentIndex(1)  # "medium"
        self.thickness_combo.currentIndexChanged.connect(self._on_thickness_changed)

        self.border_check = QCheckBox("Рамка 0.5 pt (серая)")
        self.border_check.toggled.connect(self._on_border_toggled)

        self.undo_btn = QPushButton("↶ Отменить")
        self.undo_btn.setToolTip("Отменить последнее действие (Ctrl+Z)")
        self.undo_btn.setEnabled(False)
        self.undo_btn.clicked.connect(self.undo)

        self.reset_btn = QPushButton("Сбросить всё")
        self.reset_btn.setEnabled(False)
        self.reset_btn.clicked.connect(self.reset_all)

        self.composite_btn = QPushButton("а) б) Склеить...")
        self.composite_btn.setToolTip(
            "Объединить текущее изображение с другими в составной рисунок ГОСТ (а, б, в, г)"
        )
        self.composite_btn.clicked.connect(self._on_open_composite)

        tb_layout.addWidget(self.crop_btn)
        tb_layout.addWidget(self.rect_btn)
        tb_layout.addWidget(self.arrow_btn)
        tb_layout.addWidget(self.apply_crop_btn)
        tb_layout.addWidget(self.cancel_crop_btn)
        tb_layout.addSpacing(8)
        tb_layout.addWidget(thickness_lbl)
        tb_layout.addWidget(self.thickness_combo)
        tb_layout.addSpacing(8)
        tb_layout.addWidget(self.border_check)
        tb_layout.addStretch(1)
        tb_layout.addWidget(self.composite_btn)
        tb_layout.addWidget(self.undo_btn)
        tb_layout.addWidget(self.reset_btn)
        root.addWidget(toolbar)

        # Канвас
        self.canvas = ScreenshotCanvas(image, parent=self)
        self.canvas.state_changed.connect(self._sync_ui)
        self.canvas.crop_selection_changed.connect(self._sync_crop_buttons)
        root.addWidget(self.canvas, 1)

        # Нижняя панель
        footer = QFrame()
        footer.setObjectName("EditorFooter")
        ft_layout = QHBoxLayout(footer)
        ft_layout.setContentsMargins(12, 8, 12, 8)
        ft_layout.setSpacing(10)

        self.info_label = QLabel()
        self.info_label.setObjectName("MutedLabel")

        hint_label = QLabel("Enter — готово  |  Esc — отмена  |  Ctrl+Z — отменить шаг")
        hint_label.setObjectName("MutedLabel")

        self.cancel_btn = QPushButton("Отмена")
        self.cancel_btn.clicked.connect(self.reject)

        self.done_btn = QPushButton("Готово")
        self.done_btn.setProperty("variant", "primary")
        self.done_btn.setDefault(True)
        self.done_btn.setAutoDefault(True)
        self.done_btn.clicked.connect(self.accept)

        ft_layout.addWidget(self.info_label)
        ft_layout.addSpacing(12)
        ft_layout.addWidget(hint_label)
        ft_layout.addStretch(1)
        ft_layout.addWidget(self.cancel_btn)
        ft_layout.addWidget(self.done_btn)
        root.addWidget(footer)

        # Горячая клавиша Ctrl+Z
        self._undo_shortcut = QShortcut(QKeySequence.StandardKey.Undo, self)
        self._undo_shortcut.activated.connect(self.undo)

        self._sync_ui()

    # ------------------------------------------------------------------
    # Публичный API
    # ------------------------------------------------------------------

    def set_tool(self, tool: str) -> None:
        self.canvas.set_tool(tool)
        self.crop_btn.setChecked(tool == "crop")
        self.rect_btn.setChecked(tool == "rect")
        self.arrow_btn.setChecked(tool == "arrow")
        is_crop = tool == "crop"
        self.apply_crop_btn.setVisible(is_crop)
        self.cancel_crop_btn.setVisible(is_crop)
        self._sync_crop_buttons(self.canvas.has_crop_selection())

    def set_thickness(self, preset: str) -> None:
        idx = self.thickness_combo.findData(preset)
        if idx >= 0:
            self.thickness_combo.setCurrentIndex(idx)
        self.canvas.set_thickness(preset)

    def set_border_enabled(self, enabled: bool) -> None:
        self.border_check.setChecked(enabled)

    def apply_crop_rect(self, rect: QRect) -> bool:
        return self.canvas.apply_crop_rect(rect)

    def add_rect_annotation(
        self,
        p1: QPointF,
        p2: QPointF,
        thickness: str | None = None,
    ) -> None:
        preset = thickness or str(self.thickness_combo.currentData() or "medium")
        self.canvas.add_annotation(Annotation(kind="rect", p1=p1, p2=p2, thickness=preset))

    def add_arrow_annotation(
        self,
        p1: QPointF,
        p2: QPointF,
        thickness: str | None = None,
    ) -> None:
        preset = thickness or str(self.thickness_combo.currentData() or "medium")
        self.canvas.add_annotation(Annotation(kind="arrow", p1=p1, p2=p2, thickness=preset))

    def undo(self) -> bool:
        return self.canvas.undo()

    def reset_all(self) -> None:
        self.canvas.reset_all()

    def has_changes(self) -> bool:
        return self.canvas.has_changes()

    def result_image(self) -> QImage:
        return self.canvas.result_image()

    # ------------------------------------------------------------------
    # Обработчики
    # ------------------------------------------------------------------

    def _on_open_composite(self) -> None:
        from ui.composite_figure_dialog import CompositeFigureDialog, _qimage_to_pil

        pil_current = _qimage_to_pil(self.result_image())
        dlg = CompositeFigureDialog(initial_images=[pil_current], parent=self)
        if dlg.exec() == QDialog.DialogCode.Accepted and dlg.saved_path is not None:
            new_img = QImage(str(dlg.saved_path))
            if not new_img.isNull():
                self.canvas.replace_base_image(new_img)
                self.info_label.setText(f"Собран составной рисунок: {dlg.saved_path.name}")

    def _on_thickness_changed(self) -> None:
        preset = str(self.thickness_combo.currentData() or "medium")
        self.canvas.set_thickness(preset)

    def _on_border_toggled(self, checked: bool) -> None:
        self.canvas.set_border_enabled(checked)

    def _on_apply_crop(self) -> None:
        self.canvas.apply_crop_rect()

    def _on_cancel_crop(self) -> None:
        self.canvas.cancel_crop_selection()

    def _sync_crop_buttons(self, has_selection: bool) -> None:
        self.apply_crop_btn.setEnabled(has_selection)
        self.cancel_crop_btn.setEnabled(has_selection)

    def _sync_ui(self) -> None:
        size = self.canvas.image_size
        border_px = compute_border_px(size.width())
        border_info = f"  |  Рамка: {border_px} px (~0.5 pt)" if self.canvas.border_enabled() else ""
        self.info_label.setText(f"Размер: {size.width()} × {size.height()} px{border_info}")

        # Синхронизируем чекбокс рамки без рекурсии (например, после Undo / Reset)
        if self.border_check.isChecked() != self.canvas.border_enabled():
            self.border_check.blockSignals(True)
            self.border_check.setChecked(self.canvas.border_enabled())
            self.border_check.blockSignals(False)

        self.undo_btn.setEnabled(self.canvas.can_undo())
        self.reset_btn.setEnabled(self.canvas.has_changes())

    def keyPressEvent(self, event: QKeyEvent) -> None:  # noqa: N802
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            self.accept()
            return
        if event.key() == Qt.Key.Key_Escape:
            self.reject()
            return
        super().keyPressEvent(event)
