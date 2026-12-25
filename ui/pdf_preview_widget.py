"""Виджеты предпросмотра страниц PDF (лента миниатюр и диалог просмотра с зумом)."""

from __future__ import annotations

from typing import Sequence

from PySide6.QtCore import QSize, Qt, Signal
from PySide6.QtGui import QIcon, QKeyEvent, QPixmap
from PySide6.QtWidgets import (
    QDialog,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from ui.theme import theme_colors
from core.pdf_preview import DEFAULT_VIEWER_DPI, PdfPreviewRenderer


THUMB_WIDTH = 132
THUMB_HEIGHT = 186


class PdfPageViewerDialog(QDialog):
    """Увеличенный просмотр страниц PDF с зумом и перелистыванием ← / →."""

    ZOOM_STEPS: tuple[float, ...] = (0.5, 0.75, 1.0, 1.25, 1.5, 1.75, 2.0)

    def __init__(
        self,
        renderer: PdfPreviewRenderer,
        initial_page: int = 0,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._renderer = renderer
        self._page_count = max(0, renderer.page_count())
        self._current_page = max(0, min(initial_page, max(0, self._page_count - 1)))
        self._zoom = 1.0
        self._fit_width = False

        self.setWindowTitle("Предпросмотр страницы PDF")
        self.resize(860, 920)
        self.setMinimumSize(620, 520)

        self._build_ui()
        self._render_current_page()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(10, 10, 10, 10)
        root.setSpacing(8)

        toolbar = QHBoxLayout()
        toolbar.setSpacing(6)

        self.prev_btn = QPushButton("← Предыдущая")
        self.prev_btn.clicked.connect(self.prev_page)

        self.page_label = QLabel("")
        self.page_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.page_label.setMinimumWidth(110)

        self.next_btn = QPushButton("Следующая →")
        self.next_btn.clicked.connect(self.next_page)

        self.zoom_out_btn = QPushButton("−")
        self.zoom_out_btn.setFixedWidth(34)
        self.zoom_out_btn.clicked.connect(self.zoom_out)

        self.zoom_label = QLabel("100%")
        self.zoom_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.zoom_label.setMinimumWidth(52)

        self.zoom_in_btn = QPushButton("+")
        self.zoom_in_btn.setFixedWidth(34)
        self.zoom_in_btn.clicked.connect(self.zoom_in)

        self.zoom_reset_btn = QPushButton("100%")
        self.zoom_reset_btn.clicked.connect(self.zoom_reset)

        self.fit_width_btn = QPushButton("По ширине")
        self.fit_width_btn.clicked.connect(self.toggle_fit_width)

        self.close_btn = QPushButton("Закрыть")
        self.close_btn.clicked.connect(self.accept)

        toolbar.addWidget(self.prev_btn)
        toolbar.addWidget(self.page_label)
        toolbar.addWidget(self.next_btn)
        toolbar.addStretch(1)
        toolbar.addWidget(self.zoom_out_btn)
        toolbar.addWidget(self.zoom_label)
        toolbar.addWidget(self.zoom_in_btn)
        toolbar.addWidget(self.zoom_reset_btn)
        toolbar.addWidget(self.fit_width_btn)
        toolbar.addSpacing(8)
        toolbar.addWidget(self.close_btn)
        root.addLayout(toolbar)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(False)
        self.scroll.setAlignment(Qt.AlignmentFlag.AlignCenter)

        self.image_label = QLabel()
        self.image_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.image_label.setStyleSheet(
            f"background-color: #FFFFFF; border: 1px solid {theme_colors()['preview_border']};"
        )
        self.scroll.setWidget(self.image_label)
        root.addWidget(self.scroll, 1)

    @property
    def current_page(self) -> int:
        return self._current_page

    @property
    def zoom(self) -> float:
        return self._zoom

    def prev_page(self) -> None:
        if self._current_page > 0:
            self._current_page -= 1
            self._render_current_page()

    def next_page(self) -> None:
        if self._current_page + 1 < self._page_count:
            self._current_page += 1
            self._render_current_page()

    def zoom_in(self) -> None:
        self._fit_width = False
        for step in self.ZOOM_STEPS:
            if step > self._zoom + 1e-6:
                self._zoom = step
                break
        self._render_current_page()

    def zoom_out(self) -> None:
        self._fit_width = False
        for step in reversed(self.ZOOM_STEPS):
            if step < self._zoom - 1e-6:
                self._zoom = step
                break
        self._render_current_page()

    def zoom_reset(self) -> None:
        self._fit_width = False
        self._zoom = 1.0
        self._render_current_page()

    def toggle_fit_width(self) -> None:
        self._fit_width = True
        self._render_current_page()

    def _render_current_page(self) -> None:
        if self._page_count <= 0 or self._renderer.is_closed:
            self.page_label.setText("Нет страниц")
            self.prev_btn.setEnabled(False)
            self.next_btn.setEnabled(False)
            return

        self.page_label.setText(f"Стр. {self._current_page + 1} из {self._page_count}")
        self.setWindowTitle(
            f"Предпросмотр PDF — Стр. {self._current_page + 1} из {self._page_count}"
        )
        self.prev_btn.setEnabled(self._current_page > 0)
        self.next_btn.setEnabled(self._current_page + 1 < self._page_count)

        render_dpi = int(round(DEFAULT_VIEWER_DPI * (1.25 if self._fit_width else self._zoom)))
        png_bytes = self._renderer.render_page_png(self._current_page, dpi=render_dpi)
        pix = QPixmap()
        pix.loadFromData(png_bytes, "PNG")

        if self._fit_width and not pix.isNull():
            avail_w = max(240, self.scroll.viewport().width() - 28)
            if pix.width() > 0:
                self._zoom = avail_w / max(1, int(pix.width() / 1.25))
            pix = pix.scaledToWidth(avail_w, Qt.TransformationMode.SmoothTransformation)

        self.zoom_label.setText(f"{int(round(self._zoom * 100))}%")
        self.image_label.setPixmap(pix)
        self.image_label.adjustSize()

    def keyPressEvent(self, event: QKeyEvent) -> None:  # noqa: N802
        key = event.key()
        if key in (Qt.Key.Key_Left, Qt.Key.Key_PageUp):
            self.prev_page()
            event.accept()
            return
        if key in (Qt.Key.Key_Right, Qt.Key.Key_PageDown):
            self.next_page()
            event.accept()
            return
        if key in (Qt.Key.Key_Plus, Qt.Key.Key_Equal):
            self.zoom_in()
            event.accept()
            return
        if key == Qt.Key.Key_Minus:
            self.zoom_out()
            event.accept()
            return
        super().keyPressEvent(event)


class PdfPreviewPanel(QGroupBox):
    """Прокручиваемая лента миниатюр страниц PDF с открытием увеличенного просмотра."""

    page_clicked = Signal(int)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__("Предпросмотр страниц (PDF)", parent)
        self._renderer: PdfPreviewRenderer | None = None
        self._thumb_buttons: list[QToolButton] = []
        self._build_ui()

    def _build_ui(self) -> None:
        self.setMinimumHeight(290)
        self.setSizePolicy(
            QSizePolicy.Policy.Expanding,
            QSizePolicy.Policy.MinimumExpanding,
        )
        root = QVBoxLayout(self)
        root.setContentsMargins(10, 12, 10, 10)
        root.setSpacing(6)

        header = QHBoxLayout()
        self.info_label = QLabel(
            "Сформируйте отчёт, чтобы увидеть миниатюры страниц (клик — увеличенный просмотр)."
        )
        self.info_label.setObjectName("SectionHint")
        header.addWidget(self.info_label)
        header.addStretch(1)
        root.addLayout(header)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.scroll.setMinimumHeight(232)

        self._strip_container = QWidget()
        self._strip_layout = QHBoxLayout(self._strip_container)
        self._strip_layout.setContentsMargins(6, 6, 6, 6)
        self._strip_layout.setSpacing(10)
        self._strip_layout.addStretch(1)

        self.scroll.setWidget(self._strip_container)
        root.addWidget(self.scroll, 1)

    @property
    def page_buttons(self) -> list[QToolButton]:
        return list(self._thumb_buttons)

    def _clear_strip(self) -> None:
        self._thumb_buttons.clear()
        while self._strip_layout.count():
            item = self._strip_layout.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.deleteLater()

    def clear_preview(
        self,
        message: str = "Сформируйте отчёт, чтобы увидеть миниатюры страниц.",
    ) -> None:
        self._renderer = None
        self._clear_strip()
        self._strip_layout.addStretch(1)
        self.info_label.setText(message)

    def set_preview(
        self,
        renderer: PdfPreviewRenderer | None,
        thumbnails: Sequence[bytes],
    ) -> None:
        self._renderer = renderer
        self._clear_strip()

        if not thumbnails:
            self._strip_layout.addStretch(1)
            self.info_label.setText("Нет страниц для предпросмотра.")
            return

        total = len(thumbnails)
        self.info_label.setText(
            f"Страниц: {total} — нажмите на миниатюру для просмотра с увеличением (← / →)."
        )

        for idx, png_bytes in enumerate(thumbnails):
            btn = QToolButton()
            btn.setObjectName("PdfThumbCard")
            btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
            btn.setText(f"Стр. {idx + 1}")
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)

            pix = QPixmap()
            pix.loadFromData(png_bytes, "PNG")
            if not pix.isNull():
                scaled = pix.scaled(
                    THUMB_WIDTH,
                    THUMB_HEIGHT,
                    Qt.AspectRatioMode.KeepAspectRatio,
                    Qt.TransformationMode.SmoothTransformation,
                )
                btn.setIcon(QIcon(scaled))
                btn.setIconSize(QSize(THUMB_WIDTH, THUMB_HEIGHT))
            else:
                btn.setIconSize(QSize(THUMB_WIDTH, THUMB_HEIGHT))

            btn.clicked.connect(lambda _checked=False, page_idx=idx: self._on_thumb_clicked(page_idx))
            self._strip_layout.addWidget(btn)
            self._thumb_buttons.append(btn)

        self._strip_layout.addStretch(1)

    def _on_thumb_clicked(self, page_index: int) -> None:
        self.page_clicked.emit(page_index)
        self.open_page_dialog(page_index)

    def open_page_dialog(self, page_index: int) -> PdfPageViewerDialog | None:
        if self._renderer is None or self._renderer.is_closed:
            return None
        dlg = PdfPageViewerDialog(self._renderer, initial_page=page_index, parent=self)
        dlg.exec()
        return dlg
