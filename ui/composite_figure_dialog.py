"""Диалог сборки составных рисунков ГОСТ («а)», «б)», «в)», «г)») в обеих темах."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Sequence
import uuid

from PySide6.QtCore import Qt
from PySide6.QtGui import QImage, QPixmap
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QPushButton,
    QSizePolicy,
    QSpinBox,
    QSplitter,
    QVBoxLayout,
    QWidget,
)
from PIL import Image

from core.image_composer import (
    MAX_SUBFIGURES,
    MIN_SUBFIGURES,
    SUBFIGURE_LETTERS,
    CompositeFigureOptions,
    ImageComposeError,
    compose_figures,
)
from core.paths import get_data_path
from ui.theme import theme_colors

DEFAULT_COMPOSITE_OUTPUT_DIR: Path = get_data_path("imported_images")

_LAYOUT_CHOICES: tuple[tuple[str, str], ...] = (
    ("auto", "Автоподбор"),
    ("2x1", "2×1 (горизонтально)"),
    ("1x2", "1×2 (вертикально)"),
    ("2x2", "2×2 (сетка)"),
    ("3x1", "3×1 (в ряд)"),
)


def _qimage_to_pil(qimg: QImage) -> Image.Image:
    conv = qimg.convertToFormat(QImage.Format.Format_RGBA8888)
    w, h = conv.width(), conv.height()
    ptr = conv.constBits()
    raw = bytes(ptr[: conv.sizeInBytes()])
    return Image.frombytes("RGBA", (w, h), raw, "raw", "RGBA")


def _pil_to_qpixmap(img: Image.Image) -> QPixmap:
    rgb = img.convert("RGB")
    data = rgb.tobytes("raw", "RGB")
    qimg = QImage(data, rgb.width, rgb.height, rgb.width * 3, QImage.Format.Format_RGB888)
    return QPixmap.fromImage(qimg.copy())


class CompositeFigureDialog(QDialog):
    """Окно склейки 2–4 изображений в составной рисунок ГОСТ с подписями а)–г)."""

    def __init__(
        self,
        *,
        initial_images: Sequence[str | Path | Image.Image] = (),
        default_font_pt: float = 12.0,
        output_dir: str | Path | None = None,
        figure_slots: Sequence[tuple[str, str]] = (),
        initial_slot_id: str | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Составной рисунок ГОСТ (а, б, в, г)")
        self.setMinimumSize(820, 560)
        self.resize(940, 620)
        self._output_dir = Path(output_dir) if output_dir is not None else DEFAULT_COMPOSITE_OUTPUT_DIR
        self._items: list[tuple[str, str | Image.Image]] = []
        self._last_composed: Image.Image | None = None
        self.saved_path: Path | None = None
        self.open_in_editor: bool = False
        self.selected_slot_id: str = ""

        self._build_ui(default_font_pt, figure_slots, initial_slot_id)
        for src in initial_images[:MAX_SUBFIGURES]:
            if isinstance(src, Image.Image):
                self._items.append((f"Изображение {len(self._items) + 1}", src.copy()))
            else:
                p = Path(src)
                if p.is_file():
                    self._items.append((p.name, str(p)))
        self._sync_list_and_captions()
        self._refresh_preview()

    def _build_ui(
        self,
        default_font_pt: float,
        figure_slots: Sequence[tuple[str, str]],
        initial_slot_id: str | None,
    ) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        splitter = QSplitter(Qt.Orientation.Horizontal)

        # Левая панель: список изображений, подписи а)–г), настройки сетки
        left = QWidget()
        left_lay = QVBoxLayout(left)
        left_lay.setContentsMargins(0, 0, 6, 0)
        left_lay.setSpacing(8)

        lbl = QLabel("Подрисунки (от 2 до 4 изображений):")
        lbl.setObjectName("SectionHint")
        left_lay.addWidget(lbl)

        self.items_list = QListWidget()
        self.items_list.setMaximumHeight(130)
        self.items_list.currentRowChanged.connect(lambda _r: self._sync_buttons())
        left_lay.addWidget(self.items_list)

        img_btn_row = QHBoxLayout()
        img_btn_row.setSpacing(6)
        self.add_files_btn = QPushButton("Добавить...")
        self.add_files_btn.clicked.connect(self._on_add_files)
        self.paste_btn = QPushButton("Из буфера")
        self.paste_btn.clicked.connect(self._on_paste)
        self.up_btn = QPushButton("▲")
        self.up_btn.setToolTip("Переместить выше")
        self.up_btn.setFixedWidth(34)
        self.up_btn.clicked.connect(lambda: self._move_item(-1))
        self.down_btn = QPushButton("▼")
        self.down_btn.setToolTip("Переместить ниже")
        self.down_btn.setFixedWidth(34)
        self.down_btn.clicked.connect(lambda: self._move_item(1))
        self.remove_btn = QPushButton("Удалить")
        self.remove_btn.clicked.connect(self._on_remove)
        img_btn_row.addWidget(self.add_files_btn)
        img_btn_row.addWidget(self.paste_btn)
        img_btn_row.addWidget(self.up_btn)
        img_btn_row.addWidget(self.down_btn)
        img_btn_row.addWidget(self.remove_btn)
        left_lay.addLayout(img_btn_row)

        cap_form = QFormLayout()
        cap_form.setSpacing(6)
        self.caption_edits: list[QLineEdit] = []
        for idx, letter in enumerate(SUBFIGURE_LETTERS):
            ed = QLineEdit()
            ed.setPlaceholderText("необязательное пояснение")
            ed.textChanged.connect(self._refresh_preview)
            self.caption_edits.append(ed)
            cap_form.addRow(f"{letter})", ed)
        left_lay.addLayout(cap_form)

        opts_form = QFormLayout()
        opts_form.setSpacing(6)

        self.layout_combo = QComboBox()
        for key, label in _LAYOUT_CHOICES:
            self.layout_combo.addItem(label, key)
        self.layout_combo.currentIndexChanged.connect(self._refresh_preview)
        opts_form.addRow("Сетка:", self.layout_combo)

        self.font_pt_spin = QDoubleSpinBox()
        self.font_pt_spin.setRange(8.0, 20.0)
        self.font_pt_spin.setSingleStep(1.0)
        self.font_pt_spin.setDecimals(1)
        self.font_pt_spin.setSuffix(" пт")
        self.font_pt_spin.setValue(float(default_font_pt if default_font_pt >= 8 else 12.0))
        self.font_pt_spin.setToolTip(
            "Целевой кегль подписей а)–г) при вставке в Word на ширину 16,5 см "
            "(по умолчанию совпадает с кеглем активного профиля)."
        )
        self.font_pt_spin.valueChanged.connect(self._refresh_preview)
        opts_form.addRow("Кегль (16,5 см):", self.font_pt_spin)

        self.gap_spin = QSpinBox()
        self.gap_spin.setRange(8, 120)
        self.gap_spin.setSingleStep(4)
        self.gap_spin.setValue(24)
        self.gap_spin.setSuffix(" px")
        self.gap_spin.valueChanged.connect(self._refresh_preview)
        opts_form.addRow("Отступ:", self.gap_spin)

        self.border_check = QCheckBox("Рамка 0.5 pt (#808080) вокруг подрисунков")
        self.border_check.setChecked(True)
        self.border_check.toggled.connect(self._refresh_preview)
        opts_form.addRow(self.border_check)

        self.slot_combo: QComboBox | None = None
        if figure_slots:
            self.slot_combo = QComboBox()
            for slot_id, slot_label in figure_slots:
                self.slot_combo.addItem(slot_label, slot_id)
            if initial_slot_id:
                s_idx = self.slot_combo.findData(initial_slot_id)
                if s_idx >= 0:
                    self.slot_combo.setCurrentIndex(s_idx)
            opts_form.addRow("Слот рисунка:", self.slot_combo)

        left_lay.addLayout(opts_form)
        left_lay.addStretch(1)
        left.setMinimumWidth(340)
        splitter.addWidget(left)

        # Правая панель: живое превью
        right = QFrame()
        right.setObjectName("PreviewFrame")
        right_lay = QVBoxLayout(right)
        right_lay.setContentsMargins(8, 8, 8, 8)
        right_lay.setSpacing(6)
        prev_lbl = QLabel("Предпросмотр результата (белый фон):")
        prev_lbl.setObjectName("SectionHint")
        right_lay.addWidget(prev_lbl)

        self.preview_label = QLabel("Добавьте 2–4 изображения для сборки составного рисунка")
        self.preview_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.preview_label.setWordWrap(True)
        self.preview_label.setMinimumSize(360, 320)
        self.preview_label.setSizePolicy(
            QSizePolicy.Policy.Ignored,
            QSizePolicy.Policy.Ignored,
        )
        right_lay.addWidget(self.preview_label, 1)

        self.status_label = QLabel("")
        self.status_label.setObjectName("MutedLabel")
        self.status_label.setWordWrap(True)
        right_lay.addWidget(self.status_label)
        splitter.addWidget(right)

        splitter.setSizes([380, 540])
        root.addWidget(splitter, 1)

        # Кнопки
        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        self.open_editor_btn = QPushButton("Открыть в редакторе")
        self.open_editor_btn.clicked.connect(self._on_open_in_editor)
        self.save_btn = QPushButton("Сохранить и прикрепить" if figure_slots else "Сохранить PNG")
        self.save_btn.setProperty("variant", "primary")
        self.save_btn.clicked.connect(self._on_save)
        self.cancel_btn = QPushButton("Отмена")
        self.cancel_btn.clicked.connect(self.reject)
        btn_row.addStretch(1)
        btn_row.addWidget(self.open_editor_btn)
        btn_row.addWidget(self.save_btn)
        btn_row.addWidget(self.cancel_btn)
        root.addLayout(btn_row)

        self.refresh_theme()

    def refresh_theme(self) -> None:
        c = theme_colors()
        self.preview_label.setStyleSheet(
            f"background-color: {c['bg_input']}; color: {c['text_muted']}; "
            f"border: 1px solid {c['border_card']}; border-radius: 6px; padding: 8px;"
        )

    def current_options(self) -> CompositeFigureOptions:
        return CompositeFigureOptions(
            layout=str(self.layout_combo.currentData() or "auto"),
            sub_captions=tuple(ed.text().strip() for ed in self.caption_edits[: len(self._items)]),
            gap_px=int(self.gap_spin.value()),
            draw_border=self.border_check.isChecked(),
            label_font_pt=float(self.font_pt_spin.value()),
        )

    def _sync_list_and_captions(self) -> None:
        cur = self.items_list.currentRow()
        self.items_list.blockSignals(True)
        self.items_list.clear()
        for idx, (label, _src) in enumerate(self._items):
            letter = SUBFIGURE_LETTERS[idx] if idx < len(SUBFIGURE_LETTERS) else str(idx + 1)
            self.items_list.addItem(f"{letter}) {label}")
        self.items_list.blockSignals(False)
        if self._items:
            target = cur if 0 <= cur < len(self._items) else len(self._items) - 1
            self.items_list.setCurrentRow(target)
        for idx, ed in enumerate(self.caption_edits):
            ed.setEnabled(idx < len(self._items))
        self._sync_buttons()

    def _sync_buttons(self) -> None:
        row = self.items_list.currentRow()
        count = len(self._items)
        can_add = count < MAX_SUBFIGURES
        self.add_files_btn.setEnabled(can_add)
        self.paste_btn.setEnabled(can_add)
        self.up_btn.setEnabled(row > 0)
        self.down_btn.setEnabled(0 <= row < count - 1)
        self.remove_btn.setEnabled(row >= 0)
        ready = MIN_SUBFIGURES <= count <= MAX_SUBFIGURES
        self.save_btn.setEnabled(ready)
        self.open_editor_btn.setEnabled(ready)

    def _on_add_files(self) -> None:
        remain = MAX_SUBFIGURES - len(self._items)
        if remain <= 0:
            return
        files, _ = QFileDialog.getOpenFileNames(
            self,
            "Выберите изображения для составного рисунка",
            "",
            "Изображения (*.png *.jpg *.jpeg *.webp *.bmp)",
        )
        for f in files[:remain]:
            p = Path(f)
            if p.is_file():
                self._items.append((p.name, str(p)))
        self._sync_list_and_captions()
        self._refresh_preview()

    def _on_paste(self) -> None:
        if len(self._items) >= MAX_SUBFIGURES:
            return
        cb = QApplication.clipboard()
        if cb is None:
            return
        qimg = cb.image()
        if qimg.isNull():
            self.status_label.setText("В буфере обмена нет изображения.")
            return
        pil_img = _qimage_to_pil(qimg)
        self._items.append((f"Буфер обмена #{len(self._items) + 1}", pil_img))
        self._sync_list_and_captions()
        self._refresh_preview()

    def _move_item(self, delta: int) -> None:
        row = self.items_list.currentRow()
        new_row = row + delta
        if row < 0 or not (0 <= new_row < len(self._items)):
            return
        self._items[row], self._items[new_row] = self._items[new_row], self._items[row]
        txt_a = self.caption_edits[row].text()
        txt_b = self.caption_edits[new_row].text()
        self.caption_edits[row].setText(txt_b)
        self.caption_edits[new_row].setText(txt_a)
        self._sync_list_and_captions()
        self.items_list.setCurrentRow(new_row)
        self._refresh_preview()

    def _on_remove(self) -> None:
        row = self.items_list.currentRow()
        if row < 0 or row >= len(self._items):
            return
        self._items.pop(row)
        self._sync_list_and_captions()
        self._refresh_preview()

    def _refresh_preview(self) -> None:
        if len(self._items) < MIN_SUBFIGURES:
            self._last_composed = None
            self.preview_label.setPixmap(QPixmap())
            self.preview_label.setText(
                f"Добавлено: {len(self._items)}. Нужно от {MIN_SUBFIGURES} до {MAX_SUBFIGURES} изображений."
            )
            self.status_label.setText("")
            return
        try:
            composed = compose_figures([src for _lbl, src in self._items], self.current_options())
        except ImageComposeError as exc:
            self._last_composed = None
            self.status_label.setText(str(exc))
            return
        self._last_composed = composed
        self._update_preview_pixmap()
        self.status_label.setText(
            f"Итог: {composed.width}×{composed.height} px · подписи TNR {self.font_pt_spin.value():.0f} пт при 16,5 см"
        )

    def _update_preview_pixmap(self) -> None:
        if self._last_composed is None:
            return
        pm = _pil_to_qpixmap(self._last_composed)
        rect = self.preview_label.contentsRect()
        w = max(200, rect.width() - 16)
        h = max(180, rect.height() - 16)
        self.preview_label.setPixmap(
            pm.scaled(w, h, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
        )

    def showEvent(self, event) -> None:  # noqa: N802
        super().showEvent(event)
        self._update_preview_pixmap()

    def resizeEvent(self, event) -> None:  # noqa: N802
        super().resizeEvent(event)
        self._update_preview_pixmap()

    def _save_to_disk(self) -> Path | None:
        if self._last_composed is None:
            return None
        self._output_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        short = uuid.uuid4().hex[:6]
        out_path = self._output_dir / f"composite_{stamp}_{short}.png"
        self._last_composed.save(out_path, format="PNG")
        return out_path

    def _on_save(self) -> None:
        out = self._save_to_disk()
        if out is None:
            return
        self.saved_path = out
        self.open_in_editor = False
        if self.slot_combo is not None:
            self.selected_slot_id = str(self.slot_combo.currentData() or "")
        self.accept()

    def _on_open_in_editor(self) -> None:
        out = self._save_to_disk()
        if out is None:
            return
        self.saved_path = out
        self.open_in_editor = True
        if self.slot_combo is not None:
            self.selected_slot_id = str(self.slot_combo.currentData() or "")
        self.accept()
