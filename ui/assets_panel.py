"""Панель управления вложениями (скриншоты, внешние листинги, таблицы)."""

from __future__ import annotations

import csv
from datetime import datetime
from pathlib import Path
from typing import Callable, Mapping, Sequence

from PySide6.QtCore import QSize, Qt, Signal
from PySide6.QtGui import QIcon, QImage, QKeySequence, QMouseEvent, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.chart_builder import extract_markdown_tables
from core.models import BlockType, DocBlock, ReportDocument
from core.paths import get_data_path
from core.project_io import (
    AssetRefreshSummary,
    compute_file_hash,
    refresh_assets_from_disk,
)
from core.project_sync import ProjectSyncSummary, sync_project_code_slots
from core.tables_import import (
    Table,
    TableImportError,
    load_table_from_clipboard_text,
    load_table_from_csv,
    load_table_from_google_sheets,
    load_table_from_xlsx,
)
from ui.chart_dialog import ChartBuilderDialog
from ui.composite_figure_dialog import CompositeFigureDialog
from ui.diagram_dialog import DiagramGeneratorDialog
from ui.flowchart_dialog import FlowchartDialog
from ui.screenshot_editor import ScreenshotEditorDialog
from ui.theme import set_badge_style, theme_colors
from ui.tree_dialog import DirectoryTreeDialog

IMPORTED_TABLES_DIR = get_data_path("imported_tables")
_CLIPBOARD_IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".webp"}

_IMAGE_FILTER = "Изображения (*.png *.jpg *.jpeg *.bmp *.gif *.webp *.tif *.tiff);;Все файлы (*.*)"
_CODE_FILTER = (
    "Исходный код и данные (*.py *.cs *.cpp *.c *.h *.hpp *.js *.ts *.java "
    "*.go *.rs *.sql *.json *.xml *.yaml *.yml *.csv *.txt *.html *.css *.sh *.ps1);;"
    "Все файлы (*.*)"
)
_TABLE_FILTER = "Таблицы Excel и CSV (*.xlsx *.xlsm *.csv);;Все файлы (*.*)"


def _save_table_csv(rows: Table, slot_id: str, suffix: str, target_dir: Path) -> Path:
    target_dir.mkdir(parents=True, exist_ok=True)
    safe_id = "".join(ch if ch.isalnum() or ch in ("_", "-") else "_" for ch in slot_id)
    out = target_dir / f"{safe_id}_{suffix}.csv"
    with out.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh, delimiter=";")
        writer.writerows(rows)
    return out.resolve()


class BaseSlotCard(QFrame):
    """Базовая карточка слота вложения."""

    changed = Signal()
    activated = Signal(str)

    def __init__(
        self,
        index: int,
        block: DocBlock,
        kind_label: str,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setObjectName("SlotCard")
        self.setFocusPolicy(Qt.FocusPolicy.ClickFocus)
        self.slot_id = block.slot_id
        self.block = block
        self._files: list[str] = []
        self._sources: list[str] = []
        self._active: bool = False
        self.setProperty("active", "false")

        self._root = QVBoxLayout(self)
        self._root.setContentsMargins(12, 10, 12, 10)
        self._root.setSpacing(8)

        # Заголовок карточки
        top = QHBoxLayout()
        top.setSpacing(8)
        caption = f" – {block.caption}" if block.caption else ""
        title_text = f"#{index}  {kind_label} {block.number}{caption}".strip()
        self.title_label = QLabel(title_text)
        self.title_label.setStyleSheet("font-weight: 600; font-size: 13px; background: transparent;")
        self.title_label.setWordWrap(True)

        self.status_badge = QLabel("Не заполнен")
        set_badge_style(self.status_badge, "warning", "Не заполнен")

        top.addWidget(self.title_label, 1)
        top.addWidget(self.status_badge)
        self._root.addLayout(top)

        hint_text = str(block.meta.get("hint") or block.meta.get("file_hint") or "").strip()
        if hint_text:
            prefix = "Что должно быть на скриншоте:" if block.block_type == BlockType.FIGURE else "Подсказка:"
            hint_lbl = QLabel(f"{prefix} {hint_text}")
            hint_lbl.setObjectName("MutedLabel")
            hint_lbl.setWordWrap(True)
            self._root.addWidget(hint_lbl)

        self._update_card_border(False)

    def mousePressEvent(self, event: QMouseEvent) -> None:
        self.activated.emit(self.slot_id)
        super().mousePressEvent(event)

    def set_active(self, active: bool) -> None:
        self._active = active
        self.setProperty("active", "true" if active else "false")
        style = self.style()
        if style is not None:
            style.unpolish(self)
            style.polish(self)
        self.update()

    def is_active(self) -> bool:
        return self._active

    def _update_card_border(self, filled: bool) -> None:
        self.setProperty("filled", "true" if filled else "false")
        style = self.style()
        if style is not None:
            style.unpolish(self)
            style.polish(self)

    def files(self) -> list[str]:
        return list(self._files)

    def sources(self) -> list[str]:
        return list(self._sources)

    def set_files(
        self,
        paths: Sequence[str],
        *,
        sources: Sequence[str] | None = None,
        emit_signal: bool = False,
    ) -> None:
        cleaned = [str(p) for p in paths if str(p).strip()]
        self._files = cleaned
        if sources is not None:
            src_list = [str(s) for s in sources]
            if len(src_list) < len(cleaned):
                src_list.extend([""] * (len(cleaned) - len(src_list)))
            self._sources = src_list[: len(cleaned)]
        else:
            self._sources = [""] * len(cleaned)
        self._refresh_view()
        if emit_signal:
            self.changed.emit()

    def reload_preview(self) -> None:
        self._refresh_view()

    def _refresh_view(self) -> None:
        raise NotImplementedError


class FigureSlotCard(BaseSlotCard):
    """Карточка слота рисунка с поддержкой нескольких частей, миниатюр, редактора и порядка."""

    status_message = Signal(str)
    flowchart_requested = Signal(str)  # slot_id

    def __init__(
        self,
        index: int,
        block: DocBlock,
        pasted_images_dir: Path | None = None,
        open_editor_on_paste_getter: Callable[[], bool] | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(index, block, "Рисунок", parent)
        self._pasted_images_dir = pasted_images_dir
        self._open_editor_on_paste_getter = open_editor_on_paste_getter
        self._item_edit_buttons: list[QPushButton] = []

        btn_row_top = QHBoxLayout()
        btn_row_top.setSpacing(6)
        btn_row_bottom = QHBoxLayout()
        btn_row_bottom.setSpacing(6)

        self.add_btn = QPushButton("Выбрать файл(ы)...")
        self.add_btn.setProperty("variant", "primary")
        self.add_btn.clicked.connect(self._on_pick_files)

        self.paste_btn = QPushButton("Вставить (Ctrl+V)")
        self.paste_btn.setToolTip("Вставить скриншот из буфера обмена (Ctrl+V)")
        self.paste_btn.clicked.connect(self._on_paste_clicked)

        self.edit_btn = QPushButton("✎ Редактировать")
        self.edit_btn.setToolTip("Открыть встроенный редактор скриншота для выбранного изображения")
        self.edit_btn.clicked.connect(self._on_edit_selected)

        self.flowchart_btn = QPushButton("Блок-схема ГОСТ...")
        self.flowchart_btn.setToolTip(
            "Создать блок-схему алгоритма по ГОСТ 19.701-90 и прикрепить к этому рисунку"
        )
        self.flowchart_btn.clicked.connect(self._on_flowchart_clicked)

        self.up_btn = QPushButton("▲ Вверх")
        self.up_btn.clicked.connect(lambda: self._move_selected(-1))
        self.down_btn = QPushButton("▼ Вниз")
        self.down_btn.clicked.connect(lambda: self._move_selected(1))
        self.remove_btn = QPushButton("Удалить")
        self.remove_btn.setProperty("variant", "danger")
        self.remove_btn.clicked.connect(self._remove_selected)
        self.clear_btn = QPushButton("Очистить")
        self.clear_btn.clicked.connect(self._clear_all)

        btn_row_top.addWidget(self.add_btn)
        btn_row_top.addWidget(self.paste_btn)
        btn_row_top.addWidget(self.edit_btn)
        btn_row_top.addWidget(self.flowchart_btn)
        btn_row_top.addStretch(1)

        btn_row_bottom.addWidget(self.up_btn)
        btn_row_bottom.addWidget(self.down_btn)
        btn_row_bottom.addWidget(self.remove_btn)
        btn_row_bottom.addWidget(self.clear_btn)
        btn_row_bottom.addStretch(1)

        self._root.addLayout(btn_row_top)
        self._root.addLayout(btn_row_bottom)

        self.feedback_label = QLabel("")
        self.feedback_label.setObjectName("MutedLabel")
        self.feedback_label.setWordWrap(True)
        self.feedback_label.setVisible(False)
        self._root.addWidget(self.feedback_label)

        self.list_widget = QListWidget()
        self.list_widget.setIconSize(QSize(72, 48))
        self.list_widget.setMaximumHeight(180)
        self.list_widget.setAlternatingRowColors(True)
        self.list_widget.currentRowChanged.connect(self._sync_buttons)
        self.list_widget.itemClicked.connect(lambda _item: self.activated.emit(self.slot_id))
        self.list_widget.itemDoubleClicked.connect(self._on_item_double_clicked)
        self._root.addWidget(self.list_widget)

        self._refresh_view()

    def _should_open_editor_on_paste(self) -> bool:
        if self._open_editor_on_paste_getter is None:
            return False
        return bool(self._open_editor_on_paste_getter())

    def _save_managed_png(self, image: QImage, prefix: str = "") -> Path | None:
        """Сохранить QImage в управляемую папку data/pasted_images/ с уникальным именем."""
        target_dir = (
            self._pasted_images_dir
            if self._pasted_images_dir is not None
            else get_data_path("pasted_images")
        )
        target_dir.mkdir(parents=True, exist_ok=True)
        safe_id = "".join(
            ch if ch.isalnum() or ch in ("_", "-") else "_" for ch in self.slot_id
        )
        ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        out_path = target_dir / f"{safe_id}_{prefix}{ts}.png"
        counter = 1
        while out_path.exists():
            out_path = target_dir / f"{safe_id}_{prefix}{ts}_{counter}.png"
            counter += 1
        if not image.save(str(out_path), "PNG") or not out_path.is_file():
            return None
        return out_path.resolve()

    def _run_image_editor(self, image: QImage) -> QImage | None:
        """Открыть модальный редактор скриншота и вернуть итоговое изображение (или None при отмене)."""
        dialog = ScreenshotEditorDialog(image, parent=self)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return None
        return dialog.result_image()

    def _set_feedback(self, message: str) -> None:
        self.feedback_label.setText(message)
        self.feedback_label.setVisible(bool(message))
        if message:
            self.status_message.emit(message)

    def _on_pick_files(self) -> None:
        self.activated.emit(self.slot_id)
        paths, _ = QFileDialog.getOpenFileNames(
            self,
            f"Выберите изображение для {self.title_label.text()}",
            "",
            _IMAGE_FILTER,
        )
        if not paths:
            return
        self._files.extend(paths)
        self._sources.extend(str(Path(p).resolve()) for p in paths)
        self._set_feedback("")
        self._refresh_view()
        self.changed.emit()

    def _on_paste_clicked(self) -> None:
        self.activated.emit(self.slot_id)
        self.paste_from_clipboard()

    def _on_flowchart_clicked(self) -> None:
        self.activated.emit(self.slot_id)
        self.flowchart_requested.emit(self.slot_id)

    def _on_edit_selected(self) -> None:
        self.activated.emit(self.slot_id)
        if not self._files:
            return
        row = self.list_widget.currentRow()
        if row < 0 or row >= len(self._files):
            row = 0
        self.edit_image_at(row)

    def _on_item_double_clicked(self, item: QListWidgetItem) -> None:
        self.activated.emit(self.slot_id)
        row = self.list_widget.row(item)
        if 0 <= row < len(self._files):
            self.edit_image_at(row)

    def edit_image_at(self, index: int, *, edited_image: QImage | None = None) -> bool:
        """Отредактировать изображение в слоте по индексу, сохраняя новую копию в pasted_images."""
        if not (0 <= index < len(self._files)):
            return False
        src_path = Path(self._files[index])
        if not src_path.is_file():
            self._set_feedback(f"Файл не найден на диске: {src_path.name}")
            return False

        if edited_image is None:
            src_img = QImage(str(src_path))
            if src_img.isNull():
                self._set_feedback(f"Не удалось открыть изображение: {src_path.name}")
                return False
            result = self._run_image_editor(src_img)
            if result is None:
                return False
        else:
            result = edited_image

        saved_path = self._save_managed_png(result, prefix="edited_")
        if saved_path is None:
            self._set_feedback("Не удалось сохранить отредактированное изображение.")
            return False

        self._files[index] = str(saved_path)
        if index < len(self._sources):
            # Отредактированный скриншот отвязываем от исходника на диске
            self._sources[index] = ""
        self._refresh_view()
        if 0 <= index < self.list_widget.count():
            self.list_widget.setCurrentRow(index)
        part_note = f" (часть {index + 1})" if len(self._files) > 1 else ""
        self._set_feedback(f"Скриншот обновлён{part_note}: {saved_path.name}")
        self.changed.emit()
        return True

    def paste_from_clipboard(self) -> bool:
        """Вставить изображение (растр или файлы) из системного буфера обмена."""
        clipboard = QApplication.clipboard()
        if clipboard is None:
            self._set_feedback("Буфер обмена недоступен.")
            return False

        open_editor = self._should_open_editor_on_paste()

        mime = clipboard.mimeData()
        if mime is not None and mime.hasUrls():
            local_images: list[str] = []
            for url in mime.urls():
                if not url.isLocalFile():
                    continue
                path = Path(url.toLocalFile())
                if path.suffix.lower() in _CLIPBOARD_IMAGE_EXTS and path.is_file():
                    local_images.append(str(path.resolve()))
            if local_images:
                if open_editor and len(local_images) == 1:
                    src_img = QImage(local_images[0])
                    if not src_img.isNull():
                        edited = self._run_image_editor(src_img)
                        if edited is None:
                            self._set_feedback("Редактирование отменено.")
                            return False
                        saved_path = self._save_managed_png(edited, prefix="edited_")
                        if saved_path is None:
                            self._set_feedback("Не удалось сохранить отредактированное изображение.")
                            return False
                        self._files.append(str(saved_path))
                        self._sources.append("")
                        self._refresh_view()
                        self._set_feedback(f"Добавлен отредактированный скриншот: {saved_path.name}")
                        self.changed.emit()
                        return True
                self._files.extend(local_images)
                self._sources.extend(local_images)
                self._refresh_view()
                self._set_feedback(f"Добавлено изображений из буфера: {len(local_images)}")
                self.changed.emit()
                return True

        image = QImage()
        if mime is not None and mime.hasImage():
            img_data = mime.imageData()
            if isinstance(img_data, QImage):
                image = img_data
            elif isinstance(img_data, QPixmap):
                image = img_data.toImage()
        if image.isNull():
            image = clipboard.image()

        if not image.isNull():
            if open_editor:
                edited = self._run_image_editor(image)
                if edited is None:
                    self._set_feedback("Вставка скриншота отменена.")
                    return False
                image = edited

            out_path = self._save_managed_png(image)
            if out_path is None:
                self._set_feedback("Не удалось сохранить изображение из буфера обмена.")
                return False
            self._files.append(str(out_path))
            self._sources.append("")
            self._refresh_view()
            part_note = f" (часть {len(self._files)})" if len(self._files) > 1 else ""
            self._set_feedback(f"Вставлен скриншот из буфера: {out_path.name}{part_note}")
            self.changed.emit()
            return True

        self._set_feedback("В буфере обмена нет изображения.")
        return False

    def _move_selected(self, delta: int) -> None:
        row = self.list_widget.currentRow()
        target = row + delta
        if row < 0 or target < 0 or target >= len(self._files):
            return
        self._files[row], self._files[target] = self._files[target], self._files[row]
        if row < len(self._sources) and target < len(self._sources):
            self._sources[row], self._sources[target] = (
                self._sources[target],
                self._sources[row],
            )
        self._refresh_view()
        self.list_widget.setCurrentRow(target)
        self.changed.emit()

    def _remove_selected(self) -> None:
        row = self.list_widget.currentRow()
        if 0 <= row < len(self._files):
            self._files.pop(row)
            if row < len(self._sources):
                self._sources.pop(row)
            self._refresh_view()
            self.changed.emit()

    def _clear_all(self) -> None:
        if not self._files:
            return
        self._files.clear()
        self._sources.clear()
        self._refresh_view()
        self.changed.emit()

    def _sync_buttons(self) -> None:
        row = self.list_widget.currentRow()
        count = len(self._files)
        self.edit_btn.setEnabled(count > 0)
        self.up_btn.setEnabled(row > 0)
        self.down_btn.setEnabled(0 <= row < count - 1)
        self.remove_btn.setEnabled(0 <= row < count)
        self.clear_btn.setEnabled(count > 0)

    def _refresh_view(self) -> None:
        self.list_widget.clear()
        self._item_edit_buttons.clear()
        many = len(self._files) > 1
        missing = 0
        for idx, file_str in enumerate(self._files):
            path = Path(file_str)
            exists = path.is_file()
            if not exists:
                missing += 1
            part = f" (часть {idx + 1})" if many else ""
            suffix = "" if exists else "  [ФАЙЛ НЕ НАЙДЕН]"
            display_text = f"{path.name}{part}{suffix}"

            item = QListWidgetItem(display_text)
            item.setToolTip(str(path))
            item.setForeground(Qt.GlobalColor.transparent)
            item.setSizeHint(QSize(0, 56))
            self.list_widget.addItem(item)

            row_widget = QWidget()
            row_widget.setStyleSheet("background: transparent;")
            row_layout = QHBoxLayout(row_widget)
            row_layout.setContentsMargins(6, 4, 6, 4)
            row_layout.setSpacing(10)

            thumb_label = QLabel()
            thumb_label.setFixedSize(72, 48)
            thumb_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            c = theme_colors()
            thumb_label.setStyleSheet(
                f"background-color: {c['thumb_bg']}; border: 1px solid {c['thumb_border']}; border-radius: 4px;"
            )
            if exists:
                pix = QPixmap(str(path))
                if not pix.isNull():
                    scaled = pix.scaled(
                        70,
                        46,
                        Qt.AspectRatioMode.KeepAspectRatio,
                        Qt.TransformationMode.SmoothTransformation,
                    )
                    thumb_label.setPixmap(scaled)

            name_label = QLabel(display_text)
            name_label.setStyleSheet("background: transparent;")
            name_label.setToolTip(str(path))

            part_edit_btn = QPushButton("✎ Редактировать")
            part_edit_btn.setEnabled(exists)
            part_edit_btn.setToolTip(f"Редактировать {path.name}")
            part_edit_btn.clicked.connect(lambda _checked=False, i=idx: self._on_part_edit_clicked(i))
            self._item_edit_buttons.append(part_edit_btn)

            row_layout.addWidget(thumb_label)
            row_layout.addWidget(name_label, 1)
            row_layout.addWidget(part_edit_btn)

            self.list_widget.setItemWidget(item, row_widget)

        self.list_widget.setVisible(bool(self._files))
        if not self._files:
            set_badge_style(self.status_badge, "warning", "Не заполнен")
            self._update_card_border(False)
        elif missing:
            set_badge_style(self.status_badge, "error", f"Не найдено файлов: {missing}")
            self._update_card_border(False)
        else:
            lbl = f"Файлов: {len(self._files)} (части 1..{len(self._files)})" if many else "Прикреплён"
            set_badge_style(self.status_badge, "ok", lbl)
            self._update_card_border(True)
        self._sync_buttons()

    def _on_part_edit_clicked(self, index: int) -> None:
        self.activated.emit(self.slot_id)
        if 0 <= index < self.list_widget.count():
            self.list_widget.setCurrentRow(index)
        self.edit_image_at(index)

    def append_managed_file(self, path: str | Path) -> None:
        """Добавить сгенерированный/управляемый рисунок (например, график) без привязки к диску."""
        self._files.append(str(Path(path).resolve()))
        self._sources.append("")
        self._refresh_view()
        self.changed.emit()


class ListingSlotCard(BaseSlotCard):
    """Карточка слота внешнего файла кода/данных (1 файл, возможно несколько диапазонов)."""

    def __init__(
        self,
        index: int,
        block: DocBlock,
        parent: QWidget | None = None,
        *,
        related_blocks: Sequence[DocBlock] | None = None,
    ) -> None:
        super().__init__(index, block, "Листинг", parent)
        self._related_blocks: list[DocBlock] = list(related_blocks) if related_blocks else [block]

        # Если файл используется в нескольких листингах или со срезом строк — показываем сводку
        usage_parts: list[str] = []
        has_ranges = False
        for blk in self._related_blocks:
            rng = str(blk.meta.get("line_range_raw") or "").strip()
            if rng:
                has_ranges = True
                usage_parts.append(f"Листинг {blk.number} (стр. {rng})")
            else:
                usage_parts.append(f"Листинг {blk.number} (весь файл)")

        if len(self._related_blocks) > 1:
            file_hint = str(block.meta.get("file_hint") or "").strip()
            if file_hint:
                self.title_label.setText(f"#{index}  Исходник: {file_hint}")
            usage_lbl = QLabel("Используется в: " + ", ".join(usage_parts))
            usage_lbl.setObjectName("MutedLabel")
            usage_lbl.setWordWrap(True)
            self._root.addWidget(usage_lbl)
        elif has_ranges:
            rng = str(block.meta.get("line_range_raw") or "").strip()
            range_lbl = QLabel(f"Диапазон строк: {rng}")
            range_lbl.setObjectName("MutedLabel")
            self._root.addWidget(range_lbl)

        row = QHBoxLayout()
        row.setSpacing(6)
        self.pick_btn = QPushButton("Выбрать файл исходника...")
        self.pick_btn.setProperty("variant", "primary")
        self.pick_btn.clicked.connect(self._on_pick_file)

        self.clear_btn = QPushButton("Очистить")
        self.clear_btn.clicked.connect(self._on_clear)

        self.path_label = QLabel("Файл не выбран")
        self.path_label.setObjectName("MutedLabel")
        self.path_label.setWordWrap(True)

        row.addWidget(self.pick_btn)
        row.addWidget(self.clear_btn)
        row.addWidget(self.path_label, 1)
        self._root.addLayout(row)

        self._refresh_view()

    def _on_pick_file(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            f"Выберите файл для {self.title_label.text()}",
            "",
            _CODE_FILTER,
        )
        if not path:
            return
        self._files = [path]
        self._sources = [str(Path(path).resolve())]
        self._refresh_view()
        self.changed.emit()

    def _on_clear(self) -> None:
        if not self._files:
            return
        self._files.clear()
        self._sources.clear()
        self._refresh_view()
        self.changed.emit()

    def _refresh_view(self) -> None:
        self.clear_btn.setEnabled(bool(self._files))
        if not self._files:
            self.path_label.setText("Файл не выбран")
            set_badge_style(self.status_badge, "warning", "Не заполнен")
            self._update_card_border(False)
            return
        path = Path(self._files[0])
        self.path_label.setText(str(path))
        if path.is_file():
            set_badge_style(self.status_badge, "ok", path.name)
            self._update_card_border(True)
        else:
            set_badge_style(self.status_badge, "error", "Файл не найден")
            self._update_card_border(False)


class TableSlotCard(BaseSlotCard):
    """Карточка слота внешней таблицы (.xlsx/.csv, Google Sheets, буфер обмена)."""

    chart_requested = Signal(str)

    def __init__(
        self,
        index: int,
        block: DocBlock,
        imported_dir: Path = IMPORTED_TABLES_DIR,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(index, block, "Таблица", parent)
        self._imported_dir = imported_dir
        self._preview_rows: Table = []

        btn_row = QHBoxLayout()
        btn_row.setSpacing(6)
        self.file_btn = QPushButton("Загрузить .xlsx / .csv")
        self.file_btn.setProperty("variant", "primary")
        self.file_btn.clicked.connect(self._on_load_file)

        self.gsheets_btn = QPushButton("Импорт из Google Sheets (URL)")
        self.gsheets_btn.clicked.connect(self._on_load_gsheets)

        self.clipboard_btn = QPushButton("Вставить из буфера обмена")
        self.clipboard_btn.clicked.connect(self._on_load_clipboard)

        self.chart_btn = QPushButton("Построить график")
        self.chart_btn.setToolTip(
            "Открыть конструктор академического графика (300 DPI) по данным этой таблицы"
        )
        self.chart_btn.clicked.connect(lambda: self.chart_requested.emit(self.slot_id))

        self.clear_btn = QPushButton("Очистить")
        self.clear_btn.clicked.connect(self._on_clear)

        btn_row.addWidget(self.file_btn)
        btn_row.addWidget(self.gsheets_btn)
        btn_row.addWidget(self.clipboard_btn)
        btn_row.addWidget(self.chart_btn)
        btn_row.addWidget(self.clear_btn)
        btn_row.addStretch(1)
        self._root.addLayout(btn_row)

        self.info_label = QLabel("Таблица не загружена")
        self.info_label.setObjectName("MutedLabel")
        self.info_label.setWordWrap(True)
        self._root.addWidget(self.info_label)

        self.preview_table = QTableWidget()
        self.preview_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.preview_table.setMaximumHeight(165)
        self.preview_table.setAlternatingRowColors(True)
        self.preview_table.verticalHeader().setVisible(False)
        self.preview_table.horizontalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.ResizeToContents
        )
        self.preview_table.setVisible(False)
        self._root.addWidget(self.preview_table)

        self._refresh_view()

    def _on_load_file(self) -> None:
        path_str, _ = QFileDialog.getOpenFileName(
            self,
            f"Выберите таблицу для {self.title_label.text()}",
            "",
            _TABLE_FILTER,
        )
        if not path_str:
            return
        self.load_from_file(path_str)

    def load_from_file(self, path_str: str | Path) -> bool:
        path = Path(path_str)
        try:
            if path.suffix.lower() in (".xlsx", ".xlsm"):
                rows = load_table_from_xlsx(path)
            else:
                rows = load_table_from_csv(path)
        except TableImportError as exc:
            self._show_error(str(exc))
            return False
        if not rows:
            self._show_error("Файл не содержит строк таблицы.")
            return False
        self._files = [str(path)]
        self._sources = [str(path.resolve())]
        self._preview_rows = rows
        self._refresh_view()
        self.changed.emit()
        return True

    def _on_load_gsheets(self) -> None:
        url, ok = QInputDialog.getText(
            self,
            "Импорт из Google Sheets",
            "Вставьте публичную ссылку Google Таблиц (доступ «Все, у кого есть ссылка»):",
        )
        if not ok or not url.strip():
            return
        self.load_from_google_sheets(url.strip())

    def load_from_google_sheets(self, url: str) -> bool:
        try:
            rows = load_table_from_google_sheets(url)
        except TableImportError as exc:
            self._show_error(str(exc))
            return False
        if not rows:
            self._show_error("Google Таблица пуста.")
            return False
        csv_path = _save_table_csv(rows, self.slot_id, "gsheets", self._imported_dir)
        self._files = [str(csv_path)]
        self._sources = [""]
        self._preview_rows = rows
        self._refresh_view()
        self.changed.emit()
        return True

    def _on_load_clipboard(self) -> None:
        clipboard = QApplication.clipboard()
        text = clipboard.text() if clipboard is not None else ""
        self.load_from_clipboard_text(text)

    def load_from_clipboard_text(self, text: str) -> bool:
        try:
            rows = load_table_from_clipboard_text(text)
        except TableImportError as exc:
            self._show_error(str(exc))
            return False
        if not rows:
            self._show_error("В буфере обмена нет табличных данных.")
            return False
        csv_path = _save_table_csv(rows, self.slot_id, "clipboard", self._imported_dir)
        self._files = [str(csv_path)]
        self._sources = [""]
        self._preview_rows = rows
        self._refresh_view()
        self.changed.emit()
        return True

    def _on_clear(self) -> None:
        if not self._files and not self._preview_rows:
            return
        self._files.clear()
        self._sources.clear()
        self._preview_rows.clear()
        self._refresh_view()
        self.changed.emit()

    def reload_preview(self) -> None:
        self._preview_rows = []
        self._refresh_view()

    def preview_rows(self) -> Table:
        return [list(r) for r in self._preview_rows]

    def _show_error(self, message: str) -> None:
        set_badge_style(self.status_badge, "error", "Ошибка импорта")
        self.info_label.setText(message)
        QMessageBox.warning(self, "Ошибка импорта таблицы", message)

    def _try_load_preview_from_file(self, path: Path) -> None:
        try:
            if path.suffix.lower() in (".xlsx", ".xlsm"):
                self._preview_rows = load_table_from_xlsx(path)
            else:
                self._preview_rows = load_table_from_csv(path)
        except TableImportError:
            self._preview_rows = []

    def _render_preview(self) -> None:
        rows = self._preview_rows
        if not rows:
            self.preview_table.setVisible(False)
            return
        max_rows = min(len(rows), 6)
        max_cols = min(max(len(r) for r in rows), 8)
        self.preview_table.clear()
        self.preview_table.setRowCount(max(0, max_rows - 1))
        self.preview_table.setColumnCount(max_cols)
        headers = [rows[0][c] if c < len(rows[0]) else "" for c in range(max_cols)]
        self.preview_table.setHorizontalHeaderLabels(headers)
        for r_idx in range(1, max_rows):
            for c_idx in range(max_cols):
                val = rows[r_idx][c_idx] if c_idx < len(rows[r_idx]) else ""
                self.preview_table.setItem(r_idx - 1, c_idx, QTableWidgetItem(val))
        self.preview_table.setVisible(True)

    def _refresh_view(self) -> None:
        self.clear_btn.setEnabled(bool(self._files))
        if not self._files:
            self._preview_rows = []
            self.chart_btn.setEnabled(False)
            self.preview_table.setVisible(False)
            self.info_label.setText("Таблица не загружена")
            set_badge_style(self.status_badge, "warning", "Не заполнен")
            self._update_card_border(False)
            return

        path = Path(self._files[0])
        if not path.is_file():
            self._preview_rows = []
            self.chart_btn.setEnabled(False)
            self.preview_table.setVisible(False)
            self.info_label.setText(f"Файл не найден: {path}")
            set_badge_style(self.status_badge, "error", "Файл не найден")
            self._update_card_border(False)
            return

        if not self._preview_rows:
            self._try_load_preview_from_file(path)

        total_rows = len(self._preview_rows)
        total_cols = max((len(r) for r in self._preview_rows), default=0)
        self.chart_btn.setEnabled(total_rows >= 2 and total_cols >= 2)
        self.info_label.setText(f"{path.name}  ({total_rows} строк × {total_cols} столбцов)")
        set_badge_style(self.status_badge, "ok", f"{total_rows}×{total_cols}")
        self._update_card_border(True)
        self._render_preview()


class AssetsPanel(QWidget):
    """Панель списка всех слотов вложений (скриншоты, листинги, таблицы)."""

    assets_changed = Signal()
    status_message = Signal(str)
    insert_figure_placeholder_requested = Signal(str, str)  # (caption, png_path)
    insert_flowchart_block_requested = Signal(str, str)  # (gost_flow_code, caption)
    source_project_dir_changed = Signal(str)
    insert_markdown_requested = Signal(str, str)  # (markdown_snippet, status_msg)

    def __init__(
        self,
        imported_dir: Path = IMPORTED_TABLES_DIR,
        pasted_images_dir: Path | None = None,
        arrow_style_getter: Callable[[], str] | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._imported_dir = imported_dir
        self._pasted_images_dir = pasted_images_dir
        self._arrow_style_getter = arrow_style_getter
        self._cards: dict[str, BaseSlotCard] = {}
        self._active_slot_id: str | None = None
        self._file_hashes: dict[str, str] = {}
        self._current_doc: ReportDocument | None = None
        self._source_project_dir: str = ""
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        header_top = QHBoxLayout()
        header_top.setSpacing(8)
        self.summary_label = QLabel("Слоты вложений появятся после разбора текста отчёта.")
        self.summary_label.setObjectName("SectionHint")
        self.summary_label.setWordWrap(True)

        self.counter_badge = QLabel("Слотов: 0")
        set_badge_style(self.counter_badge, "neutral")
        header_top.addWidget(self.summary_label, 1)
        header_top.addWidget(self.counter_badge)

        header_actions = QHBoxLayout()
        header_actions.setSpacing(8)
        self.refresh_from_disk_btn = QPushButton("Обновить с диска")
        self.refresh_from_disk_btn.setToolTip(
            "Перечитать изменившиеся файлы кода, таблиц и картинок по их исходным путям на диске "
            "(отредактированные скриншоты не перезатираются)."
        )
        self.refresh_from_disk_btn.clicked.connect(self.refresh_from_disk)

        self.chart_from_md_btn = QPushButton("График из таблицы...")
        self.chart_from_md_btn.setToolTip(
            "Выбрать Markdown-таблицу из вкладки «Текст отчёта» и построить академический график (300 DPI)"
        )
        self.chart_from_md_btn.clicked.connect(self.open_chart_from_markdown_tables)

        self.create_flowchart_btn = QPushButton("Блок-схема ГОСТ...")
        self.create_flowchart_btn.setToolTip(
            "Открыть офлайн-редактор блок-схем ГОСТ 19.701-90 (gost-flow и импорт из Python)"
        )
        self.create_flowchart_btn.clicked.connect(lambda: self.open_flowchart_dialog())

        self.composite_figure_btn = QPushButton("Составной (а, б)...")
        self.composite_figure_btn.setToolTip(
            "Склеить 2–4 изображения в составной рисунок ГОСТ с подписями а), б), в), г)"
        )
        self.composite_figure_btn.clicked.connect(lambda: self.open_composite_figure_dialog())

        self.diagram_gen_btn = QPushButton("UML / ER...")
        self.diagram_gen_btn.setToolTip(
            "Офлайн-генератор UML-диаграмм классов (Python AST) и ER-диаграмм (SQL CREATE TABLE) 300 DPI"
        )
        self.diagram_gen_btn.clicked.connect(self.open_diagram_dialog)

        self.open_editor_on_paste_check = QCheckBox("Открывать редактор после Ctrl+V")
        self.open_editor_on_paste_check.setChecked(False)
        self.open_editor_on_paste_check.setToolTip(
            "После вставки скриншота из буфера обмена сразу открывать редактор "
            "(Enter — сохранить без правок, Esc — отменить)."
        )

        header_actions.addWidget(self.refresh_from_disk_btn)
        header_actions.addWidget(self.chart_from_md_btn)
        header_actions.addWidget(self.create_flowchart_btn)
        header_actions.addWidget(self.composite_figure_btn)
        header_actions.addWidget(self.diagram_gen_btn)
        header_actions.addStretch(1)
        header_actions.addWidget(self.open_editor_on_paste_check)

        root.addLayout(header_top)
        root.addLayout(header_actions)

        project_row = QHBoxLayout()
        project_row.setSpacing(6)
        self.project_dir_label = QLabel("Проект кода: не выбран")
        self.project_dir_label.setObjectName("MutedLabel")
        self.project_dir_label.setWordWrap(False)
        self.pick_project_dir_btn = QPushButton("Папка проекта...")
        self.pick_project_dir_btn.setToolTip(
            "Привязать корневую папку исходного проекта / Git-репозитория для переносимых "
            "относительных путей, синхронизации кода и генерации дерева каталогов."
        )
        self.pick_project_dir_btn.clicked.connect(self.choose_source_project_dir)

        self.sync_project_btn = QPushButton("Синхронизировать с проектом")
        self.sync_project_btn.setToolTip(
            "Обновить привязанные файлы кода из папки проекта, автопривязать пустые кодовые слоты "
            "и проверить границы срезов :start-end."
        )
        self.sync_project_btn.clicked.connect(self.sync_with_project)

        self.insert_tree_btn = QPushButton("Вставить дерево каталогов")
        self.insert_tree_btn.setToolTip(
            "Сгенерировать дерево каталогов проекта (с учётом .gitignore) и вставить как ГОСТ-листинг."
        )
        self.insert_tree_btn.clicked.connect(self.open_directory_tree_dialog)

        project_row.addWidget(self.project_dir_label, 1)
        project_row.addWidget(self.pick_project_dir_btn)
        project_row.addWidget(self.sync_project_btn)
        project_row.addWidget(self.insert_tree_btn)
        root.addLayout(project_row)

        self.sync_summary_label = QLabel("")
        self.sync_summary_label.setWordWrap(True)
        self.sync_summary_label.setVisible(False)
        root.addWidget(self.sync_summary_label)

        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.container = QWidget()
        self.cards_layout = QVBoxLayout(self.container)
        self.cards_layout.setContentsMargins(0, 0, 4, 0)
        self.cards_layout.setSpacing(10)
        self.cards_layout.addStretch(1)
        self.scroll_area.setWidget(self.container)
        root.addWidget(self.scroll_area, 1)

        self._paste_shortcut = QShortcut(QKeySequence.StandardKey.Paste, self)
        self._paste_shortcut.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
        self._paste_shortcut.activated.connect(self.paste_into_active_figure)

    def _clear_cards(self) -> None:
        self._cards.clear()
        self._active_slot_id = None
        while self.cards_layout.count() > 0:
            item = self.cards_layout.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.deleteLater()

    def set_document(
        self,
        doc: ReportDocument,
        assets: Mapping[str, Sequence[str]] | None = None,
        asset_sources: Mapping[str, Sequence[str]] | None = None,
    ) -> None:
        existing = dict(assets) if assets is not None else self.get_assets()
        existing_sources = (
            dict(asset_sources)
            if asset_sources is not None
            else self.get_asset_sources()
        )
        self._current_doc = doc
        self._clear_cards()

        slot_blocks = [
            b
            for b in doc.blocks
            if b.block_type
            in (BlockType.FIGURE, BlockType.EXTERNAL_LISTING, BlockType.EXTERNAL_TABLE)
        ]

        if not slot_blocks:
            empty = QLabel(
                "В разобранном тексте нет меток [ВСТАВИТЬ СКРИНШОТ / ТЕКСТ ФАЙЛА / ТАБЛИЦУ].\n"
                "Отчёт можно сразу проверять и собирать."
            )
            empty.setObjectName("MutedLabel")
            empty.setAlignment(Qt.AlignmentFlag.AlignCenter)
            self.cards_layout.addWidget(empty)
            self.cards_layout.addStretch(1)
            self._update_summary()
            return

        # Группируем блоки с одинаковым slot_id (например, разные срезы одного файла кода)
        grouped_order: list[str] = []
        grouped_blocks: dict[str, list[DocBlock]] = {}
        for blk in slot_blocks:
            if blk.slot_id not in grouped_blocks:
                grouped_order.append(blk.slot_id)
                grouped_blocks[blk.slot_id] = []
            grouped_blocks[blk.slot_id].append(blk)

        for idx, slot_id in enumerate(grouped_order, start=1):
            blocks_for_slot = grouped_blocks[slot_id]
            block = blocks_for_slot[0]
            if block.block_type == BlockType.FIGURE:
                fig_card = FigureSlotCard(
                    idx,
                    block,
                    pasted_images_dir=self._pasted_images_dir,
                    open_editor_on_paste_getter=self.open_editor_on_paste_check.isChecked,
                    parent=self.container,
                )
                fig_card.status_message.connect(self.status_message.emit)
                fig_card.flowchart_requested.connect(self.open_flowchart_dialog)
                card: BaseSlotCard = fig_card
            elif block.block_type == BlockType.EXTERNAL_LISTING:
                card = ListingSlotCard(
                    idx,
                    block,
                    self.container,
                    related_blocks=blocks_for_slot,
                )
            else:
                table_card = TableSlotCard(idx, block, self._imported_dir, self.container)
                table_card.chart_requested.connect(self.open_chart_for_table_slot)
                card = table_card

            if block.slot_id in existing:
                card.set_files(
                    existing[block.slot_id],
                    sources=existing_sources.get(block.slot_id),
                    emit_signal=False,
                )
            card.changed.connect(self._on_card_changed)
            card.activated.connect(self.set_active_slot)
            self._cards[block.slot_id] = card
            self.cards_layout.addWidget(card)

        self.cards_layout.addStretch(1)
        self._snapshot_file_hashes()
        self._update_summary()

    def set_active_slot(self, slot_id: str | None) -> None:
        if self._active_slot_id and self._active_slot_id in self._cards:
            self._cards[self._active_slot_id].set_active(False)
        if slot_id and slot_id in self._cards:
            self._active_slot_id = slot_id
            self._cards[slot_id].set_active(True)
        else:
            self._active_slot_id = None

    def active_slot_id(self) -> str | None:
        return self._active_slot_id

    def focus_slot(self, slot_id: str) -> bool:
        card = self._cards.get(slot_id)
        if card is None:
            return False
        self.set_active_slot(slot_id)
        self.scroll_area.ensureWidgetVisible(card, 20, 20)
        card.setFocus()
        return True

    def paste_into_active_figure(self) -> bool:
        """Вставить изображение из буфера в активный (или первый незаполненный) слот FIGURE."""
        target: FigureSlotCard | None = None
        if self._active_slot_id:
            active_card = self._cards.get(self._active_slot_id)
            if isinstance(active_card, FigureSlotCard):
                target = active_card
        if target is None:
            figure_cards = [c for c in self._cards.values() if isinstance(c, FigureSlotCard)]
            for card in figure_cards:
                if not card.files():
                    target = card
                    break
            if target is None and figure_cards:
                target = figure_cards[0]
        if target is None:
            self.status_message.emit("В отчёте нет слотов рисунков для вставки изображения.")
            return False
        self.focus_slot(target.slot_id)
        return target.paste_from_clipboard()

    def _snapshot_file_hashes(self) -> None:
        self._file_hashes.clear()
        for slot_id, card in self._cards.items():
            for idx, path_str in enumerate(card.files()):
                digest = compute_file_hash(path_str)
                if digest is not None:
                    self._file_hashes[f"{slot_id}::{idx}::{path_str}"] = digest

    def _on_card_changed(self) -> None:
        self._snapshot_file_hashes()
        self._update_summary()
        self.assets_changed.emit()

    def refresh_from_disk(self) -> AssetRefreshSummary:
        """Перечитать изменившиеся файлы вложений по их исходным путям на диске."""
        current_assets = self.get_assets()
        current_sources = self.get_asset_sources()
        new_assets, summary = refresh_assets_from_disk(
            current_assets,
            current_sources,
            file_hashes=self._file_hashes,
        )
        for slot_id in summary.updated_slots:
            card = self._cards.get(slot_id)
            if card is None:
                continue
            card.set_files(
                new_assets.get(slot_id, []),
                sources=current_sources.get(slot_id),
                emit_signal=False,
            )
            card.reload_preview()
        self._update_summary()
        self.status_message.emit(summary.format_summary())
        if summary.updated > 0:
            self.assets_changed.emit()
        return summary

    # ------------------------------------------------------------------
    # B4: Синхронизация с папкой проекта / Git-репозиторием и дерево
    # ------------------------------------------------------------------

    def source_project_dir(self) -> str:
        return self._source_project_dir

    def set_source_project_dir(self, path: str, *, emit_signal: bool = False) -> None:
        clean = (path or "").strip()
        self._source_project_dir = clean
        if not clean:
            self.project_dir_label.setText("Проект кода: не выбран")
            self.project_dir_label.setToolTip("")
        else:
            p = Path(clean)
            if p.is_dir():
                self.project_dir_label.setText(f"Проект кода: {p.name}")
                self.project_dir_label.setToolTip(str(p))
            else:
                self.project_dir_label.setText(f"Проект кода (не найден): {p.name or clean}")
                self.project_dir_label.setToolTip(f"Папка не найдена на этом ПК: {clean}")
        if emit_signal:
            self.source_project_dir_changed.emit(clean)

    def choose_source_project_dir(self) -> str | None:
        start = self._source_project_dir if (self._source_project_dir and Path(self._source_project_dir).is_dir()) else ""
        chosen = QFileDialog.getExistingDirectory(
            self,
            "Выберите корневую папку кодового проекта",
            start,
        )
        if not chosen:
            return None
        resolved = str(Path(chosen).resolve())
        self.set_source_project_dir(resolved, emit_signal=True)
        self.status_message.emit(f"Привязана папка проекта: {resolved}")
        return resolved

    def _ensure_valid_project_dir(self) -> Path | None:
        if self._source_project_dir:
            p = Path(self._source_project_dir)
            if p.is_dir():
                return p.resolve()
        # Мягкое предложение выбрать папку, если не задана или переехала на другой ПК
        chosen = self.choose_source_project_dir()
        if chosen and Path(chosen).is_dir():
            return Path(chosen).resolve()
        self.sync_summary_label.setText("Папка проекта не выбрана или недоступна на диске.")
        self.sync_summary_label.setStyleSheet(f"color: {theme_colors()['text_warning']};")
        self.sync_summary_label.setVisible(True)
        return None

    def sync_with_project(self, *, prompt_if_missing: bool = True) -> ProjectSyncSummary | None:
        """Синхронизировать кодовые слоты с привязанной папкой проекта."""
        if self._current_doc is None:
            msg = "Сначала разберите текст отчёта на вкладке «Текст отчёта»."
            self.sync_summary_label.setText(msg)
            self.sync_summary_label.setStyleSheet(f"color: {theme_colors()['text_warning']};")
            self.sync_summary_label.setVisible(True)
            self.status_message.emit(msg)
            return None

        if prompt_if_missing:
            root_path = self._ensure_valid_project_dir()
        else:
            root_path = Path(self._source_project_dir).resolve() if (
                self._source_project_dir and Path(self._source_project_dir).is_dir()
            ) else None
        if root_path is None:
            return None

        new_assets, new_sources, summary = sync_project_code_slots(
            self._current_doc,
            root_path,
            self.get_assets(),
            self.get_asset_sources(),
            file_hashes=self._file_hashes,
            auto_bind_empty=True,
        )
        for slot_id in summary.updated_slots:
            card = self._cards.get(slot_id)
            if card is None:
                continue
            card.set_files(
                new_assets.get(slot_id, []),
                sources=new_sources.get(slot_id),
                emit_signal=False,
            )
            card.reload_preview()
        # Сохраняем обновлённые переносимые пути даже если содержимое файла не менялось
        for slot_id, srcs in new_sources.items():
            card = self._cards.get(slot_id)
            if card is not None and slot_id not in summary.updated_slots:
                card.set_files(
                    new_assets.get(slot_id, card.files()),
                    sources=srcs,
                    emit_signal=False,
                )

        self._update_summary()
        summary_text = summary.format_summary()
        if summary.slice_warnings:
            summary_text += "\n" + "\n".join(f"⚠ {w}" for w in summary.slice_warnings)
            self.sync_summary_label.setStyleSheet(f"color: {theme_colors()['text_warning']};")
        elif summary.missing:
            self.sync_summary_label.setStyleSheet(f"color: {theme_colors()['text_warning']};")
        else:
            self.sync_summary_label.setStyleSheet(f"color: {theme_colors()['text_ok']};")
        self.sync_summary_label.setText(summary_text)
        self.sync_summary_label.setVisible(True)
        self.status_message.emit(summary.format_summary())
        if summary.updated > 0 or summary.auto_bound > 0:
            self.assets_changed.emit()
        return summary

    def open_directory_tree_dialog(self) -> str | None:
        root_path = self._ensure_valid_project_dir()
        if root_path is None:
            return None
        dlg = DirectoryTreeDialog(root_path, parent=self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return None
        snippet = dlg.result_markdown()
        if snippet:
            self.insert_markdown_requested.emit(
                snippet,
                f"Дерево каталогов «{root_path.name}» вставлено во вкладку 2",
            )
        return snippet or None

    def _update_summary(self) -> None:
        total = len(self._cards)
        filled = sum(
            1
            for card in self._cards.values()
            if card.files() and all(Path(p).is_file() for p in card.files())
        )
        if total == 0:
            self.summary_label.setText("В тексте не найдено слотов вложений.")
            set_badge_style(self.counter_badge, "ok", "Слотов: 0")
        elif filled == total:
            self.summary_label.setText("Все слоты вложений заполнены и готовы к сборке.")
            set_badge_style(self.counter_badge, "ok", f"Заполнено: {filled} / {total}")
        else:
            self.summary_label.setText(
                "Прикрепите файлы ко всем слотам перед сборкой итогового .docx."
            )
            set_badge_style(self.counter_badge, "warning", f"Заполнено: {filled} / {total}")

    def get_assets(self) -> dict[str, list[str]]:
        return {slot_id: card.files() for slot_id, card in self._cards.items() if card.files()}

    def get_asset_sources(self) -> dict[str, list[str]]:
        result: dict[str, list[str]] = {}
        for slot_id, card in self._cards.items():
            srcs = card.sources()
            if any(srcs):
                result[slot_id] = srcs
        return result

    def set_assets(
        self,
        assets: Mapping[str, Sequence[str]],
        asset_sources: Mapping[str, Sequence[str]] | None = None,
    ) -> None:
        for slot_id, card in self._cards.items():
            card.set_files(
                assets.get(slot_id, []),
                sources=asset_sources.get(slot_id) if asset_sources is not None else None,
                emit_signal=False,
            )
        self._snapshot_file_hashes()
        self._update_summary()

    def slot_count(self) -> int:
        return len(self._cards)

    def slot_cards(self) -> dict[str, BaseSlotCard]:
        return dict(self._cards)

    # ------------------------------------------------------------------
    # Конструктор академических графиков (строго ручной запуск)
    # ------------------------------------------------------------------

    def _list_figure_slots(self) -> list[tuple[str, str]]:
        return [
            (slot_id, card.title_label.text())
            for slot_id, card in self._cards.items()
            if isinstance(card, FigureSlotCard)
        ]

    def _run_chart_dialog(self, rows: Table, source_name: str) -> Path | None:
        dialog = ChartBuilderDialog(
            rows,
            source_name=source_name,
            figure_slots=self._list_figure_slots(),
            pasted_images_dir=self._pasted_images_dir,
            parent=self,
        )
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return None
        saved_path = dialog.saved_png_path()
        if saved_path is None:
            return None

        target_slot_id = dialog.selected_target_slot_id()
        if target_slot_id and target_slot_id in self._cards:
            card = self._cards[target_slot_id]
            if isinstance(card, FigureSlotCard):
                card.append_managed_file(saved_path)
                self.focus_slot(target_slot_id)
                self.status_message.emit(
                    f"График сохранён (300 DPI) и прикреплён к «{card.title_label.text()}»"
                )
                return saved_path

        caption = dialog.new_figure_caption()
        self.insert_figure_placeholder_requested.emit(caption, str(saved_path))
        return saved_path

    def open_chart_for_table_slot(self, slot_id: str) -> Path | None:
        card = self._cards.get(slot_id)
        if not isinstance(card, TableSlotCard):
            return None
        rows = card.preview_rows()
        if len(rows) < 2:
            QMessageBox.information(
                self,
                "Построение графика",
                "Сначала загрузите таблицу с заголовками и числовыми данными.",
            )
            return None
        source_name = card.block.caption or f"Таблица {card.block.number}".strip()
        return self._run_chart_dialog(rows, source_name)

    def open_chart_from_markdown_tables(self) -> Path | None:
        if self._current_doc is None:
            QMessageBox.information(
                self,
                "График из таблицы текста",
                "Сначала разберите текст отчёта на вкладке «Текст отчёта».",
            )
            return None
        md_tables = extract_markdown_tables(self._current_doc)
        if not md_tables:
            QMessageBox.information(
                self,
                "График из таблицы текста",
                "В разобранном Markdown-тексте не найдено таблиц.",
            )
            return None

        if len(md_tables) == 1:
            chosen = md_tables[0]
        else:
            labels = [t.display_label for t in md_tables]
            selected_label, ok = QInputDialog.getItem(
                self,
                "Выбор таблицы из текста отчёта",
                "Выберите Markdown-таблицу для построения графика:",
                labels,
                0,
                False,
            )
            if not ok or not selected_label:
                return None
            chosen = next((t for t in md_tables if t.display_label == selected_label), md_tables[0])

        source_name = chosen.caption or f"Таблица {chosen.number}".strip()
        return self._run_chart_dialog(chosen.rows, source_name)

    # ------------------------------------------------------------------
    # Конструктор блок-схем ГОСТ 19.701-90
    # ------------------------------------------------------------------

    def open_flowchart_dialog(self, target_slot_id: str | None = None) -> Path | str | None:
        arrow_style = self._arrow_style_getter() if self._arrow_style_getter else "gost"
        initial_caption = ""
        if target_slot_id and target_slot_id in self._cards:
            card = self._cards[target_slot_id]
            initial_caption = card.block.caption or ""
        dialog = FlowchartDialog(
            initial_caption=initial_caption,
            arrow_style=arrow_style,
            figure_slots=self._list_figure_slots(),
            default_slot_id=target_slot_id,
            pasted_images_dir=self._pasted_images_dir,
            parent=self,
        )
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return None

        mode = dialog.action_mode()
        if mode == "insert_block":
            code = dialog.flowchart_code()
            caption = dialog.flowchart_caption()
            self.insert_flowchart_block_requested.emit(code, caption)
            return code

        if mode == "save_png":
            saved_path = dialog.saved_png_path()
            if saved_path is None:
                return None
            slot_id = dialog.selected_target_slot_id()
            if slot_id and slot_id in self._cards:
                card = self._cards[slot_id]
                if isinstance(card, FigureSlotCard):
                    card.append_managed_file(saved_path)
                    self.focus_slot(slot_id)
                    self.status_message.emit(
                        f"Блок-схема ГОСТ сохранена (300 DPI) и прикреплена к «{card.title_label.text()}»"
                    )
                    return saved_path
            caption = dialog.flowchart_caption()
            self.insert_figure_placeholder_requested.emit(caption, str(saved_path))
            return saved_path

        return None

    # ------------------------------------------------------------------
    # Составные рисунки ГОСТ (а, б, в, г)
    # ------------------------------------------------------------------

    def open_composite_figure_dialog(
        self,
        target_slot_id: str | None = None,
        initial_images: Sequence[str | Path] = (),
    ) -> Path | None:
        """Открыть сборщик составных рисунков и прикрепить PNG к выбранному слоту."""
        body_fs = 12.0
        if self._current_doc is not None:
            raw_fs = getattr(self._current_doc.options, "body_font_size", 12)
            body_fs = float(raw_fs) if raw_fs in (12, 14) else 12.0

        init_imgs = list(initial_images)
        if not init_imgs and target_slot_id and target_slot_id in self._cards:
            card = self._cards[target_slot_id]
            if isinstance(card, FigureSlotCard) and 2 <= len(card.files()) <= 4:
                init_imgs = list(card.files())

        dialog = CompositeFigureDialog(
            initial_images=init_imgs,
            default_font_pt=body_fs,
            output_dir=self._pasted_images_dir,
            figure_slots=self._list_figure_slots(),
            initial_slot_id=target_slot_id or self.active_slot_id(),
            parent=self,
        )
        if dialog.exec() != QDialog.DialogCode.Accepted or dialog.saved_path is None:
            return None

        final_path = dialog.saved_path
        if dialog.open_in_editor:
            img = QImage(str(final_path))
            if not img.isNull():
                editor = ScreenshotEditorDialog(img, parent=self)
                if editor.exec() == QDialog.DialogCode.Accepted and editor.has_changes():
                    edited = editor.result_image()
                    edited.save(str(final_path), "PNG")

        slot_id = dialog.selected_slot_id
        if slot_id and slot_id in self._cards:
            card = self._cards[slot_id]
            if isinstance(card, FigureSlotCard):
                card.append_managed_file(final_path)
                self.focus_slot(slot_id)
                self.status_message.emit(
                    f"Составной рисунок ГОСТ сохранён и прикреплён к «{card.title_label.text()}»"
                )
                return final_path

        self.insert_figure_placeholder_requested.emit("Составной рисунок", str(final_path))
        self.status_message.emit(f"Составной рисунок ГОСТ сохранён: {final_path.name}")
        return final_path

    # ------------------------------------------------------------------
    # Офлайн-генератор UML / ER-диаграмм (N7)
    # ------------------------------------------------------------------

    def open_diagram_dialog(self) -> Path | None:
        """Открыть генератор UML/ER-диаграмм (300 DPI) и вставить результат в отчёт."""
        result_holder: list[tuple[str, str]] = []

        def _on_insert(png_path: str, caption: str) -> None:
            result_holder.append((png_path, caption))

        dialog = DiagramGeneratorDialog(
            output_dir=self._pasted_images_dir,
            on_insert=_on_insert,
            parent=self,
        )
        if dialog.exec() != QDialog.DialogCode.Accepted or not result_holder:
            return None
        png_path, caption = result_holder[-1]
        self.insert_figure_placeholder_requested.emit(caption, png_path)
        self.status_message.emit(f"Диаграмма сохранена (300 DPI): {Path(png_path).name}")
        return Path(png_path)
