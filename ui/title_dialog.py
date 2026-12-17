"""Отдельное окно создания только титульного листа (.docx)."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt, QUrl, Signal
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from core.models import TITLE_HEADER_MODES, TitleData
from core.presets import DEFAULT_PRESETS_PATH, PresetsStore
from core.title_generator import export_title_only
from ui.theme import set_badge_style
from ui.title_widget import TitleFormWidget


class TitleStandaloneWindow(QDialog):
    """Окно «Создать только титульный лист» (автономный экспорт 1 страницы)."""

    presets_updated = Signal(object)

    def __init__(
        self,
        initial_title: TitleData | None = None,
        presets: PresetsStore | None = None,
        presets_path: Path | str = DEFAULT_PRESETS_PATH,
        header_mode: str = "short",
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Создать только титульный лист — GostGUAP Report")
        self.setWindowFlags(
            self.windowFlags()
            | Qt.WindowType.WindowMinimizeButtonHint
            | Qt.WindowType.WindowMaximizeButtonHint
        )
        self.resize(620, 540)
        self._last_exported: Path | None = None

        root = QVBoxLayout(self)
        root.setContentsMargins(16, 16, 16, 16)
        root.setSpacing(12)

        subtitle = QLabel(
            "Заполните поля и экспортируйте одностраничный титульный лист ГУАП в формат .docx."
        )
        subtitle.setObjectName("SectionHint")
        subtitle.setWordWrap(True)
        root.addWidget(subtitle)

        self.title_form = TitleFormWidget(
            presets=presets,
            presets_path=presets_path,
            parent=self,
        )
        self.title_form.presets_updated.connect(self.presets_updated.emit)
        if initial_title is not None:
            self.title_form.set_title_data(initial_title)
        root.addWidget(self.title_form, 1)

        header_form = QFormLayout()
        header_form.setSpacing(8)
        self.header_mode_combo = QComboBox()
        for value, label in TITLE_HEADER_MODES:
            self.header_mode_combo.addItem(label, value)
        idx = self.header_mode_combo.findData(header_mode)
        if idx >= 0:
            self.header_mode_combo.setCurrentIndex(idx)
        header_form.addRow("Шапка титульного листа:", self.header_mode_combo)
        root.addLayout(header_form)

        self.status_label = QLabel("Готово к экспорту")
        set_badge_style(self.status_label, "neutral")
        root.addWidget(self.status_label)

        actions = QHBoxLayout()
        actions.setSpacing(8)
        self.export_btn = QPushButton("Экспортировать титульник в .docx")
        self.export_btn.setProperty("variant", "primary")
        self.export_btn.clicked.connect(self._on_export)

        self.open_file_btn = QPushButton("Открыть файл")
        self.open_file_btn.setEnabled(False)
        self.open_file_btn.clicked.connect(self._open_exported_file)

        self.open_dir_btn = QPushButton("Открыть папку")
        self.open_dir_btn.setEnabled(False)
        self.open_dir_btn.clicked.connect(self._open_exported_dir)

        close_btn = QPushButton("Закрыть")
        close_btn.clicked.connect(self.close)

        actions.addWidget(self.export_btn)
        actions.addWidget(self.open_file_btn)
        actions.addWidget(self.open_dir_btn)
        actions.addStretch(1)
        actions.addWidget(close_btn)
        root.addLayout(actions)

    def _suggested_filename(self, data: TitleData) -> str:
        kind = "ЛР" if data.work_type.upper().startswith("ЛАБ") else "ПР"
        num = data.work_number.strip() or "1"
        grp = data.student_group.strip() or "ГУАП"
        return f"Титульник_{kind}{num}_{grp}.docx"

    def export_to(self, path: Path | str) -> Path:
        data = self.title_form.get_title_data()
        header_mode = str(self.header_mode_combo.currentData() or "short")
        out = export_title_only(data, path, header_mode=header_mode)
        self._last_exported = out
        self.open_file_btn.setEnabled(True)
        self.open_dir_btn.setEnabled(True)
        set_badge_style(self.status_label, "ok", f"Сохранено: {out.name}")
        return out

    def _on_export(self) -> None:
        data = self.title_form.get_title_data()
        suggested = self._suggested_filename(data)
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "Сохранить титульный лист",
            suggested,
            "Документ Word (*.docx)",
        )
        if not file_path:
            return
        if not file_path.lower().endswith(".docx"):
            file_path += ".docx"
        try:
            self.export_to(file_path)
        except Exception as exc:  # noqa: BLE001
            set_badge_style(self.status_label, "error", f"Ошибка экспорта: {exc}")
            QMessageBox.critical(self, "Ошибка экспорта", str(exc))

    def _open_exported_file(self) -> None:
        if self._last_exported and self._last_exported.exists():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(self._last_exported)))

    def _open_exported_dir(self) -> None:
        if self._last_exported and self._last_exported.parent.exists():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(self._last_exported.parent)))
