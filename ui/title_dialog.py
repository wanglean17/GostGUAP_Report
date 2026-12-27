"""Отдельное окно создания только титульного листа (.docx) для всех типов работ."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt, QUrl, Signal
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

from core.doc_types import list_doc_types, suggest_output_filename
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
        doc_type: str = "lab",
        extra_meta: dict | None = None,
        custom_title_template: Path | str | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Создать только титульный лист — GostGUAP Report")
        self.setWindowFlags(
            self.windowFlags()
            | Qt.WindowType.WindowMinimizeButtonHint
            | Qt.WindowType.WindowMaximizeButtonHint
        )
        self.resize(680, 620)
        self._last_exported: Path | None = None
        self._custom_title_template = str(custom_title_template or "").strip()

        root = QVBoxLayout(self)
        root.setContentsMargins(16, 16, 16, 16)
        root.setSpacing(10)

        subtitle = QLabel(
            "Выберите тип работы, заполните поля и экспортируйте одностраничный титульный лист ГУАП в формат .docx."
        )
        subtitle.setObjectName("SectionHint")
        subtitle.setWordWrap(True)
        root.addWidget(subtitle)

        top_form = QFormLayout()
        top_form.setSpacing(8)
        self.doc_type_combo = QComboBox()
        for spec in list_doc_types():
            self.doc_type_combo.addItem(spec.name, spec.id)
        dt_idx = self.doc_type_combo.findData(doc_type or "lab")
        if dt_idx >= 0:
            self.doc_type_combo.setCurrentIndex(dt_idx)
        self.doc_type_combo.currentIndexChanged.connect(self._on_doc_type_changed)
        top_form.addRow("Тип работы:", self.doc_type_combo)

        self.header_mode_combo = QComboBox()
        for value, label in TITLE_HEADER_MODES:
            self.header_mode_combo.addItem(label, value)
        idx = self.header_mode_combo.findData(header_mode)
        if idx >= 0:
            self.header_mode_combo.setCurrentIndex(idx)
        top_form.addRow("Шапка титульного листа:", self.header_mode_combo)

        self.use_custom_tpl_check = QCheckBox()
        if self._custom_title_template:
            tpl_name = Path(self._custom_title_template).name
            self.use_custom_tpl_check.setText(
                f"Использовать кастомный титульник активного профиля ({tpl_name})"
            )
            self.use_custom_tpl_check.setChecked(True)
            self.use_custom_tpl_check.toggled.connect(self._on_doc_type_changed)
            top_form.addRow("Шаблон вуза:", self.use_custom_tpl_check)
        else:
            self.use_custom_tpl_check.setVisible(False)
        root.addLayout(top_form)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        self.title_form = TitleFormWidget(
            presets=presets,
            presets_path=presets_path,
            title_only_mode=True,
            parent=scroll,
        )
        self.title_form.presets_updated.connect(self.presets_updated.emit)
        if initial_title is not None:
            self.title_form.set_title_data(initial_title)
        if extra_meta:
            self.title_form.set_extra_meta(extra_meta)
        self.title_form.set_doc_type(str(self.doc_type_combo.currentData() or "lab"))
        scroll.setWidget(self.title_form)
        root.addWidget(scroll, 1)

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

        self._on_doc_type_changed()

    def _on_doc_type_changed(self) -> None:
        doc_type = str(self.doc_type_combo.currentData() or "lab")
        self.title_form.set_doc_type(doc_type)
        using_custom = bool(
            self._custom_title_template and self.use_custom_tpl_check.isChecked()
        )
        # Официальная шапка обязательна для курсовой/практики/контрольной/реферата
        self.header_mode_combo.setEnabled(
            (not using_custom) and doc_type in ("lab", "practice_work")
        )

    def _suggested_filename(self, data: TitleData) -> str:
        doc_type = str(self.doc_type_combo.currentData() or "lab")
        return suggest_output_filename(
            doc_type,
            data,
            self.title_form.get_extra_meta(),
            standalone_title=True,
        )

    def export_to(self, path: Path | str) -> Path:
        data = self.title_form.get_title_data()
        doc_type = str(self.doc_type_combo.currentData() or "lab")
        extra_meta = self.title_form.get_extra_meta()
        header_mode = str(self.header_mode_combo.currentData() or "short")
        custom_tpl = (
            self._custom_title_template
            if (self._custom_title_template and self.use_custom_tpl_check.isChecked())
            else None
        )
        out = export_title_only(
            data,
            path,
            header_mode=header_mode,
            doc_type=doc_type,
            extra_meta=extra_meta,
            custom_title_template=custom_tpl,
        )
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
