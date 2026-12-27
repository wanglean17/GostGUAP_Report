"""Диалог пакетной заготовки серии проектов .gostrep на семестр (N14)."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtCore import Qt, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSpinBox,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

from core.doc_types import list_doc_types
from core.models import DEFAULT_PROFILE_ID, TitleData
from core.profiles import ProfileManager
from core.semester_batch import (
    SemesterBatchConfig,
    SemesterBatchError,
    SemesterBatchResult,
    generate_semester_batch,
    normalize_topics,
    preview_semester_batch,
)
from ui.theme import set_badge_style, theme_colors


class SemesterBatchDialog(QDialog):
    """Диалог «Создать серию работ на семестр...» (генерация .gostrep пачкой)."""

    open_project_requested = Signal(str)

    def __init__(
        self,
        *,
        initial_title: TitleData | None = None,
        initial_doc_type: str = "lab",
        initial_profile_id: str = DEFAULT_PROFILE_ID,
        initial_extra_meta: dict[str, Any] | None = None,
        profile_manager: ProfileManager | None = None,
        initial_output_dir: str | Path | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Создать серию работ на семестр — GostGUAP Report")
        self.resize(860, 620)
        self.setMinimumSize(740, 520)

        self._base_title = (
            TitleData.from_dict(initial_title.to_dict())
            if initial_title is not None
            else TitleData()
        )
        self._extra_meta = dict(initial_extra_meta or {})
        self._profile_manager = profile_manager or ProfileManager()
        self._last_result: SemesterBatchResult | None = None

        self._build_ui(
            initial_doc_type=initial_doc_type,
            initial_profile_id=initial_profile_id,
            initial_output_dir=initial_output_dir,
        )
        self._refresh_preview()

    def last_result(self) -> SemesterBatchResult | None:
        return self._last_result

    def _build_ui(
        self,
        *,
        initial_doc_type: str,
        initial_profile_id: str,
        initial_output_dir: str | Path | None,
    ) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(14, 14, 14, 14)
        root.setSpacing(10)

        hint = QLabel(
            "Укажите дисциплину, параметры и список тем (по одной теме на строку) — "
            "приложение создаст готовые проекты .gostrep с титульными данными и каркасом ГОСТ."
        )
        hint.setObjectName("SectionHint")
        hint.setWordWrap(True)
        root.addWidget(hint)

        form = QFormLayout()
        form.setSpacing(8)

        self.course_edit = QLineEdit(self._base_title.course_name)
        self.course_edit.setPlaceholderText("Например: Алгоритмы и структуры данных")
        form.addRow("Дисциплина:", self.course_edit)

        row_type_prof = QHBoxLayout()
        row_type_prof.setSpacing(8)

        self.doc_type_combo = QComboBox()
        docx_specs = list_doc_types(output_format="docx")
        for spec in docx_specs:
            self.doc_type_combo.addItem(spec.name, spec.id)
        dt_idx = self.doc_type_combo.findData(initial_doc_type)
        if dt_idx >= 0:
            self.doc_type_combo.setCurrentIndex(dt_idx)
        self.doc_type_combo.currentIndexChanged.connect(self._refresh_preview)

        self.profile_combo = QComboBox()
        for prof in self._profile_manager.list_profiles():
            self.profile_combo.addItem(prof.name, prof.id)
        prof_idx = self.profile_combo.findData(initial_profile_id)
        if prof_idx >= 0:
            self.profile_combo.setCurrentIndex(prof_idx)

        self.start_number_spin = QSpinBox()
        self.start_number_spin.setRange(1, 99)
        self.start_number_spin.setValue(1)
        self.start_number_spin.valueChanged.connect(self._refresh_preview)

        row_type_prof.addWidget(self.doc_type_combo, 2)
        row_type_prof.addWidget(QLabel("Профиль:"))
        row_type_prof.addWidget(self.profile_combo, 2)
        row_type_prof.addWidget(QLabel("Нач. №:"))
        row_type_prof.addWidget(self.start_number_spin)
        form.addRow("Тип работы:", row_type_prof)

        dir_row = QHBoxLayout()
        dir_row.setSpacing(6)
        default_dir = (
            str(Path(initial_output_dir))
            if initial_output_dir
            else str(Path.home() / "Documents" / "GostGUAP_Semester")
        )
        self.output_dir_edit = QLineEdit(default_dir)
        self.output_dir_edit.textChanged.connect(self._refresh_preview)
        self.browse_dir_btn = QPushButton("Выбрать папку...")
        self.browse_dir_btn.clicked.connect(self._on_browse_dir)
        dir_row.addWidget(self.output_dir_edit, 1)
        dir_row.addWidget(self.browse_dir_btn)
        form.addRow("Папка сохранения:", dir_row)

        opts_row = QHBoxLayout()
        opts_row.setSpacing(14)
        self.include_skeleton_check = QCheckBox("Добавить каркас разделов ГОСТ")
        self.include_skeleton_check.setChecked(True)
        self.overwrite_check = QCheckBox("Перезаписывать существующие")
        self.overwrite_check.setChecked(False)
        self.overwrite_check.toggled.connect(self._refresh_preview)
        opts_row.addWidget(self.include_skeleton_check)
        opts_row.addWidget(self.overwrite_check)
        opts_row.addStretch(1)
        form.addRow("Параметры:", opts_row)

        root.addLayout(form)

        # Центральный сплиттер: список тем + предпросмотр имён файлов
        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.setChildrenCollapsible(False)

        left_box = QWidget()
        left_lay = QVBoxLayout(left_box)
        left_lay.setContentsMargins(0, 0, 6, 0)
        left_lay.setSpacing(6)

        topics_hdr = QHBoxLayout()
        topics_hdr.addWidget(QLabel("Список тем (одна тема на строку):"))
        topics_hdr.addStretch(1)
        self.count_label = QLabel("Будет создано проектов: 0")
        self.count_label.setObjectName("SectionHint")
        topics_hdr.addWidget(self.count_label)
        left_lay.addLayout(topics_hdr)

        self.topics_edit = QPlainTextEdit()
        self.topics_edit.setPlaceholderText(
            "Линейные структуры данных\n"
            "Алгоритмы сортировки\n"
            "Бинарные деревья поиска\n"
            "Хеш-таблицы\n"
            "Алгоритмы на графах"
        )
        self.topics_edit.textChanged.connect(self._refresh_preview)
        left_lay.addWidget(self.topics_edit, 1)
        splitter.addWidget(left_box)

        right_box = QWidget()
        right_lay = QVBoxLayout(right_box)
        right_lay.setContentsMargins(6, 0, 0, 0)
        right_lay.setSpacing(6)
        right_lay.addWidget(QLabel("Предпросмотр файлов (.gostrep):"))
        self.preview_list = QListWidget()
        self.preview_list.setHorizontalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAsNeeded
        )
        right_lay.addWidget(self.preview_list, 1)
        splitter.addWidget(right_box)

        splitter.setSizes([430, 400])
        root.addWidget(splitter, 1)

        # Нижняя панель статуса и кнопок
        self.status_badge = QLabel("Введите хотя бы одну тему")
        set_badge_style(self.status_badge, "neutral", "Введите хотя бы одну тему")
        root.addWidget(self.status_badge)

        footer = QHBoxLayout()
        footer.setSpacing(8)

        self.generate_btn = QPushButton("Создать серию")
        self.generate_btn.setProperty("variant", "primary")
        self.generate_btn.clicked.connect(self.run_generation)

        self.open_dir_btn = QPushButton("Открыть папку")
        self.open_dir_btn.setEnabled(False)
        self.open_dir_btn.clicked.connect(self._on_open_dir)

        self.open_first_btn = QPushButton("Открыть первый проект")
        self.open_first_btn.setEnabled(False)
        self.open_first_btn.clicked.connect(self._on_open_first)

        self.close_btn = QPushButton("Закрыть")
        self.close_btn.clicked.connect(self.accept)

        footer.addWidget(self.generate_btn)
        footer.addWidget(self.open_dir_btn)
        footer.addWidget(self.open_first_btn)
        footer.addStretch(1)
        footer.addWidget(self.close_btn)
        root.addLayout(footer)

    def build_config(self) -> SemesterBatchConfig:
        """Собрать SemesterBatchConfig из текущих полей диалога."""
        return SemesterBatchConfig(
            title=TitleData.from_dict(self._base_title.to_dict()),
            doc_type=str(self.doc_type_combo.currentData() or "lab"),
            profile_id=str(self.profile_combo.currentData() or DEFAULT_PROFILE_ID),
            course_name=self.course_edit.text().strip(),
            start_number=self.start_number_spin.value(),
            topics=normalize_topics(self.topics_edit.toPlainText()),
            include_skeleton=self.include_skeleton_check.isChecked(),
            output_dir=self.output_dir_edit.text().strip() or ".",
            overwrite=self.overwrite_check.isChecked(),
            extra_meta=dict(self._extra_meta),
        )

    def _refresh_preview(self) -> None:
        self.preview_list.clear()
        colors = theme_colors()
        topics = normalize_topics(self.topics_edit.toPlainText())
        self.count_label.setText(f"Будет создано проектов: {len(topics)}")
        self.generate_btn.setEnabled(bool(topics and self.output_dir_edit.text().strip()))

        if not topics:
            set_badge_style(self.status_badge, "neutral", "Введите хотя бы одну тему")
            return

        try:
            items = preview_semester_batch(self.build_config())
        except SemesterBatchError as exc:
            set_badge_style(self.status_badge, "error", str(exc))
            self.generate_btn.setEnabled(False)
            return

        existing_count = 0
        overwrite = self.overwrite_check.isChecked()
        for item in items:
            suffix = ""
            if item.exists:
                existing_count += 1
                suffix = " [будет перезаписан]" if overwrite else " [уже существует — пропуск]"
            lw_item = QListWidgetItem(f"{item.filename}{suffix}")
            lw_item.setToolTip(str(item.path))
            if item.exists and not overwrite:
                lw_item.setForeground(QColor(colors["text_warning"]))
            self.preview_list.addItem(lw_item)

        if existing_count and not overwrite:
            set_badge_style(
                self.status_badge,
                "warning",
                f"Тем: {len(items)} (пропустится существующих: {existing_count})",
            )
        else:
            set_badge_style(
                self.status_badge,
                "neutral",
                f"Готово к созданию проектов: {len(items)}",
            )

    def _on_browse_dir(self) -> None:
        chosen = QFileDialog.getExistingDirectory(
            self,
            "Выберите папку для сохранения серии проектов",
            self.output_dir_edit.text().strip() or str(Path.home()),
        )
        if chosen:
            self.output_dir_edit.setText(chosen)

    def run_generation(self) -> SemesterBatchResult | None:
        """Выполнить пакетную генерацию .gostrep и обновить статус."""
        out_dir_str = self.output_dir_edit.text().strip()
        if not out_dir_str:
            set_badge_style(self.status_badge, "error", "Укажите папку сохранения.")
            return None
        cfg = self.build_config()
        if not cfg.topics:
            set_badge_style(self.status_badge, "warning", "Добавьте хотя бы одну тему.")
            return None
        try:
            result = generate_semester_batch(cfg, profile_manager=self._profile_manager)
        except Exception as exc:  # noqa: BLE001
            set_badge_style(self.status_badge, "error", f"Ошибка генерации: {exc}")
            QMessageBox.critical(self, "Ошибка генерации серии", str(exc))
            return None

        self._last_result = result
        self._refresh_preview()

        self.open_dir_btn.setEnabled(result.output_dir.is_dir())
        self.open_first_btn.setEnabled(bool(result.created))

        if result.errors:
            set_badge_style(
                self.status_badge,
                "error",
                f"Создано: {len(result.created)}, пропущено: {len(result.skipped)}, ошибок: {len(result.errors)}",
            )
        elif result.created:
            extra = f", пропущено: {len(result.skipped)}" if result.skipped else ""
            set_badge_style(
                self.status_badge,
                "ok",
                f"Готово! Создано проектов: {len(result.created)}{extra}",
            )
        else:
            set_badge_style(
                self.status_badge,
                "warning",
                f"Новых проектов не создано (пропущено: {len(result.skipped)})",
            )
        return result

    def _on_open_dir(self) -> None:
        if self._last_result is not None and self._last_result.output_dir.is_dir():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(self._last_result.output_dir)))

    def _on_open_first(self) -> None:
        if self._last_result is not None and self._last_result.created:
            first_path = self._last_result.created[0]
            if first_path.is_file():
                self.open_project_requested.emit(str(first_path))
                self.accept()
