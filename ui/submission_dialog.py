"""Диалог «Собрать ZIP для сдачи преподавателю» (N11)."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Callable, Mapping, Sequence

from PySide6.QtCore import QUrl, Qt
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QDialog,
    QFileDialog,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.models import TitleData
from core.submission_packer import (
    SubmissionPackError,
    SubmissionPackResult,
    SubmissionPlan,
    collect_submission_plan,
    format_size_human,
    pack_submission_zip,
)
from ui.theme import set_badge_style, theme_colors

_CAT_LABELS = {
    "docx": "Отчёт DOCX",
    "blanks": "Бланки",
    "pdf": "PDF",
    "pptx": "Презентация PPTX",
    "src": "Исходники",
}


class SubmissionPackDialog(QDialog):
    """Диалог предпросмотра и сборки ZIP-архива для сдачи преподавателю."""

    def __init__(
        self,
        *,
        title_data: TitleData | Mapping[str, Any] | None = None,
        doc_type: str = "lab",
        extra_meta: Mapping[str, Any] | None = None,
        docx_path: Path | str | None = None,
        pdf_path: Path | str | None = None,
        pptx_path: Path | str | None = None,
        companion_paths: Sequence[Path | str] = (),
        source_project_dir: Path | str | None = None,
        attached_code_files: Sequence[Path | str] = (),
        default_dir: Path | str | None = None,
        on_build_docx_if_missing: Callable[[], Path | None] | None = None,
        on_build_pptx_if_missing: Callable[[], Path | None] | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Собрать ZIP для сдачи преподавателю")
        self.resize(860, 580)
        self.setMinimumSize(720, 480)

        self._title_data = title_data
        self._doc_type = doc_type
        self._extra_meta = dict(extra_meta) if extra_meta else {}
        self._docx_path = Path(docx_path) if docx_path else None
        self._pdf_path = Path(pdf_path) if pdf_path else None
        self._pptx_path = Path(pptx_path) if pptx_path else None
        self._companion_paths = [Path(p) for p in companion_paths if p]
        self._source_project_dir = Path(source_project_dir) if source_project_dir else None
        self._attached_code_files = [Path(p) for p in attached_code_files if p]
        self._default_dir = Path(default_dir) if default_dir else Path.cwd()
        self._on_build_docx_if_missing = on_build_docx_if_missing
        self._on_build_pptx_if_missing = on_build_pptx_if_missing

        self._plan: SubmissionPlan | None = None
        self._last_result: SubmissionPackResult | None = None

        self._build_ui()
        self._init_default_paths()
        self.refresh_plan()
        self.apply_theme()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        # Галочки состава архива (в 2 ряда, чтобы чекбоксы не обрезались при 125% DPI)
        opts_grid = QGridLayout()
        opts_grid.setContentsMargins(0, 0, 0, 0)
        opts_grid.setHorizontalSpacing(16)
        opts_grid.setVerticalSpacing(6)
        self.include_docx_check = QCheckBox("Итоговый .docx")
        self.include_docx_check.setChecked(True)
        self.include_blanks_check = QCheckBox("Сопутствующие бланки")
        self.include_blanks_check.setChecked(bool(self._companion_paths))
        self.include_pdf_check = QCheckBox("PDF-версия (если есть)")
        self.include_pdf_check.setChecked(True)
        self.include_sources_check = QCheckBox("Исходники проекта (src/)")
        self.include_sources_check.setChecked(
            bool(self._source_project_dir or self._attached_code_files)
        )
        self.include_pptx_check = QCheckBox("Включить презентацию для защиты (.pptx)")
        self.include_pptx_check.setChecked(bool(self._pptx_path and self._pptx_path.is_file()))
        for cb in (
            self.include_docx_check,
            self.include_blanks_check,
            self.include_pdf_check,
            self.include_sources_check,
            self.include_pptx_check,
        ):
            cb.stateChanged.connect(lambda _s: self.refresh_plan())
        opts_grid.addWidget(self.include_docx_check, 0, 0)
        opts_grid.addWidget(self.include_blanks_check, 0, 1)
        opts_grid.addWidget(self.include_pdf_check, 0, 2)
        opts_grid.addWidget(self.include_sources_check, 1, 0)
        opts_grid.addWidget(self.include_pptx_check, 1, 1, 1, 2)
        opts_grid.setColumnStretch(3, 1)
        root.addLayout(opts_grid)

        self.pptx_hint_label = QLabel("")
        self.pptx_hint_label.setWordWrap(True)
        root.addWidget(self.pptx_hint_label)

        # Путь к .docx и исходникам (если пользователь хочет выбрать/уточнить)
        docx_row = QHBoxLayout()
        docx_row.setSpacing(8)
        docx_row.addWidget(QLabel("Отчёт .docx:"))
        self.docx_edit = QLineEdit()
        self.docx_edit.setPlaceholderText("Путь к собранному .docx…")
        self.docx_edit.textChanged.connect(lambda _t: self.refresh_plan())
        self.browse_docx_btn = QPushButton("Выбрать…")
        self.browse_docx_btn.clicked.connect(self._on_browse_docx)
        docx_row.addWidget(self.docx_edit, 1)
        docx_row.addWidget(self.browse_docx_btn)
        root.addLayout(docx_row)

        # Путь сохранения итогового .zip
        out_row = QHBoxLayout()
        out_row.setSpacing(8)
        out_row.addWidget(QLabel("Архив .zip:"))
        self.output_edit = QLineEdit()
        self.browse_out_btn = QPushButton("Куда сохранить…")
        self.browse_out_btn.clicked.connect(self._on_browse_output)
        out_row.addWidget(self.output_edit, 1)
        out_row.addWidget(self.browse_out_btn)
        root.addLayout(out_row)

        # Сводка
        badge_row = QHBoxLayout()
        badge_row.setSpacing(8)
        self.badge_files = QLabel("Файлов: 0")
        self.badge_size = QLabel("Размер: 0 Б")
        self.badge_skipped = QLabel("Исключено мусора/секретов: 0")
        for lbl in (self.badge_files, self.badge_size, self.badge_skipped):
            badge_row.addWidget(lbl)
        badge_row.addStretch(1)
        root.addLayout(badge_row)

        # Предпросмотр состава архива
        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(["Путь в архиве", "Категория", "Размер"])
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.verticalHeader().setVisible(False)
        hdr = self.table.horizontalHeader()
        hdr.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        hdr.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        root.addWidget(self.table, 1)

        # Статус результата
        self.result_label = QLabel("")
        self.result_label.setWordWrap(True)
        root.addWidget(self.result_label)

        # Кнопки
        bottom = QHBoxLayout()
        bottom.setSpacing(8)
        self.open_folder_btn = QPushButton("Открыть папку")
        self.open_folder_btn.setEnabled(False)
        self.open_folder_btn.clicked.connect(self._on_open_folder)

        self.pack_btn = QPushButton("Собрать ZIP")
        self.pack_btn.setObjectName("PrimaryButton")
        self.pack_btn.clicked.connect(self._on_pack_clicked)

        self.close_btn = QPushButton("Закрыть")
        self.close_btn.clicked.connect(self.close)

        bottom.addWidget(self.open_folder_btn)
        bottom.addStretch(1)
        bottom.addWidget(self.pack_btn)
        bottom.addWidget(self.close_btn)
        root.addLayout(bottom)

    def _init_default_paths(self) -> None:
        if self._docx_path:
            self.docx_edit.setText(str(self._docx_path))
        initial_plan = collect_submission_plan(
            title_data=self._title_data,
            doc_type=self._doc_type,
            extra_meta=self._extra_meta,
        )
        base_dir = self._docx_path.parent if (self._docx_path and self._docx_path.parent.is_dir()) else self._default_dir
        self.output_edit.setText(str(base_dir / initial_plan.suggested_filename))

    def apply_theme(self, theme_name: str | None = None) -> None:
        colors = theme_colors(theme_name)
        set_badge_style(self.badge_files, "ok" if (self._plan and self._plan.items) else "warning")
        set_badge_style(self.badge_size, "neutral")
        set_badge_style(self.badge_skipped, "neutral")
        self.result_label.setStyleSheet(f"color: {colors['text_ok']}; font-weight: 600;")

    def current_plan(self) -> SubmissionPlan | None:
        return self._plan

    def last_result(self) -> SubmissionPackResult | None:
        return self._last_result

    def refresh_plan(self) -> SubmissionPlan:
        docx_raw = self.docx_edit.text().strip()
        out_raw = self.output_edit.text().strip()
        plan = collect_submission_plan(
            title_data=self._title_data,
            doc_type=self._doc_type,
            extra_meta=self._extra_meta,
            docx_path=docx_raw or None,
            pdf_path=self._pdf_path,
            pptx_path=self._pptx_path,
            companion_paths=self._companion_paths,
            source_project_dir=self._source_project_dir,
            attached_code_files=self._attached_code_files,
            include_docx=self.include_docx_check.isChecked(),
            include_blanks=self.include_blanks_check.isChecked(),
            include_pdf=self.include_pdf_check.isChecked(),
            include_sources=self.include_sources_check.isChecked(),
            include_pptx=self.include_pptx_check.isChecked(),
            output_zip_path=out_raw or None,
        )
        self._plan = plan

        pptx_name = plan.pptx_suggested_name or "Презентация.pptx"
        if self.include_pptx_check.isChecked():
            if self._pptx_path and self._pptx_path.is_file():
                self.pptx_hint_label.setText(f"В архив будет добавлена презентация: {pptx_name}")
            elif self._on_build_pptx_if_missing is not None:
                self.pptx_hint_label.setText(
                    f"Презентация «{pptx_name}» будет собрана автоматически при упаковке ZIP."
                )
            else:
                self.pptx_hint_label.setText(
                    f"Файл «{pptx_name}» ещё не собран — соберите его в мастере презентаций."
                )
            self.pptx_hint_label.setVisible(True)
        else:
            self.pptx_hint_label.setVisible(False)

        self.badge_files.setText(f"Файлов: {len(plan.items)}")
        self.badge_size.setText(f"Исходный размер: {format_size_human(plan.total_bytes)}")
        self.badge_skipped.setText(f"Исключено: {plan.skipped_count}")
        set_badge_style(self.badge_files, "ok" if plan.items else "warning")

        self.table.setRowCount(len(plan.items))
        for row_idx, item in enumerate(plan.items):
            self.table.setItem(row_idx, 0, QTableWidgetItem(item.arcname))
            self.table.setItem(row_idx, 1, QTableWidgetItem(_CAT_LABELS.get(item.category, item.category)))
            sz_item = QTableWidgetItem(format_size_human(item.size_bytes))
            sz_item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            self.table.setItem(row_idx, 2, sz_item)

        self.pack_btn.setEnabled(
            bool(plan.items)
            or self._on_build_docx_if_missing is not None
            or (self.include_pptx_check.isChecked() and self._on_build_pptx_if_missing is not None)
        )
        return plan

    def build_zip_now(self, output_path: Path | str | None = None) -> SubmissionPackResult:
        """Собрать ZIP программно без модальных окон (удобно для UI и автотестов)."""
        if output_path is not None:
            self.output_edit.setText(str(output_path))
        plan = self.refresh_plan()
        out_str = self.output_edit.text().strip()
        if not out_str:
            raise SubmissionPackError("Укажите путь для сохранения ZIP-архива.")
        res = pack_submission_zip(plan, out_str)
        self._last_result = res
        self.open_folder_btn.setEnabled(True)
        self.result_label.setText(
            f"Архив собран: {res.zip_path.name} — {res.file_count} файл(ов), "
            f"{format_size_human(res.zip_size_bytes)}."
        )
        return res

    def _on_browse_docx(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, "Выберите итоговый .docx", self.docx_edit.text().strip() or "", "Word (*.docx)"
        )
        if path:
            self.docx_edit.setText(path)

    def _on_browse_output(self) -> None:
        path, _ = QFileDialog.getSaveFileName(
            self, "Сохранить ZIP для сдачи", self.output_edit.text().strip(), "ZIP-архив (*.zip)"
        )
        if path:
            self.output_edit.setText(path)
            self.refresh_plan()

    def _on_pack_clicked(self) -> None:
        # Если .docx ещё не собран, но задан callback автосборки — соберём его
        if (
            self.include_docx_check.isChecked()
            and not (self.docx_edit.text().strip() and Path(self.docx_edit.text().strip()).is_file())
            and self._on_build_docx_if_missing is not None
        ):
            built = self._on_build_docx_if_missing()
            if built is not None and built.is_file():
                self.docx_edit.setText(str(built))

        # Если .pptx включён, но ещё не собран — вызываем автосборку
        if (
            self.include_pptx_check.isChecked()
            and not (self._pptx_path is not None and self._pptx_path.is_file())
            and self._on_build_pptx_if_missing is not None
        ):
            built_pptx = self._on_build_pptx_if_missing()
            if built_pptx is not None and built_pptx.is_file():
                self._pptx_path = built_pptx

        try:
            self.build_zip_now()
        except (SubmissionPackError, OSError) as exc:
            QMessageBox.warning(self, "Сборка ZIP для сдачи", str(exc))

    def _on_open_folder(self) -> None:
        if self._last_result is None:
            return
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(self._last_result.zip_path.parent)))
