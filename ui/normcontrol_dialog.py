"""Диалог «Нормоконтроль чужого .docx» (C3) с фильтрами, экспортом HTML/PDF и переходом на перевёрстку."""

from __future__ import annotations

from pathlib import Path
from typing import Callable

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QDialog,
    QFileDialog,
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

from core.normcontrol import (
    ALL_CATEGORIES,
    NormControlError,
    NormControlIssue,
    NormControlReport,
    export_normcontrol_html,
    export_normcontrol_pdf,
    run_normcontrol,
)
from core.profiles import ProfileManager, StyleProfile
from ui.theme import set_badge_style, theme_colors

_ALL_CATS = "Все категории"
_SEV_LABELS = {
    "all": "Все уровни",
    "error": "Ошибки",
    "warning": "Предупреждения",
    "info": "Инфо",
}
_SEV_BADGE_RU = {
    "error": "Ошибка",
    "warning": "Предупреждение",
    "info": "Инфо",
}


class NormControlDialog(QDialog):
    """Диалог проверки внешнего .docx по ГОСТ 7.32-2017 / ГУАП."""

    open_rebuild_requested = Signal(str)  # путь к .docx для перевёрстки

    def __init__(
        self,
        *,
        profile_manager: ProfileManager | None = None,
        default_profile_id: str = "guap_gost_14",
        on_open_rebuild: Callable[[str], None] | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Нормоконтроль чужого .docx (ГОСТ / ГУАП)")
        self.resize(960, 640)
        self.setMinimumSize(780, 520)

        self._profile_manager = profile_manager or ProfileManager()
        self._default_profile_id = default_profile_id or "guap_gost_14"
        self._on_open_rebuild = on_open_rebuild
        self._current_report: NormControlReport | None = None
        self._filtered_issues: list[NormControlIssue] = []

        self._build_ui()
        self._populate_profiles()
        self.apply_theme()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        # Выбор файла
        file_row = QHBoxLayout()
        file_row.setSpacing(8)
        self.browse_btn = QPushButton("Выбрать .docx…")
        self.browse_btn.clicked.connect(self._on_browse_clicked)
        self.path_edit = QLineEdit()
        self.path_edit.setPlaceholderText("Путь к проверяемому файлу .docx…")
        self.check_btn = QPushButton("Проверить по ГОСТ")
        self.check_btn.setObjectName("PrimaryButton")
        self.check_btn.clicked.connect(self._on_check_clicked)
        file_row.addWidget(self.browse_btn)
        file_row.addWidget(self.path_edit, 1)
        file_row.addWidget(self.check_btn)
        root.addLayout(file_row)

        # Профиль и фильтры
        ctrl_row = QHBoxLayout()
        ctrl_row.setSpacing(8)
        ctrl_row.addWidget(QLabel("Профиль:"))
        self.profile_combo = QComboBox()
        self.profile_combo.setMinimumWidth(220)
        ctrl_row.addWidget(self.profile_combo)

        ctrl_row.addSpacing(12)
        ctrl_row.addWidget(QLabel("Категория:"))
        self.category_combo = QComboBox()
        self.category_combo.addItem(_ALL_CATS)
        for cat in ALL_CATEGORIES:
            self.category_combo.addItem(cat)
        self.category_combo.currentIndexChanged.connect(self._refresh_table)
        ctrl_row.addWidget(self.category_combo)

        ctrl_row.addWidget(QLabel("Уровень:"))
        self.severity_combo = QComboBox()
        for key, label in _SEV_LABELS.items():
            self.severity_combo.addItem(label, key)
        self.severity_combo.currentIndexChanged.connect(self._refresh_table)
        ctrl_row.addWidget(self.severity_combo)
        ctrl_row.addStretch(1)
        root.addLayout(ctrl_row)

        # Сводка (бейджи)
        summary_row = QHBoxLayout()
        summary_row.setSpacing(6)
        self.badge_score = QLabel("Соответствие: —")
        self.badge_verdict = QLabel("Статус: не проверено")
        self.badge_errors = QLabel("Ошибок: 0")
        self.badge_warnings = QLabel("Предупреждений: 0")
        self.badge_infos = QLabel("Инфо: 0")
        for lbl in (
            self.badge_score,
            self.badge_verdict,
            self.badge_errors,
            self.badge_warnings,
            self.badge_infos,
        ):
            summary_row.addWidget(lbl)
        summary_row.addStretch(1)
        root.addLayout(summary_row)

        # Таблица замечаний
        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels(
            ["Уровень", "Категория", "Позиция", "Замечание", "Рекомендация"]
        )
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.setWordWrap(True)
        self.table.verticalHeader().setVisible(False)
        hdr = self.table.horizontalHeader()
        hdr.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        hdr.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        root.addWidget(self.table, 1)

        # Нижняя панель действий
        bottom_row = QHBoxLayout()
        bottom_row.setSpacing(8)
        self.export_html_btn = QPushButton("Экспорт HTML…")
        self.export_html_btn.setEnabled(False)
        self.export_html_btn.clicked.connect(self._on_export_html_clicked)

        self.export_pdf_btn = QPushButton("Экспорт PDF…")
        self.export_pdf_btn.setEnabled(False)
        self.export_pdf_btn.clicked.connect(self._on_export_pdf_clicked)

        self.open_rebuild_btn = QPushButton("Открыть на перевёрстку")
        self.open_rebuild_btn.setEnabled(False)
        self.open_rebuild_btn.clicked.connect(self._on_open_rebuild_clicked)

        self.close_btn = QPushButton("Закрыть")
        self.close_btn.clicked.connect(self.close)

        bottom_row.addWidget(self.export_html_btn)
        bottom_row.addWidget(self.export_pdf_btn)
        bottom_row.addWidget(self.open_rebuild_btn)
        bottom_row.addStretch(1)
        bottom_row.addWidget(self.close_btn)
        root.addLayout(bottom_row)

    def _populate_profiles(self) -> None:
        self.profile_combo.clear()
        profiles = self._profile_manager.list_profiles()
        target_idx = 0
        for idx, prof in enumerate(profiles):
            self.profile_combo.addItem(f"{prof.name} ({prof.id})", prof.id)
            if prof.id == self._default_profile_id:
                target_idx = idx
        if self.profile_combo.count() > 0:
            self.profile_combo.setCurrentIndex(target_idx)

    def selected_profile(self) -> StyleProfile | None:
        pid = self.profile_combo.currentData()
        if pid:
            return self._profile_manager.get(str(pid))
        return self._profile_manager.get_default()

    def current_report(self) -> NormControlReport | None:
        return self._current_report

    def set_docx_path(self, path: str | Path) -> None:
        self.path_edit.setText(str(path))

    def apply_theme(self, theme_name: str | None = None) -> None:
        """Обновить бейджи и цвета строк таблицы под активную тему."""
        self._update_summary_badges(self._current_report, theme_name=theme_name)
        self._refresh_table(theme_name=theme_name)

    def run_check(self, docx_path: str | Path | None = None) -> NormControlReport | None:
        """Выполнить проверку указанного или выбранного в поле .docx (без модальных окон)."""
        raw = str(docx_path if docx_path is not None else self.path_edit.text()).strip()
        if not raw:
            return None
        self.path_edit.setText(raw)
        prof = self.selected_profile()
        report = run_normcontrol(raw, profile=prof)
        self.apply_report(report)
        return report

    def apply_report(self, report: NormControlReport) -> None:
        self._current_report = report
        self.export_html_btn.setEnabled(True)
        self.export_pdf_btn.setEnabled(True)
        self.open_rebuild_btn.setEnabled(True)
        self._update_summary_badges(report)
        self._refresh_table()

    def _update_summary_badges(
        self,
        report: NormControlReport | None,
        *,
        theme_name: str | None = None,
    ) -> None:
        if report is None:
            self.badge_score.setText("Соответствие: —")
            self.badge_verdict.setText("Статус: не проверено")
            self.badge_errors.setText("Ошибок: 0")
            self.badge_warnings.setText("Предупреждений: 0")
            self.badge_infos.setText("Инфо: 0")
            for lbl in (
                self.badge_score,
                self.badge_verdict,
                self.badge_errors,
                self.badge_warnings,
                self.badge_infos,
            ):
                set_badge_style(lbl, "neutral", theme_name)
            return

        s = report.summary
        self.badge_score.setText(f"Соответствие: {s.score_percent:.1f}%")
        self.badge_verdict.setText(s.verdict)
        self.badge_errors.setText(f"Ошибок: {s.errors}")
        self.badge_warnings.setText(f"Предупреждений: {s.warnings}")
        self.badge_infos.setText(f"Инфо: {s.infos}")

        score_kind = "ok" if s.errors == 0 and s.score_percent >= 80 else (
            "warn" if s.score_percent >= 60 else "err"
        )
        set_badge_style(self.badge_score, score_kind, theme_name)
        set_badge_style(self.badge_verdict, score_kind, theme_name)
        set_badge_style(self.badge_errors, "err" if s.errors > 0 else "ok", theme_name)
        set_badge_style(self.badge_warnings, "warn" if s.warnings > 0 else "neutral", theme_name)
        set_badge_style(self.badge_infos, "neutral", theme_name)

    def _refresh_table(self, *_args: object, theme_name: str | None = None) -> None:
        self.table.setRowCount(0)
        self._filtered_issues = []
        if self._current_report is None:
            return

        cat_filter = self.category_combo.currentText()
        sev_filter = str(self.severity_combo.currentData() or "all")
        colors = theme_colors(theme_name)

        sev_fg = {
            "error": QColor(colors["text_error"]),
            "warning": QColor(colors["text_warning"]),
            "info": QColor(colors["text_info"]),
        }

        for issue in self._current_report.issues:
            if cat_filter != _ALL_CATS and issue.category != cat_filter:
                continue
            if sev_filter != "all" and issue.severity != sev_filter:
                continue
            self._filtered_issues.append(issue)

        self.table.setRowCount(len(self._filtered_issues))
        for row_idx, issue in enumerate(self._filtered_issues):
            sev_item = QTableWidgetItem(_SEV_BADGE_RU.get(issue.severity, issue.severity))
            sev_item.setForeground(sev_fg.get(issue.severity, QColor(colors["text_primary"])))
            sev_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)

            cat_item = QTableWidgetItem(issue.category)
            loc_item = QTableWidgetItem(issue.location)
            msg_text = issue.message
            if issue.snippet:
                msg_text += f"\n«{issue.snippet}»"
            msg_item = QTableWidgetItem(msg_text)
            rec_item = QTableWidgetItem(issue.recommendation)

            self.table.setItem(row_idx, 0, sev_item)
            self.table.setItem(row_idx, 1, cat_item)
            self.table.setItem(row_idx, 2, loc_item)
            self.table.setItem(row_idx, 3, msg_item)
            self.table.setItem(row_idx, 4, rec_item)

        self.table.resizeRowsToContents()

    def _on_browse_clicked(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Выберите файл .docx для нормоконтроля",
            self.path_edit.text().strip() or "",
            "Документы Word (*.docx)",
        )
        if path:
            self.path_edit.setText(path)

    def _on_check_clicked(self) -> None:
        raw = self.path_edit.text().strip()
        if not raw:
            QMessageBox.warning(self, "Нормоконтроль", "Выберите файл .docx для проверки.")
            return
        try:
            self.run_check(raw)
        except (FileNotFoundError, NormControlError, OSError) as exc:
            QMessageBox.critical(self, "Ошибка нормоконтроля", str(exc))

    def _on_export_html_clicked(self) -> None:
        if self._current_report is None:
            return
        stem = Path(self._current_report.docx_path).stem
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            "Сохранить HTML-чеклист нормоконтроля",
            f"{stem}_normcontrol.html",
            "HTML-отчёт (*.html)",
        )
        if not out_path:
            return
        try:
            saved = export_normcontrol_html(self._current_report, out_path)
            QMessageBox.information(
                self, "Экспорт HTML", f"Чеклист нормоконтроля сохранён:\n{saved}"
            )
        except OSError as exc:
            QMessageBox.critical(self, "Ошибка экспорта HTML", str(exc))

    def _on_export_pdf_clicked(self) -> None:
        if self._current_report is None:
            return
        stem = Path(self._current_report.docx_path).stem
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            "Сохранить PDF-чеклист нормоконтроля",
            f"{stem}_normcontrol.pdf",
            "PDF-документ (*.pdf)",
        )
        if not out_path:
            return
        try:
            saved = export_normcontrol_pdf(self._current_report, out_path)
            QMessageBox.information(
                self, "Экспорт PDF", f"PDF-чеклист нормоконтроля сохранён:\n{saved}"
            )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Ошибка экспорта PDF", str(exc))

    def _on_open_rebuild_clicked(self) -> None:
        if self._current_report is None:
            return
        docx_path = self._current_report.docx_path
        self.open_rebuild_requested.emit(docx_path)
        if self._on_open_rebuild is not None:
            self._on_open_rebuild(docx_path)
