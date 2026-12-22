"""Диалог импорта, перевёрстки по ГОСТ и просмотра журнала аудита готового .docx."""

from __future__ import annotations

from pathlib import Path
from typing import Callable

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from core.docx_importer import (
    AUDIT_CATEGORIES,
    AuditEntry,
    DocxImportOptions,
    DocxImportResult,
    format_audit_report_markdown,
    format_audit_report_text,
    import_docx_for_gost,
)
from core.models import ReportOptions
from ui.theme import set_badge_style

_ALL_CATEGORIES_LABEL = "Все категории"


class DocxImportDialog(QDialog):
    """Немодальный диалог «Переверстать .docx по ГОСТ» с журналом изменений."""

    load_requested = Signal(object)  # DocxImportResult
    jump_to_line_requested = Signal(int)  # 1-based markdown line

    def __init__(
        self,
        *,
        options_provider: Callable[[], ReportOptions] | None = None,
        on_load: Callable[[DocxImportResult], None] | None = None,
        on_jump_to_line: Callable[[int], None] | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Переверстать готовый .docx по ГОСТ")
        self.resize(1080, 720)
        self.setMinimumSize(860, 560)

        self._options_provider = options_provider
        self._on_load = on_load
        self._on_jump_to_line = on_jump_to_line
        self._current_result: DocxImportResult | None = None
        self._filtered_entries: list[AuditEntry] = []

        self._build_ui()
        self._update_stats_badges(None)

    # ------------------------------------------------------------------
    # Построение интерфейса
    # ------------------------------------------------------------------

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        # ---- Верхняя панель выбора файла и опций ----
        file_row = QHBoxLayout()
        file_row.setSpacing(8)
        self.browse_btn = QPushButton("Выбрать .docx…")
        self.browse_btn.clicked.connect(self._on_browse_clicked)
        self.path_edit = QLineEdit()
        self.path_edit.setPlaceholderText("Путь к исходному файлу .docx…")
        self.analyze_btn = QPushButton("Проанализировать и подготовить")
        self.analyze_btn.setObjectName("PrimaryButton")
        self.analyze_btn.clicked.connect(self._on_analyze_clicked)
        file_row.addWidget(self.browse_btn)
        file_row.addWidget(self.path_edit, 1)
        file_row.addWidget(self.analyze_btn)
        root.addLayout(file_row)

        opts_row = QHBoxLayout()
        opts_row.setSpacing(16)
        self.skip_title_check = QCheckBox("Пропустить титульный лист")
        self.skip_title_check.setChecked(True)
        self.skip_toc_check = QCheckBox("Пропустить оглавление (TOC)")
        self.skip_toc_check.setChecked(True)
        self.extract_images_check = QCheckBox("Извлечь рисунки в слоты")
        self.extract_images_check.setChecked(True)
        opts_row.addWidget(self.skip_title_check)
        opts_row.addWidget(self.skip_toc_check)
        opts_row.addWidget(self.extract_images_check)
        opts_row.addStretch(1)
        root.addLayout(opts_row)

        # ---- Сводная полоса статистики ----
        stats_row = QHBoxLayout()
        stats_row.setSpacing(6)
        self.badge_headings = QLabel()
        self.badge_paragraphs = QLabel()
        self.badge_tables = QLabel()
        self.badge_images = QLabel()
        self.badge_listings = QLabel()
        self.badge_fixed = QLabel()
        self.badge_manual = QLabel()
        for b in (
            self.badge_headings,
            self.badge_paragraphs,
            self.badge_tables,
            self.badge_images,
            self.badge_listings,
            self.badge_fixed,
            self.badge_manual,
        ):
            stats_row.addWidget(b)
        stats_row.addStretch(1)
        root.addLayout(stats_row)

        # ---- Центральные вкладки ----
        self.tabs = QTabWidget()
        root.addWidget(self.tabs, 1)

        # Вкладка 1: Журнал изменений ГОСТ
        audit_tab = QWidget()
        audit_layout = QVBoxLayout(audit_tab)
        audit_layout.setContentsMargins(8, 8, 8, 8)
        audit_layout.setSpacing(6)

        filter_row = QHBoxLayout()
        filter_row.addWidget(QLabel("Категория:"))
        self.category_combo = QComboBox()
        self.category_combo.addItem(_ALL_CATEGORIES_LABEL)
        for cat in AUDIT_CATEGORIES:
            self.category_combo.addItem(cat)
        self.category_combo.currentTextChanged.connect(self._refresh_audit_table)
        filter_row.addWidget(self.category_combo)
        filter_hint = QLabel("Двойной клик по строке — переход к месту во вкладке 2")
        filter_hint.setObjectName("MutedLabel")
        filter_row.addSpacing(12)
        filter_row.addWidget(filter_hint)
        filter_row.addStretch(1)
        audit_layout.addLayout(filter_row)

        self.audit_table = QTableWidget(0, 5)
        self.audit_table.setHorizontalHeaderLabels(
            ["Категория", "Где в исходнике", "Фрагмент", "Было", "Стало"]
        )
        self.audit_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.audit_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.audit_table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.audit_table.setAlternatingRowColors(True)
        self.audit_table.verticalHeader().setVisible(False)
        hdr = self.audit_table.horizontalHeader()
        hdr.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(2, QHeaderView.ResizeMode.Interactive)
        hdr.setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        hdr.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        self.audit_table.cellDoubleClicked.connect(self._on_audit_row_double_clicked)
        audit_layout.addWidget(self.audit_table, 1)
        self.tabs.addTab(audit_tab, "Журнал изменений ГОСТ (0)")

        # Вкладка 2: Требует ручной проверки
        manual_tab = QWidget()
        manual_layout = QVBoxLayout(manual_tab)
        manual_layout.setContentsMargins(8, 8, 8, 8)
        self.manual_list = QListWidget()
        self.manual_list.setAlternatingRowColors(True)
        self.manual_list.itemDoubleClicked.connect(self._on_manual_item_double_clicked)
        manual_layout.addWidget(self.manual_list, 1)
        self.tabs.addTab(manual_tab, "Требует ручной проверки (0)")

        # Вкладка 3: Предпросмотр Markdown
        preview_tab = QWidget()
        preview_layout = QVBoxLayout(preview_tab)
        preview_layout.setContentsMargins(8, 8, 8, 8)
        self.markdown_preview = QPlainTextEdit()
        self.markdown_preview.setReadOnly(True)
        preview_layout.addWidget(self.markdown_preview, 1)
        self.tabs.addTab(preview_tab, "Предпросмотр Markdown")

        # ---- Нижняя панель кнопок ----
        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        self.copy_report_btn = QPushButton("Копировать отчёт аудита")
        self.copy_report_btn.setEnabled(False)
        self.copy_report_btn.clicked.connect(self.copy_audit_report)

        self.save_report_btn = QPushButton("Сохранить отчёт…")
        self.save_report_btn.setEnabled(False)
        self.save_report_btn.clicked.connect(self._on_save_report_clicked)

        self.load_btn = QPushButton("Загрузить в проект")
        self.load_btn.setObjectName("PrimaryButton")
        self.load_btn.setEnabled(False)
        self.load_btn.clicked.connect(self.load_into_project)

        self.close_btn = QPushButton("Закрыть")
        self.close_btn.clicked.connect(self.close)

        btn_row.addWidget(self.copy_report_btn)
        btn_row.addWidget(self.save_report_btn)
        btn_row.addStretch(1)
        btn_row.addWidget(self.load_btn)
        btn_row.addWidget(self.close_btn)
        root.addLayout(btn_row)

    # ------------------------------------------------------------------
    # Публичный API
    # ------------------------------------------------------------------

    @property
    def current_result(self) -> DocxImportResult | None:
        return self._current_result

    def set_docx_path(self, path: str | Path, *, auto_analyze: bool = True) -> bool:
        """Установить путь к ``.docx`` и (по желанию) сразу запустить анализ."""
        p = Path(path)
        self.path_edit.setText(str(p))
        if auto_analyze and p.is_file():
            return self.analyze_file(p)
        return p.is_file()

    def build_options(self) -> DocxImportOptions:
        target = (
            self._options_provider()
            if self._options_provider is not None
            else ReportOptions()
        )
        return DocxImportOptions(
            skip_title_page=self.skip_title_check.isChecked(),
            skip_toc=self.skip_toc_check.isChecked(),
            extract_images=self.extract_images_check.isChecked(),
            target_options=target,
        )

    def analyze_file(
        self,
        path: str | Path | None = None,
        *,
        output_images_dir: str | Path | None = None,
        show_errors: bool = True,
    ) -> bool:
        """Выполнить разбор и ГОСТ-аудит выбранного ``.docx``."""
        raw = str(path) if path is not None else self.path_edit.text().strip()
        if not raw:
            if show_errors:
                QMessageBox.warning(self, "Файл не выбран", "Укажите путь к файлу .docx.")
            return False
        p = Path(raw)
        if not p.is_file():
            if show_errors:
                QMessageBox.warning(self, "Файл не найден", f"Файл не найден:\n{p}")
            return False
        try:
            result = import_docx_for_gost(
                p,
                options=self.build_options(),
                output_images_dir=output_images_dir,
            )
        except Exception as exc:  # noqa: BLE001
            if show_errors:
                QMessageBox.critical(
                    self,
                    "Ошибка разбора .docx",
                    f"Не удалось проанализировать файл:\n{exc}",
                )
            return False

        self.path_edit.setText(str(p))
        self.apply_result(result)
        return True

    def apply_result(self, result: DocxImportResult) -> None:
        """Отобразить готовый ``DocxImportResult`` в элементах диалога."""
        self._current_result = result
        self._update_stats_badges(result)
        self._refresh_audit_table()
        self._refresh_manual_list()
        self.markdown_preview.setPlainText(result.markdown)

        self.tabs.setTabText(0, f"Журнал изменений ГОСТ ({len(result.audit_entries)})")
        self.tabs.setTabText(
            1, f"Требует ручной проверки ({len(result.manual_review_items)})"
        )
        self.copy_report_btn.setEnabled(True)
        self.save_report_btn.setEnabled(True)
        self.load_btn.setEnabled(True)

    def copy_audit_report(self) -> str:
        """Скопировать отчёт аудита (Markdown) в буфер обмена и вернуть текст."""
        if self._current_result is None:
            return ""
        text = format_audit_report_markdown(self._current_result)
        cb = QApplication.clipboard()
        if cb is not None:
            cb.setText(text)
        return text

    def save_audit_report_to(self, out_path: str | Path) -> Path:
        """Сохранить отчёт аудита в ``.md`` или ``.txt`` без модальных диалогов."""
        if self._current_result is None:
            raise ValueError("Нет результатов анализа для сохранения отчёта")
        target = Path(out_path)
        if target.suffix.lower() == ".txt":
            content = format_audit_report_text(self._current_result)
        else:
            content = format_audit_report_markdown(self._current_result)
        target.write_text(content, encoding="utf-8")
        return target

    def load_into_project(self) -> bool:
        """Передать текущий результат в главное окно."""
        if self._current_result is None:
            return False
        self.load_requested.emit(self._current_result)
        if self._on_load is not None:
            self._on_load(self._current_result)
        return True

    # ------------------------------------------------------------------
    # Внутренние обработчики
    # ------------------------------------------------------------------

    def _update_stats_badges(self, result: DocxImportResult | None) -> None:
        s = result.stats if result is not None else {}
        set_badge_style(self.badge_headings, "neutral", f"Разделов: {s.get('headings', 0)}")
        set_badge_style(self.badge_paragraphs, "neutral", f"Абзацев: {s.get('paragraphs', 0)}")
        set_badge_style(self.badge_tables, "neutral", f"Таблиц: {s.get('tables', 0)}")
        set_badge_style(self.badge_images, "neutral", f"Рисунков: {s.get('images', 0)}")
        set_badge_style(self.badge_listings, "neutral", f"Листингов: {s.get('code_blocks', 0)}")
        fixed = s.get("fixed_issues", 0)
        manual = s.get("manual_checks", 0)
        set_badge_style(
            self.badge_fixed,
            "ok" if fixed else "neutral",
            f"Исправлений ГОСТ: {fixed}",
        )
        set_badge_style(
            self.badge_manual,
            "warning" if manual else "neutral",
            f"Ручная проверка: {manual}",
        )

    def _refresh_audit_table(self) -> None:
        self.audit_table.setRowCount(0)
        self._filtered_entries = []
        if self._current_result is None:
            return
        selected_cat = self.category_combo.currentText()
        for entry in self._current_result.audit_entries:
            if selected_cat != _ALL_CATEGORIES_LABEL and entry.category != selected_cat:
                continue
            self._filtered_entries.append(entry)

        self.audit_table.setRowCount(len(self._filtered_entries))
        for row_idx, e in enumerate(self._filtered_entries):
            values = [e.category, e.location, e.snippet, e.before, e.after]
            for col_idx, val in enumerate(values):
                item = QTableWidgetItem(val)
                if e.markdown_line:
                    item.setToolTip(f"Строка Markdown: {e.markdown_line}")
                self.audit_table.setItem(row_idx, col_idx, item)

    def _refresh_manual_list(self) -> None:
        self.manual_list.clear()
        if self._current_result is None:
            return
        for e in self._current_result.manual_review_items:
            line_hint = f" [MD строка {e.markdown_line}]" if e.markdown_line else ""
            text = f"[{e.category}] {e.location}{line_hint} — {e.before} → {e.after}"
            item = QListWidgetItem(text)
            item.setData(Qt.ItemDataRole.UserRole, e)
            self.manual_list.addItem(item)

    def _emit_jump(self, entry: AuditEntry) -> None:
        if entry.markdown_line is None:
            return
        self.jump_to_line_requested.emit(entry.markdown_line)
        if self._on_jump_to_line is not None:
            self._on_jump_to_line(entry.markdown_line)

    def _on_audit_row_double_clicked(self, row: int, _col: int) -> None:
        if 0 <= row < len(self._filtered_entries):
            self._emit_jump(self._filtered_entries[row])

    def _on_manual_item_double_clicked(self, item: QListWidgetItem) -> None:
        entry = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(entry, AuditEntry):
            self._emit_jump(entry)

    def _on_browse_clicked(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Выберите готовый отчёт .docx",
            self.path_edit.text().strip(),
            "Документы Word (*.docx);;Все файлы (*.*)",
        )
        if path:
            self.path_edit.setText(path)

    def _on_analyze_clicked(self) -> None:
        self.analyze_file()

    def _on_save_report_clicked(self) -> None:
        if self._current_result is None:
            return
        default_name = f"audit_{Path(self._current_result.source_path).stem}.md"
        path, _ = QFileDialog.getSaveFileName(
            self,
            "Сохранить отчёт ГОСТ-аудита",
            default_name,
            "Markdown (*.md);;Текстовый файл (*.txt)",
        )
        if path:
            self.save_audit_report_to(path)
