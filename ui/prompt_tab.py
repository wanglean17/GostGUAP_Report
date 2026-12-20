"""Вкладка «Конструктор промта для ИИ»."""

from __future__ import annotations

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

from core.models import WORK_TYPES, ReportOptions, TitleData
from core.prompt_builder import PromptParams, build_prompt
from ui.theme import set_badge_style


class PromptTab(QWidget):
    """Конструктор системного промта для ИИ с живым превью."""

    sync_requested = Signal()
    pdf_extract_requested = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._numbering_mode: str = "continuous"
        self._conclusion_title: str = "Выводы"
        self._build_ui()
        self.refresh_preview()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        splitter = QSplitter(Qt.Orientation.Horizontal)
        root.addWidget(splitter, 1)

        # Левая колонка: параметры и методичка
        left_panel = QWidget()
        left_layout = QVBoxLayout(left_panel)
        left_layout.setContentsMargins(0, 0, 6, 0)
        left_layout.setSpacing(10)

        params_group = QGroupBox("Параметры работы для промта")
        form = QFormLayout(params_group)
        form.setSpacing(8)

        type_row = QHBoxLayout()
        type_row.setSpacing(8)
        self.work_type_combo = QComboBox()
        self.work_type_combo.addItems(list(WORK_TYPES))
        self.work_number_edit = QLineEdit("1")
        self.work_number_edit.setMaximumWidth(80)
        type_row.addWidget(self.work_type_combo, 1)
        type_row.addWidget(QLabel("№"))
        type_row.addWidget(self.work_number_edit)
        form.addRow("Тип и номер:", type_row)

        self.discipline_edit = QLineEdit()
        self.discipline_edit.setPlaceholderText("Название дисциплины")
        form.addRow("Дисциплина:", self.discipline_edit)

        self.topic_edit = QLineEdit()
        self.topic_edit.setPlaceholderText("Тема лабораторной / практической работы")
        form.addRow("Тема работы:", self.topic_edit)

        self.variant_edit = QLineEdit()
        self.variant_edit.setPlaceholderText("Например: 5 (необязательно)")
        form.addRow("Вариант:", self.variant_edit)

        self.include_refs_check = QCheckBox("Включить «Список использованных источников»")
        form.addRow("", self.include_refs_check)

        self.include_diagrams_check = QCheckBox("В работе нужны блок-схемы / диаграммы")
        self.include_diagrams_check.setChecked(False)
        self.include_diagrams_check.setToolTip(
            "Добавить в системный промт правила генерации блок-схем ГОСТ (gost-flow) и UML/ER (mermaid)"
        )
        form.addRow("", self.include_diagrams_check)

        self.sync_btn = QPushButton("Подтянуть данные из титульного листа")
        self.sync_btn.clicked.connect(self.sync_requested.emit)
        form.addRow("", self.sync_btn)

        left_layout.addWidget(params_group)

        req_group = QGroupBox("Требования методички / задание")
        req_layout = QVBoxLayout(req_group)
        req_header = QHBoxLayout()
        req_header.setSpacing(8)
        req_hint = QLabel(
            "Вставьте текст задания, контрольные вопросы или требования преподавателя:"
        )
        req_hint.setObjectName("MutedLabel")
        req_hint.setWordWrap(True)
        self.load_pdf_methodology_btn = QPushButton("Загрузить из PDF-методички...")
        self.load_pdf_methodology_btn.clicked.connect(self.pdf_extract_requested.emit)
        req_header.addWidget(req_hint, 1)
        req_header.addWidget(self.load_pdf_methodology_btn)
        self.requirements_edit = QPlainTextEdit()
        self.requirements_edit.setPlaceholderText(
            "1. Реализовать алгоритм...\n"
            "2. Провести замеры времени при N = 100, 500, 1000...\n"
            "3. Построить сравнительную таблицу и сделать выводы."
        )
        req_layout.addLayout(req_header)
        req_layout.addWidget(self.requirements_edit, 1)
        left_layout.addWidget(req_group, 1)

        splitter.addWidget(left_panel)

        # Правая колонка: живое превью и копирование
        right_panel = QWidget()
        right_layout = QVBoxLayout(right_panel)
        right_layout.setContentsMargins(6, 0, 0, 0)
        right_layout.setSpacing(8)

        header = QHBoxLayout()
        preview_title = QLabel("Готовый системный промт (обновляется автоматически)")
        preview_title.setStyleSheet("font-weight: 600;")
        self.copy_status = QLabel("Готов к копированию")
        set_badge_style(self.copy_status, "neutral")
        header.addWidget(preview_title, 1)
        header.addWidget(self.copy_status)
        right_layout.addLayout(header)

        self.preview_edit = QPlainTextEdit()
        self.preview_edit.setReadOnly(True)
        mono = QFont("Consolas", 10)
        mono.setStyleHint(QFont.StyleHint.Monospace)
        self.preview_edit.setFont(mono)
        right_layout.addWidget(self.preview_edit, 1)

        copy_row = QHBoxLayout()
        self.copy_btn = QPushButton("Скопировать промт в буфер обмена")
        self.copy_btn.setProperty("variant", "primary")
        self.copy_btn.clicked.connect(self.copy_to_clipboard)
        copy_row.addStretch(1)
        copy_row.addWidget(self.copy_btn)
        right_layout.addLayout(copy_row)

        splitter.addWidget(right_panel)
        splitter.setSizes([420, 580])

        # Автообновление превью
        self.work_type_combo.currentTextChanged.connect(self.refresh_preview)
        self.work_number_edit.textChanged.connect(self.refresh_preview)
        self.discipline_edit.textChanged.connect(self.refresh_preview)
        self.topic_edit.textChanged.connect(self.refresh_preview)
        self.variant_edit.textChanged.connect(self.refresh_preview)
        self.include_refs_check.toggled.connect(self.refresh_preview)
        self.include_diagrams_check.toggled.connect(self.refresh_preview)
        self.requirements_edit.textChanged.connect(self.refresh_preview)

    def get_params(self) -> PromptParams:
        return PromptParams(
            work_type=self.work_type_combo.currentText().strip() or "ЛАБОРАТОРНОЙ",
            work_number=self.work_number_edit.text().strip() or "1",
            topic=self.topic_edit.text().strip(),
            discipline=self.discipline_edit.text().strip(),
            variant=self.variant_edit.text().strip(),
            requirements=self.requirements_edit.toPlainText(),
            include_references=self.include_refs_check.isChecked(),
            include_diagrams=self.include_diagrams_check.isChecked(),
            numbering_mode=self._numbering_mode,
            conclusion_title=self._conclusion_title,
        )

    def sync_options(self, options: ReportOptions) -> None:
        """Автоматически синхронизировать настройки оформления (нумерация, итог) с вкладкой 1."""
        self._numbering_mode = options.numbering_mode
        self._conclusion_title = options.conclusion_title
        self.refresh_preview()

    def sync_from_title(
        self,
        title: TitleData,
        include_references: bool,
        options: ReportOptions | None = None,
    ) -> None:
        idx = self.work_type_combo.findText(title.work_type)
        if idx >= 0:
            self.work_type_combo.setCurrentIndex(idx)
        self.work_number_edit.setText(title.work_number)
        self.discipline_edit.setText(title.course_name)
        self.topic_edit.setText(title.work_title)
        self.include_refs_check.setChecked(include_references)
        if options is not None:
            self._numbering_mode = options.numbering_mode
            self._conclusion_title = options.conclusion_title
        self.refresh_preview()

    def set_or_append_requirements(self, text: str, *, append: bool = False) -> None:
        """Подставить или дописать текст методички в поле требований и обновить промт."""
        clean = text.strip()
        if not clean:
            return
        if append:
            existing = self.requirements_edit.toPlainText().rstrip()
            combined = f"{existing}\n\n{clean}" if existing else clean
            self.requirements_edit.setPlainText(combined)
        else:
            self.requirements_edit.setPlainText(clean)
        self.refresh_preview()

    def refresh_preview(self) -> None:
        prompt = build_prompt(self.get_params())
        self.preview_edit.setPlainText(prompt)

    def current_prompt(self) -> str:
        return self.preview_edit.toPlainText()

    def copy_to_clipboard(self) -> None:
        text = self.current_prompt()
        clipboard = QApplication.clipboard()
        if clipboard is not None:
            clipboard.setText(text)
        set_badge_style(self.copy_status, "ok", "Скопировано ✓")
        self.copy_btn.setText("Скопировано в буфер обмена ✓")
        QTimer.singleShot(2500, self._reset_copy_badge)

    def _reset_copy_badge(self) -> None:
        set_badge_style(self.copy_status, "neutral", "Готов к копированию")
        self.copy_btn.setText("Скопировать промт в буфер обмена")
