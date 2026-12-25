"""Вкладка «Конструктор промта для ИИ» + опциональная генерация через API (BYOK)."""

from __future__ import annotations

from pathlib import Path
import threading
from typing import Callable, Sequence

from PySide6.QtCore import Qt, QThread, QTimer, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

from core.ai_client import (
    DEFAULT_SOURCE_MAX_CHARS,
    AICancelledError,
    AIConfig,
    AIConfigStore,
    AIError,
    AIGenerationResult,
    format_source_files_for_prompt,
    generate_report_markdown,
)
from core.doc_types import get_doc_type_spec
from core.models import WORK_TYPES, ReportOptions, TitleData
from core.prompt_builder import (
    PromptParams,
    build_prompt,
    extract_report_context_for_abstract,
)
from ui.ai_settings_dialog import AISettingsDialog
from ui.theme import set_badge_style, theme_colors


_SOURCE_FILES_FILTER = (
    "Исходный код (*.py *.cpp *.cc *.cxx *.c *.h *.hpp *.cs *.js *.ts *.java "
    "*.go *.rs *.sql *.html *.css *.json *.xml *.yaml *.yml *.txt);;"
    "Все файлы (*.*)"
)


class AIGenerationWorker(QThread):
    """Фоновый поток генерации черновика отчёта через API нейросети."""

    finished_ok = Signal(object)  # AIGenerationResult
    failed = Signal(str)
    cancelled = Signal()

    def __init__(
        self,
        config: AIConfig,
        system_prompt: str,
        user_message: str,
        cancel_event: threading.Event,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._config = config
        self._system_prompt = system_prompt
        self._user_message = user_message
        self._cancel_event = cancel_event

    def run(self) -> None:
        try:
            result = generate_report_markdown(
                self._config,
                system_prompt=self._system_prompt,
                user_message=self._user_message,
                cancel_event=self._cancel_event,
            )
            self.finished_ok.emit(result)
        except AICancelledError:
            self.cancelled.emit()
        except AIError as exc:
            self.failed.emit(str(exc))
        except Exception as exc:  # noqa: BLE001
            self.failed.emit(f"Непредвиденная ошибка API: {exc}")


class PromptTab(QWidget):
    """Конструктор системного промта для ИИ с живым превью и опциональным API."""

    sync_requested = Signal()
    pdf_extract_requested = Signal()
    draft_generated = Signal(str, list)  # (markdown, attached_source_paths)
    draft_append_requested = Signal(str, list)  # (markdown, attached_source_paths)
    work_type_changed = Signal(str)  # обратная синхронизация ЛАБОРАТОРНОЙ / ПРАКТИЧЕСКОЙ

    def __init__(
        self,
        parent: QWidget | None = None,
        ai_config_store: AIConfigStore | None = None,
        code_sources_provider: Callable[[], list[str]] | None = None,
        report_text_provider: Callable[[], str] | None = None,
    ) -> None:
        super().__init__(parent)
        self._doc_type: str = "lab"
        self._coursework_kind: str = "work"
        self._practice_kind: str = "учебная"
        self._practice_type: str = "ознакомительная"
        self._numbering_mode: str = "continuous"
        self._conclusion_title: str = "Выводы"
        self._references_title: str = "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
        self._caption_dash: str = "–"
        self._ai_store: AIConfigStore = ai_config_store or AIConfigStore()
        self._ai_config: AIConfig = self._ai_store.load()
        self._code_sources_provider = code_sources_provider
        self._report_text_provider = report_text_provider
        self._attached_sources: list[str] = []
        self._gen_worker: AIGenerationWorker | None = None
        self._cancel_event: threading.Event | None = None
        self._build_ui()
        self.set_doc_type("lab")
        self.refresh_preview()
        self._refresh_ai_status()
        self._refresh_sources_summary()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        splitter = QSplitter(Qt.Orientation.Horizontal)
        root.addWidget(splitter, 1)

        # Левая колонка: параметры и методичка (внутри QScrollArea, чтобы ничего не сжималось)
        self.left_scroll = QScrollArea()
        self.left_scroll.setWidgetResizable(True)
        self.left_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.left_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.left_scroll.setMinimumWidth(385)

        self.left_panel = QWidget()
        self.left_panel.setMinimumWidth(0)
        self.left_panel.setSizePolicy(
            QSizePolicy.Policy.Ignored,
            QSizePolicy.Policy.Preferred,
        )
        left_layout = QVBoxLayout(self.left_panel)
        left_layout.setContentsMargins(0, 0, 6, 0)
        left_layout.setSpacing(10)

        params_group = QGroupBox("Параметры работы для промта")
        params_group.setMinimumWidth(0)
        params_group.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        self._params_form = QFormLayout(params_group)
        form = self._params_form
        form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
        form.setHorizontalSpacing(10)
        form.setVerticalSpacing(8)

        self.mode_badge_label = QLabel("Режим: Экспресс (1-шаговый промт)")
        self.mode_badge_label.setWordWrap(True)
        self.mode_badge_label.setMinimumWidth(0)
        self.mode_badge_label.setSizePolicy(
            QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred
        )
        set_badge_style(self.mode_badge_label, "neutral")
        form.addRow("Активный режим:", self.mode_badge_label)

        self.project_submode_label = QLabel("Подрежим:")
        self.project_submode_combo = QComboBox()
        self.project_submode_combo.setSizeAdjustPolicy(
            QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon
        )
        self.project_submode_combo.setMinimumContentsLength(10)
        self.project_submode_combo.setMinimumWidth(0)
        self.project_submode_combo.setSizePolicy(
            QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed
        )
        self.project_submode_combo.addItem("По главам (для ИИ-чата)", "chapter")
        self.project_submode_combo.addItem("Для IDE-агента (Antigravity / Cursor)", "ide_agent")
        if self.project_submode_combo.view() is not None:
            self.project_submode_combo.view().setMinimumWidth(310)
        form.addRow(self.project_submode_label, self.project_submode_combo)

        self.target_section_label = QLabel("Целевой раздел:")
        self.target_section_combo = QComboBox()
        self.target_section_combo.setSizeAdjustPolicy(
            QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon
        )
        self.target_section_combo.setMinimumContentsLength(10)
        self.target_section_combo.setMinimumWidth(0)
        self.target_section_combo.setSizePolicy(
            QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed
        )
        self.target_section_combo.setEditable(True)
        if self.target_section_combo.view() is not None:
            self.target_section_combo.view().setMinimumWidth(320)
        self.target_section_combo.currentIndexChanged.connect(
            self._reset_target_section_cursor
        )
        form.addRow(self.target_section_label, self.target_section_combo)

        self.type_row_label = QLabel("Номер работы:")
        type_row = QHBoxLayout()
        type_row.setSpacing(8)
        type_row.setContentsMargins(0, 0, 0, 0)
        self.work_type_combo = QComboBox(self)
        self.work_type_combo.addItems(list(WORK_TYPES))
        self.work_type_combo.setVisible(False)
        self.work_number_edit = QLineEdit("1")
        self.work_number_edit.setFixedWidth(80)
        self.work_number_edit.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)
        type_row.addWidget(self.work_number_edit)
        type_row.addStretch(1)
        self.type_row_widget = QWidget()
        self.type_row_widget.setProperty("transparentContainer", True)
        self.type_row_widget.setAutoFillBackground(False)
        self.type_row_widget.setMinimumWidth(0)
        self.type_row_widget.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.type_row_widget.setLayout(type_row)
        form.addRow(self.type_row_label, self.type_row_widget)

        self.discipline_edit = QLineEdit()
        self.discipline_edit.setMinimumWidth(0)
        self.discipline_edit.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.discipline_edit.setPlaceholderText("Название дисциплины")
        form.addRow("Дисциплина:", self.discipline_edit)

        self.topic_edit = QLineEdit()
        self.topic_edit.setMinimumWidth(0)
        self.topic_edit.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.topic_edit.setPlaceholderText("Тема лабораторной / практической работы")
        form.addRow("Тема работы:", self.topic_edit)

        self.variant_edit = QLineEdit()
        self.variant_edit.setMinimumWidth(0)
        self.variant_edit.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.variant_edit.setPlaceholderText("Например: 5 (необязательно)")
        form.addRow("Вариант:", self.variant_edit)

        self.include_refs_check = QCheckBox("Включить список источников")
        self.include_refs_check.setToolTip("Включить «Список использованных источников» (ГОСТ Р 7.0.100-2018)")
        self.include_refs_check.setMinimumWidth(0)
        self.include_refs_check.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        form.addRow(self.include_refs_check)

        self.include_code_screenshots_check = QCheckBox(
            "Добавить требования к скриншотам и листингам кода"
        )
        self.include_code_screenshots_check.setMinimumWidth(0)
        self.include_code_screenshots_check.setSizePolicy(
            QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed
        )
        self.include_code_screenshots_check.setChecked(True)
        form.addRow(self.include_code_screenshots_check)

        self.include_diagrams_check = QCheckBox("В работе нужны блок-схемы / диаграммы")
        self.include_diagrams_check.setMinimumWidth(0)
        self.include_diagrams_check.setSizePolicy(
            QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed
        )
        self.include_diagrams_check.setChecked(False)
        self.include_diagrams_check.setToolTip(
            "Добавить в системный промт правила генерации блок-схем ГОСТ (gost-flow) и UML/ER (mermaid)"
        )
        form.addRow(self.include_diagrams_check)

        self.sync_btn = QPushButton("Подтянуть данные из титульного листа")
        self.sync_btn.setMinimumWidth(0)
        self.sync_btn.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        self.sync_btn.clicked.connect(self.sync_requested.emit)
        form.addRow(self.sync_btn)

        left_layout.addWidget(params_group)

        self.project_context_group = QGroupBox("Контекст проекта / план / что уже написано")
        self.project_context_group.setMinimumWidth(0)
        self.project_context_group.setSizePolicy(
            QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Minimum
        )
        ctx_layout = QVBoxLayout(self.project_context_group)
        self.project_context_edit = QPlainTextEdit()
        self.project_context_edit.setMinimumWidth(0)
        self.project_context_edit.setPlaceholderText(
            "Кратко опишите архитектуру проекта, стек, цель, уже готовые главы или ключевые результаты..."
        )
        self.project_context_edit.setMinimumHeight(85)
        self.project_context_edit.setMaximumHeight(130)
        ctx_layout.addWidget(self.project_context_edit)
        self.pull_abstract_context_btn = QPushButton("Подтянуть контекст из текущего текста отчёта")
        self.pull_abstract_context_btn.setMinimumWidth(0)
        self.pull_abstract_context_btn.setSizePolicy(
            QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed
        )
        self.pull_abstract_context_btn.setToolTip(
            "Извлечь структуру глав, статистику блоков и фрагменты Введения/Заключения "
            "из вкладки 2 для подготовки черновика «РЕФЕРАТ»"
        )
        self.pull_abstract_context_btn.clicked.connect(self.pull_context_from_report)
        self.pull_abstract_context_btn.setVisible(False)
        ctx_layout.addWidget(self.pull_abstract_context_btn)
        left_layout.addWidget(self.project_context_group)

        req_group = QGroupBox("Требования методички / задание")
        req_group.setMinimumWidth(0)
        req_group.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.MinimumExpanding)
        req_layout = QVBoxLayout(req_group)
        req_layout.setSpacing(6)
        req_hint = QLabel(
            "Вставьте текст задания, контрольные вопросы или требования преподавателя:"
        )
        req_hint.setObjectName("MutedLabel")
        req_hint.setWordWrap(True)
        req_hint.setMinimumWidth(0)
        req_btn_row = QHBoxLayout()
        req_btn_row.setContentsMargins(0, 0, 0, 0)
        self.load_pdf_methodology_btn = QPushButton("Загрузить из PDF-методички...")
        self.load_pdf_methodology_btn.setMinimumWidth(0)
        self.load_pdf_methodology_btn.setSizePolicy(
            QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed
        )
        self.load_pdf_methodology_btn.clicked.connect(self.pdf_extract_requested.emit)
        req_btn_row.addWidget(self.load_pdf_methodology_btn, 1)
        self.requirements_edit = QPlainTextEdit()
        self.requirements_edit.setMinimumWidth(0)
        self.requirements_edit.setMinimumHeight(115)
        self.requirements_edit.setPlaceholderText(
            "1. Реализовать алгоритм...\n"
            "2. Провести замеры времени при N = 100, 500, 1000...\n"
            "3. Построить сравнительную таблицу и сделать выводы."
        )
        req_layout.addWidget(req_hint)
        req_layout.addLayout(req_btn_row)
        req_layout.addWidget(self.requirements_edit, 1)
        left_layout.addWidget(req_group, 1)

        self.left_scroll.setWidget(self.left_panel)
        splitter.addWidget(self.left_scroll)

        # Правая колонка: живое превью, копирование и опциональная генерация через API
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

        # Компактная панель генерации через API (опционально)
        api_group = QGroupBox("Генерация черновика через API (опционально)")
        api_layout = QVBoxLayout(api_group)
        api_layout.setSpacing(8)

        provider_row = QHBoxLayout()
        provider_row.setSpacing(8)
        self.ai_provider_badge = QLabel("API не настроен (офлайн-режим)")
        set_badge_style(self.ai_provider_badge, "neutral")
        self.ai_settings_btn = QPushButton("Настройки API...")
        self.ai_settings_btn.clicked.connect(self.open_ai_settings_dialog)
        provider_row.addWidget(self.ai_provider_badge, 1)
        provider_row.addWidget(self.ai_settings_btn)
        api_layout.addLayout(provider_row)

        src_btn_row = QHBoxLayout()
        src_btn_row.setSpacing(6)
        self.attach_sources_btn = QPushButton("Прикрепить исходники...")
        self.attach_sources_btn.setToolTip("Прикрепить файлы исходного кода к запросу к API")
        self.attach_sources_btn.clicked.connect(self._on_attach_sources_dialog)
        self.pull_sources_btn = QPushButton("Из вкладки 3")
        self.pull_sources_btn.setToolTip(
            "Подтянуть файлы исходного кода, уже прикреплённые к слотам листингов на вкладке 3"
        )
        self.pull_sources_btn.clicked.connect(self.pull_code_sources_from_assets)
        self.clear_sources_btn = QPushButton("Очистить")
        self.clear_sources_btn.clicked.connect(self.clear_attached_sources)
        self.sources_summary_label = QLabel("Исходники не прикреплены")
        self.sources_summary_label.setObjectName("MutedLabel")
        self.sources_summary_label.setWordWrap(True)
        src_btn_row.addWidget(self.attach_sources_btn)
        src_btn_row.addWidget(self.pull_sources_btn)
        src_btn_row.addWidget(self.clear_sources_btn)
        src_btn_row.addStretch(1)
        api_layout.addLayout(src_btn_row)
        api_layout.addWidget(self.sources_summary_label)

        self.attached_sources_list = QListWidget()
        self.attached_sources_list.setMaximumHeight(68)
        self.attached_sources_list.setVisible(False)
        api_layout.addWidget(self.attached_sources_list)

        self.append_to_editor_check = QCheckBox("Добавить в конец редактора (собирать работу по главам)")
        self.append_to_editor_check.setChecked(False)
        self.append_to_editor_check.setVisible(False)
        api_layout.addWidget(self.append_to_editor_check)

        gen_row = QHBoxLayout()
        gen_row.setSpacing(8)
        self.generate_ai_btn = QPushButton("Сгенерировать черновик через ИИ")
        self.generate_ai_btn.setProperty("variant", "primary")
        self.generate_ai_btn.clicked.connect(self.start_ai_generation)
        self.cancel_ai_btn = QPushButton("Отмена")
        self.cancel_ai_btn.setEnabled(False)
        self.cancel_ai_btn.setVisible(False)
        self.cancel_ai_btn.clicked.connect(self.cancel_ai_generation)
        self.ai_progress = QProgressBar()
        self.ai_progress.setRange(0, 0)
        self.ai_progress.setMaximumHeight(16)
        self.ai_progress.setVisible(False)
        self.ai_status_label = QLabel("")
        self.ai_status_label.setObjectName("MutedLabel")
        self.ai_status_label.setWordWrap(True)
        gen_row.addWidget(self.generate_ai_btn)
        gen_row.addWidget(self.cancel_ai_btn)
        gen_row.addWidget(self.ai_progress, 1)
        gen_row.addWidget(self.ai_status_label, 1)
        api_layout.addLayout(gen_row)

        right_layout.addWidget(api_group)

        splitter.addWidget(right_panel)
        splitter.setChildrenCollapsible(False)
        splitter.setSizes([440, 560])

        # Автообновление превью
        self.project_submode_combo.currentIndexChanged.connect(self._on_project_submode_changed)
        self.target_section_combo.currentTextChanged.connect(self.refresh_preview)
        self.project_context_edit.textChanged.connect(self.refresh_preview)
        self.work_type_combo.currentTextChanged.connect(self._on_work_type_combo_changed)
        self.work_number_edit.textChanged.connect(self.refresh_preview)
        self.discipline_edit.textChanged.connect(self.refresh_preview)
        self.topic_edit.textChanged.connect(self.refresh_preview)
        self.variant_edit.textChanged.connect(self.refresh_preview)
        self.include_refs_check.toggled.connect(self.refresh_preview)
        self.include_code_screenshots_check.toggled.connect(self.refresh_preview)
        self.include_diagrams_check.toggled.connect(self.refresh_preview)
        self.requirements_edit.textChanged.connect(self.refresh_preview)

    # ------------------------------------------------------------------
    # Параметры и превью промта
    # ------------------------------------------------------------------

    def doc_type(self) -> str:
        return self._doc_type

    def set_doc_type(
        self,
        doc_type: str,
        *,
        coursework_kind: str | None = None,
        practice_kind: str | None = None,
        practice_type: str | None = None,
    ) -> None:
        spec = get_doc_type_spec(doc_type)
        self._doc_type = spec.id
        if coursework_kind is not None:
            self._coursework_kind = coursework_kind
        if practice_kind is not None:
            self._practice_kind = practice_kind
        if practice_type is not None:
            self._practice_type = practice_type

        is_project = spec.prompt_mode == "project"
        is_classic_lab = spec.id in ("lab", "practice_work")
        is_academic_express = spec.id in ("control_work", "essay")

        self._params_form.setRowVisible(self.project_submode_combo, is_project)
        self._params_form.setRowVisible(self.target_section_combo, is_project)
        self.project_submode_label.setVisible(is_project)
        self.project_submode_combo.setVisible(is_project)
        self.target_section_label.setVisible(is_project)
        self.target_section_combo.setVisible(is_project)
        self.project_context_group.setVisible(is_project)
        self.append_to_editor_check.setVisible(is_project)

        self._params_form.setRowVisible(self.type_row_widget, spec.show_work_number)
        self.type_row_label.setVisible(spec.show_work_number)
        self.type_row_widget.setVisible(spec.show_work_number)
        self.type_row_label.setText("Номер работы:")
        # Дублирующий комбобокс скрыт визуально; синхронизируется из верхнего doc_type
        self.work_type_combo.setVisible(False)
        if spec.id == "lab":
            self._set_work_type_silent("ЛАБОРАТОРНОЙ")
        elif spec.id == "practice_work":
            self._set_work_type_silent("ПРАКТИЧЕСКОЙ")

        self._params_form.setRowVisible(self.include_code_screenshots_check, is_academic_express)
        self.include_code_screenshots_check.setVisible(is_academic_express)
        if is_academic_express:
            self.include_code_screenshots_check.setChecked(spec.default_include_code_and_screenshots)

        if is_project:
            prev_text = self.target_section_combo.currentText().strip()
            self.target_section_combo.blockSignals(True)
            self.target_section_combo.clear()
            for sec in spec.prompt_sections:
                self.target_section_combo.addItem(sec)
            if prev_text in spec.prompt_sections:
                self.target_section_combo.setCurrentText(prev_text)
            self.target_section_combo.blockSignals(False)
            self._reset_target_section_cursor()
            self.append_to_editor_check.setChecked(True)
            self._update_mode_badge()
        else:
            self.append_to_editor_check.setChecked(False)
            mode_title = (
                f"Экспресс — {spec.name}"
                if not is_classic_lab
                else "Экспресс (1-шаговый промт)"
            )
            set_badge_style(self.mode_badge_label, "neutral", f"Режим: {mode_title}")

        self.refresh_preview()

    def _reset_target_section_cursor(self) -> None:
        line_edit = self.target_section_combo.lineEdit()
        if line_edit is not None and not line_edit.hasFocus():
            line_edit.setCursorPosition(0)

    def _set_work_type_silent(self, work_type: str) -> None:
        idx = self.work_type_combo.findText(work_type)
        if idx >= 0 and self.work_type_combo.currentIndex() != idx:
            self.work_type_combo.blockSignals(True)
            try:
                self.work_type_combo.setCurrentIndex(idx)
            finally:
                self.work_type_combo.blockSignals(False)

    def _on_work_type_combo_changed(self, text: str) -> None:
        self.refresh_preview()
        self.work_type_changed.emit(text)

    def _update_mode_badge(self) -> None:
        spec = get_doc_type_spec(self._doc_type)
        sub = str(self.project_submode_combo.currentData() or "chapter")
        if sub == "ide_agent":
            set_badge_style(self.mode_badge_label, "ok", f"Проектный / IDE-агент ({spec.short_name})")
        else:
            set_badge_style(self.mode_badge_label, "ok", f"Проектный / По главам ({spec.short_name})")
        self._sync_abstract_context_button()

    def _sync_abstract_context_button(self) -> None:
        spec = get_doc_type_spec(self._doc_type)
        sec_low = self.target_section_combo.currentText().strip().lower()
        show = (spec.prompt_mode == "project") and ("реферат" in sec_low)
        self.pull_abstract_context_btn.setVisible(show)

    def pull_context_from_report(self) -> str:
        """Вызвать чистую core-функцию извлечения контекста из текущего текста отчёта."""
        raw_md = ""
        if self._report_text_provider is not None:
            raw_md = self._report_text_provider() or ""
        extracted = extract_report_context_for_abstract(raw_md)
        if not extracted:
            set_badge_style(self.copy_status, "warning", "Текст отчёта пуст")
            return ""
        self.project_context_edit.setPlainText(extracted)
        set_badge_style(self.copy_status, "ok", "Контекст подтянут из текста")
        self.refresh_preview()
        return extracted

    def _on_project_submode_changed(self) -> None:
        self._update_mode_badge()
        self.refresh_preview()

    def get_params(self) -> PromptParams:
        spec = get_doc_type_spec(self._doc_type)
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
            references_title=self._references_title,
            caption_dash=self._caption_dash,
            doc_type=spec.id,
            prompt_mode=spec.prompt_mode,
            project_submode=str(self.project_submode_combo.currentData() or "chapter"),
            target_section=self.target_section_combo.currentText().strip(),
            project_context=self.project_context_edit.toPlainText(),
            include_code_and_screenshots=self.include_code_screenshots_check.isChecked(),
            coursework_kind=self._coursework_kind,
            practice_kind=self._practice_kind,
            practice_type=self._practice_type,
        )

    def sync_options(self, options: ReportOptions) -> None:
        """Автоматически синхронизировать настройки оформления (нумерация, итог) с вкладкой 1."""
        self._numbering_mode = options.numbering_mode
        self._conclusion_title = options.conclusion_title
        self._references_title = options.references_title
        self._caption_dash = options.caption_dash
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
            self._references_title = options.references_title
            self._caption_dash = options.caption_dash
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
        self._sync_abstract_context_button()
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

    # ------------------------------------------------------------------
    # Опциональная генерация черновика через API (BYOK)
    # ------------------------------------------------------------------

    def set_code_sources_provider(
        self, provider: Callable[[], list[str]] | None
    ) -> None:
        self._code_sources_provider = provider

    def get_attached_sources(self) -> list[str]:
        return list(self._attached_sources)

    def add_attached_sources(self, paths: Sequence[str | Path]) -> int:
        existing_norm = {str(Path(p)).lower() for p in self._attached_sources}
        added = 0
        for item in paths:
            p = Path(item)
            key = str(p).lower()
            if p.is_file() and key not in existing_norm:
                self._attached_sources.append(str(p))
                existing_norm.add(key)
                added += 1
        self._refresh_sources_summary()
        return added

    def clear_attached_sources(self) -> None:
        self._attached_sources.clear()
        self._refresh_sources_summary()

    def _on_attach_sources_dialog(self) -> None:
        files, _ = QFileDialog.getOpenFileNames(
            self,
            "Выберите файлы исходного кода для контекста ИИ",
            "",
            _SOURCE_FILES_FILTER,
        )
        if files:
            self.add_attached_sources(files)

    def pull_code_sources_from_assets(self) -> int:
        if self._code_sources_provider is None:
            return 0
        paths = self._code_sources_provider()
        if not paths:
            self.ai_status_label.setText("На вкладке 3 нет прикреплённых файлов кода.")
            return 0
        added = self.add_attached_sources(paths)
        if added:
            self.ai_status_label.setText(f"Подтянуто файлов из вкладки 3: {added}.")
        else:
            self.ai_status_label.setText("Все файлы кода из вкладки 3 уже прикреплены.")
        return added

    def _refresh_sources_summary(self) -> None:
        self.attached_sources_list.clear()
        if not self._attached_sources:
            self.attached_sources_list.setVisible(False)
            self.clear_sources_btn.setEnabled(False)
            self.sources_summary_label.setText("Исходники не прикреплены")
            self.sources_summary_label.setStyleSheet("")
            return

        self.attached_sources_list.setVisible(True)
        self.clear_sources_btn.setEnabled(True)
        total_bytes = 0
        for raw in self._attached_sources:
            p = Path(raw)
            size = p.stat().st_size if p.is_file() else 0
            total_bytes += size
            self.attached_sources_list.addItem(
                f"{p.name} ({max(1, round(size / 1024))} КБ) — {p}"
            )

        res = format_source_files_for_prompt(
            self._attached_sources,
            max_chars=DEFAULT_SOURCE_MAX_CHARS,
            truncate=False,
        )
        kb = total_bytes / 1024.0
        if res.exceeded_limit:
            self.sources_summary_label.setText(
                f"Файлов: {len(self._attached_sources)} · {kb:.1f} КБ "
                f"({res.total_chars} симв. > {DEFAULT_SOURCE_MAX_CHARS})"
            )
            self.sources_summary_label.setStyleSheet(
                f"color: {theme_colors()['text_warning']}; font-weight: 600;"
            )
        else:
            self.sources_summary_label.setText(
                f"Файлов: {len(self._attached_sources)} · {kb:.1f} КБ ({res.total_chars} симв.)"
            )
            self.sources_summary_label.setStyleSheet("")

    def _refresh_ai_status(self) -> None:
        self._ai_config = self._ai_store.load()
        if self._ai_config.is_ready():
            set_badge_style(self.ai_provider_badge, "ok", self._ai_config.summary_label())
        else:
            set_badge_style(
                self.ai_provider_badge, "neutral", "API не настроен (офлайн-режим)"
            )

    def open_ai_settings_dialog(self) -> bool:
        dlg = AISettingsDialog(store=self._ai_store, parent=self)
        accepted = dlg.exec() == AISettingsDialog.DialogCode.Accepted
        self._refresh_ai_status()
        return accepted

    def build_api_messages(
        self, *, truncate_sources: bool = True
    ) -> tuple[str, str]:
        """Сформировать (system_prompt, user_message) для отправки в API."""
        system_prompt = self.current_prompt()
        if not self._attached_sources:
            user_message = (
                "Сгенерируй готовый отчёт в формате Markdown строго по требованиям выше."
            )
            return system_prompt, user_message

        formatted = format_source_files_for_prompt(
            self._attached_sources,
            max_chars=DEFAULT_SOURCE_MAX_CHARS,
            truncate=truncate_sources,
        )
        user_message = (
            "Сгенерируй готовый отчёт в формате Markdown строго по требованиям выше.\n"
            "Ниже приложены исходные файлы проекта с нумерацией строк — при необходимости "
            "ссылайся на нужные фрагменты через `[ВСТАВИТЬ ТЕКСТ ФАЙЛА имя:от-до]`.\n\n"
            f"{formatted.text}"
        )
        return system_prompt, user_message

    def start_ai_generation(self) -> None:
        if self._gen_worker is not None and self._gen_worker.isRunning():
            return

        self._refresh_ai_status()
        if not self._ai_config.is_ready():
            if not self.open_ai_settings_dialog():
                return
            if not self._ai_config.is_ready():
                return

        truncate_sources = True
        if self._attached_sources:
            preview_src = format_source_files_for_prompt(
                self._attached_sources,
                max_chars=DEFAULT_SOURCE_MAX_CHARS,
                truncate=False,
            )
            if preview_src.exceeded_limit:
                box = QMessageBox(self)
                box.setIcon(QMessageBox.Icon.Warning)
                box.setWindowTitle("Большой объём исходников")
                box.setText(
                    f"Суммарный объём прикреплённых исходников ({preview_src.total_chars} симв.) "
                    f"превышает рекомендуемый лимит {DEFAULT_SOURCE_MAX_CHARS} симв."
                )
                box.setInformativeText("Как отправить исходники в API?")
                btn_cut = box.addButton(
                    f"Обрезать до {DEFAULT_SOURCE_MAX_CHARS} симв.",
                    QMessageBox.ButtonRole.AcceptRole,
                )
                btn_full = box.addButton(
                    "Отправить целиком", QMessageBox.ButtonRole.ActionRole
                )
                btn_cancel = box.addButton("Отмена", QMessageBox.ButtonRole.RejectRole)
                box.setDefaultButton(btn_cut)
                box.exec()
                clicked = box.clickedButton()
                if clicked == btn_cancel or clicked is None:
                    return
                truncate_sources = clicked == btn_cut

        system_prompt, user_message = self.build_api_messages(
            truncate_sources=truncate_sources
        )

        self._cancel_event = threading.Event()
        self._set_generating_state(True)
        self.ai_status_label.setText(
            f"Запрос к {self._ai_config.model}..."
        )

        worker = AIGenerationWorker(
            self._ai_config,
            system_prompt=system_prompt,
            user_message=user_message,
            cancel_event=self._cancel_event,
            parent=self,
        )
        worker.finished_ok.connect(self._on_generation_ok)
        worker.failed.connect(self._on_generation_failed)
        worker.cancelled.connect(self._on_generation_cancelled)
        worker.finished.connect(worker.deleteLater)
        self._gen_worker = worker
        worker.start()

    def cancel_ai_generation(self) -> None:
        if self._cancel_event is not None:
            self._cancel_event.set()
        self.cancel_ai_btn.setEnabled(False)
        self.ai_status_label.setText("Отмена запроса...")

    def _set_generating_state(self, running: bool) -> None:
        self.generate_ai_btn.setEnabled(not running)
        self.ai_settings_btn.setEnabled(not running)
        self.attach_sources_btn.setEnabled(not running)
        self.pull_sources_btn.setEnabled(not running)
        self.clear_sources_btn.setEnabled((not running) and bool(self._attached_sources))
        self.cancel_ai_btn.setVisible(running)
        self.cancel_ai_btn.setEnabled(running)
        self.ai_progress.setVisible(running)

    def _on_generation_ok(self, result: AIGenerationResult) -> None:
        self._set_generating_state(False)
        self._gen_worker = None
        tokens_info = ""
        if result.total_tokens is not None:
            tokens_info = f" · токенов: {result.total_tokens}"
        self.ai_status_label.setText(f"Черновик получен ({result.model}{tokens_info}).")
        if self.append_to_editor_check.isVisible() and self.append_to_editor_check.isChecked():
            self.draft_append_requested.emit(result.markdown, list(self._attached_sources))
        else:
            self.draft_generated.emit(result.markdown, list(self._attached_sources))

    def _on_generation_failed(self, error_text: str) -> None:
        self._set_generating_state(False)
        self._gen_worker = None
        self.ai_status_label.setText(f"Ошибка: {error_text}")
        QMessageBox.warning(
            self,
            "Ошибка генерации через API",
            error_text,
        )

    def _on_generation_cancelled(self) -> None:
        self._set_generating_state(False)
        self._gen_worker = None
        self.ai_status_label.setText("Генерация отменена.")
