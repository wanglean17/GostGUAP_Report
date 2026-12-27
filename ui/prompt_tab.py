"""Вкладка «Конструктор промта для ИИ»: стандартный режим, Пошаговый мастер (U5),
Мастер старта проекта (U6) и опциональная генерация через API (BYOK)."""

from __future__ import annotations

from pathlib import Path
import threading
from typing import Callable, Sequence

from PySide6.QtCore import QSize, Qt, QThread, QTimer, Signal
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
    QSpinBox,
    QSplitter,
    QStackedWidget,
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
from core.project_starter import (
    STARTER_LEVELS,
    ProjectStarterParams,
    ProjectStarterResult,
    build_project_starter_prompt,
    parse_project_starter_response,
)
from core.prompt_builder import (
    PromptParams,
    build_presentation_prompt,
    build_prompt,
    extract_report_context_for_abstract,
)
from core.prompt_pipeline import (
    PIPELINE_STEPS,
    PipelineParams,
    build_pipeline_step_prompt,
    collect_pipeline_issues,
    extract_chapters_from_plan,
    extract_handoff_summary,
)
from ui.ai_settings_dialog import AISettingsDialog
from ui.theme import set_badge_style, theme_colors


_SOURCE_FILES_FILTER = (
    "Исходный код (*.py *.cpp *.cc *.cxx *.c *.h *.hpp *.cs *.js *.ts *.java "
    "*.go *.rs *.sql *.html *.css *.json *.xml *.yaml *.yml *.txt);;"
    "Все файлы (*.*)"
)


class _AdaptiveStackedWidget(QStackedWidget):
    """QStackedWidget, принимающий размеры только активной страницы (не раздувает QScrollArea)."""

    def sizeHint(self) -> QSize:
        cur = self.currentWidget()
        if cur is not None:
            sh = cur.sizeHint()
            return QSize(0, sh.height())
        return QSize(0, 0)

    def minimumSizeHint(self) -> QSize:
        cur = self.currentWidget()
        if cur is not None:
            msh = cur.minimumSizeHint()
            return QSize(0, msh.height())
        return QSize(0, 0)


def _configure_compact_combo(combo: QComboBox, popup_min_width: int = 290) -> None:
    combo.setSizeAdjustPolicy(
        QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon
    )
    combo.setMinimumContentsLength(10)
    combo.setMinimumWidth(0)
    combo.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
    if combo.view() is not None:
        combo.view().setMinimumWidth(popup_min_width)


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
    """Конструктор промтов для ИИ: стандартный режим, Пошаговый мастер (U5), Мастер старта (U6)."""

    sync_requested = Signal()
    pdf_extract_requested = Signal()
    draft_generated = Signal(str, list)  # (markdown, attached_source_paths)
    draft_append_requested = Signal(str, list)  # (markdown, attached_source_paths)
    draft_replace_section_requested = Signal(str, list)  # (markdown, attached_source_paths)
    starter_apply_requested = Signal(object, str, bool)  # (ProjectStarterResult, discipline, insert_intro)
    presentation_slides_apply_requested = Signal(str)  # (markdown_slides)
    work_type_changed = Signal(str)  # обратная синхронизация ЛАБОРАТОРНОЙ / ПРАКТИЧЕСКОЙ

    def __init__(
        self,
        parent: QWidget | None = None,
        ai_config_store: AIConfigStore | None = None,
        code_sources_provider: Callable[[], list[str]] | None = None,
        report_text_provider: Callable[[], str] | None = None,
        profile_name_provider: Callable[[], str] | None = None,
        report_options_provider: Callable[[], ReportOptions] | None = None,
        assets_provider: Callable[[], dict[str, list[str]]] | None = None,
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
        self._profile_name_provider = profile_name_provider
        self._report_options_provider = report_options_provider
        self._assets_provider = assets_provider
        self._attached_sources: list[str] = []
        self._gen_worker: AIGenerationWorker | None = None
        self._cancel_event: threading.Event | None = None
        self._last_starter_result: ProjectStarterResult = ProjectStarterResult()
        self._last_generation_context: tuple[str, int] = ("standard", 0)
        self._build_ui()
        self.set_doc_type("lab")
        self.set_workspace_mode("standard")
        self._refresh_ai_status()
        self._refresh_sources_summary()
        self.refresh_theme()

    # ------------------------------------------------------------------
    # Построение UI
    # ------------------------------------------------------------------

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        splitter = QSplitter(Qt.Orientation.Horizontal)
        root.addWidget(splitter, 1)

        # Левая колонка: параметры, режимы и методичка внутри QScrollArea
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

        # --- Группа общих параметров и выбора режима вкладки ---
        params_group = QGroupBox("Параметры работы для промта")
        params_group.setMinimumWidth(0)
        params_group.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        self._params_form = QFormLayout(params_group)
        form = self._params_form
        form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
        form.setHorizontalSpacing(10)
        form.setVerticalSpacing(8)

        self.workspace_mode_label = QLabel("Сценарий:")
        self.workspace_mode_combo = QComboBox()
        _configure_compact_combo(self.workspace_mode_combo, popup_min_width=320)
        self.workspace_mode_combo.addItem("Конструктор промта (авто)", "standard")
        self.workspace_mode_combo.addItem("Пошаговый мастер (4 шага + Handoff)", "pipeline")
        self.workspace_mode_combo.addItem("Мастер старта проекта (темы, цель, задачи)", "starter")
        self.workspace_mode_combo.addItem("Презентация ГУАП (.pptx)", "presentation")
        form.addRow(self.workspace_mode_label, self.workspace_mode_combo)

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
        _configure_compact_combo(self.project_submode_combo, popup_min_width=310)
        self.project_submode_combo.addItem("По главам (для ИИ-чата)", "chapter")
        self.project_submode_combo.addItem("Для IDE-агента (Antigravity / Cursor)", "ide_agent")
        form.addRow(self.project_submode_label, self.project_submode_combo)

        self.target_section_label = QLabel("Целевой раздел:")
        self.target_section_combo = QComboBox()
        _configure_compact_combo(self.target_section_combo, popup_min_width=320)
        self.target_section_combo.setEditable(True)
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

        self.topic_label = QLabel("Тема работы:")
        self.topic_edit = QLineEdit()
        self.topic_edit.setMinimumWidth(0)
        self.topic_edit.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.topic_edit.setPlaceholderText("Тема лабораторной / практической работы")
        form.addRow(self.topic_label, self.topic_edit)

        self.variant_label = QLabel("Вариант:")
        self.variant_edit = QLineEdit()
        self.variant_edit.setMinimumWidth(0)
        self.variant_edit.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.variant_edit.setPlaceholderText("Например: 5 (необязательно)")
        form.addRow(self.variant_label, self.variant_edit)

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

        # --- Стек режимов (0 = стандартный контекст, 1 = U5 пошаговый, 2 = U6 стартер) ---
        self.mode_stack = _AdaptiveStackedWidget()
        self.mode_stack.setMinimumWidth(0)
        self.mode_stack.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Maximum)
        left_layout.addWidget(self.mode_stack)

        # Страница 0: Стандартный контекст проекта
        self.standard_context_page = QWidget()
        self.standard_context_page.setMinimumWidth(0)
        std_ctx_outer = QVBoxLayout(self.standard_context_page)
        std_ctx_outer.setContentsMargins(0, 0, 0, 0)
        std_ctx_outer.setSpacing(8)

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
        std_ctx_outer.addWidget(self.project_context_group)
        self.mode_stack.addWidget(self.standard_context_page)

        # Страница 1: U5 Пошаговый мастер (4 шага + Handoff)
        self.pipeline_page = self._build_pipeline_page()
        self.mode_stack.addWidget(self.pipeline_page)

        # Страница 2: U6 Мастер старта проекта
        self.starter_page = self._build_starter_page()
        self.mode_stack.addWidget(self.starter_page)

        # Страница 3: Презентация ГУАП (.pptx) — 2 режима («По текущему отчёту» / «С нуля»)
        self.presentation_page = self._build_presentation_page()
        self.mode_stack.addWidget(self.presentation_page)

        # --- Группа требований методички (видна в standard и pipeline) ---
        self.req_group = QGroupBox("Требования методички / задание")
        self.req_group.setMinimumWidth(0)
        self.req_group.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.MinimumExpanding)
        req_layout = QVBoxLayout(self.req_group)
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
        left_layout.addWidget(self.req_group, 1)

        self.left_scroll.setWidget(self.left_panel)
        splitter.addWidget(self.left_scroll)

        # --- Правая колонка: живое превью, копирование и опциональная генерация через API ---
        right_panel = QWidget()
        right_layout = QVBoxLayout(right_panel)
        right_layout.setContentsMargins(6, 0, 0, 0)
        right_layout.setSpacing(8)

        header = QHBoxLayout()
        self.preview_title_label = QLabel("Готовый системный промт (обновляется автоматически)")
        self.preview_title_label.setStyleSheet("font-weight: 600;")
        self.copy_status = QLabel("Готов к копированию")
        set_badge_style(self.copy_status, "neutral")
        header.addWidget(self.preview_title_label, 1)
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
        api_group = QGroupBox("Генерация через API (опционально, BYOK)")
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

        # Автообновление превью и переключение режимов
        self.workspace_mode_combo.currentIndexChanged.connect(self._on_workspace_mode_changed)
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

    def _build_pipeline_page(self) -> QWidget:
        """Построить компактную панель 4-шагового пайплайна (U5) для левой колонки."""
        page = QWidget()
        page.setMinimumWidth(0)
        outer = QVBoxLayout(page)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(8)

        group = QGroupBox("Пошаговый мастер (как в IDE, 4 шага)")
        group.setMinimumWidth(0)
        group.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Minimum)
        gl = QVBoxLayout(group)
        gl.setSpacing(8)

        # Навигация по 4 шагам
        nav_row = QHBoxLayout()
        nav_row.setContentsMargins(0, 0, 0, 0)
        nav_row.setSpacing(6)
        self.pipeline_prev_btn = QPushButton("◀")
        self.pipeline_prev_btn.setFixedWidth(34)
        self.pipeline_prev_btn.setToolTip("Предыдущий шаг")
        self.pipeline_prev_btn.clicked.connect(self._on_pipeline_prev_step)

        self.pipeline_step_combo = QComboBox()
        _configure_compact_combo(self.pipeline_step_combo, popup_min_width=310)
        for step_num, title, desc in PIPELINE_STEPS:
            self.pipeline_step_combo.addItem(title, step_num)
            self.pipeline_step_combo.setItemData(
                step_num - 1, desc, Qt.ItemDataRole.ToolTipRole
            )
        self.pipeline_step_combo.currentIndexChanged.connect(self._on_pipeline_step_changed)

        self.pipeline_next_btn = QPushButton("▶")
        self.pipeline_next_btn.setFixedWidth(34)
        self.pipeline_next_btn.setToolTip("Следующий шаг")
        self.pipeline_next_btn.clicked.connect(self._on_pipeline_next_step)

        nav_row.addWidget(self.pipeline_prev_btn)
        nav_row.addWidget(self.pipeline_step_combo, 1)
        nav_row.addWidget(self.pipeline_next_btn)
        gl.addLayout(nav_row)

        self.pipeline_step_desc = QLabel(PIPELINE_STEPS[0][2])
        self.pipeline_step_desc.setObjectName("MutedLabel")
        self.pipeline_step_desc.setWordWrap(True)
        self.pipeline_step_desc.setMinimumWidth(0)
        gl.addWidget(self.pipeline_step_desc)

        self.pipeline_step_stack = _AdaptiveStackedWidget()
        self.pipeline_step_stack.setMinimumWidth(0)
        self.pipeline_step_stack.setSizePolicy(
            QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Maximum
        )
        gl.addWidget(self.pipeline_step_stack)

        # --- Шаг 1: Уточнение требований ---
        s1 = QWidget()
        s1.setMinimumWidth(0)
        s1_l = QVBoxLayout(s1)
        s1_l.setContentsMargins(0, 0, 0, 0)
        s1_l.setSpacing(6)
        s1_hint = QLabel(
            "Шаг 1 запрещает модели сразу писать отчёт и просит задать 5–8 конкретных вопросов "
            "по теме, методичке и исходникам."
        )
        s1_hint.setObjectName("MutedLabel")
        s1_hint.setWordWrap(True)
        s1_hint.setMinimumWidth(0)
        s1_l.addWidget(s1_hint)
        self.pipeline_extra_edit = QPlainTextEdit()
        self.pipeline_extra_edit.setMinimumWidth(0)
        self.pipeline_extra_edit.setMinimumHeight(60)
        self.pipeline_extra_edit.setMaximumHeight(90)
        self.pipeline_extra_edit.setPlaceholderText(
            "Дополнительные акценты или ограничения для вопросов ИИ (необязательно)..."
        )
        self.pipeline_extra_edit.textChanged.connect(self.refresh_preview)
        s1_l.addWidget(self.pipeline_extra_edit)
        self.pipeline_step1_output_edit = QPlainTextEdit()
        self.pipeline_step1_output_edit.setMinimumWidth(0)
        self.pipeline_step1_output_edit.setReadOnly(True)
        self.pipeline_step1_output_edit.setMaximumHeight(110)
        self.pipeline_step1_output_edit.setPlaceholderText(
            "Здесь появятся вопросы от ИИ при запуске через BYOK API..."
        )
        self.pipeline_step1_output_edit.setVisible(False)
        s1_l.addWidget(self.pipeline_step1_output_edit)
        self.pipeline_step_stack.addWidget(s1)

        # --- Шаг 2: Утверждение плана структуры ---
        s2 = QWidget()
        s2.setMinimumWidth(0)
        s2_l = QVBoxLayout(s2)
        s2_l.setContentsMargins(0, 0, 0, 0)
        s2_l.setSpacing(6)
        s2_lbl = QLabel("Ваши ответы на вопросы Шага 1 (необязательно):")
        s2_lbl.setWordWrap(True)
        s2_lbl.setMinimumWidth(0)
        s2_l.addWidget(s2_lbl)
        self.pipeline_answers_edit = QPlainTextEdit()
        self.pipeline_answers_edit.setMinimumWidth(0)
        self.pipeline_answers_edit.setMinimumHeight(85)
        self.pipeline_answers_edit.setMaximumHeight(130)
        self.pipeline_answers_edit.setPlaceholderText(
            "1. Стек: Python 3.12 + SQLite...\n2. Замеры выполнены на 1000 записях..."
        )
        self.pipeline_answers_edit.textChanged.connect(self.refresh_preview)
        s2_l.addWidget(self.pipeline_answers_edit)
        self.pipeline_step_stack.addWidget(s2)

        # --- Шаг 3: Генерация по главам + авто-сводка Handoff ---
        s3 = QWidget()
        s3.setMinimumWidth(0)
        s3_l = QVBoxLayout(s3)
        s3_l.setContentsMargins(0, 0, 0, 0)
        s3_l.setSpacing(6)

        plan_hdr = QHBoxLayout()
        plan_hdr.setContentsMargins(0, 0, 0, 0)
        plan_lbl = QLabel("Утверждённый план (из Шага 2):")
        plan_lbl.setMinimumWidth(0)
        self.pipeline_parse_plan_btn = QPushButton("Взять главы")
        self.pipeline_parse_plan_btn.setToolTip("Обновить выпадающий список глав из утверждённого плана")
        self.pipeline_parse_plan_btn.clicked.connect(self.sync_chapters_from_plan)
        plan_hdr.addWidget(plan_lbl, 1)
        plan_hdr.addWidget(self.pipeline_parse_plan_btn)
        s3_l.addLayout(plan_hdr)

        self.pipeline_plan_edit = QPlainTextEdit()
        self.pipeline_plan_edit.setMinimumWidth(0)
        self.pipeline_plan_edit.setMinimumHeight(72)
        self.pipeline_plan_edit.setMaximumHeight(110)
        self.pipeline_plan_edit.setPlaceholderText(
            "Вставьте план разделов, таблиц/рисунков и меток {#id} из Шага 2..."
        )
        self.pipeline_plan_edit.textChanged.connect(self.refresh_preview)
        s3_l.addWidget(self.pipeline_plan_edit)

        chap_lbl = QLabel("Текущая глава / раздел:")
        chap_lbl.setMinimumWidth(0)
        s3_l.addWidget(chap_lbl)
        self.pipeline_chapter_combo = QComboBox()
        _configure_compact_combo(self.pipeline_chapter_combo, popup_min_width=310)
        self.pipeline_chapter_combo.setEditable(True)
        self.pipeline_chapter_combo.currentTextChanged.connect(self.refresh_preview)
        s3_l.addWidget(self.pipeline_chapter_combo)

        handoff_hdr = QHBoxLayout()
        handoff_hdr.setContentsMargins(0, 0, 0, 0)
        handoff_lbl = QLabel("Авто-сводка Handoff (из вкладки 2):")
        handoff_lbl.setMinimumWidth(0)
        self.pipeline_refresh_handoff_btn = QPushButton("Обновить")
        self.pipeline_refresh_handoff_btn.setToolTip(
            "Пересобрать контекст уже написанных глав, меток {#id}, терминов и объектов из вкладки 2"
        )
        self.pipeline_refresh_handoff_btn.clicked.connect(self.refresh_handoff_preview)
        handoff_hdr.addWidget(handoff_lbl, 1)
        handoff_hdr.addWidget(self.pipeline_refresh_handoff_btn)
        s3_l.addLayout(handoff_hdr)

        self.pipeline_handoff_preview = QPlainTextEdit()
        self.pipeline_handoff_preview.setMinimumWidth(0)
        self.pipeline_handoff_preview.setReadOnly(True)
        self.pipeline_handoff_preview.setMinimumHeight(78)
        self.pipeline_handoff_preview.setMaximumHeight(125)
        s3_l.addWidget(self.pipeline_handoff_preview)

        ins_lbl = QLabel("При получении главы (BYOK или ручная вставка):")
        ins_lbl.setObjectName("MutedLabel")
        ins_lbl.setWordWrap(True)
        ins_lbl.setMinimumWidth(0)
        s3_l.addWidget(ins_lbl)

        self.pipeline_insert_mode_combo = QComboBox()
        _configure_compact_combo(self.pipeline_insert_mode_combo, popup_min_width=290)
        self.pipeline_insert_mode_combo.addItem("Вставить сгенерированную главу в конец редактора", "append")
        self.pipeline_insert_mode_combo.addItem("Заменить совпадающий раздел в редакторе", "replace")
        s3_l.addWidget(self.pipeline_insert_mode_combo)

        self.pipeline_manual_chapter_edit = QPlainTextEdit()
        self.pipeline_manual_chapter_edit.setMinimumWidth(0)
        self.pipeline_manual_chapter_edit.setMinimumHeight(56)
        self.pipeline_manual_chapter_edit.setMaximumHeight(90)
        self.pipeline_manual_chapter_edit.setPlaceholderText(
            "Офлайн-режим: вставьте сюда готовую главу из внешнего чата, чтобы перенести во вкладку 2..."
        )
        s3_l.addWidget(self.pipeline_manual_chapter_edit)

        self.pipeline_apply_chapter_btn = QPushButton("Перенести главу во вкладку 2")
        self.pipeline_apply_chapter_btn.setMinimumWidth(0)
        self.pipeline_apply_chapter_btn.setSizePolicy(
            QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed
        )
        self.pipeline_apply_chapter_btn.clicked.connect(self.apply_manual_pipeline_chapter)
        s3_l.addWidget(self.pipeline_apply_chapter_btn)

        self.pipeline_step_stack.addWidget(s3)

        # --- Шаг 4: Самопроверка по чеклисту линтера ГОСТ ---
        s4 = QWidget()
        s4.setMinimumWidth(0)
        s4_l = QVBoxLayout(s4)
        s4_l.setContentsMargins(0, 0, 0, 0)
        s4_l.setSpacing(6)

        iss_hdr = QHBoxLayout()
        iss_hdr.setContentsMargins(0, 0, 0, 0)
        self.pipeline_issues_badge = QLabel("Замечаний: 0")
        set_badge_style(self.pipeline_issues_badge, "neutral")
        self.pipeline_refresh_issues_btn = QPushButton("Проверить вкладку 2")
        self.pipeline_refresh_issues_btn.clicked.connect(self.refresh_pipeline_issues)
        iss_hdr.addWidget(self.pipeline_issues_badge, 1)
        iss_hdr.addWidget(self.pipeline_refresh_issues_btn)
        s4_l.addLayout(iss_hdr)

        self.pipeline_issues_preview = QPlainTextEdit()
        self.pipeline_issues_preview.setMinimumWidth(0)
        self.pipeline_issues_preview.setReadOnly(True)
        self.pipeline_issues_preview.setMinimumHeight(90)
        self.pipeline_issues_preview.setMaximumHeight(145)
        s4_l.addWidget(self.pipeline_issues_preview)
        self.pipeline_step_stack.addWidget(s4)

        outer.addWidget(group)
        return page

    def _build_starter_page(self) -> QWidget:
        """Построить компактную панель «Мастер старта проекта» (U6)."""
        page = QWidget()
        page.setMinimumWidth(0)
        outer = QVBoxLayout(page)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(8)

        cfg_group = QGroupBox("Мастер старта (ОПД / курсовая / ВКР)")
        cfg_group.setMinimumWidth(0)
        cfg_group.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Minimum)
        cfg_form = QFormLayout(cfg_group)
        cfg_form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
        cfg_form.setHorizontalSpacing(8)
        cfg_form.setVerticalSpacing(6)

        self.starter_stack_edit = QLineEdit()
        self.starter_stack_edit.setMinimumWidth(0)
        self.starter_stack_edit.setPlaceholderText("Python, PySide6, FastAPI, PostgreSQL...")
        self.starter_stack_edit.textChanged.connect(self.refresh_preview)
        cfg_form.addRow("Стек / навыки:", self.starter_stack_edit)

        self.starter_level_combo = QComboBox()
        _configure_compact_combo(self.starter_level_combo, popup_min_width=240)
        for level_id, label in STARTER_LEVELS:
            self.starter_level_combo.addItem(label, level_id)
        self.starter_level_combo.setCurrentIndex(1)  # Средний
        self.starter_level_combo.currentIndexChanged.connect(self.refresh_preview)
        cfg_form.addRow("Сложность:", self.starter_level_combo)

        self.starter_wishes_edit = QPlainTextEdit()
        self.starter_wishes_edit.setMinimumWidth(0)
        self.starter_wishes_edit.setMinimumHeight(56)
        self.starter_wishes_edit.setMaximumHeight(85)
        self.starter_wishes_edit.setPlaceholderText(
            "Пожелания и ограничения: предметная область, сроки, формат защиты..."
        )
        self.starter_wishes_edit.textChanged.connect(self.refresh_preview)
        cfg_form.addRow("Пожелания:", self.starter_wishes_edit)

        outer.addWidget(cfg_group)

        resp_group = QGroupBox("Ответ ИИ и перенос в проект")
        resp_group.setMinimumWidth(0)
        resp_group.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Minimum)
        rl = QVBoxLayout(resp_group)
        rl.setSpacing(6)

        resp_hint = QLabel(
            "Вставьте ответ ИИ из внешнего чата (или сгенерируйте через BYOK справа) и нажмите «Разобрать»:"
        )
        resp_hint.setObjectName("MutedLabel")
        resp_hint.setWordWrap(True)
        resp_hint.setMinimumWidth(0)
        rl.addWidget(resp_hint)

        self.starter_response_edit = QPlainTextEdit()
        self.starter_response_edit.setMinimumWidth(0)
        self.starter_response_edit.setMinimumHeight(92)
        self.starter_response_edit.setMaximumHeight(135)
        self.starter_response_edit.setPlaceholderText(
            "- **Тема:** Разработка ...\n"
            "- **Цель:** ...\n"
            "- **Объект исследования:** ...\n"
            "- **Предмет исследования:** ...\n"
            "- **Задачи:**\n  1. ..."
        )
        rl.addWidget(self.starter_response_edit)

        parse_row = QHBoxLayout()
        parse_row.setContentsMargins(0, 0, 0, 0)
        parse_row.setSpacing(6)
        self.starter_parse_btn = QPushButton("Разобрать ответ")
        self.starter_parse_btn.clicked.connect(self.parse_starter_response_from_ui)
        self.starter_parse_badge = QLabel("Не разобрано")
        set_badge_style(self.starter_parse_badge, "neutral")
        parse_row.addWidget(self.starter_parse_btn)
        parse_row.addWidget(self.starter_parse_badge, 1)
        rl.addLayout(parse_row)

        self.starter_parsed_preview = QPlainTextEdit()
        self.starter_parsed_preview.setMinimumWidth(0)
        self.starter_parsed_preview.setReadOnly(True)
        self.starter_parsed_preview.setMinimumHeight(78)
        self.starter_parsed_preview.setMaximumHeight(115)
        self.starter_parsed_preview.setPlaceholderText(
            "Здесь отобразятся распознанные Тема, Цель, Объект, Предмет и Задачи."
        )
        rl.addWidget(self.starter_parsed_preview)

        self.starter_insert_intro_check = QCheckBox(
            "Также добавить цель/задачи/объект/предмет в ВВЕДЕНИЕ (вкладка 2)"
        )
        self.starter_insert_intro_check.setMinimumWidth(0)
        self.starter_insert_intro_check.setSizePolicy(
            QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed
        )
        self.starter_insert_intro_check.setChecked(True)
        rl.addWidget(self.starter_insert_intro_check)

        self.starter_apply_btn = QPushButton("Перенести в проект (Вкладка 1 / Введение)")
        self.starter_apply_btn.setProperty("variant", "primary")
        self.starter_apply_btn.setMinimumWidth(0)
        self.starter_apply_btn.setSizePolicy(
            QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed
        )
        self.starter_apply_btn.setEnabled(False)
        self.starter_apply_btn.clicked.connect(self.apply_starter_to_project)
        rl.addWidget(self.starter_apply_btn)

        outer.addWidget(resp_group)
        return page

    # ------------------------------------------------------------------
    # Тема и переключение режимов вкладки
    # ------------------------------------------------------------------

    def _build_presentation_page(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)

        grp = QGroupBox("Презентация ГУАП (.pptx) — 2 режима")
        g_lay = QVBoxLayout(grp)
        g_lay.setSpacing(6)

        p_form = QFormLayout()
        p_form.setSpacing(6)
        self.pres_prompt_mode_combo = QComboBox()
        _configure_compact_combo(self.pres_prompt_mode_combo, popup_min_width=290)
        self.pres_prompt_mode_combo.addItem("По текущему отчёту", "from_report")
        self.pres_prompt_mode_combo.addItem("С нуля (по теме и тезисам)", "from_scratch")
        p_form.addRow("Режим:", self.pres_prompt_mode_combo)

        row_opt = QHBoxLayout()
        row_opt.setSpacing(8)
        self.pres_slides_spin = QSpinBox()
        self.pres_slides_spin.setRange(8, 14)
        self.pres_slides_spin.setValue(11)
        self.pres_slides_lang_combo = QComboBox()
        self.pres_slides_lang_combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToContents)
        self.pres_slides_lang_combo.addItem("RU (ГУАП)", "ru")
        self.pres_slides_lang_combo.addItem("EN (SUAI)", "en")
        row_opt.addWidget(self.pres_slides_spin)
        row_opt.addWidget(QLabel("Язык:"))
        row_opt.addWidget(self.pres_slides_lang_combo)
        row_opt.addStretch(1)
        p_form.addRow("Слайдов:", row_opt)

        self.pres_audience_label = QLabel("Аудитория / защита:")
        self.pres_audience_edit = QLineEdit()
        self.pres_audience_edit.setPlaceholderText("Например: комиссия кафедры, защита ЛР/КР/ВКР")
        p_form.addRow(self.pres_audience_label, self.pres_audience_edit)
        self._pres_form = p_form
        g_lay.addLayout(p_form)

        hint = QLabel(
            "Скопируйте промт во внешний ИИ-чат или нажмите «Сгенерировать слайды через ИИ». "
            "Ответ вставляется сюда в Markdown-формате слайдов (разделитель '---')."
        )
        hint.setObjectName("MutedLabel")
        hint.setWordWrap(True)
        g_lay.addWidget(hint)

        self.pres_response_edit = QPlainTextEdit()
        self.pres_response_edit.setMinimumHeight(88)
        self.pres_response_edit.setPlaceholderText(
            "Вставьте сюда ответ ИИ в формате слайдов (# Заголовок / Макет: ... / ---)..."
        )
        g_lay.addWidget(self.pres_response_edit, 1)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(6)
        self.apply_pres_slides_btn = QPushButton("Загрузить ответ ИИ в слайды")
        self.apply_pres_slides_btn.setProperty("variant", "primary")
        self.apply_pres_slides_btn.clicked.connect(self.apply_presentation_response_to_slides)
        btn_row.addWidget(self.apply_pres_slides_btn)
        btn_row.addStretch(1)
        g_lay.addLayout(btn_row)

        layout.addWidget(grp)

        self.pres_prompt_mode_combo.currentIndexChanged.connect(self._on_pres_prompt_mode_changed)
        self.pres_slides_spin.valueChanged.connect(self.refresh_preview)
        self.pres_slides_lang_combo.currentIndexChanged.connect(self.refresh_preview)
        self.pres_audience_edit.textChanged.connect(self.refresh_preview)
        return page

    def _on_pres_prompt_mode_changed(self) -> None:
        self._apply_workspace_mode_visibility()
        self.refresh_preview()

    def apply_presentation_response_to_slides(self) -> bool:
        raw = self.pres_response_edit.toPlainText().strip()
        if not raw:
            QMessageBox.information(
                self,
                "Презентация (.pptx)",
                "Сначала вставьте ответ ИИ в поле выше (или выполните генерацию через API).",
            )
            return False
        self.presentation_slides_apply_requested.emit(raw)
        return True

    def refresh_theme(self) -> None:
        """Обновить динамические цвета/бейджи при переключении тёмной и светлой темы."""
        c = theme_colors()
        self.preview_title_label.setStyleSheet(f"font-weight: 600; color: {c['text_strong']};")
        self._update_mode_badge()
        self._refresh_ai_status()
        self._refresh_sources_summary()
        set_badge_style(self.copy_status, "neutral")
        if self._last_starter_result.has_core_fields:
            set_badge_style(self.starter_parse_badge, "ok")
        else:
            set_badge_style(self.starter_parse_badge, "neutral")
        self._refresh_pipeline_issues_badge_style()

    def workspace_mode(self) -> str:
        return str(self.workspace_mode_combo.currentData() or "standard")

    def set_workspace_mode(self, mode: str) -> None:
        idx = self.workspace_mode_combo.findData(mode)
        if idx < 0:
            idx = 0
        if self.workspace_mode_combo.currentIndex() != idx:
            self.workspace_mode_combo.blockSignals(True)
            self.workspace_mode_combo.setCurrentIndex(idx)
            self.workspace_mode_combo.blockSignals(False)
        self._apply_workspace_mode_visibility()
        self.refresh_preview()

    def _on_workspace_mode_changed(self) -> None:
        self._apply_workspace_mode_visibility()
        self.refresh_preview()

    def _apply_workspace_mode_visibility(self) -> None:
        mode = self.workspace_mode()
        spec = get_doc_type_spec(self._doc_type)
        is_project = spec.prompt_mode == "project"
        is_academic_express = spec.id in ("control_work", "essay")

        is_standard = mode == "standard"
        is_pipeline = mode == "pipeline"
        is_starter = mode == "starter"
        is_presentation = mode == "presentation"

        stack_idx = 0 if is_standard else (1 if is_pipeline else (2 if is_starter else 3))
        self.mode_stack.setCurrentIndex(stack_idx)
        self.mode_stack.updateGeometry()

        if is_presentation and hasattr(self, "_pres_form"):
            is_scratch = str(self.pres_prompt_mode_combo.currentData() or "from_report") == "from_scratch"
            self._pres_form.setRowVisible(self.pres_audience_edit, is_scratch)
            self.pres_audience_label.setVisible(is_scratch)
            self.pres_audience_edit.setVisible(is_scratch)

        # Поля, специфичные для стандартного режима
        self._params_form.setRowVisible(self.project_submode_combo, is_standard and is_project)
        self._params_form.setRowVisible(self.target_section_combo, is_standard and is_project)
        self.project_submode_label.setVisible(is_standard and is_project)
        self.project_submode_combo.setVisible(is_standard and is_project)
        self.target_section_label.setVisible(is_standard and is_project)
        self.target_section_combo.setVisible(is_standard and is_project)
        self.project_context_group.setVisible(is_standard and is_project)
        self.append_to_editor_check.setVisible(is_standard and is_project)

        self._params_form.setRowVisible(
            self.include_code_screenshots_check, is_standard and is_academic_express
        )
        self.include_code_screenshots_check.setVisible(is_standard and is_academic_express)

        # Поля, скрываемые в Мастере старта (U6) и режиме презентаций для компактности
        show_work_num = (not is_starter) and (not is_presentation) and spec.show_work_number
        self._params_form.setRowVisible(self.type_row_widget, show_work_num)
        self.type_row_label.setVisible(show_work_num)
        self.type_row_widget.setVisible(show_work_num)

        self._params_form.setRowVisible(self.topic_edit, not is_starter)
        self.topic_label.setVisible(not is_starter)
        self.topic_edit.setVisible(not is_starter)

        self._params_form.setRowVisible(self.variant_edit, (not is_starter) and (not is_presentation))
        self.variant_label.setVisible((not is_starter) and (not is_presentation))
        self.variant_edit.setVisible((not is_starter) and (not is_presentation))

        self._params_form.setRowVisible(self.include_refs_check, is_standard)
        self.include_refs_check.setVisible(is_standard)

        self._params_form.setRowVisible(self.include_diagrams_check, (not is_starter) and (not is_presentation))
        self.include_diagrams_check.setVisible((not is_starter) and (not is_presentation))

        self.req_group.setVisible(not is_starter)

        if is_pipeline:
            self._sync_pipeline_step_ui()
            self.generate_ai_btn.setText("Выполнить шаг через ИИ")
        elif is_starter:
            self.generate_ai_btn.setText("Подобрать тему и паспорт через ИИ")
        elif is_presentation:
            self.generate_ai_btn.setText("Сгенерировать слайды через ИИ")
        else:
            self.generate_ai_btn.setText("Сгенерировать черновик через ИИ")

        self._update_mode_badge()
        self.left_panel.updateGeometry()

    # ------------------------------------------------------------------
    # Управление шагами U5 (Пошаговый мастер)
    # ------------------------------------------------------------------

    def pipeline_step(self) -> int:
        return int(self.pipeline_step_combo.currentData() or 1)

    def set_pipeline_step(self, step: int) -> None:
        clamped = max(1, min(4, int(step)))
        idx = self.pipeline_step_combo.findData(clamped)
        if idx >= 0 and self.pipeline_step_combo.currentIndex() != idx:
            self.pipeline_step_combo.blockSignals(True)
            self.pipeline_step_combo.setCurrentIndex(idx)
            self.pipeline_step_combo.blockSignals(False)
        self._sync_pipeline_step_ui()
        self.refresh_preview()

    def _on_pipeline_prev_step(self) -> None:
        self.set_pipeline_step(self.pipeline_step() - 1)

    def _on_pipeline_next_step(self) -> None:
        self.set_pipeline_step(self.pipeline_step() + 1)

    def _on_pipeline_step_changed(self) -> None:
        self._sync_pipeline_step_ui()
        self.refresh_preview()

    def _sync_pipeline_step_ui(self) -> None:
        step = self.pipeline_step()
        self.pipeline_step_stack.setCurrentIndex(step - 1)
        self.pipeline_step_stack.updateGeometry()
        self.pipeline_prev_btn.setEnabled(step > 1)
        self.pipeline_next_btn.setEnabled(step < 4)
        self.pipeline_step_desc.setText(PIPELINE_STEPS[step - 1][2])
        if step == 3:
            self.refresh_handoff_preview(refresh_prompt=False)
        elif step == 4:
            self.refresh_pipeline_issues(refresh_prompt=False)
        self._update_mode_badge()

    def _get_current_report_markdown(self) -> str:
        if self._report_text_provider is not None:
            return self._report_text_provider() or ""
        return ""

    def _get_current_profile_name(self) -> str:
        if self._profile_name_provider is not None:
            return self._profile_name_provider() or ""
        return ""

    def _get_current_report_options(self) -> ReportOptions | None:
        if self._report_options_provider is not None:
            return self._report_options_provider()
        return None

    def sync_chapters_from_plan(self) -> list[str]:
        """Извлечь главы из утверждённого плана Шага 2 и обновить комбобокс Шага 3."""
        chapters = extract_chapters_from_plan(self.pipeline_plan_edit.toPlainText())
        if not chapters:
            spec = get_doc_type_spec(self._doc_type)
            chapters = list(spec.prompt_sections) or ["Введение", "Глава 1", "Заключение"]
        prev = self.pipeline_chapter_combo.currentText().strip()
        self.pipeline_chapter_combo.blockSignals(True)
        self.pipeline_chapter_combo.clear()
        for ch in chapters:
            self.pipeline_chapter_combo.addItem(ch)
        if prev in chapters:
            self.pipeline_chapter_combo.setCurrentText(prev)
        self.pipeline_chapter_combo.blockSignals(False)
        self.refresh_preview()
        return chapters

    def refresh_handoff_preview(self, *, refresh_prompt: bool = True) -> str:
        """Обновить авто-сводку Handoff из редактора вкладки 2."""
        summary = extract_handoff_summary(self._get_current_report_markdown())
        text = summary.to_prompt_text()
        self.pipeline_handoff_preview.setPlainText(text)
        if refresh_prompt:
            self.refresh_preview()
        return text

    def _refresh_pipeline_issues_badge_style(self) -> None:
        txt = self.pipeline_issues_badge.text()
        if "0" in txt and "Замечаний: 0" in txt:
            set_badge_style(self.pipeline_issues_badge, "ok")
        elif txt.startswith("Замечаний:"):
            set_badge_style(self.pipeline_issues_badge, "warning")
        else:
            set_badge_style(self.pipeline_issues_badge, "neutral")

    def refresh_pipeline_issues(self, *, refresh_prompt: bool = True) -> int:
        """Собрать замечания линтера/валидатора по тексту вкладки 2 для Шага 4."""
        summary = collect_pipeline_issues(
            self._get_current_report_markdown(),
            doc_type=self._doc_type,
            options=self._get_current_report_options(),
        )
        self.pipeline_issues_preview.setPlainText(summary.to_prompt_text())
        self.pipeline_issues_badge.setText(f"Замечаний: {summary.total_count}")
        self._refresh_pipeline_issues_badge_style()
        if refresh_prompt:
            self.refresh_preview()
        return summary.total_count

    def apply_manual_pipeline_chapter(self) -> bool:
        """Перенести вставленную вручную главу Шага 3 во вкладку 2 (добавить или заменить)."""
        md = self.pipeline_manual_chapter_edit.toPlainText().strip()
        if not md:
            set_badge_style(self.copy_status, "warning", "Поле главы пусто")
            return False
        mode = str(self.pipeline_insert_mode_combo.currentData() or "append")
        if mode == "replace":
            self.draft_replace_section_requested.emit(md, list(self._attached_sources))
        else:
            self.draft_append_requested.emit(md, list(self._attached_sources))
        set_badge_style(self.copy_status, "ok", "Глава перенесена во вкладку 2 ✓")
        return True

    def get_pipeline_params(self) -> PipelineParams:
        return PipelineParams(
            prompt_params=self.get_params(),
            profile_name=self._get_current_profile_name(),
            step1_answers=self.pipeline_answers_edit.toPlainText(),
            approved_plan=self.pipeline_plan_edit.toPlainText(),
            target_chapter=self.pipeline_chapter_combo.currentText().strip(),
            extra_instructions=self.pipeline_extra_edit.toPlainText(),
        )

    # ------------------------------------------------------------------
    # Управление U6 (Мастер старта проекта)
    # ------------------------------------------------------------------

    def get_starter_params(self) -> ProjectStarterParams:
        return ProjectStarterParams(
            doc_type=self._doc_type,
            discipline=self.discipline_edit.text().strip(),
            stack_and_skills=self.starter_stack_edit.text().strip(),
            difficulty_level=str(self.starter_level_combo.currentData() or "medium"),
            wishes=self.starter_wishes_edit.toPlainText().strip(),
        )

    def parse_starter_response_from_ui(self) -> ProjectStarterResult:
        """Разобрать текст из поля ответа ИИ (U6) и обновить карточку превью."""
        raw = self.starter_response_edit.toPlainText()
        parsed = parse_project_starter_response(raw)
        self._last_starter_result = parsed

        lines: list[str] = []
        if parsed.topic:
            lines.append(f"Тема: {parsed.topic}")
        if parsed.goal:
            lines.append(f"Цель: {parsed.goal}")
        if parsed.research_object:
            lines.append(f"Объект: {parsed.research_object}")
        if parsed.research_subject:
            lines.append(f"Предмет: {parsed.research_subject}")
        if parsed.tasks:
            lines.append("Задачи:")
            for idx, task in enumerate(parsed.tasks, 1):
                lines.append(f"  {idx}. {task}")

        self.starter_parsed_preview.setPlainText("\n".join(lines))
        ok = parsed.has_core_fields
        self.starter_apply_btn.setEnabled(ok)
        if ok:
            set_badge_style(
                self.starter_parse_badge,
                "ok",
                f"Распознано (задач: {len(parsed.tasks)})",
            )
        else:
            set_badge_style(self.starter_parse_badge, "warning", "Поля не найдены")
        return parsed

    def apply_starter_to_project(self) -> bool:
        """Перенести распознанные поля U6 на вкладку 1 и (опционально) в ВВЕДЕНИЕ вкладки 2."""
        if not self._last_starter_result.has_core_fields:
            self.parse_starter_response_from_ui()
        if not self._last_starter_result.has_core_fields:
            return False
        if self._last_starter_result.topic:
            self.topic_edit.setText(self._last_starter_result.topic)
        self.starter_apply_requested.emit(
            self._last_starter_result,
            self.discipline_edit.text().strip(),
            self.starter_insert_intro_check.isChecked(),
        )
        set_badge_style(self.copy_status, "ok", "Перенесено в проект ✓")
        return True

    # ------------------------------------------------------------------
    # Параметры и превью промта (совместимость со всеми тестами v2.0.x)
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
        is_academic_express = spec.id in ("control_work", "essay")

        # Дублирующий комбобокс скрыт визуально; синхронизируется из верхнего doc_type
        self.work_type_combo.setVisible(False)
        if spec.id == "lab":
            self._set_work_type_silent("ЛАБОРАТОРНОЙ")
        elif spec.id == "practice_work":
            self._set_work_type_silent("ПРАКТИЧЕСКОЙ")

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
        else:
            self.append_to_editor_check.setChecked(False)

        # Обновляем дефолтные главы для Шага 3 пайплайна, если пользователь ещё не вводил свой план
        if not self.pipeline_plan_edit.toPlainText().strip():
            default_chapters = (
                list(spec.prompt_sections)
                if spec.prompt_sections
                else ["Введение", "1 Цель и постановка задачи", "2 Ход работы", "Выводы"]
            )
            self.pipeline_chapter_combo.blockSignals(True)
            self.pipeline_chapter_combo.clear()
            for ch in default_chapters:
                self.pipeline_chapter_combo.addItem(ch)
            self.pipeline_chapter_combo.blockSignals(False)

        if spec.output_format == "pptx" and self.workspace_mode() != "presentation":
            self.set_workspace_mode("presentation")
            return

        self._apply_workspace_mode_visibility()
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
        mode = self.workspace_mode()
        if mode == "pipeline":
            step = self.pipeline_step()
            set_badge_style(
                self.mode_badge_label,
                "ok",
                f"Пошаговый мастер · Шаг {step}/4 ({spec.short_name})",
            )
        elif mode == "starter":
            set_badge_style(
                self.mode_badge_label,
                "ok",
                f"Мастер старта проекта ({spec.short_name})",
            )
        elif mode == "presentation":
            pres_mode_lbl = (
                "С нуля"
                if hasattr(self, "pres_prompt_mode_combo")
                and str(self.pres_prompt_mode_combo.currentData() or "from_report") == "from_scratch"
                else "По отчёту"
            )
            set_badge_style(
                self.mode_badge_label,
                "ok",
                f"Презентация ГУАП (.pptx) · {pres_mode_lbl}",
            )
        elif spec.prompt_mode == "project":
            sub = str(self.project_submode_combo.currentData() or "chapter")
            if sub == "ide_agent":
                set_badge_style(
                    self.mode_badge_label, "ok", f"Проектный / IDE-агент ({spec.short_name})"
                )
            else:
                set_badge_style(
                    self.mode_badge_label, "ok", f"Проектный / По главам ({spec.short_name})"
                )
        else:
            is_classic_lab = spec.id in ("lab", "practice_work")
            mode_title = (
                f"Экспресс — {spec.name}"
                if not is_classic_lab
                else "Экспресс (1-шаговый промт)"
            )
            set_badge_style(self.mode_badge_label, "neutral", f"Режим: {mode_title}")
        self._sync_abstract_context_button()

    def _sync_abstract_context_button(self) -> None:
        spec = get_doc_type_spec(self._doc_type)
        sec_low = self.target_section_combo.currentText().strip().lower()
        show = (
            self.workspace_mode() == "standard"
            and spec.prompt_mode == "project"
            and ("реферат" in sec_low)
        )
        self.pull_abstract_context_btn.setVisible(show)

    def pull_context_from_report(self) -> str:
        """Вызвать чистую core-функцию извлечения контекста из текущего текста отчёта."""
        raw_md = self._get_current_report_markdown()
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
        mode = self.workspace_mode()
        if mode == "pipeline":
            step = self.pipeline_step()
            prompt = build_pipeline_step_prompt(
                step,
                self.get_pipeline_params(),
                markdown_text=self._get_current_report_markdown(),
                options=self._get_current_report_options(),
            )
        elif mode == "starter":
            prompt = build_project_starter_prompt(self.get_starter_params())
        elif mode == "presentation":
            pres_mode = str(self.pres_prompt_mode_combo.currentData() or "from_report")
            assets = self._assets_provider() if self._assets_provider is not None else None
            prompt = build_presentation_prompt(
                mode=pres_mode,
                topic=self.topic_edit.text().strip(),
                discipline=self.discipline_edit.text().strip(),
                report_markdown=self._get_current_report_markdown() if pres_mode == "from_report" else "",
                assets=assets if pres_mode == "from_report" else None,
                target_slides=self.pres_slides_spin.value(),
                language=str(self.pres_slides_lang_combo.currentData() or "ru"),
                audience=self.pres_audience_edit.text().strip(),
                requirements=self.requirements_edit.toPlainText().strip(),
            )
        else:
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
    # Опциональная генерация через API (BYOK)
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
        mode = self.workspace_mode()

        if mode == "starter":
            base_msg = "Предложи темы, формулировки (Тема, Цель, Объект, Предмет, Задачи) и план строго в указанной структуре."
        elif mode == "presentation":
            base_msg = "Сформируй презентацию ГУАП строго в Markdown-формате слайдов с разделителем '---' и заметками докладчика."
        elif mode == "pipeline":
            step = self.pipeline_step()
            if step == 1:
                base_msg = "Задай 5–8 конкретных уточняющих вопросов. НЕ пиши сейчас текст отчёта."
            elif step == 2:
                base_msg = "Составь детальный план структуры документа с метками {#id} без написания полного текста глав."
            elif step == 3:
                base_msg = "Напиши указанную целевую главу в Markdown строго по плану и контексту Handoff."
            else:
                current_md = self._get_current_report_markdown().strip()
                base_msg = (
                    "Выполни точечную вычитку и исправь перечисленные замечания ГОСТ без порчи слотов и меток.\n\n"
                    f"ТЕКУЩИЙ ТЕКСТ ОТЧЁТА:\n{current_md}"
                    if current_md
                    else "Проведи контрольную проверку и выдай рекомендации по улучшению."
                )
        else:
            base_msg = "Сгенерируй готовый отчёт в формате Markdown строго по требованиям выше."

        if not self._attached_sources:
            return system_prompt, base_msg

        formatted = format_source_files_for_prompt(
            self._attached_sources,
            max_chars=DEFAULT_SOURCE_MAX_CHARS,
            truncate=truncate_sources,
        )
        user_message = (
            f"{base_msg}\n"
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

        self._last_generation_context = (
            self.workspace_mode(),
            self.pipeline_step() if self.workspace_mode() == "pipeline" else 0,
        )
        system_prompt, user_message = self.build_api_messages(
            truncate_sources=truncate_sources
        )

        self._cancel_event = threading.Event()
        self._set_generating_state(True)
        self.ai_status_label.setText(f"Запрос к {self._ai_config.model}...")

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
        self.ai_status_label.setText(f"Ответ получен ({result.model}{tokens_info}).")

        gen_mode, gen_step = self._last_generation_context
        if gen_mode == "starter":
            self.starter_response_edit.setPlainText(result.markdown)
            self.parse_starter_response_from_ui()
            return

        if gen_mode == "presentation":
            self.pres_response_edit.setPlainText(result.markdown)
            return

        if gen_mode == "pipeline":
            if gen_step == 1:
                self.pipeline_step1_output_edit.setVisible(True)
                self.pipeline_step1_output_edit.setPlainText(result.markdown)
                self.pipeline_step_stack.updateGeometry()
                return
            if gen_step == 2:
                self.pipeline_plan_edit.setPlainText(result.markdown)
                self.sync_chapters_from_plan()
                self.set_pipeline_step(3)
                return
            if gen_step == 3:
                self.pipeline_manual_chapter_edit.setPlainText(result.markdown)
                ins_mode = str(self.pipeline_insert_mode_combo.currentData() or "append")
                if ins_mode == "replace":
                    self.draft_replace_section_requested.emit(
                        result.markdown, list(self._attached_sources)
                    )
                else:
                    self.draft_append_requested.emit(
                        result.markdown, list(self._attached_sources)
                    )
                return
            # Шаг 4 — обновлённый вычитанный текст
            self.draft_generated.emit(result.markdown, list(self._attached_sources))
            return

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
