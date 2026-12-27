"""Главное окно приложения GostGUAP Report."""

from __future__ import annotations

from dataclasses import dataclass, field
import os
from pathlib import Path
import shutil
import sys
import tempfile
import threading
from typing import Mapping, Sequence

from PySide6.QtCore import Qt, QThread, QTimer, QUrl, Signal
from PySide6.QtGui import (
    QAction,
    QActionGroup,
    QCloseEvent,
    QColor,
    QDesktopServices,
    QDragEnterEvent,
    QDropEvent,
    QFont,
    QIcon,
    QKeySequence,
    QPainter,
    QPixmap,
    QShortcut,
    QTextCursor,
    QTextFormat,
)
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QProgressDialog,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QSplitter,
    QSystemTrayIcon,
    QTabWidget,
    QTextBrowser,
    QTextEdit,
    QToolButton,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.ai_client import AICancelledError, AIConfig, AIConfigStore, sanitize_secret
from core.inline_ai import (
    INLINE_AI_ACTIONS,
    InlinePromptSpec,
    build_inline_prompt,
    run_inline_ai_action,
)
from core.blank_generator import export_companion_blanks
from core.cross_refs import get_block_anchor_id
from core.doc_types import (
    get_doc_type_spec,
    is_presentation_doc_type,
    list_doc_types,
    parse_extra_meta,
    suggest_output_filename,
)
from core.docx_builder import ReportBuildError, VkrBundleResult, build_report, export_vkr_bundle
from core.linter import (
    LintIssue,
    apply_safe_typography_fixes,
    lint_markdown_report,
)
from core.mermaid_renderer import DEFAULT_MERMAID_CACHE_DIR
from core.models import (
    TABLE_CONTINUATION_ALIGNS,
    BlockType,
    ProjectDraft,
    ReportDocument,
    ReportOptions,
    TitleData,
)
from core.office_backend import (
    OfficeBackendStatus,
    PostprocessResult,
    detect_office_backend,
    postprocess_docx,
)
from core.parser import ParseResult, parse_markdown
from core.paths import get_asset_path, get_data_path
from core.session_store import (
    DEFAULT_AUTOSAVE_DIR,
    DEFAULT_RECENT_PROJECTS_PATH,
    DEFAULT_UI_SETTINGS_PATH,
    LEGACY_AUTOSAVE_PATH,
    AutosaveManager,
    add_recent_project,
    clear_recent_projects,
    load_recent_projects,
    load_ui_settings,
    save_ui_settings,
)
from core.pdf_preview import (
    PdfPreviewRenderer,
    cleanup_preview_path,
    create_preview_temp_dir,
    is_pymupdf_available,
)
from core.presets import DEFAULT_PRESETS_PATH, PresetsStore, load_presets
from core.profiles import ProfileManager
from core.project_io import (
    LEGACY_FORMAT_VERSION,
    PROJECT_EXTENSION,
    cleanup_temp_dir,
    load_project_bundle,
    save_project_bundle,
)
from core.validator import IssueLevel, ValidationIssue, has_errors, validate_report
from core.version import APP_NAME, APP_VERSION
from core.docx_importer import DocxImportResult
from core.doc_stats import compute_doc_stats
from core.ipynb_importer import (
    DEFAULT_IMPORTED_IMAGES_DIR,
    IpynbImportOptions,
    import_ipynb_file,
)
from core.live_preview import render_preview_html
from core.project_starter import ProjectStarterResult, merge_starter_into_markdown
from core.prompt_pipeline import replace_section_in_markdown
from core.snapshots import ProjectSnapshot
from core.spellcheck import DEFAULT_USER_DICT_PATH, add_to_user_dict, load_user_dict
from core.table_markdown import find_table_at_line
from ui.ai_diff_dialog import AIDiffDialog, AIOfflinePromptDialog
from ui.ai_settings_dialog import AISettingsDialog
from ui.command_palette import CommandPaletteDialog, PaletteCommand
from ui.diagram_dialog import DiagramGeneratorDialog
from ui.formula_dialog import FormulaDialog
from ui.normcontrol_dialog import NormControlDialog
from ui.presentation_dialog import PresentationWizardDialog
from ui.semester_batch_dialog import SemesterBatchDialog
from ui.snapshots_dialog import SnapshotsDialog
from ui.spell_highlighter import SpellSyntaxHighlighter
from ui.submission_dialog import SubmissionPackDialog
from ui.table_editor_dialog import TableEditorDialog
from core.updater import GITHUB_REPO_URL, UpdateCheckResult, check_for_updates
from ui.assets_panel import IMPORTED_TABLES_DIR, AssetsPanel
from ui.bibliography_dialog import BibliographyDialog
from ui.cheatsheet_dialog import GostCheatsheetDialog
from ui.docx_import_dialog import DocxImportDialog
from ui.experiment_wizard_dialog import ExperimentWizardDialog
from ui.pdf_extractor_dialog import PdfExtractorDialog
from ui.pdf_preview_widget import PdfPreviewPanel
from ui.profile_editor_dialog import ProfileEditorDialog
from ui.prompt_tab import PromptTab
from ui.theme import (
    apply_theme,
    get_current_theme,
    set_badge_style,
    theme_colors,
)
from ui.title_dialog import TitleStandaloneWindow
from ui.title_widget import ReportOptionsWidget, TitleFormWidget

_AUTOSAVE_INTERVAL_MS = 60_000
_DEFAULT_AUTOSAVE_PATH = DEFAULT_AUTOSAVE_DIR / "draft.gostrep"
_DROP_IMAGE_EXTS = frozenset({".png", ".jpg", ".jpeg", ".bmp", ".webp"})
_DROP_TABLE_EXTS = frozenset({".xlsx", ".csv"})
_DROP_CODE_EXTS = frozenset(
    {".py", ".cpp", ".c", ".h", ".hpp", ".cs", ".js", ".ts", ".java", ".txt", ".json"}
)
_DROP_SUPPORTED_EXTS = (
    frozenset({PROJECT_EXTENSION, ".pdf", ".docx"})
    | _DROP_IMAGE_EXTS
    | _DROP_TABLE_EXTS
    | _DROP_CODE_EXTS
)


def load_app_icon() -> QIcon:
    """Загрузить фирменную иконку приложения из ``assets/icons/`` с резервным рендером."""
    ico_path = get_asset_path("icons", "app_icon.ico")
    if ico_path.is_file():
        icon = QIcon(str(ico_path))
        if not icon.isNull() and icon.availableSizes():
            return icon

    svg_path = get_asset_path("icons", "app_icon.svg")
    if svg_path.is_file():
        icon = QIcon(str(svg_path))
        if not icon.isNull():
            return icon

    pix = QPixmap(32, 32)
    pix.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pix)
    try:
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor("#005AAA"))
        painter.drawRoundedRect(2, 2, 28, 28, 6, 6)
        painter.setPen(QColor("#FFFFFF"))
        font = QFont("Segoe UI", 15, QFont.Weight.Bold)
        painter.setFont(font)
        painter.drawText(pix.rect(), Qt.AlignmentFlag.AlignCenter, "G")
    finally:
        painter.end()
    return QIcon(pix)


_create_app_icon = load_app_icon


@dataclass
class BuildWorkerResult:
    """Результат фоновой сборки DOCX, постобработки и рендера миниатюр PDF."""

    docx_path: Path
    pdf_path: Path | None = None
    preview_dir: Path | None = None
    thumbnails: list[bytes] = field(default_factory=list)
    postprocess: PostprocessResult | None = None
    preview_warning: str = ""
    used_external_engine: bool = False
    companion_paths: list[Path] = field(default_factory=list)


class UpdateCheckWorker(QThread):
    """Фоновый поток для неблокирующей проверки обновлений через GitHub API."""

    finished_check = Signal(object)

    def __init__(self, current_version: str = APP_VERSION, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._current_version = current_version

    def run(self) -> None:  # noqa: D102
        result = check_for_updates(current_version=self._current_version)
        self.finished_check.emit(result)


class BuildReportWorker(QThread):
    """Фоновая сборка .docx, опциональная постобработка и рендер миниатюр PDF."""

    progress_text = Signal(str)
    finished_ok = Signal(object)
    failed = Signal(str)

    def __init__(
        self,
        report: ReportDocument,
        output_path: Path,
        assets: Mapping[str, Sequence[str]],
        base_dir: Path | None = None,
        office_status: OfficeBackendStatus | None = None,
        use_word_postprocess: bool = False,
        show_pdf_preview: bool = False,
        extra_mermaid_cache_dirs: Sequence[Path] = (),
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._report = report
        self._output_path = output_path
        self._assets = {k: list(v) for k, v in assets.items()}
        self._base_dir = base_dir
        self._office_status = office_status or OfficeBackendStatus()
        self._use_word_postprocess = use_word_postprocess
        self._show_pdf_preview = show_pdf_preview
        self._extra_mermaid_cache_dirs = list(extra_mermaid_cache_dirs)

    def run(self) -> None:
        preview_dir: Path | None = None
        try:
            self.progress_text.emit("Сборка документа .docx...")
            out = build_report(
                self._report,
                self._output_path,
                assets=self._assets,
                base_dir=self._base_dir,
                extra_mermaid_cache_dirs=self._extra_mermaid_cache_dirs,
            )
            companion_paths = export_companion_blanks(
                self._report.doc_type,
                self._report.title,
                self._report.extra_meta,
                out,
            )

            need_word = self._use_word_postprocess and self._office_status.word_available
            need_pdf = self._show_pdf_preview and self._office_status.pdf_available

            postprocess: PostprocessResult | None = None
            pdf_path: Path | None = None
            thumbnails: list[bytes] = []
            preview_warning = ""

            if need_word or need_pdf:
                if need_pdf:
                    preview_dir = create_preview_temp_dir()
                postprocess = postprocess_docx(
                    out,
                    self._report.options,
                    backend_status=self._office_status,
                    use_word_postprocess=need_word,
                    export_pdf=need_pdf,
                    pdf_output_dir=preview_dir,
                    status_callback=self.progress_text.emit,
                )
                pdf_path = postprocess.pdf_path

            if pdf_path is not None and pdf_path.is_file():
                if self._show_pdf_preview:
                    if is_pymupdf_available():
                        self.progress_text.emit("Рендеринг миниатюр страниц PDF...")
                        try:
                            with PdfPreviewRenderer(pdf_path) as renderer:
                                thumbnails = renderer.render_thumbnails()
                        except Exception as exc:  # noqa: BLE001
                            preview_warning = (
                                f"PDF сформирован, но не удалось отрендерить миниатюры: {exc}"
                            )
                    else:
                        preview_warning = (
                            "PDF сформирован, но пакет PyMuPDF не установлен — "
                            "миниатюры недоступны (файл можно сохранить кнопкой «Сохранить PDF...»)."
                        )
            elif preview_dir is not None:
                cleanup_preview_path(preview_dir)
                preview_dir = None

            self.finished_ok.emit(
                BuildWorkerResult(
                    docx_path=out,
                    pdf_path=pdf_path,
                    preview_dir=preview_dir,
                    thumbnails=thumbnails,
                    postprocess=postprocess,
                    preview_warning=preview_warning,
                    used_external_engine=bool(need_word or need_pdf),
                    companion_paths=companion_paths,
                )
            )
        except (ReportBuildError, OSError, ValueError) as exc:
            cleanup_preview_path(preview_dir)
            self.failed.emit(str(exc))
        except Exception as exc:  # noqa: BLE001
            cleanup_preview_path(preview_dir)
            self.failed.emit(f"Непредвиденная ошибка сборки: {exc}")


class InlineAIWorker(QThread):
    """Фоновый поток точечного ИИ-помощника на вкладке 2 (с поддержкой отмены)."""

    finished_ok = Signal(str)
    cancelled = Signal()
    failed = Signal(str)

    def __init__(
        self,
        config: AIConfig,
        spec: InlinePromptSpec,
        cancel_event: threading.Event,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._config = config
        self._spec = spec
        self._cancel_event = cancel_event

    def run(self) -> None:
        try:
            text = run_inline_ai_action(
                self._config,
                self._spec,
                cancel_event=self._cancel_event,
            )
            if self._cancel_event.is_set():
                self.cancelled.emit()
                return
            self.finished_ok.emit(text)
        except AICancelledError:
            self.cancelled.emit()
        except Exception as exc:  # noqa: BLE001
            if self._cancel_event.is_set():
                self.cancelled.emit()
            else:
                self.failed.emit(sanitize_secret(str(exc), self._config.api_key))


class VkrBundleWorker(QThread):
    """Фоновый поток пакетного экспорта комплекта ВКР в выбранную папку."""

    progress_text = Signal(str)
    finished_ok = Signal(object)  # VkrBundleResult
    failed = Signal(str)

    def __init__(
        self,
        report: ReportDocument,
        output_dir: Path,
        assets: Mapping[str, Sequence[str]],
        base_dir: Path | None = None,
        office_status: OfficeBackendStatus | None = None,
        update_fields: bool = False,
        include_pptx: bool = False,
        presentation_spec: dict[str, Any] | None = None,
        extra_mermaid_cache_dirs: Sequence[Path] = (),
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._report = report
        self._output_dir = output_dir
        self._assets = {k: list(v) for k, v in assets.items()}
        self._base_dir = base_dir
        self._office_status = office_status or OfficeBackendStatus()
        self._update_fields = update_fields
        self._include_pptx = include_pptx
        self._presentation_spec = dict(presentation_spec) if presentation_spec else None
        self._extra_mermaid_cache_dirs = list(extra_mermaid_cache_dirs)

    def run(self) -> None:
        try:
            result = export_vkr_bundle(
                self._report,
                self._output_dir,
                assets=self._assets,
                base_dir=self._base_dir,
                extra_mermaid_cache_dirs=self._extra_mermaid_cache_dirs,
                update_fields=self._update_fields,
                include_pptx=self._include_pptx,
                presentation_spec=self._presentation_spec,
                progress_callback=self.progress_text.emit,
                backend_status=self._office_status,
            )
            self.finished_ok.emit(result)
        except Exception as exc:  # noqa: BLE001
            self.failed.emit(str(exc))


class MainWindow(QMainWindow):
    """Главное окно GostGUAP Report (5 вкладок + верхняя панель)."""

    def __init__(
        self,
        presets_path: Path | str = DEFAULT_PRESETS_PATH,
        imported_tables_dir: Path | str = IMPORTED_TABLES_DIR,
        pasted_images_dir: Path | str | None = None,
        office_status: OfficeBackendStatus | None = None,
        ai_config_store: AIConfigStore | None = None,
        autosave_path: Path | str | None = None,
        enable_autosave_recovery_prompt: bool = False,
        confirm_on_close: bool = False,
        profile_manager: ProfileManager | None = None,
        recent_projects_path: Path | str | None = None,
        ui_settings_path: Path | str | None = None,
        user_dict_path: Path | str | None = None,
        imported_images_dir: Path | str | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._app_icon = _create_app_icon()
        self.setWindowIcon(self._app_icon)
        self.setWindowTitle(f"{APP_NAME} v{APP_VERSION} — Генератор отчётов ГУАП")
        self.resize(1180, 780)
        self.setMinimumSize(940, 620)
        self.setAcceptDrops(True)

        self._presets_path = Path(presets_path)
        self._presets: PresetsStore = load_presets(self._presets_path)
        self._profile_manager: ProfileManager = profile_manager or ProfileManager()
        self._doc_type: str = "lab"
        self._extra_meta: dict[str, object] = {}
        self._profile_manually_selected: bool = False
        self._recommended_profile_id: str | None = None
        self._syncing_doc_type: bool = False
        self._imported_tables_dir = Path(imported_tables_dir)
        self._pasted_images_dir = (
            Path(pasted_images_dir) if pasted_images_dir is not None else None
        )
        self._ai_config_store: AIConfigStore | None = ai_config_store
        self._office_status: OfficeBackendStatus = (
            office_status if office_status is not None else detect_office_backend()
        )
        if autosave_path is not None:
            self._autosave_manager = AutosaveManager(
                draft_path=Path(autosave_path),
                legacy_path=None,
            )
        else:
            self._autosave_manager = AutosaveManager(
                autosave_dir=DEFAULT_AUTOSAVE_DIR,
                legacy_path=LEGACY_AUTOSAVE_PATH,
            )
        self._autosave_path: Path = self._autosave_manager.draft_path
        self._recent_projects_path: Path = (
            Path(recent_projects_path)
            if recent_projects_path is not None
            else DEFAULT_RECENT_PROJECTS_PATH
        )
        self._ui_settings_path: Path = (
            Path(ui_settings_path)
            if ui_settings_path is not None
            else DEFAULT_UI_SETTINGS_PATH
        )
        self._user_dict_path: Path = (
            Path(user_dict_path)
            if user_dict_path is not None
            else DEFAULT_USER_DICT_PATH
        )
        self._imported_images_dir: Path = (
            Path(imported_images_dir)
            if imported_images_dir is not None
            else DEFAULT_IMPORTED_IMAGES_DIR
        )
        _ui_cfg = load_ui_settings(self._ui_settings_path)
        self._live_preview_enabled: bool = bool(_ui_cfg.get("live_preview_enabled", False))
        self._spellcheck_enabled: bool = bool(_ui_cfg.get("spellcheck_enabled", True))
        self._session_ignored_words: set[str] = set()
        self._zen_mode: bool = False
        self._zen_prev_state: dict[str, bool] = {}
        self._enable_autosave_recovery_prompt = enable_autosave_recovery_prompt
        self._confirm_on_close = confirm_on_close

        self._project_path: Path | None = None
        self._project_temp_dir: Path | None = None
        self._project_mermaid_cache_dir: Path | None = None
        self._last_io_warnings: list[str] = []
        self._parse_result: ParseResult | None = None
        self._last_parsed_markdown: str | None = None
        self._last_issues: list[ValidationIssue] = []
        self._last_lint_issues: list[LintIssue] = []
        self._last_docx_path: Path | None = None
        self._last_pdf_path: Path | None = None
        self._last_pptx_path: Path | None = None
        self._presentation_spec: dict[str, Any] | None = None
        self._preview_temp_dir: Path | None = None
        self._pdf_renderer: PdfPreviewRenderer | None = None
        self._syncing_table_align = False
        self._build_worker: BuildReportWorker | None = None
        self._vkr_bundle_worker: VkrBundleWorker | None = None
        self._update_worker: UpdateCheckWorker | None = None
        self._last_build_used_external_engine: bool = False
        self._tray_icon: QSystemTrayIcon | None = None
        self._title_window: TitleStandaloneWindow | None = None
        self._pdf_extractor_dialog: PdfExtractorDialog | None = None
        self._bibliography_dialog: BibliographyDialog | None = None
        self._docx_import_dialog: DocxImportDialog | None = None
        self._normcontrol_dialog: NormControlDialog | None = None
        self._presentation_dialog: PresentationWizardDialog | None = None
        self._profile_editor_dialog: ProfileEditorDialog | None = None
        self._cheatsheet_dialog: GostCheatsheetDialog | None = None
        self._snapshots: list[ProjectSnapshot] = []
        self._is_dirty: bool = False
        self._suppress_dirty: bool = True

        self._preview_timer = QTimer(self)
        self._preview_timer.setSingleShot(True)
        self._preview_timer.setInterval(300)
        self._preview_timer.timeout.connect(self._update_live_preview_and_stats)

        self._build_ui()
        self._setup_shortcuts()
        self._sync_export_table_align_from_options()
        self._refresh_validation()
        self._update_live_preview_and_stats()
        self._suppress_dirty = False
        self.set_dirty(False)

        self._autosave_timer = QTimer(self)
        self._autosave_timer.setInterval(_AUTOSAVE_INTERVAL_MS)
        self._autosave_timer.timeout.connect(self._on_autosave_tick)
        self._autosave_timer.start()
        if not self._enable_autosave_recovery_prompt:
            self._autosave_manager.mark_session_started()

    # ------------------------------------------------------------------
    # Построение интерфейса
    # ------------------------------------------------------------------

    def _build_ui(self) -> None:
        self._build_menu_bar()
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        self.top_bar = self._build_top_bar()
        root.addWidget(self.top_bar)

        content = QWidget()
        self.content_widget = content
        content_layout = QVBoxLayout(content)
        content_layout.setContentsMargins(12, 10, 12, 10)
        content_layout.setSpacing(8)

        self.tabs = QTabWidget()
        self.tabs.addTab(self._build_title_tab(), "1. Титульный лист и настройки")
        self.tabs.addTab(self._build_markdown_tab(), "2. Текст отчёта")
        self.tabs.addTab(self._build_assets_tab(), "3. Вложения (Скриншоты / Код / Таблицы)")
        self.tabs.addTab(self._build_export_tab(), "4. Проверка и сборка DOCX")
        self.tabs.addTab(self._build_prompt_tab(), "5. Промт для ИИ")
        self.tabs.currentChanged.connect(self._on_tab_changed)
        content_layout.addWidget(self.tabs, 1)

        root.addWidget(content, 1)
        self.doc_stats_label = QLabel("≈ 1 стр. А4 | 100% текст / 0% код")
        self.doc_stats_label.setObjectName("MutedLabel")
        self.doc_stats_label.setContentsMargins(8, 0, 8, 0)
        self.statusBar().addPermanentWidget(self.doc_stats_label)
        self.statusBar().showMessage("Готово к работе")

    def _build_menu_bar(self) -> None:
        menu_bar = self.menuBar()

        self.file_menu = menu_bar.addMenu("Файл")
        self.action_file_new = QAction("Новый проект", self)
        self.action_file_new.triggered.connect(self._on_new_project)
        self.file_menu.addAction(self.action_file_new)

        self.action_file_open = QAction("Открыть...", self)
        self.action_file_open.triggered.connect(self._on_open_project)
        self.file_menu.addAction(self.action_file_open)

        self.recent_menu = self.file_menu.addMenu("Недавние проекты")
        self.recent_menu.aboutToShow.connect(self._rebuild_recent_menu)
        self._rebuild_recent_menu()

        self.file_menu.addSeparator()

        self.action_file_save = QAction("Сохранить", self)
        self.action_file_save.triggered.connect(self._on_quick_save_project)
        self.file_menu.addAction(self.action_file_save)

        self.action_file_save_as = QAction("Сохранить как...", self)
        self.action_file_save_as.triggered.connect(self._on_save_project)
        self.file_menu.addAction(self.action_file_save_as)

        self.file_menu.addSeparator()

        self.action_import_ipynb = QAction("Импорт из Jupyter Notebook (.ipynb)...", self)
        self.action_import_ipynb.triggered.connect(self.open_ipynb_import_dialog)
        self.file_menu.addAction(self.action_import_ipynb)

        self.action_snapshots = QAction("Снимки версий (Snapshots)...", self)
        self.action_snapshots.triggered.connect(self.open_snapshots_dialog)
        self.file_menu.addAction(self.action_snapshots)

        self.action_submission_zip = QAction("Собрать ZIP для сдачи...", self)
        self.action_submission_zip.triggered.connect(self.open_submission_pack_dialog)
        self.file_menu.addAction(self.action_submission_zip)

        self.action_semester_batch = QAction("Создать серию работ на семестр...", self)
        self.action_semester_batch.triggered.connect(self.open_semester_batch_dialog)
        self.file_menu.addAction(self.action_semester_batch)

        self.tools_menu = menu_bar.addMenu("Инструменты")

        self.action_bibliography = QAction("Библиография (ГОСТ)...", self)
        self.action_bibliography.triggered.connect(self.open_bibliography_dialog)
        self.tools_menu.addAction(self.action_bibliography)

        self.action_pdf_extractor = QAction("PDF-методичка...", self)
        self.action_pdf_extractor.triggered.connect(self.open_pdf_extractor_dialog)
        self.tools_menu.addAction(self.action_pdf_extractor)

        self.action_docx_import = QAction("Переверстать .docx по ГОСТ...", self)
        self.action_docx_import.triggered.connect(self.open_docx_import_dialog)
        self.tools_menu.addAction(self.action_docx_import)

        self.action_normcontrol = QAction("Нормоконтроль чужого .docx...", self)
        self.action_normcontrol.triggered.connect(self.open_normcontrol_dialog)
        self.tools_menu.addAction(self.action_normcontrol)

        self.action_diagram_generator = QAction("Генератор UML / ER-диаграмм...", self)
        self.action_diagram_generator.triggered.connect(self.open_diagram_generator_dialog)
        self.tools_menu.addAction(self.action_diagram_generator)

        self.action_presentation = QAction("Презентация для защиты (.pptx)...", self)
        self.action_presentation.triggered.connect(lambda: self.open_presentation_dialog(0))
        self.tools_menu.addAction(self.action_presentation)

        self.action_profile_editor = QAction("Редактор профилей оформления...", self)
        self.action_profile_editor.triggered.connect(self.open_profile_editor_dialog)
        self.tools_menu.addAction(self.action_profile_editor)

        self.tools_menu.addSeparator()

        self.action_autofix_typography = QAction("Автофикс типографики", self)
        self.action_autofix_typography.triggered.connect(self.apply_typography_autofix)
        self.tools_menu.addAction(self.action_autofix_typography)

        self.insert_gost_menu = self.tools_menu.addMenu("Вставить ГОСТ-блок")
        self._populate_gost_snippets_menu(self.insert_gost_menu)

        self.view_menu = menu_bar.addMenu("Вид")
        self.theme_action_group = QActionGroup(self)
        self.theme_action_group.setExclusive(True)

        self.action_theme_dark = QAction("Тёмная тема", self)
        self.action_theme_dark.setCheckable(True)
        self.action_theme_dark.triggered.connect(lambda _checked: self.set_ui_theme("dark"))
        self.theme_action_group.addAction(self.action_theme_dark)
        self.view_menu.addAction(self.action_theme_dark)

        self.action_theme_light = QAction("Светлая тема", self)
        self.action_theme_light.setCheckable(True)
        self.action_theme_light.triggered.connect(lambda _checked: self.set_ui_theme("light"))
        self.theme_action_group.addAction(self.action_theme_light)
        self.view_menu.addAction(self.action_theme_light)
        self._sync_theme_menu_checks()

        self.view_menu.addSeparator()

        self.action_toggle_live_preview = QAction("Живое превью (Ctrl+Shift+P)", self)
        self.action_toggle_live_preview.setCheckable(True)
        self.action_toggle_live_preview.setChecked(self._live_preview_enabled)
        self.action_toggle_live_preview.triggered.connect(self.set_live_preview_enabled)
        self.view_menu.addAction(self.action_toggle_live_preview)

        self.action_toggle_spellcheck = QAction("Проверка орфографии", self)
        self.action_toggle_spellcheck.setCheckable(True)
        self.action_toggle_spellcheck.setChecked(self._spellcheck_enabled)
        self.action_toggle_spellcheck.triggered.connect(self.set_spellcheck_enabled)
        self.view_menu.addAction(self.action_toggle_spellcheck)

        self.action_toggle_zen_mode = QAction("Zen-mode (F11)", self)
        self.action_toggle_zen_mode.setCheckable(True)
        self.action_toggle_zen_mode.setChecked(False)
        self.action_toggle_zen_mode.triggered.connect(self.set_zen_mode)
        self.view_menu.addAction(self.action_toggle_zen_mode)

        self.view_menu.addSeparator()

        self.action_command_palette = QAction("Палитра команд (Ctrl+K)...", self)
        self.action_command_palette.triggered.connect(self.open_command_palette)
        self.view_menu.addAction(self.action_command_palette)

        self.help_menu = menu_bar.addMenu("Справка")

        self.action_gost_cheatsheet = QAction("Шпаргалка ГОСТ ГУАП...", self)
        self.action_gost_cheatsheet.triggered.connect(self.open_gost_cheatsheet_dialog)
        self.help_menu.addAction(self.action_gost_cheatsheet)

        self.help_menu.addSeparator()

        self.action_check_updates = QAction("Проверить обновления...", self)
        self.action_check_updates.triggered.connect(self.check_for_updates_async)
        self.help_menu.addAction(self.action_check_updates)

        self.help_menu.addSeparator()

        self.action_about = QAction("О программе", self)
        self.action_about.triggered.connect(self.show_about_dialog)
        self.help_menu.addAction(self.action_about)

    def _build_top_bar(self) -> QFrame:
        bar = QFrame()
        bar.setObjectName("TopBar")
        layout = QVBoxLayout(bar)
        layout.setContentsMargins(14, 8, 14, 8)
        layout.setSpacing(6)

        row1 = QHBoxLayout()
        row1.setContentsMargins(0, 0, 0, 0)
        row1.setSpacing(8)

        title = QLabel(APP_NAME)
        title.setObjectName("AppTitle")
        row1.addWidget(title)

        version_lbl = QLabel(f"v{APP_VERSION}")
        version_lbl.setObjectName("MutedLabel")
        row1.addWidget(version_lbl)

        row1.addSpacing(10)

        doc_type_lbl = QLabel("Тип работы:")
        doc_type_lbl.setObjectName("MutedLabel")
        self.doc_type_combo = QComboBox()
        self.doc_type_combo.setSizeAdjustPolicy(
            QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon
        )
        self.doc_type_combo.setMinimumContentsLength(26)
        self.doc_type_combo.setMinimumWidth(280)
        self.doc_type_combo.setMaximumWidth(350)
        self.doc_type_combo.setSizePolicy(
            QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Fixed
        )
        for spec in list_doc_types():
            self.doc_type_combo.addItem(spec.name, spec.id)
        if self.doc_type_combo.view() is not None:
            self.doc_type_combo.view().setMinimumWidth(360)
        self.doc_type_combo.currentIndexChanged.connect(self._on_doc_type_combo_changed)
        row1.addWidget(doc_type_lbl)
        row1.addWidget(self.doc_type_combo)
        row1.addStretch(1)

        self.validation_badge = QLabel("Текст не разобран")
        set_badge_style(self.validation_badge, "neutral")
        row1.addWidget(self.validation_badge)

        row2 = QHBoxLayout()
        row2.setContentsMargins(0, 0, 0, 0)
        row2.setSpacing(8)

        self.new_project_btn = QPushButton("Новый проект")
        self.new_project_btn.clicked.connect(self._on_new_project)

        self.open_project_btn = QPushButton("Открыть .gostrep")
        self.open_project_btn.clicked.connect(self._on_open_project)

        self.save_project_btn = QPushButton("Сохранить .gostrep")
        self.save_project_btn.clicked.connect(self._on_save_project)

        self.standalone_title_btn = QPushButton("Отдельный титульный лист")
        self.standalone_title_btn.clicked.connect(self.open_standalone_title_window)

        self.pdf_extractor_btn = QPushButton("PDF-методичка")
        self.pdf_extractor_btn.setToolTip(
            "Извлечь чистый Markdown и картинки из PDF-методички или конвертировать PDF в DOCX"
        )
        self.pdf_extractor_btn.clicked.connect(self.open_pdf_extractor_dialog)

        row2.addWidget(self.new_project_btn)
        row2.addWidget(self.open_project_btn)
        row2.addWidget(self.save_project_btn)
        row2.addWidget(self.standalone_title_btn)
        row2.addWidget(self.pdf_extractor_btn)
        row2.addStretch(1)

        layout.addLayout(row1)
        layout.addLayout(row2)
        return bar

    def _build_title_tab(self) -> QWidget:
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(12)

        self.title_form = TitleFormWidget(
            presets=self._presets,
            presets_path=self._presets_path,
            parent=page,
        )
        self.title_form.presets_updated.connect(self._on_presets_updated)
        self.title_form.data_changed.connect(self._on_title_or_options_changed)
        self.title_form.work_type_changed.connect(self._on_external_work_type_changed)
        layout.addWidget(self.title_form)

        self.profile_hint_bar = QFrame()
        self.profile_hint_bar.setObjectName("ProfileHintBar")
        ph_layout = QHBoxLayout(self.profile_hint_bar)
        ph_layout.setContentsMargins(10, 6, 10, 6)
        ph_layout.setSpacing(8)
        self.profile_hint_label = QLabel("")
        self.profile_hint_label.setObjectName("SectionHint")
        self.apply_rec_profile_btn = QPushButton("Применить рекомендуемый профиль")
        self.apply_rec_profile_btn.clicked.connect(self._apply_recommended_profile)
        self.dismiss_rec_profile_btn = QPushButton("Скрыть")
        self.dismiss_rec_profile_btn.clicked.connect(lambda: self.profile_hint_bar.setVisible(False))
        ph_layout.addWidget(self.profile_hint_label, 1)
        ph_layout.addWidget(self.apply_rec_profile_btn)
        ph_layout.addWidget(self.dismiss_rec_profile_btn)
        self.profile_hint_bar.setVisible(False)
        layout.addWidget(self.profile_hint_bar)

        self.options_widget = ReportOptionsWidget(
            parent=page,
            profile_manager=self._profile_manager,
        )
        self.options_widget.options_changed.connect(self._on_title_or_options_changed)
        self.options_widget.profile_combo.activated.connect(self._on_profile_manually_selected)
        self.options_widget.manage_profiles_requested.connect(self.open_profile_editor_dialog)

        # Прямые ссылки на виджеты опций для удобства доступа и обратной совместимости
        self.include_toc_check = self.options_widget.include_toc_check
        self.include_references_check = self.options_widget.include_references_check
        self.syntax_highlight_check = self.options_widget.syntax_highlight_check
        self.code_soft_wrap_check = self.options_widget.code_soft_wrap_check
        self.title_header_mode_combo = self.options_widget.title_header_mode_combo
        self.numbering_mode_combo = self.options_widget.numbering_mode_combo
        self.bullet_style_combo = self.options_widget.bullet_style_combo
        self.em_dash_mode_combo = self.options_widget.em_dash_mode_combo
        self.conclusion_title_combo = self.options_widget.conclusion_title_combo
        self.flowchart_arrow_style_combo = self.options_widget.flowchart_arrow_style_combo
        self.render_mermaid_online_check = self.options_widget.render_mermaid_online_check
        self.section_page_breaks_check = self.options_widget.section_page_breaks_check
        self.table_continuation_check = self.options_widget.table_continuation_check
        self.table_continuation_align_combo = self.options_widget.table_continuation_align_combo
        self.table_caption_align_combo = self.options_widget.table_caption_align_combo
        self.body_font_size_combo = self.options_widget.body_font_size_combo

        layout.addWidget(self.options_widget)
        layout.addStretch(1)

        scroll.setWidget(page)
        return scroll

    def _build_markdown_tab(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(10)

        # Компактная плашка выхода из Zen-mode (скрыта в обычном режиме)
        self.zen_exit_bar = QFrame()
        zen_bar_layout = QHBoxLayout(self.zen_exit_bar)
        zen_bar_layout.setContentsMargins(8, 4, 8, 4)
        zen_bar_layout.setSpacing(8)
        self.zen_info_label = QLabel("Zen-mode: фокусное редактирование")
        self.zen_info_label.setObjectName("MutedLabel")
        self.zen_exit_btn = QPushButton("Выйти из Zen-mode (Esc / F11)")
        self.zen_exit_btn.clicked.connect(lambda: self.set_zen_mode(False))
        zen_bar_layout.addWidget(self.zen_info_label)
        zen_bar_layout.addStretch(1)
        zen_bar_layout.addWidget(self.zen_exit_btn)
        self.zen_exit_bar.setVisible(False)
        layout.addWidget(self.zen_exit_bar)

        self.md_toolbar_widget = QWidget()
        tb_layout = QVBoxLayout(self.md_toolbar_widget)
        tb_layout.setContentsMargins(0, 0, 0, 0)
        tb_layout.setSpacing(6)

        toolbar_top = QHBoxLayout()
        toolbar_top.setSpacing(6)
        toolbar_bottom = QHBoxLayout()
        toolbar_bottom.setSpacing(6)

        self.load_md_btn = QPushButton("Загрузить .md")
        self.load_md_btn.setToolTip("Загрузить Markdown-файл (.md / .txt)")
        self.load_md_btn.clicked.connect(self._on_load_markdown_file)

        self.clear_md_btn = QPushButton("Очистить")
        self.clear_md_btn.clicked.connect(self._on_clear_markdown)

        self.autofix_typography_btn = QPushButton("Автофикс")
        self.autofix_typography_btn.setToolTip(
            "Безопасно исправить неразрывные пробелы, лишние пробелы и прямые кавычки вне кода/LaTeX/URL"
        )
        self.autofix_typography_btn.clicked.connect(self.apply_typography_autofix)

        self.bibliography_btn = QPushButton("Библиография")
        self.bibliography_btn.setToolTip(
            "Конструктор списка использованных источников по ГОСТ Р 7.0.100-2018 и проверка ссылок [N]"
        )
        self.bibliography_btn.clicked.connect(self.open_bibliography_dialog)

        self.insert_gost_btn = QToolButton()
        self.insert_gost_btn.setText("Вставка ▾")
        self.insert_gost_btn.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        self.insert_gost_btn.setToolTip(
            "Вставка ГОСТ-блоков, LaTeX-формулы и визуальной таблицы Markdown"
        )
        gost_btn_menu = QMenu(self.insert_gost_btn)
        self._populate_gost_snippets_menu(gost_btn_menu)
        gost_btn_menu.addSeparator()
        self.action_insert_formula = QAction("Формула (LaTeX)...", gost_btn_menu)
        self.action_insert_formula.triggered.connect(self.open_formula_dialog)
        gost_btn_menu.addAction(self.action_insert_formula)
        self.action_insert_table = QAction("Таблица Markdown...", gost_btn_menu)
        self.action_insert_table.triggered.connect(self.open_table_editor_dialog)
        gost_btn_menu.addAction(self.action_insert_table)
        self.action_experiment_wizard = QAction(
            "Замеры (Excel/CSV) → таблица + график...", gost_btn_menu
        )
        self.action_experiment_wizard.triggered.connect(self.open_experiment_wizard_dialog)
        gost_btn_menu.addAction(self.action_experiment_wizard)
        self.action_insert_diagram = QAction(
            "UML / ER-диаграмма (Python / SQL)...", gost_btn_menu
        )
        self.action_insert_diagram.triggered.connect(self.open_diagram_generator_dialog)
        gost_btn_menu.addAction(self.action_insert_diagram)
        self.insert_gost_btn.setMenu(gost_btn_menu)

        self.insert_skeleton_btn = QPushButton("Типовая структура")
        self.insert_skeleton_btn.setToolTip(
            "Вставить стартовый Markdown-каркас для активного типа работы"
        )
        self.insert_skeleton_btn.clicked.connect(self._on_insert_skeleton_clicked)

        self.toggle_preview_btn = QPushButton("Превью")
        self.toggle_preview_btn.setCheckable(True)
        self.toggle_preview_btn.setChecked(self._live_preview_enabled)
        self.toggle_preview_btn.setToolTip("Показать/скрыть быстрое офлайн-превью (Ctrl+Shift+P)")
        self.toggle_preview_btn.toggled.connect(self.set_live_preview_enabled)

        self.command_palette_btn = QPushButton("Команды")
        self.command_palette_btn.setToolTip("Открыть палитру команд (Ctrl+K)")
        self.command_palette_btn.clicked.connect(self.open_command_palette)

        self.parse_btn = QPushButton("Разобрать текст")
        self.parse_btn.setProperty("variant", "primary")
        self.parse_btn.clicked.connect(self.parse_current_markdown)

        self.parse_status_badge = QLabel("Не разобран")
        set_badge_style(self.parse_status_badge, "neutral")

        toolbar_top.addWidget(self.load_md_btn)
        toolbar_top.addWidget(self.clear_md_btn)
        toolbar_top.addWidget(self.insert_skeleton_btn)
        toolbar_top.addWidget(self.insert_gost_btn)
        toolbar_top.addStretch(1)
        toolbar_top.addWidget(self.parse_status_badge)

        toolbar_bottom.addWidget(self.autofix_typography_btn)
        toolbar_bottom.addWidget(self.bibliography_btn)
        toolbar_bottom.addWidget(self.toggle_preview_btn)
        toolbar_bottom.addWidget(self.command_palette_btn)
        toolbar_bottom.addStretch(1)
        toolbar_bottom.addWidget(self.parse_btn)

        tb_layout.addLayout(toolbar_top)
        tb_layout.addLayout(toolbar_bottom)
        layout.addWidget(self.md_toolbar_widget)

        self.md_splitter = QSplitter(Qt.Orientation.Horizontal)
        layout.addWidget(self.md_splitter, 1)

        # Редактор Markdown
        left = QWidget()
        left_layout = QVBoxLayout(left)
        left_layout.setContentsMargins(0, 0, 6, 0)
        left_layout.setSpacing(6)
        md_lbl = QLabel("Исходный текст отчёта (Markdown от ИИ или вручную)")
        md_lbl.setObjectName("SectionHint")
        self.markdown_edit = QPlainTextEdit()
        mono = QFont("Consolas", 10)
        mono.setStyleHint(QFont.StyleHint.Monospace)
        self.markdown_edit.setFont(mono)
        self.markdown_edit.setPlaceholderText(
            "Вставьте сюда Markdown-текст отчёта (например, сгенерированный по промту с вкладки 5)\n"
            "и нажмите «Разобрать текст»."
        )
        self.markdown_edit.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.markdown_edit.customContextMenuRequested.connect(self._on_markdown_context_menu)
        self.markdown_edit.textChanged.connect(self._on_markdown_text_changed)
        self._spell_highlighter = SpellSyntaxHighlighter(
            self.markdown_edit.document(),
            enabled=self._spellcheck_enabled,
            user_dict=load_user_dict(self._user_dict_path),
        )
        left_layout.addWidget(md_lbl)
        left_layout.addWidget(self.markdown_edit, 1)
        self.md_splitter.addWidget(left)

        # Правая панель QSplitter: мини-вкладки «Структура» / «Превью»
        self.md_right_tabs = QTabWidget()
        self.md_right_tabs.setDocumentMode(True)

        struct_page = QWidget()
        right_layout = QVBoxLayout(struct_page)
        right_layout.setContentsMargins(6, 6, 0, 0)
        right_layout.setSpacing(6)
        tree_lbl = QLabel("Распознанная структура документа (нажмите для перехода)")
        tree_lbl.setObjectName("SectionHint")
        self.structure_tree = QTreeWidget()
        self.structure_tree.setHeaderLabels(["Элемент", "Детали"])
        self.structure_tree.setColumnWidth(0, 220)
        self.structure_tree.setAlternatingRowColors(True)
        self.structure_tree.viewport().setCursor(Qt.CursorShape.PointingHandCursor)
        self.structure_tree.itemClicked.connect(self._on_structure_item_clicked)
        self.structure_tree.itemDoubleClicked.connect(self._on_structure_item_clicked)
        right_layout.addWidget(tree_lbl)
        right_layout.addWidget(self.structure_tree, 3)

        warn_lbl = QLabel("Предупреждения парсера")
        warn_lbl.setObjectName("SectionHint")
        self.parser_warnings_list = QListWidget()
        self.parser_warnings_list.setMaximumHeight(110)
        self.parser_warnings_list.viewport().setCursor(Qt.CursorShape.PointingHandCursor)
        self.parser_warnings_list.itemClicked.connect(self._on_parser_warning_clicked)
        self.parser_warnings_list.itemDoubleClicked.connect(self._on_parser_warning_clicked)
        right_layout.addWidget(warn_lbl)
        right_layout.addWidget(self.parser_warnings_list, 1)

        self.md_right_tabs.addTab(struct_page, "Структура")

        preview_page = QWidget()
        preview_layout = QVBoxLayout(preview_page)
        preview_layout.setContentsMargins(6, 6, 0, 0)
        preview_layout.setSpacing(6)
        preview_lbl = QLabel("Быстрое офлайн-превью (обновление с дебаунсом)")
        preview_lbl.setObjectName("SectionHint")
        self.live_preview_browser = QTextBrowser()
        self.live_preview_browser.setOpenExternalLinks(True)
        preview_layout.addWidget(preview_lbl)
        preview_layout.addWidget(self.live_preview_browser, 1)

        self.md_right_tabs.addTab(preview_page, "Превью")
        self.md_right_tabs.setCurrentIndex(1 if self._live_preview_enabled else 0)
        self.md_right_tabs.currentChanged.connect(self._on_md_right_tab_changed)

        self.md_splitter.addWidget(self.md_right_tabs)
        self.md_splitter.setSizes([600, 420])

        return page

    def _build_assets_tab(self) -> QWidget:
        self.assets_panel = AssetsPanel(
            imported_dir=self._imported_tables_dir,
            pasted_images_dir=self._pasted_images_dir,
            arrow_style_getter=lambda: self.get_report_options().flowchart_arrow_style,
            parent=self,
        )
        self.assets_panel.assets_changed.connect(self._on_assets_changed)
        self.assets_panel.status_message.connect(self._show_status_message)
        self.assets_panel.insert_figure_placeholder_requested.connect(
            self._on_insert_chart_figure_slot
        )
        self.assets_panel.insert_flowchart_block_requested.connect(
            self._on_insert_flowchart_block
        )
        self.assets_panel.source_project_dir_changed.connect(
            lambda _path: self.set_dirty(True)
        )
        self.assets_panel.insert_markdown_requested.connect(
            self._on_insert_markdown_snippet
        )
        return self.assets_panel

    def _build_export_tab(self) -> QWidget:
        scroll = QScrollArea()
        scroll.setObjectName("ExportTabScroll")
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)

        page = QWidget()
        page.setObjectName("ExportTabPage")
        layout = QVBoxLayout(page)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(10)

        top = QHBoxLayout()
        top.setSpacing(8)
        self.revalidate_btn = QPushButton("Обновить проверку")
        self.revalidate_btn.clicked.connect(self._refresh_validation)
        self.export_summary_badge = QLabel("Текст не разобран")
        set_badge_style(self.export_summary_badge, "neutral")
        top.addWidget(QLabel("Результаты pre-flight проверки (нажмите на замечание для перехода):"))
        top.addStretch(1)
        top.addWidget(self.export_summary_badge)
        top.addWidget(self.revalidate_btn)
        layout.addLayout(top)

        self.issues_list = QListWidget()
        self.issues_list.setAlternatingRowColors(True)
        self.issues_list.setMinimumHeight(110)
        self.issues_list.setSizePolicy(
            QSizePolicy.Policy.Expanding,
            QSizePolicy.Policy.Expanding,
        )
        self.issues_list.viewport().setCursor(Qt.CursorShape.PointingHandCursor)
        self.issues_list.itemClicked.connect(self._on_issue_item_clicked)
        self.issues_list.itemDoubleClicked.connect(self._on_issue_item_clicked)
        layout.addWidget(self.issues_list, 1)

        # Отдельная неблокирующая секция академического линтера и типографики
        self.linter_group = QGroupBox("Академический линтер и типографика (не блокирует сборку)")
        linter_layout = QVBoxLayout(self.linter_group)
        linter_layout.setContentsMargins(10, 10, 10, 10)
        linter_layout.setSpacing(6)

        linter_top = QHBoxLayout()
        linter_top.setSpacing(8)
        self.linter_summary_badge = QLabel("Замечаний нет")
        set_badge_style(self.linter_summary_badge, "neutral")
        self.export_autofix_typography_btn = QPushButton("Автофикс типографики")
        self.export_autofix_typography_btn.setToolTip(
            "Исправить неразрывные пробелы, пробелы и кавычки и сразу пересчитать проверку"
        )
        self.export_autofix_typography_btn.clicked.connect(self.apply_typography_autofix)
        linter_top.addWidget(QLabel("Проверка стиля, 1-го лица, тавтологий и типографики:"))
        linter_top.addStretch(1)
        linter_top.addWidget(self.linter_summary_badge)
        linter_top.addWidget(self.export_autofix_typography_btn)
        linter_layout.addLayout(linter_top)

        self.linter_issues_list = QListWidget()
        self.linter_issues_list.setAlternatingRowColors(True)
        self.linter_issues_list.setMaximumHeight(130)
        self.linter_issues_list.viewport().setCursor(Qt.CursorShape.PointingHandCursor)
        self.linter_issues_list.itemClicked.connect(self._on_linter_issue_clicked)
        self.linter_issues_list.itemDoubleClicked.connect(self._on_linter_issue_clicked)
        linter_layout.addWidget(self.linter_issues_list)
        layout.addWidget(self.linter_group)

        # Панель движка постобработки и настроек экспорта (не сжимается ниже естественной высоты)
        self.export_postprocess_box = QGroupBox("Постобработка и предпросмотр PDF")
        self.export_postprocess_box.setSizePolicy(
            QSizePolicy.Policy.Expanding,
            QSizePolicy.Policy.Fixed,
        )
        export_layout = QVBoxLayout(self.export_postprocess_box)
        export_layout.setContentsMargins(10, 12, 10, 10)
        export_layout.setSpacing(8)

        status_row = QHBoxLayout()
        status_row.setSpacing(8)
        self.office_backend_badge = QLabel()
        self.office_backend_badge.setWordWrap(True)
        self.office_backend_badge.setMinimumHeight(30)
        self.office_backend_badge.setSizePolicy(
            QSizePolicy.Policy.Expanding,
            QSizePolicy.Policy.Minimum,
        )
        badge_level = (
            "ok"
            if self._office_status.mode == "word"
            else ("warning" if self._office_status.mode == "libreoffice" else "neutral")
        )
        set_badge_style(self.office_backend_badge, badge_level, self._office_status.summary)
        status_row.addWidget(self.office_backend_badge, 1)
        export_layout.addLayout(status_row)

        opts_row = QHBoxLayout()
        opts_row.setSpacing(14)

        self.use_word_postprocess_check = QCheckBox(
            "Постобработка в MS Word (обновить оглавление/поля и разбить длинные таблицы)"
        )
        self.use_word_postprocess_check.setSizePolicy(
            QSizePolicy.Policy.Preferred,
            QSizePolicy.Policy.Fixed,
        )
        self.use_word_postprocess_check.setEnabled(self._office_status.word_available)
        self.use_word_postprocess_check.setChecked(self._office_status.word_available)
        if not self._office_status.word_available and self._office_status.word_reason:
            self.use_word_postprocess_check.setToolTip(self._office_status.word_reason)

        self.show_pdf_preview_check = QCheckBox("Показать предпросмотр страниц (PDF)")
        self.show_pdf_preview_check.setSizePolicy(
            QSizePolicy.Policy.Preferred,
            QSizePolicy.Policy.Fixed,
        )
        self.show_pdf_preview_check.setEnabled(self._office_status.pdf_available)
        self.show_pdf_preview_check.setChecked(self._office_status.pdf_available)
        self.show_pdf_preview_check.toggled.connect(self._on_show_pdf_preview_toggled)

        opts_row.addWidget(self.use_word_postprocess_check)
        opts_row.addWidget(self.show_pdf_preview_check)
        opts_row.addStretch(1)
        export_layout.addLayout(opts_row)

        align_row = QHBoxLayout()
        align_row.setSpacing(8)
        self.export_table_align_label = QLabel("Выравнивание «Продолжение таблицы N»:")
        self.export_table_align_label.setObjectName("SectionHint")
        self.export_table_align_combo = QComboBox()
        self.export_table_align_combo.setMinimumHeight(32)
        self.export_table_align_combo.setSizePolicy(
            QSizePolicy.Policy.Preferred,
            QSizePolicy.Policy.Fixed,
        )
        for value, label in TABLE_CONTINUATION_ALIGNS:
            self.export_table_align_combo.addItem(label, value)
        self.export_table_align_combo.currentIndexChanged.connect(
            self._on_export_table_align_changed
        )
        align_row.addWidget(self.export_table_align_label)
        align_row.addWidget(self.export_table_align_combo)
        self.include_pptx_in_vkr_check = QCheckBox("Включить презентацию (.pptx) в пакет ВКР")
        self.include_pptx_in_vkr_check.setToolTip(
            "При сборке комплекта ВКР сохранить рядом фирменную презентацию ГУАП (.pptx)"
        )
        align_row.addSpacing(12)
        align_row.addWidget(self.include_pptx_in_vkr_check)
        align_row.addStretch(1)
        export_layout.addLayout(align_row)

        layout.addWidget(self.export_postprocess_box)

        self.build_progress = QProgressBar()
        self.build_progress.setRange(0, 0)
        self.build_progress.setSizePolicy(
            QSizePolicy.Policy.Expanding,
            QSizePolicy.Policy.Fixed,
        )
        self.build_progress.setVisible(False)
        layout.addWidget(self.build_progress)

        self.build_result_label = QLabel("")
        self.build_result_label.setWordWrap(True)
        self.build_result_label.setSizePolicy(
            QSizePolicy.Policy.Expanding,
            QSizePolicy.Policy.Minimum,
        )
        self.build_result_label.setVisible(False)
        layout.addWidget(self.build_result_label)

        actions = QHBoxLayout()
        actions.setSpacing(8)
        self.build_docx_btn = QPushButton("Сформировать отчёт .docx")
        self.build_docx_btn.setProperty("variant", "primary")
        self.build_docx_btn.clicked.connect(self._on_build_docx)

        self.build_vkr_bundle_btn = QPushButton("Собрать пакет ВКР в папку...")
        self.build_vkr_bundle_btn.setProperty("variant", "primary")
        self.build_vkr_bundle_btn.setToolTip(
            "Собрать полный комплект ВКР (ПЗ, задание при режиме separate, отзыв руководителя, рецензию) в выбранную папку"
        )
        self.build_vkr_bundle_btn.setVisible(False)
        self.build_vkr_bundle_btn.clicked.connect(self._on_build_vkr_bundle)

        self.save_pdf_btn = QPushButton("Сохранить PDF...")
        self.save_pdf_btn.setEnabled(False)
        self.save_pdf_btn.clicked.connect(self._on_save_pdf)

        self.open_docx_btn = QPushButton("Открыть готовый файл")
        self.open_docx_btn.setEnabled(False)
        self.open_docx_btn.clicked.connect(self._open_last_docx)

        self.open_folder_btn = QPushButton("Открыть папку")
        self.open_folder_btn.setEnabled(False)
        self.open_folder_btn.clicked.connect(self._open_last_folder)

        self.pack_submission_zip_btn = QPushButton("Собрать ZIP для сдачи...")
        self.pack_submission_zip_btn.setToolTip(
            "Упаковать отчёт (.docx, .pdf, бланки, .pptx) и очищенные исходники проекта в ZIP для преподавателя"
        )
        self.pack_submission_zip_btn.clicked.connect(self.open_submission_pack_dialog)

        self.open_presentation_btn = QPushButton("Презентация (.pptx)...")
        self.open_presentation_btn.setToolTip(
            "Открыть мастер фирменной презентации ГУАП (.pptx) и подготовки к защите"
        )
        self.open_presentation_btn.clicked.connect(lambda: self.open_presentation_dialog(0))

        actions.addWidget(self.build_docx_btn)
        actions.addWidget(self.build_vkr_bundle_btn)
        actions.addWidget(self.save_pdf_btn)
        actions.addWidget(self.open_docx_btn)
        actions.addWidget(self.open_folder_btn)
        actions.addStretch(1)
        layout.addLayout(actions)

        actions_row2 = QHBoxLayout()
        actions_row2.setSpacing(8)
        actions_row2.addWidget(self.pack_submission_zip_btn)
        actions_row2.addWidget(self.open_presentation_btn)
        actions_row2.addStretch(1)
        layout.addLayout(actions_row2)

        # Нижняя часть: панель миниатюр PDF
        self.pdf_preview_panel = PdfPreviewPanel(parent=page)
        self.pdf_preview_panel.setVisible(
            self._office_status.pdf_available and self.show_pdf_preview_check.isChecked()
        )
        layout.addWidget(self.pdf_preview_panel, 1)

        scroll.setWidget(page)
        return scroll

    def _build_prompt_tab(self) -> QWidget:
        self.prompt_tab = PromptTab(
            parent=self,
            ai_config_store=self._ai_config_store,
            code_sources_provider=self._get_attached_code_files,
            report_text_provider=lambda: self.markdown_edit.toPlainText()
            if hasattr(self, "markdown_edit")
            else "",
            profile_name_provider=lambda: self.options_widget.profile_combo.currentText().strip()
            if hasattr(self, "options_widget")
            else "",
            report_options_provider=self.get_report_options,
            assets_provider=lambda: self.assets_panel.get_assets()
            if hasattr(self, "assets_panel")
            else {},
        )
        self.prompt_tab.sync_requested.connect(self._sync_prompt_from_title)
        self.prompt_tab.pdf_extract_requested.connect(self.open_pdf_extractor_dialog)
        self.prompt_tab.draft_generated.connect(self._on_ai_draft_generated)
        self.prompt_tab.draft_append_requested.connect(self._on_ai_draft_append_requested)
        self.prompt_tab.draft_replace_section_requested.connect(
            self._on_ai_draft_replace_section_requested
        )
        self.prompt_tab.starter_apply_requested.connect(self._on_starter_apply_requested)
        self.prompt_tab.presentation_slides_apply_requested.connect(
            self._on_presentation_slides_apply_requested
        )
        self.prompt_tab.work_type_changed.connect(self._on_external_work_type_changed)
        return self.prompt_tab

    # ------------------------------------------------------------------
    # Состояние настроек и документов
    # ------------------------------------------------------------------

    def get_report_options(self) -> ReportOptions:
        return self.options_widget.get_options()

    def set_report_options(self, options: ReportOptions) -> None:
        self.options_widget.set_options(options)

    def doc_type(self) -> str:
        return self._doc_type

    def _on_profile_manually_selected(self) -> None:
        self._profile_manually_selected = True
        self._recommended_profile_id = None
        if hasattr(self, "profile_hint_bar"):
            self.profile_hint_bar.setVisible(False)

    def _on_doc_type_combo_changed(self) -> None:
        if self._syncing_doc_type:
            return
        new_type = str(self.doc_type_combo.currentData() or "lab")
        self.set_doc_type(new_type, auto_apply_profile=True)

    def _on_external_work_type_changed(self, work_type: str) -> None:
        """Обратная синхронизация скрытых комбобоксов ЛАБОРАТОРНОЙ / ПРАКТИЧЕСКОЙ -> doc_type."""
        if self._syncing_doc_type:
            return
        wt = (work_type or "").strip().upper()
        if wt.startswith("ПРАКТ"):
            target = "practice_work"
        elif wt.startswith("ЛАБ"):
            target = "lab"
        else:
            return
        if target != self._doc_type:
            self.set_doc_type(target, auto_apply_profile=True)

    def _apply_recommended_profile(self) -> None:
        if not self._recommended_profile_id:
            return
        target_id = self._recommended_profile_id
        self.options_widget.apply_profile(target_id, clear_overrides=True)
        self._recommended_profile_id = None
        self.profile_hint_bar.setVisible(False)
        self._refresh_validation()

    def set_doc_type(
        self,
        doc_type: str,
        *,
        auto_apply_profile: bool = True,
    ) -> None:
        spec = get_doc_type_spec(doc_type)
        prev_type = self._doc_type
        self._doc_type = spec.id
        self._syncing_doc_type = True
        try:
            if hasattr(self, "doc_type_combo"):
                idx = self.doc_type_combo.findData(spec.id)
                if idx >= 0 and self.doc_type_combo.currentIndex() != idx:
                    self.doc_type_combo.setCurrentIndex(idx)

            if hasattr(self, "title_form"):
                self.title_form.set_doc_type(spec.id)
                extra = parse_extra_meta(self.title_form.get_extra_meta())
                self._extra_meta = extra.to_dict()
            else:
                extra = parse_extra_meta(self._extra_meta)

            if hasattr(self, "prompt_tab"):
                self.prompt_tab.set_doc_type(
                    spec.id,
                    coursework_kind=extra.coursework_kind,
                    practice_kind=extra.practice_kind,
                    practice_type=extra.practice_type,
                )
        finally:
            self._syncing_doc_type = False

        if hasattr(self, "build_vkr_bundle_btn"):
            self.build_vkr_bundle_btn.setVisible(spec.is_vkr)

        is_pres = spec.output_format == "pptx"
        if hasattr(self, "build_docx_btn"):
            self.build_docx_btn.setText(
                "Собрать презентацию (.pptx)" if is_pres else "Сформировать отчёт .docx"
            )
        if hasattr(self, "open_docx_btn"):
            self.open_docx_btn.setText("Открыть .pptx" if is_pres else "Открыть готовый файл")
            has_target = (
                self._last_pptx_path is not None and self._last_pptx_path.exists()
                if is_pres
                else self._last_docx_path is not None and self._last_docx_path.exists()
            )
            self.open_docx_btn.setEnabled(has_target)
        if hasattr(self, "open_folder_btn"):
            has_target_dir = (
                self._last_pptx_path is not None and self._last_pptx_path.parent.exists()
                if is_pres
                else self._last_docx_path is not None and self._last_docx_path.parent.exists()
            )
            self.open_folder_btn.setEnabled(has_target_dir)
        if hasattr(self, "open_presentation_btn"):
            self.open_presentation_btn.setText(
                "Открыть визуальный редактор слайдов..." if is_pres else "Презентация (.pptx)..."
            )
        if is_pres and hasattr(self, "title_form") and isinstance(self._presentation_spec, dict):
            cfg_dict = self._presentation_spec.get("config")
            if isinstance(cfg_dict, dict):
                self.title_form.set_presentation_settings(cfg_dict)

        if prev_type != spec.id and hasattr(self, "build_result_label"):
            self.build_result_label.clear()
            self.build_result_label.setVisible(False)

        if auto_apply_profile and hasattr(self, "options_widget"):
            opts = self.get_report_options()
            rec_id = spec.default_profile_id
            if rec_id and opts.profile_id != rec_id:
                if not self._profile_manually_selected and not opts.profile_overrides:
                    self.options_widget.apply_profile(rec_id, clear_overrides=True)
                    self._recommended_profile_id = None
                    if hasattr(self, "profile_hint_bar"):
                        self.profile_hint_bar.setVisible(False)
                else:
                    rec_profile = self._profile_manager.get(rec_id)
                    rec_name = rec_profile.name if rec_profile is not None else rec_id
                    self._recommended_profile_id = rec_id
                    if hasattr(self, "profile_hint_bar"):
                        self.profile_hint_label.setText(
                            f"Для типа работы «{spec.name}» рекомендуется профиль «{rec_name}»."
                        )
                        self.profile_hint_bar.setVisible(True)
            else:
                self._recommended_profile_id = None
                if hasattr(self, "profile_hint_bar"):
                    self.profile_hint_bar.setVisible(False)

        self._mark_dirty()
        self._refresh_validation()

    def _on_insert_skeleton_clicked(self) -> None:
        self.insert_doc_type_skeleton(interactive=True)

    def insert_doc_type_skeleton(
        self,
        *,
        mode: str | None = None,
        interactive: bool = False,
    ) -> bool:
        """Вставить типовую Markdown-структуру для активного ``doc_type``.

        В пустой редактор вставляет сразу. Если текст уже есть и ``interactive=True``,
        предлагает выбор: Заменить / Добавить в конец / Отмена.
        """
        spec = get_doc_type_spec(self._doc_type)
        skeleton = (spec.markdown_skeleton or "").strip()
        if not skeleton:
            return False

        existing = self.markdown_edit.toPlainText().strip()
        action = mode
        if existing and action is None:
            if not interactive:
                action = "replace"
            else:
                box = QMessageBox(self)
                box.setIcon(QMessageBox.Icon.Question)
                box.setWindowTitle("Типовая структура")
                box.setText(
                    f"В редакторе уже есть текст. Как вставить структуру для типа «{spec.name}»?"
                )
                btn_replace = box.addButton("Заменить", QMessageBox.ButtonRole.AcceptRole)
                btn_append = box.addButton("Добавить в конец", QMessageBox.ButtonRole.ActionRole)
                box.addButton("Отмена", QMessageBox.ButtonRole.RejectRole)
                box.setDefaultButton(btn_append)
                box.exec()
                clicked = box.clickedButton()
                if clicked is btn_replace:
                    action = "replace"
                elif clicked is btn_append:
                    action = "append"
                else:
                    return False

        if existing and action == "append":
            self.markdown_edit.setPlainText(existing + "\n\n" + skeleton + "\n")
        else:
            self.markdown_edit.setPlainText(skeleton + "\n")
        self.parse_current_markdown()
        self.statusBar().showMessage(f"Вставлена типовая структура: {spec.name}", 3500)
        return True

    def current_document(self) -> ReportDocument | None:
        if self._parse_result is None:
            return None
        doc = self._parse_result.document
        doc.title = self.title_form.get_title_data()
        doc.options = self.get_report_options()
        doc.doc_type = self._doc_type
        doc.extra_meta = self.title_form.get_extra_meta()
        self._extra_meta = dict(doc.extra_meta)
        return doc

    def _on_presets_updated(self, presets: PresetsStore) -> None:
        self._presets = presets
        self.title_form.set_presets(presets)
        self.statusBar().showMessage("Пресеты сохранены", 3000)

    def _on_title_or_options_changed(self) -> None:
        self._mark_dirty()
        self._sync_export_table_align_from_options()
        if hasattr(self, "title_form"):
            self._extra_meta = self.title_form.get_extra_meta()
            extra = parse_extra_meta(self._extra_meta)
        else:
            extra = parse_extra_meta(self._extra_meta)
        if hasattr(self, "prompt_tab"):
            self.prompt_tab.sync_options(self.get_report_options())
            self.prompt_tab.set_doc_type(
                self._doc_type,
                coursework_kind=extra.coursework_kind,
                practice_kind=extra.practice_kind,
                practice_type=extra.practice_type,
            )
        self._refresh_validation()

    def _on_markdown_text_changed(self) -> None:
        self._clear_markdown_highlight()
        self._mark_dirty()
        if hasattr(self, "_preview_timer"):
            self._preview_timer.start()

    def _on_assets_changed(self) -> None:
        self._mark_dirty()
        self._refresh_validation()
        if hasattr(self, "_preview_timer") and self._live_preview_enabled:
            self._preview_timer.start()

    def _sync_export_table_align_from_options(self) -> None:
        if not hasattr(self, "export_table_align_combo") or self._syncing_table_align:
            return
        self._syncing_table_align = True
        try:
            opts = self.get_report_options()
            enabled = opts.table_continuation
            self.export_table_align_label.setEnabled(enabled)
            self.export_table_align_combo.setEnabled(enabled)
            idx = self.export_table_align_combo.findData(opts.table_continuation_align)
            if idx >= 0 and self.export_table_align_combo.currentIndex() != idx:
                self.export_table_align_combo.setCurrentIndex(idx)
        finally:
            self._syncing_table_align = False

    def _on_export_table_align_changed(self) -> None:
        if self._syncing_table_align:
            return
        value = str(self.export_table_align_combo.currentData() or "left")
        self._syncing_table_align = True
        try:
            idx = self.table_continuation_align_combo.findData(value)
            if idx >= 0 and self.table_continuation_align_combo.currentIndex() != idx:
                self.table_continuation_align_combo.setCurrentIndex(idx)
        finally:
            self._syncing_table_align = False

    def _on_show_pdf_preview_toggled(self, checked: bool) -> None:
        if hasattr(self, "pdf_preview_panel"):
            self.pdf_preview_panel.setVisible(checked and self._office_status.pdf_available)

    def _sync_prompt_from_title(self) -> None:
        options = self.get_report_options()
        self.prompt_tab.sync_from_title(
            self.title_form.get_title_data(),
            options.include_references,
            options=options,
        )
        self.statusBar().showMessage("Параметры промта обновлены из титульного листа", 3000)

    def open_docx_import_dialog(self) -> DocxImportDialog:
        """Открыть немодальный диалог «Переверстать .docx по ГОСТ»."""
        if self._docx_import_dialog is None:
            self._docx_import_dialog = DocxImportDialog(
                options_provider=self.get_report_options,
                on_load=self._on_docx_import_load_requested,
                on_jump_to_line=self._on_docx_audit_jump_to_line,
                parent=self,
            )
        self._docx_import_dialog.show()
        self._docx_import_dialog.raise_()
        self._docx_import_dialog.activateWindow()
        return self._docx_import_dialog

    def open_normcontrol_dialog(self) -> NormControlDialog:
        """Открыть немодальный диалог «Нормоконтроль чужого .docx» (C3)."""
        opts = self.get_report_options()
        default_pid = opts.profile_id or "guap_gost_14"
        if self._normcontrol_dialog is None:
            self._normcontrol_dialog = NormControlDialog(
                profile_manager=self._profile_manager,
                default_profile_id=default_pid,
                on_open_rebuild=self._open_docx_import_for_path,
                parent=self,
            )
        self._normcontrol_dialog.show()
        self._normcontrol_dialog.raise_()
        self._normcontrol_dialog.activateWindow()
        return self._normcontrol_dialog

    def _open_docx_import_for_path(self, docx_path: str) -> None:
        dlg = self.open_docx_import_dialog()
        dlg.set_docx_path(docx_path)

    def open_diagram_generator_dialog(self) -> Path | None:
        """Открыть офлайн-генератор UML/ER-диаграмм (N7)."""
        return self.assets_panel.open_diagram_dialog()

    def open_snapshots_dialog(self) -> SnapshotsDialog:
        """Открыть диалог снимков версий и Diff внутри .gostrep (N9)."""
        dlg = SnapshotsDialog(
            snapshots=self._snapshots,
            current_markdown_provider=lambda: self.markdown_edit.toPlainText(),
            current_title_provider=lambda: self.title_form.get_title_data(),
            on_restore=self._on_snapshot_restored,
            on_changed=lambda: self.set_dirty(True),
            parent=self,
        )
        dlg.exec()
        return dlg

    def _on_snapshot_restored(self, markdown_text: str) -> None:
        self.markdown_edit.setPlainText(markdown_text)
        self.parse_current_markdown()
        self.set_dirty(True)
        self.statusBar().showMessage("Текст отчёта восстановлен из снимка (создан авто-бэкап)", 5000)

    def _on_presentation_plan_saved(self, spec_dict: dict[str, Any]) -> None:
        self._presentation_spec = dict(spec_dict)
        self._mark_dirty()

    def _on_pptx_exported(self, path: Path) -> None:
        self._last_pptx_path = path
        if is_presentation_doc_type(self._doc_type):
            if hasattr(self, "open_docx_btn"):
                self.open_docx_btn.setEnabled(path.exists())
            if hasattr(self, "open_folder_btn"):
                self.open_folder_btn.setEnabled(path.parent.exists())
        self.statusBar().showMessage(f"Презентация сохранена: {path.name}", 6000)

    def _on_presentation_slides_apply_requested(self, md_slides: str) -> None:
        """Принять ответ ИИ в Markdown-формате слайдов из вкладки 5."""
        from core.pptx_markdown import parse_presentation_markdown

        cleaned = (md_slides or "").strip()
        if not cleaned:
            return
        if not is_presentation_doc_type(self._doc_type):
            self.set_doc_type("presentation", auto_apply_profile=False)
        self.markdown_edit.setPlainText(cleaned)
        base_dir = self._project_path.parent if self._project_path else None
        spec = parse_presentation_markdown(
            cleaned,
            assets=self.assets_panel.get_assets() if hasattr(self, "assets_panel") else None,
            base_dir=base_dir,
            title_data=self.title_form.get_title_data() if hasattr(self, "title_form") else None,
        )
        if hasattr(self, "title_form"):
            ps = self.title_form.get_presentation_settings()
            if ps:
                spec.config.institute_code = str(ps.get("institute_code", spec.config.institute_code) or "")
                spec.config.language = str(ps.get("language", spec.config.language) or "ru")
                spec.config.font_family = str(ps.get("font_family", spec.config.font_family) or "Arial")
                spec.config.title_theme = str(ps.get("title_theme", spec.config.title_theme) or "white")
                spec.config.round_image_corner = bool(ps.get("round_image_corner", True))
        spec.validate()
        self._presentation_spec = spec.to_dict()
        self._mark_dirty()
        self.tabs.setCurrentIndex(1)
        self.statusBar().showMessage(
            f"Загружено слайдов из ответа ИИ: {len(spec.slides)}", 6000
        )

    def _build_presentation_from_tab4(self) -> Path | None:
        """Собрать презентацию ГУАП (.pptx) напрямую с вкладки 4 (когда doc_type='presentation')."""
        from core.pptx_builder import PresentationBuildError, build_presentation
        from core.pptx_extractor import suggest_presentation_filename
        from core.pptx_markdown import parse_presentation_markdown

        td = self.title_form.get_title_data()
        suggested = suggest_presentation_filename(td)
        default_dir = (
            self._last_pptx_path.parent
            if self._last_pptx_path is not None and self._last_pptx_path.parent.is_dir()
            else (self._project_path.parent if self._project_path else Path.cwd())
        )
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            "Сохранить презентацию ГУАП (.pptx)",
            str(default_dir / suggested),
            "PowerPoint (*.pptx)",
        )
        if not out_path:
            return None
        base_dir = self._project_path.parent if self._project_path else None
        spec = parse_presentation_markdown(
            self.markdown_edit.toPlainText(),
            assets=self.assets_panel.get_assets(),
            base_dir=base_dir,
            title_data=td,
        )
        ps = self.title_form.get_presentation_settings()
        if ps:
            spec.config.institute_code = str(ps.get("institute_code", spec.config.institute_code) or "")
            spec.config.language = str(ps.get("language", spec.config.language) or "ru")
            spec.config.font_family = str(ps.get("font_family", spec.config.font_family) or "Arial")
            spec.config.title_theme = str(ps.get("title_theme", spec.config.title_theme) or "white")
            spec.config.round_image_corner = bool(ps.get("round_image_corner", True))
        try:
            saved = build_presentation(spec, out_path, base_dir=base_dir)
        except (PresentationBuildError, OSError, ValueError) as exc:
            QMessageBox.warning(self, "Сборка презентации (.pptx)", str(exc))
            return None
        self._presentation_spec = spec.to_dict()
        self._on_pptx_exported(saved)
        if hasattr(self, "build_result_label"):
            self.build_result_label.setText(f"Презентация готова: {saved.name} ({len(spec.slides)} сл.)")
            self.build_result_label.setVisible(True)
        return saved

    def _build_pptx_for_submission(self) -> Path | None:
        """Автоматически собрать .pptx для включения в ZIP сдачи, если файл ещё не готов."""
        from core.pptx_builder import build_presentation
        from core.pptx_extractor import spec_from_project_or_extract, suggest_presentation_filename

        extra_meta = (
            self.title_form.get_extra_meta()
            if hasattr(self, "title_form")
            else dict(self._extra_meta)
        )
        base_dir = self._project_path.parent if self._project_path else None
        out_dir = (
            self._last_docx_path.parent
            if self._last_docx_path is not None and self._last_docx_path.parent.is_dir()
            else (base_dir if (base_dir and base_dir.is_dir()) else Path.cwd())
        )
        spec = spec_from_project_or_extract(
            presentation_spec=self._presentation_spec,
            markdown=self.markdown_edit.toPlainText(),
            title_data=self.title_form.get_title_data(),
            extra_meta=extra_meta,
            doc_type=self._doc_type,
            assets=self.assets_panel.get_assets(),
            base_dir=base_dir,
        )
        out_path = out_dir / suggest_presentation_filename(self.title_form.get_title_data())
        saved = build_presentation(spec, out_path, base_dir=base_dir)
        self._last_pptx_path = saved
        return saved

    def open_presentation_dialog(self, initial_tab: int = 0) -> PresentationWizardDialog:
        """Открыть мастер презентаций ГУАП (.pptx) и подготовки к защите (N1)."""
        extra_meta = (
            self.title_form.get_extra_meta()
            if hasattr(self, "title_form")
            else dict(self._extra_meta)
        )
        base_dir = self._project_path.parent if self._project_path else None
        default_dir = (
            self._last_docx_path.parent
            if self._last_docx_path is not None and self._last_docx_path.parent.is_dir()
            else (base_dir if (base_dir and base_dir.is_dir()) else Path.cwd())
        )
        dlg = PresentationWizardDialog(
            markdown=self.markdown_edit.toPlainText(),
            title_data=self.title_form.get_title_data(),
            extra_meta=extra_meta,
            doc_type=self._doc_type,
            assets=self.assets_panel.get_assets(),
            base_dir=base_dir,
            presentation_spec=self._presentation_spec,
            initial_tab=initial_tab,
            default_dir=default_dir,
            on_save_plan=self._on_presentation_plan_saved,
            on_pptx_exported=self._on_pptx_exported,
            parent=self,
        )
        self._presentation_dialog = dlg
        dlg.exec()
        if dlg.last_pptx_path() is not None:
            self._last_pptx_path = dlg.last_pptx_path()
        self._presentation_dialog = None
        return dlg

    def open_submission_pack_dialog(self) -> SubmissionPackDialog:
        """Открыть диалог сборки ZIP-архива для сдачи преподавателю (N11)."""
        attached_code = self._get_attached_code_files()
        extra_meta = (
            self.title_form.get_extra_meta()
            if hasattr(self, "title_form")
            else dict(self._extra_meta)
        )
        default_dir = (
            self._last_docx_path.parent
            if self._last_docx_path is not None and self._last_docx_path.parent.is_dir()
            else (
                self._project_path.parent
                if self._project_path is not None and self._project_path.parent.is_dir()
                else Path.cwd()
            )
        )
        dlg = SubmissionPackDialog(
            title_data=self.title_form.get_title_data(),
            doc_type=self._doc_type,
            extra_meta=extra_meta,
            docx_path=self._last_docx_path,
            pdf_path=self._last_pdf_path,
            pptx_path=self._last_pptx_path,
            source_project_dir=self.assets_panel.source_project_dir() or None,
            attached_code_files=attached_code,
            default_dir=default_dir,
            on_build_pptx_if_missing=self._build_pptx_for_submission,
            parent=self,
        )
        dlg.exec()
        return dlg

    def _on_docx_import_load_requested(self, result: DocxImportResult) -> None:
        self.apply_docx_import(result, confirm_replace=True)

    def _on_docx_audit_jump_to_line(self, line_number: int) -> None:
        self.tabs.setCurrentIndex(1)
        self.jump_to_markdown_line(line_number)

    def apply_docx_import(
        self,
        result: DocxImportResult,
        *,
        confirm_replace: bool = False,
    ) -> bool:
        """Загрузить результат импорта ``.docx`` в проект (сохраняя титульник и ReportOptions)."""
        existing_md = self.markdown_edit.toPlainText().strip()
        if confirm_replace and existing_md:
            reply = QMessageBox.question(
                self,
                "Заменить текст отчёта?",
                "Во вкладке «2. Текст отчёта» уже есть текст. "
                "Заменить его результатом импорта .docx и привязать извлечённые рисунки?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.Yes,
            )
            if reply != QMessageBox.StandardButton.Yes:
                return False

        title_data = self.title_form.get_title_data()
        if result.stats.get("references", 0) > 0 and not self.include_references_check.isChecked():
            self.include_references_check.setChecked(True)
        options = self.get_report_options()

        prev_suppress = self._suppress_dirty
        self._suppress_dirty = True
        try:
            self.markdown_edit.setPlainText(result.markdown)
            parse_res = parse_markdown(
                result.markdown,
                work_num=title_data.work_number or "1",
            )
            parse_res.document.title = title_data
            parse_res.document.options = options
            self._parse_result = parse_res
            self._last_parsed_markdown = result.markdown

            self.title_form.set_title_hints(parse_res.title_hints)
            self._populate_structure_tree(parse_res)
            self.assets_panel.set_document(
                parse_res.document,
                {k: list(v) for k, v in result.image_attachments.items()},
                {},
            )
            blocks_count = len(parse_res.document.blocks)
            slots_count = len(parse_res.document.slots)
            set_badge_style(
                self.parse_status_badge,
                "ok" if blocks_count else "warning",
                f"Блоков: {blocks_count} | Слотов: {slots_count}",
            )
            self._refresh_validation()
        finally:
            self._suppress_dirty = prev_suppress

        self.set_dirty(True)
        self.tabs.setCurrentIndex(1)
        src_name = Path(result.source_path).name if result.source_path else "документ"
        self.statusBar().showMessage(
            f"Импортирован {src_name}: рисунков {len(result.image_attachments)}, "
            f"правок ГОСТ {result.stats.get('fixed_issues', len(result.audit_entries))}",
            5000,
        )
        return True

    def open_pdf_extractor_dialog(self) -> PdfExtractorDialog:
        """Открыть (или активировать) диалог «PDF-методичка»."""
        if self._pdf_extractor_dialog is None:
            dlg = PdfExtractorDialog(parent=self)
            dlg.send_to_prompt_requested.connect(self._on_pdf_markdown_to_prompt)
            self._pdf_extractor_dialog = dlg
        self._pdf_extractor_dialog.show()
        self._pdf_extractor_dialog.raise_()
        self._pdf_extractor_dialog.activateWindow()
        return self._pdf_extractor_dialog

    def _on_pdf_markdown_to_prompt(self, markdown_text: str) -> None:
        """Принять текст методички из PDF-экстрактора и подставить его во вкладку 5."""
        clean = markdown_text.strip()
        if not clean:
            return
        existing = self.prompt_tab.requirements_edit.toPlainText().strip()
        append = False
        if existing:
            box = QMessageBox(self)
            box.setWindowTitle("Требования методички уже заполнены")
            box.setText(
                "В поле «Требования методички» уже есть текст. "
                "Заменить его или добавить извлечённый текст в конец?"
            )
            replace_btn = box.addButton("Заменить", QMessageBox.ButtonRole.AcceptRole)
            append_btn = box.addButton("Добавить в конец", QMessageBox.ButtonRole.ActionRole)
            box.addButton("Отмена", QMessageBox.ButtonRole.RejectRole)
            box.exec()
            clicked = box.clickedButton()
            if clicked is replace_btn:
                append = False
            elif clicked is append_btn:
                append = True
            else:
                return

        self.prompt_tab.set_or_append_requirements(clean, append=append)
        self.tabs.setCurrentWidget(self.prompt_tab)
        action = "добавлен в конец требований" if append else "подставлен во вкладку 5"
        self.statusBar().showMessage(f"Текст методички из PDF {action}", 4000)

    def _get_attached_code_files(self) -> list[str]:
        """Собрать уникальные пути исходников, уже прикреплённых к слотам кода на вкладке 3."""
        if not hasattr(self, "assets_panel"):
            return []
        result: list[str] = []
        seen: set[str] = set()
        for card in self.assets_panel.slot_cards().values():
            if card.block.block_type != BlockType.EXTERNAL_LISTING:
                continue
            for raw_path in card.files():
                p = Path(raw_path)
                key = str(p).lower()
                if p.is_file() and key not in seen:
                    seen.add(key)
                    result.append(str(p))
        return result

    def _auto_bind_code_sources(self, source_paths: Sequence[str]) -> int:
        """Автоматически привязать прикреплённые к API-запросу исходники к пустым слотам кода."""
        if not source_paths or self._parse_result is None:
            return 0
        by_name: dict[str, str] = {}
        for raw in source_paths:
            p = Path(raw)
            if p.is_file():
                by_name.setdefault(p.name.lower(), str(p))
        if not by_name:
            return 0

        # Сопоставляем slot_id -> file_hint из распарсенных блоков EXTERNAL_LISTING
        slot_hints: dict[str, str] = {}
        for block in self._parse_result.document.blocks:
            if block.block_type == BlockType.EXTERNAL_LISTING and block.slot_id:
                hint = str(block.meta.get("file_hint") or "").strip()
                if hint:
                    slot_hints[block.slot_id] = Path(hint).name.lower()

        bound = 0
        cards = self.assets_panel.slot_cards()
        for slot_id, card in cards.items():
            if card.block.block_type != BlockType.EXTERNAL_LISTING or card.files():
                continue
            matched: str | None = None
            hint_name = slot_hints.get(slot_id, "")
            if hint_name and hint_name in by_name:
                matched = by_name[hint_name]
            else:
                file_hint = str(card.block.meta.get("file_hint") or "")
                haystack = f"{file_hint} {card.block.caption}".lower()
                for fname, full_path in by_name.items():
                    if fname in haystack:
                        matched = full_path
                        break
            if matched:
                card.set_files([matched])
                bound += 1

        if bound:
            self._refresh_validation()
        return bound

    def _on_ai_draft_generated(
        self, markdown_text: str, attached_source_paths: list[str]
    ) -> None:
        """Принять сгенерированный через API Markdown и подставить его во вкладку 2."""
        clean = markdown_text.strip()
        if not clean:
            return

        existing = self.markdown_edit.toPlainText().strip()
        if existing:
            box = QMessageBox(self)
            box.setIcon(QMessageBox.Icon.Question)
            box.setWindowTitle("Черновик отчёта получен")
            box.setText(
                "Во вкладке «2. Текст отчёта» уже есть текст. Что сделать с полученным черновиком?"
            )
            btn_replace = box.addButton(
                "Заменить текст во вкладке 2", QMessageBox.ButtonRole.AcceptRole
            )
            btn_copy = box.addButton(
                "Скопировать в буфер", QMessageBox.ButtonRole.ActionRole
            )
            box.addButton("Отмена", QMessageBox.ButtonRole.RejectRole)
            box.setDefaultButton(btn_replace)
            box.exec()
            clicked = box.clickedButton()
            if clicked is btn_copy:
                clipboard = QApplication.clipboard()
                if clipboard is not None:
                    clipboard.setText(clean)
                self.statusBar().showMessage(
                    "Сгенерированный черновик скопирован в буфер обмена", 4000
                )
                return
            if clicked is not btn_replace:
                return

        self.markdown_edit.setPlainText(clean)
        self.tabs.setCurrentIndex(1)
        self.parse_current_markdown()
        bound = self._auto_bind_code_sources(attached_source_paths)
        if bound:
            self.statusBar().showMessage(
                f"Черновик вставлен и разобран; автопривязано файлов кода: {bound}",
                5000,
            )
        else:
            self.statusBar().showMessage(
                "Черновик отчёта вставлен во вкладку 2 и разобран", 5000
            )

    def _on_ai_draft_append_requested(
        self, markdown_text: str, attached_source_paths: list[str]
    ) -> None:
        """Добавить сгенерированный раздел в конец редактора (проектный режим)."""
        clean = markdown_text.strip()
        if not clean:
            return
        existing = self.markdown_edit.toPlainText().rstrip()
        combined = f"{existing}\n\n{clean}\n" if existing else f"{clean}\n"
        self.markdown_edit.setPlainText(combined)
        self.tabs.setCurrentIndex(1)
        self.parse_current_markdown()
        bound = self._auto_bind_code_sources(attached_source_paths)
        if bound:
            self._refresh_validation()
        self.statusBar().showMessage("Сгенерированный раздел добавлен в конец текста отчёта", 4000)

    def _on_ai_draft_replace_section_requested(
        self, markdown_text: str, attached_source_paths: list[str]
    ) -> None:
        """Заменить совпадающий раздел в тексте отчёта (или добавить в конец)."""
        clean = markdown_text.strip()
        if not clean:
            return
        updated, replaced = replace_section_in_markdown(
            self.markdown_edit.toPlainText(), clean
        )
        self.markdown_edit.setPlainText(updated)
        self.tabs.setCurrentIndex(1)
        self.parse_current_markdown()
        bound = self._auto_bind_code_sources(attached_source_paths)
        if bound:
            self._refresh_validation()
        msg = (
            "Совпадающий раздел обновлён в тексте отчёта"
            if replaced
            else "Совпадающий заголовок не найден — раздел добавлен в конец отчёта"
        )
        self.statusBar().showMessage(msg, 4500)

    def _on_starter_apply_requested(
        self,
        result: ProjectStarterResult,
        discipline: str,
        insert_into_intro: bool,
    ) -> None:
        """Перенести распознанные поля Мастера старта (U6) на вкладку 1 и в ВВЕДЕНИЕ."""
        updated_parts: list[str] = []

        # 1. Титульный лист (вкладка 1): дисциплина и тема
        title = self.title_form.get_title_data()
        title_changed = False
        if discipline.strip():
            title.course_name = discipline.strip()
            title_changed = True
        if result.topic.strip():
            title.work_title = result.topic.strip()
            title_changed = True
        if title_changed:
            self.title_form.set_title_data(title)
            updated_parts.append("титульный лист")

        # 2. Специфические поля задания (extra_meta) в зависимости от doc_type
        meta = dict(self.title_form.get_extra_meta())
        meta_changed = False
        tasks_numbered = "\n".join(
            f"{idx}. {t}" for idx, t in enumerate(result.tasks, 1)
        )
        if self._doc_type in ("vkr_bachelor", "vkr_master"):
            if result.goal.strip():
                meta["vkr_goal"] = result.goal.strip()
                meta_changed = True
            if tasks_numbered:
                meta["vkr_tasks"] = tasks_numbered
                meta_changed = True
        elif self._doc_type in ("vkr_spec_work", "vkr_spec_project"):
            if tasks_numbered:
                meta["vkr_spec_sections"] = tasks_numbered
                meta_changed = True
        elif self._doc_type == "coursework":
            if tasks_numbered:
                meta["task_sections"] = tasks_numbered
                meta_changed = True
        if meta_changed:
            self.title_form.set_extra_meta(meta)
            updated_parts.append("бланк задания")

        # 3. Каркас раздела ВВЕДЕНИЕ на вкладке 2
        if insert_into_intro and (
            result.goal or result.tasks or result.research_object or result.research_subject
        ):
            merged = merge_starter_into_markdown(
                self.markdown_edit.toPlainText(), result
            )
            self.markdown_edit.setPlainText(merged)
            self.parse_current_markdown()
            updated_parts.append("ВВЕДЕНИЕ (вкладка 2)")

        if updated_parts:
            self.statusBar().showMessage(
                "Данные Мастера старта перенесены: " + ", ".join(updated_parts),
                5000,
            )

    # ------------------------------------------------------------------
    # Парсинг Markdown и дерево структуры
    # ------------------------------------------------------------------

    def parse_current_markdown(self) -> ParseResult:
        text = self.markdown_edit.toPlainText()
        work_num = self.title_form.get_title_data().work_number or "1"
        existing_assets = self.assets_panel.get_assets()
        existing_sources = self.assets_panel.get_asset_sources()

        result = parse_markdown(text, work_num=work_num)
        result.document.title = self.title_form.get_title_data()
        result.document.options = self.get_report_options()
        self._parse_result = result
        self._last_parsed_markdown = text

        self.title_form.set_title_hints(result.title_hints)
        self._populate_structure_tree(result)
        self.assets_panel.set_document(
            result.document, existing_assets, existing_sources
        )

        blocks_count = len(result.document.blocks)
        slots_count = len(result.document.slots)
        set_badge_style(
            self.parse_status_badge,
            "ok" if blocks_count else "warning",
            f"Блоков: {blocks_count} | Слотов: {slots_count}",
        )
        self._refresh_validation()
        self.statusBar().showMessage(
            f"Текст разобран: блоков {blocks_count}, слотов вложений {slots_count}",
            4000,
        )
        return result

    def _populate_structure_tree(self, result: ParseResult) -> None:
        self.structure_tree.clear()
        self.parser_warnings_list.clear()

        current_section: QTreeWidgetItem | None = None
        current_subsection: QTreeWidgetItem | None = None

        colors = theme_colors()
        slot_color = QColor(colors["slot_color"])
        heading_color = QColor(colors["heading_color"])

        for block in result.document.blocks:
            bt = block.block_type
            if bt == BlockType.SECTION:
                item = QTreeWidgetItem([f"Раздел {block.number}".strip(), block.text])
                item.setForeground(0, heading_color)
                self.structure_tree.addTopLevelItem(item)
                current_section = item
                current_subsection = None
            elif bt == BlockType.PAGE_BREAK_SECTION:
                item = QTreeWidgetItem(["Спецраздел (новая стр.)", block.text])
                item.setForeground(0, heading_color)
                self.structure_tree.addTopLevelItem(item)
                current_section = item
                current_subsection = None
            elif bt == BlockType.APPENDIX:
                app_lbl = f"Приложение {block.number}".strip() if block.number else "Приложение"
                item = QTreeWidgetItem([app_lbl, block.text])
                item.setForeground(0, heading_color)
                self.structure_tree.addTopLevelItem(item)
                current_section = item
                current_subsection = None
            elif bt == BlockType.SUBSECTION:
                item = QTreeWidgetItem([f"Подраздел {block.number}".strip(), block.text])
                item.setForeground(0, heading_color)
                parent_item = current_section or self.structure_tree.invisibleRootItem()
                parent_item.addChild(item)
                current_subsection = item
            elif bt == BlockType.ITEM_HEADING:
                item = QTreeWidgetItem([f"Пункт {block.number}".strip(), block.text])
                item.setForeground(0, heading_color)
                parent_item = (
                    current_subsection
                    or current_section
                    or self.structure_tree.invisibleRootItem()
                )
                parent_item.addChild(item)
            else:
                parent_item = (
                    current_subsection
                    or current_section
                    or self.structure_tree.invisibleRootItem()
                )
                label, detail, is_slot = self._describe_block(block)
                item = QTreeWidgetItem([label, detail])
                if is_slot:
                    item.setForeground(0, slot_color)
                    item.setForeground(1, slot_color)
                parent_item.addChild(item)

            item.setData(0, Qt.ItemDataRole.UserRole, block.source_line)
            if block.source_line is not None:
                tip = f"Строка {block.source_line} — нажмите для перехода в редактор"
                item.setToolTip(0, tip)
                item.setToolTip(1, tip)

        self.structure_tree.expandAll()
        self._update_parser_warnings_list()

    def _update_parser_warnings_list(self) -> None:
        self.parser_warnings_list.clear()
        result = self._parse_result
        if result is None:
            return

        has_parser_warnings = False
        if result.warning_items:
            has_parser_warnings = True
            for warn_item in result.warning_items:
                lw_item = QListWidgetItem(f"⚠ {warn_item}")
                lw_item.setData(Qt.ItemDataRole.UserRole, warn_item.source_line)
                if warn_item.source_line is not None:
                    lw_item.setToolTip(
                        f"Нажмите для перехода к строке {warn_item.source_line} в редакторе"
                    )
                self.parser_warnings_list.addItem(lw_item)
        elif result.warnings:
            has_parser_warnings = True
            for warn in result.warnings:
                self.parser_warnings_list.addItem(QListWidgetItem(f"⚠ {warn}"))

        validator_count = len(self._last_issues)
        if not has_parser_warnings:
            if validator_count > 0:
                info_item = QListWidgetItem(
                    f"Ошибок парсера нет. Замечаний валидатора ГОСТ: {validator_count} (см. вкладку 4)."
                )
                info_item.setData(Qt.ItemDataRole.UserRole, "open_export_tab")
                info_item.setToolTip(
                    "Нажмите, чтобы перейти на вкладку 4 (Проверка и сборка DOCX)"
                )
                info_item.setForeground(QColor(theme_colors()["text_warning"]))
                self.parser_warnings_list.addItem(info_item)
            else:
                self.parser_warnings_list.addItem(
                    QListWidgetItem("Предупреждений парсера нет.")
                )
        elif validator_count > 0:
            info_item = QListWidgetItem(
                f"Замечаний валидатора ГОСТ: {validator_count} (см. вкладку 4)."
            )
            info_item.setData(Qt.ItemDataRole.UserRole, "open_export_tab")
            info_item.setToolTip(
                "Нажмите, чтобы перейти на вкладку 4 (Проверка и сборка DOCX)"
            )
            info_item.setForeground(QColor(theme_colors()["text_warning"]))
            self.parser_warnings_list.addItem(info_item)

    @staticmethod
    def _describe_block(block: DocBlock) -> tuple[str, str, bool]:
        bt = block.block_type
        if bt == BlockType.FIGURE:
            cap = f"Рисунок {block.number}" + (f" – {block.caption}" if block.caption else "")
            return f"[СЛОТ] {cap}", block.meta.get("hint", "")[:80], True
        if bt == BlockType.DIAGRAM:
            engine = str(block.meta.get("engine") or block.language or "diagram")
            kind_lbl = "Блок-схема ГОСТ" if engine == "gost-flow" else "Диаграмма Mermaid"
            cap = f"Рисунок {block.number}" + (f" – {block.caption}" if block.caption else "")
            return f"{kind_lbl} ({cap})", f"{len(block.text.splitlines())} строк", False
        if bt == BlockType.EXTERNAL_LISTING:
            cap = f"Листинг {block.number}" + (f" – {block.caption}" if block.caption else "")
            return f"[СЛОТ] {cap}", block.meta.get("file_hint", "")[:80], True
        if bt == BlockType.EXTERNAL_TABLE:
            cap = f"Таблица {block.number}" + (f" – {block.caption}" if block.caption else "")
            return f"[СЛОТ] {cap}", block.meta.get("file_hint", "")[:80], True
        if bt == BlockType.TABLE:
            return f"Таблица {block.number}", block.caption or f"{len(block.rows)} строк", False
        if bt == BlockType.TERM_TABLE:
            kind_lbl = (
                "Термины и определения"
                if block.meta.get("kind") == "terms"
                else "Перечень сокращений"
            )
            return kind_lbl, f"{len(block.rows)} записей", False
        if bt == BlockType.NOTE:
            mode_lbl = "Примечания" if block.meta.get("mode") == "group" else "Примечание"
            return mode_lbl, block.text[:70], False
        if bt == BlockType.LISTING:
            return f"Листинг {block.number} ({block.language or 'text'})", block.caption, False
        if bt == BlockType.FORMULA_BLOCK:
            num = f"({block.number})" if block.number else ""
            return f"Формула {num}".strip(), block.text[:70], False
        if bt == BlockType.LIST_ITEM:
            prefix = f"{block.list_index})" if block.ordered else "•"
            return f"Список (ур. {block.level}) {prefix}", block.text[:70], False
        if bt == BlockType.PARAGRAPH and block.meta.get("kind") == "abstract_stats":
            return (
                "Автостатистика реферата",
                "Отчёт N с., X рис., Y табл., Z источн., W прил.",
                False,
            )
        if bt == BlockType.PARAGRAPH and block.meta.get("kind") == "abstract_keywords":
            return "Ключевые слова", block.text[:70], False
        return "Абзац", block.text[:70], False

    GOST_SNIPPETS: tuple[tuple[str, str, str], ...] = (
        (
            "abstract",
            "Реферат",
            "## РЕФЕРАТ\n\n"
            "[АВТОСТАТИСТИКА РЕФЕРАТА]\n\n"
            "Ключевые слова: ТЕРМИН 1, ТЕРМИН 2, ТЕРМИН 3\n\n"
            "Объём и содержание работы: краткое описание цели, методов и результатов.\n",
        ),
        (
            "terms",
            "Термины и определения",
            "## ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ\n\n"
            "| Термин | Определение |\n"
            "|---|---|\n"
            "| Алгоритм | точное предписание, определяющее вычислительный процесс |\n"
            "| Интерфейс | граница взаимодействия между программными компонентами |\n",
        ),
        (
            "abbreviations",
            "Перечень сокращений",
            "## ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ\n\n"
            "| Обозначение | Расшифровка |\n"
            "|---|---|\n"
            "| БД | база данных |\n"
            "| ОС | операционная система |\n"
            "| API | программный интерфейс приложения |\n",
        ),
        (
            "note_single",
            "Примечание",
            "Примечание — Текст примечания.\n",
        ),
        (
            "note_group",
            "Примечания (список)",
            "Примечания\n1 Текст первого примечания.\n2 Текст второго примечания.\n",
        ),
        (
            "table_source",
            "Источник к таблице",
            "Источник: составлено автором по результатам эксперимента.\n",
        ),
        (
            "figure_note",
            "Подрисуночный текст",
            "Подрисуночный текст: 1 — первый элемент; 2 — второй элемент.\n",
        ),
        (
            "appendix",
            "Приложение",
            "## ПРИЛОЖЕНИЕ: Название приложения\n\nТекст приложения.\n",
        ),
    )

    def _populate_gost_snippets_menu(self, menu: QMenu) -> None:
        for key, label, _template in self.GOST_SNIPPETS:
            act = QAction(label, menu)
            act.triggered.connect(lambda _checked=False, k=key: self.insert_gost_snippet(k))
            menu.addAction(act)

    def insert_text_into_editor(self, text: str, *, status_message: str = "") -> bool:
        """Вставить произвольный Markdown-фрагмент в текущую позицию курсора вкладки 2."""
        clean = (text or "").strip("\r\n")
        if not clean or not hasattr(self, "markdown_edit"):
            return False
        self.tabs.setCurrentIndex(1)
        cursor = self.markdown_edit.textCursor()
        existing = self.markdown_edit.toPlainText()
        pos = cursor.position()
        prefix = ""
        if pos > 0:
            before = existing[:pos]
            if not before.endswith("\n\n"):
                prefix = "\n" if before.endswith("\n") else "\n\n"
        suffix = "\n" if pos < len(existing) and not existing[pos:].startswith("\n") else ""
        cursor.beginEditBlock()
        cursor.insertText(prefix + clean + suffix)
        cursor.endEditBlock()
        self.markdown_edit.setTextCursor(cursor)
        self.markdown_edit.setFocus()
        if status_message:
            self.statusBar().showMessage(status_message, 3500)
        return True

    def open_gost_cheatsheet_dialog(self) -> GostCheatsheetDialog:
        """Открыть (или активировать) немодальную офлайн-шпаргалку ГОСТ ГУАП."""
        if self._cheatsheet_dialog is None:
            dlg = GostCheatsheetDialog(parent=self)
            dlg.insert_example_requested.connect(
                lambda example: self.insert_text_into_editor(
                    example,
                    status_message="Пример из шпаргалки ГОСТ вставлен в редактор",
                )
            )
            self._cheatsheet_dialog = dlg
        self._cheatsheet_dialog.refresh_theme()
        self._cheatsheet_dialog.show()
        self._cheatsheet_dialog.raise_()
        self._cheatsheet_dialog.activateWindow()
        return self._cheatsheet_dialog

    def insert_gost_snippet(self, snippet_key: str) -> bool:
        """Вставить ГОСТ-шаблон в редактор Markdown в позицию курсора."""
        template = next(
            (tpl for key, _lbl, tpl in self.GOST_SNIPPETS if key == snippet_key),
            None,
        )
        if template is None:
            return False
        return self.insert_text_into_editor(template)

    def _on_load_markdown_file(self) -> None:
        path_str, _ = QFileDialog.getOpenFileName(
            self,
            "Загрузить текст отчёта",
            "",
            "Markdown и текст (*.md *.txt);;Все файлы (*.*)",
        )
        if not path_str:
            return
        try:
            text = Path(path_str).read_text(encoding="utf-8")
        except UnicodeDecodeError:
            text = Path(path_str).read_text(encoding="cp1251", errors="replace")
        except OSError as exc:
            QMessageBox.critical(self, "Ошибка чтения", str(exc))
            return
        self.markdown_edit.setPlainText(text)
        self.parse_current_markdown()

    def _on_insert_chart_figure_slot(self, caption: str, png_path: str) -> None:
        """Вставить новый плейсхолдер рисунка в Markdown, переразобрать и прикрепить график."""
        doc = self.current_document()
        existing_figs = (
            sum(1 for b in doc.blocks if b.block_type in (BlockType.FIGURE, BlockType.DIAGRAM))
            if doc is not None
            else 0
        )
        next_num = existing_figs + 1
        placeholder = f"[ВСТАВИТЬ СКРИНШОТ — Рисунок {next_num} – {caption}]"

        cur_text = self.markdown_edit.toPlainText().rstrip()
        new_text = f"{cur_text}\n\n{placeholder}\n" if cur_text else f"{placeholder}\n"
        self.markdown_edit.setPlainText(new_text)

        result = self.parse_current_markdown()
        figure_slots = [
            b.slot_id for b in result.document.blocks if b.block_type == BlockType.FIGURE
        ]
        if figure_slots:
            new_slot_id = figure_slots[-1]
            card = self.assets_panel.slot_cards().get(new_slot_id)
            if card is not None and hasattr(card, "append_managed_file"):
                card.append_managed_file(png_path)
                self.assets_panel.focus_slot(new_slot_id)
        self._refresh_validation()
        self.statusBar().showMessage(
            f"Изображение сохранено (300 DPI) и добавлено как Рисунок {next_num}",
            5000,
        )

    def _on_insert_flowchart_block(self, gost_flow_code: str, caption: str) -> None:
        """Вставить кодовый блок ```gost-flow и подпись Рисунок N во вкладку 2 и переразобрать."""
        doc = self.current_document()
        existing_figs = (
            sum(1 for b in doc.blocks if b.block_type in (BlockType.FIGURE, BlockType.DIAGRAM))
            if doc is not None
            else 0
        )
        next_num = existing_figs + 1
        snippet = (
            f"```gost-flow\n"
            f"{gost_flow_code.strip()}\n"
            f"```\n"
            f"Рисунок {next_num} – {caption}"
        )
        cur_text = self.markdown_edit.toPlainText().rstrip()
        new_text = f"{cur_text}\n\n{snippet}\n" if cur_text else f"{snippet}\n"
        self.markdown_edit.setPlainText(new_text)
        self.parse_current_markdown()
        self.tabs.setCurrentIndex(1)
        self.statusBar().showMessage(
            f"Блок-схема gost-flow вставлена в текст как Рисунок {next_num}",
            5000,
        )

    def _on_insert_markdown_snippet(self, snippet: str, status_msg: str) -> None:
        """Вставить готовый Markdown-фрагмент (например, дерево каталогов) во вкладку 2."""
        cur_text = self.markdown_edit.toPlainText().rstrip()
        clean = snippet.strip()
        new_text = f"{cur_text}\n\n{clean}\n" if cur_text else f"{clean}\n"
        self.markdown_edit.setPlainText(new_text)
        self.parse_current_markdown()
        self.tabs.setCurrentIndex(1)
        self.set_dirty(True)
        if status_msg:
            self.statusBar().showMessage(status_msg, 5000)

    def _on_clear_markdown(self) -> None:
        self.markdown_edit.clear()
        self._parse_result = None
        self._last_parsed_markdown = None
        self.structure_tree.clear()
        self.parser_warnings_list.clear()
        self.title_form.set_title_hints({})
        self.assets_panel.set_document(ReportDocument(), {})
        set_badge_style(self.parse_status_badge, "neutral", "Не разобран")
        self._refresh_validation()

    # ------------------------------------------------------------------
    # Валидация и сборка DOCX
    # ------------------------------------------------------------------

    def _mermaid_cache_dirs(self) -> list[Path]:
        dirs: list[Path] = [DEFAULT_MERMAID_CACHE_DIR]
        if self._project_mermaid_cache_dir is not None:
            dirs.append(self._project_mermaid_cache_dir)
        return dirs

    def _refresh_validation(self, *, force_rerender: bool = False) -> list[ValidationIssue]:
        doc = self.current_document()
        if doc is None:
            self.issues_list.clear()
            self._last_issues = []
            set_badge_style(self.validation_badge, "neutral", "Текст не разобран")
            set_badge_style(self.export_summary_badge, "neutral", "Текст не разобран")
            self.issues_list.addItem(
                QListWidgetItem("Перейдите на вкладку «Текст отчёта» и нажмите «Разобрать текст».")
            )
            self._update_parser_warnings_list()
            return []

        assets = self.assets_panel.get_assets()
        issues = validate_report(
            doc,
            assets=assets,
            options=doc.options,
            mermaid_cache_dirs=self._mermaid_cache_dirs(),
            raw_markdown=self.markdown_edit.toPlainText(),
            doc_type=self._doc_type,
        )
        same_issues_rendered = (
            bool(issues)
            and issues == self._last_issues
            and self.issues_list.count() == len(issues)
            and self.issues_list.item(0) is not None
            and isinstance(
                self.issues_list.item(0).data(Qt.ItemDataRole.UserRole),
                ValidationIssue,
            )
        )
        self._last_issues = issues

        errors_count = sum(1 for i in issues if i.level == IssueLevel.ERROR)
        warnings_count = sum(1 for i in issues if i.level == IssueLevel.WARNING)

        if errors_count > 0:
            msg = f"Ошибок: {errors_count}" + (f" | Предупр.: {warnings_count}" if warnings_count else "")
            set_badge_style(self.validation_badge, "error", msg)
            set_badge_style(self.export_summary_badge, "error", msg)
        elif warnings_count > 0:
            msg = f"Готово (предупр.: {warnings_count})"
            set_badge_style(self.validation_badge, "warning", msg)
            set_badge_style(self.export_summary_badge, "warning", msg)
        else:
            set_badge_style(self.validation_badge, "ok", "OK — ошибок нет")
            set_badge_style(self.export_summary_badge, "ok", "OK — ошибок нет")

        if force_rerender or not same_issues_rendered:
            self.issues_list.clear()
            if not issues:
                ok_item = QListWidgetItem("✓ Проверка пройдена без ошибок и предупреждений.")
                ok_item.setForeground(QColor(theme_colors()["text_ok"]))
                self.issues_list.addItem(ok_item)
            else:
                for issue in issues:
                    line_suffix = (
                        f" (стр. {issue.source_line})" if issue.source_line is not None else ""
                    )
                    item = QListWidgetItem(f"{issue}{line_suffix}")
                    item.setData(Qt.ItemDataRole.UserRole, issue)
                    if issue.target_tab == "text" and issue.source_line is not None:
                        item.setToolTip(
                            f"Нажмите, чтобы перейти к строке {issue.source_line} в тексте отчёта"
                        )
                    elif issue.target_tab == "assets" and issue.slot_id:
                        item.setToolTip("Нажмите, чтобы перейти к карточке слота во вкладке «Вложения»")
                    elif issue.target_tab == "title":
                        item.setToolTip("Нажмите, чтобы перейти на вкладку «Титульный лист и настройки»")
                    colors = theme_colors()
                    if issue.level == IssueLevel.ERROR:
                        item.setForeground(QColor(colors["text_error"]))
                    else:
                        item.setForeground(QColor(colors["text_warning"]))
                    self.issues_list.addItem(item)

        self._update_parser_warnings_list()
        self._refresh_linter()
        return issues

    def _refresh_linter(self) -> list[LintIssue]:
        if not hasattr(self, "linter_issues_list"):
            return []
        self.linter_issues_list.clear()
        text = self.markdown_edit.toPlainText()
        if not text.strip():
            self._last_lint_issues = []
            set_badge_style(self.linter_summary_badge, "neutral", "Нет текста")
            self.linter_issues_list.addItem(
                QListWidgetItem("Добавьте текст отчёта на вкладке 2 для проверки типографики и стиля.")
            )
            return []

        lint_issues = lint_markdown_report(text)
        self._last_lint_issues = lint_issues
        if not lint_issues:
            set_badge_style(self.linter_summary_badge, "ok", "Замечаний нет")
            ok_item = QListWidgetItem("✓ Замечаний линтера и типографики не обнаружено.")
            ok_item.setForeground(QColor(theme_colors()["text_ok"]))
            self.linter_issues_list.addItem(ok_item)
            return []

        warn_count = sum(1 for i in lint_issues if i.severity == "warning")
        fix_count = sum(1 for i in lint_issues if i.auto_fixable)
        badge_level = "warning" if warn_count > 0 else "neutral"
        set_badge_style(
            self.linter_summary_badge,
            badge_level,
            f"Замечаний: {len(lint_issues)} (автофикс: {fix_count})",
        )
        for li in lint_issues:
            tag = " [автофикс]" if li.auto_fixable else ""
            item = QListWidgetItem(f"{li}{tag}")
            item.setData(Qt.ItemDataRole.UserRole, li)
            item.setToolTip(
                f"Строка {li.source_line}: {li.snippet}\nНажмите для перехода во вкладку 2."
            )
            colors = theme_colors()
            item.setForeground(
                QColor(colors["text_warning"] if li.severity == "warning" else colors["text_info"])
            )
            self.linter_issues_list.addItem(item)
        return lint_issues

    def apply_typography_autofix(self) -> dict[str, int]:
        """Применить безопасный автофикс типографики с поддержкой отмены одним Ctrl+Z."""
        original = self.markdown_edit.toPlainText()
        fixed, stats = apply_safe_typography_fixes(original)
        if stats["total"] == 0 or fixed == original:
            self.statusBar().showMessage("Автофикс типографики: исправлений не требуется", 4000)
            self._refresh_validation()
            return stats

        cursor = self.markdown_edit.textCursor()
        old_pos = cursor.position()
        scroll_bar = self.markdown_edit.verticalScrollBar()
        old_scroll = scroll_bar.value() if scroll_bar is not None else 0

        cursor.beginEditBlock()
        try:
            cursor.select(QTextCursor.SelectionType.Document)
            cursor.insertText(fixed)
        finally:
            cursor.endEditBlock()

        new_pos = min(old_pos, len(self.markdown_edit.toPlainText()))
        cursor.setPosition(new_pos)
        self.markdown_edit.setTextCursor(cursor)
        if scroll_bar is not None:
            scroll_bar.setValue(old_scroll)

        self._refresh_validation()
        self.statusBar().showMessage(
            f"Автофикс типографики: исправлено {stats['total']} "
            f"(NBSP: {stats['nbsp']}, кавычки: {stats['quotes']}, пробелы: {stats['spaces']}). "
            "Отмена — Ctrl+Z.",
            6000,
        )
        return stats

    def open_bibliography_dialog(self) -> BibliographyDialog:
        """Открыть немодальный конструктор библиографии ГОСТ Р 7.0.100-2018."""
        current_md = self.markdown_edit.toPlainText()
        if self._bibliography_dialog is None:
            self._bibliography_dialog = BibliographyDialog(
                current_md,
                on_apply=self.apply_bibliography_markdown,
                on_insert_citation=self.insert_citation_into_editor,
                markdown_provider=self.markdown_edit.toPlainText,
                parent=self,
            )
        else:
            self._bibliography_dialog.load_from_markdown(current_md)
        self._bibliography_dialog.show()
        self._bibliography_dialog.raise_()
        self._bibliography_dialog.activateWindow()
        return self._bibliography_dialog

    def ensure_markdown_parsed(self) -> ParseResult | None:
        """Пересобрать AST отчёта, если текст во вкладке 2 изменился после последнего парсинга."""
        text = self.markdown_edit.toPlainText()
        if not text.strip():
            return self._parse_result
        if self._parse_result is None or self._last_parsed_markdown != text:
            return self.parse_current_markdown()
        return self._parse_result

    def _on_tab_changed(self, index: int) -> None:
        if index == 3:
            self.ensure_markdown_parsed()

    def insert_citation_into_editor(self, number: int) -> None:
        """Вставить ссылку ``[N]`` в текущую позицию курсора редактора вкладки 2."""
        cursor = self.markdown_edit.textCursor()
        text = self.markdown_edit.toPlainText()
        pos = cursor.selectionStart()
        need_leading_space = (
            pos > 0
            and not text[pos - 1].isspace()
            and text[pos - 1] not in ("(", "[", "«", '"')
        )
        snippet = f" [{number}]" if need_leading_space else f"[{number}]"
        cursor.beginEditBlock()
        try:
            cursor.insertText(snippet)
        finally:
            cursor.endEditBlock()
        self.markdown_edit.setTextCursor(cursor)
        self.set_dirty(True)
        self.parse_current_markdown()
        self.statusBar().showMessage(f"Вставлена ссылка [{number}] в текст отчёта", 3000)

    def apply_bibliography_markdown(
        self,
        new_markdown: str,
        enable_references: bool = True,
    ) -> None:
        """Заменить текст отчёта обновлённым вариантом библиографии одним Ctrl+Z."""
        cursor = self.markdown_edit.textCursor()
        old_pos = cursor.position()
        scroll_bar = self.markdown_edit.verticalScrollBar()
        old_scroll = scroll_bar.value() if scroll_bar is not None else 0

        cursor.beginEditBlock()
        try:
            cursor.select(QTextCursor.SelectionType.Document)
            cursor.insertText(new_markdown)
        finally:
            cursor.endEditBlock()

        new_pos = min(old_pos, len(self.markdown_edit.toPlainText()))
        cursor.setPosition(new_pos)
        self.markdown_edit.setTextCursor(cursor)
        if scroll_bar is not None:
            scroll_bar.setValue(old_scroll)

        if enable_references and not self.include_references_check.isChecked():
            self.include_references_check.setChecked(True)

        self.set_dirty(True)
        self.parse_current_markdown()
        self.statusBar().showMessage(
            "Список использованных источников обновлён. Отмена — Ctrl+Z.", 5000
        )

    def _on_linter_issue_clicked(self, item: QListWidgetItem) -> None:
        li = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(li, LintIssue):
            self.tabs.setCurrentIndex(1)
            level = IssueLevel.WARNING if li.severity == "warning" else None
            self.jump_to_markdown_line(li.source_line, level=level)

    # ------------------------------------------------------------------
    # Навигация по замечаниям и дереву структуры
    # ------------------------------------------------------------------

    def _show_status_message(self, message: str) -> None:
        self.statusBar().showMessage(message, 4000)

    def _clear_markdown_highlight(self) -> None:
        if self.markdown_edit.extraSelections():
            self.markdown_edit.setExtraSelections([])

    def jump_to_markdown_line(
        self,
        line_number: int,
        level: IssueLevel | None = None,
    ) -> bool:
        """Перевести курсор на 1-based строку Markdown и подсветить её."""
        doc = self.markdown_edit.document()
        if doc is None or doc.blockCount() == 0:
            return False
        block_idx = max(0, min(line_number - 1, doc.blockCount() - 1))
        block = doc.findBlockByNumber(block_idx)
        if not block.isValid():
            return False

        cursor = QTextCursor(block)
        self.markdown_edit.setTextCursor(cursor)
        self.markdown_edit.centerCursor()
        self.markdown_edit.setFocus()

        selection = QTextEdit.ExtraSelection()
        colors = theme_colors()
        if level == IssueLevel.ERROR:
            bg = QColor(colors["text_error"])
            bg.setAlpha(68)
        elif level == IssueLevel.WARNING:
            bg = QColor(colors["text_warning"])
            bg.setAlpha(68)
        else:
            bg = QColor(colors["accent"])
            bg.setAlpha(58)
        selection.format.setBackground(bg)
        selection.format.setProperty(QTextFormat.Property.FullWidthSelection, True)
        selection.cursor = cursor
        selection.cursor.clearSelection()
        self.markdown_edit.setExtraSelections([selection])
        self.statusBar().showMessage(f"Переход к строке {block_idx + 1}", 3000)
        return True

    def navigate_to_issue(self, issue: ValidationIssue) -> bool:
        """Перейти к проблемному месту по метаданным ValidationIssue."""
        if issue.target_tab == "text" and issue.source_line is not None:
            self.tabs.setCurrentIndex(1)
            return self.jump_to_markdown_line(issue.source_line, level=issue.level)
        if issue.target_tab == "assets" and issue.slot_id:
            self.tabs.setCurrentIndex(2)
            focused = self.assets_panel.focus_slot(issue.slot_id)
            if focused:
                self.statusBar().showMessage(f"Переход к слоту {issue.slot_id}", 3000)
            return focused
        if issue.target_tab == "title":
            self.tabs.setCurrentIndex(0)
            self.statusBar().showMessage("Переход к настройкам титульного листа", 3000)
            return True
        return False

    def _on_issue_item_clicked(self, item: QListWidgetItem) -> None:
        issue = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(issue, ValidationIssue):
            self.navigate_to_issue(issue)

    def _on_structure_item_clicked(self, item: QTreeWidgetItem, _column: int = 0) -> None:
        source_line = item.data(0, Qt.ItemDataRole.UserRole)
        if isinstance(source_line, int):
            self.jump_to_markdown_line(source_line)

    def _on_parser_warning_clicked(self, item: QListWidgetItem) -> None:
        data = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(data, int):
            self.jump_to_markdown_line(data, level=IssueLevel.WARNING)
        elif data == "open_export_tab":
            self.tabs.setCurrentIndex(3)

    def _suggested_docx_name(self) -> str:
        return suggest_output_filename(
            self.doc_type(),
            self.title_form.get_title_data(),
            self.title_form.get_extra_meta(),
            standalone_title=False,
        )

    def _on_build_docx(self) -> None:
        if is_presentation_doc_type(self._doc_type):
            self._build_presentation_from_tab4()
            return
        self.ensure_markdown_parsed()
        if self._parse_result is None:
            QMessageBox.warning(
                self,
                "Нет текста отчёта",
                "Сначала вставьте текст отчёта на вкладке «Текст отчёта» и нажмите «Разобрать текст».",
            )
            return

        doc = self.current_document()
        if doc is None or not doc.blocks:
            QMessageBox.warning(
                self,
                "Пустой отчёт",
                "В разобранном тексте нет ни одного блока документа.",
            )
            return

        issues = self._refresh_validation()
        if has_errors(issues):
            err_lines = [f"• {i.message}" for i in issues if i.level == IssueLevel.ERROR]
            QMessageBox.warning(
                self,
                "Сборка заблокирована",
                "Устраните ошибки перед сборкой .docx:\n\n" + "\n".join(err_lines[:10]),
            )
            return

        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "Сохранить отчёт DOCX",
            self._suggested_docx_name(),
            "Документ Word (*.docx)",
        )
        if not file_path:
            return
        if not file_path.lower().endswith(".docx"):
            file_path += ".docx"

        self._start_build_worker(doc, Path(file_path), self.assets_panel.get_assets())

    def _clear_pdf_preview(self, message: str | None = None) -> None:
        if self._pdf_renderer is not None:
            self._pdf_renderer.close()
            self._pdf_renderer = None
        old_dir = self._preview_temp_dir
        self._preview_temp_dir = None
        self._last_pdf_path = None
        if old_dir is not None:
            cleanup_preview_path(old_dir)
        if hasattr(self, "save_pdf_btn"):
            self.save_pdf_btn.setEnabled(False)
        if hasattr(self, "pdf_preview_panel"):
            if message is not None:
                self.pdf_preview_panel.clear_preview(message)
            else:
                self.pdf_preview_panel.clear_preview()

    def _start_build_worker(
        self,
        doc: ReportDocument,
        output_path: Path,
        assets: Mapping[str, Sequence[str]],
    ) -> None:
        self._clear_pdf_preview("Выполняется сборка документа...")
        self.build_docx_btn.setEnabled(False)
        self.build_progress.setVisible(True)
        self.build_result_label.setVisible(False)
        self.statusBar().showMessage("Сборка документа .docx...")

        base_dir = self._project_path.parent if self._project_path else None
        use_word = (
            self.use_word_postprocess_check.isEnabled()
            and self.use_word_postprocess_check.isChecked()
        )
        show_pdf = (
            self.show_pdf_preview_check.isEnabled()
            and self.show_pdf_preview_check.isChecked()
        )
        self._last_build_used_external_engine = bool(
            (use_word and self._office_status.word_available)
            or (show_pdf and self._office_status.pdf_available)
        )
        worker = BuildReportWorker(
            doc,
            output_path,
            assets,
            base_dir=base_dir,
            office_status=self._office_status,
            use_word_postprocess=use_word,
            show_pdf_preview=show_pdf,
            extra_mermaid_cache_dirs=(
                [self._project_mermaid_cache_dir]
                if self._project_mermaid_cache_dir is not None
                else []
            ),
            parent=self,
        )
        worker.progress_text.connect(self._on_build_progress_text)
        worker.finished_ok.connect(self._on_build_finished)
        worker.failed.connect(self._on_build_failed)
        worker.finished.connect(worker.deleteLater)
        self._build_worker = worker
        worker.start()

    def _on_build_progress_text(self, text: str) -> None:
        self.statusBar().showMessage(text)

    def _on_build_finished(self, result: BuildWorkerResult) -> None:
        self._build_worker = None
        self.build_docx_btn.setEnabled(True)
        self.build_progress.setVisible(False)
        self._last_docx_path = result.docx_path
        self.open_docx_btn.setEnabled(True)
        self.open_folder_btn.setEnabled(True)

        # Заменяем временный PDF-предпросмотр новым
        self._clear_pdf_preview()
        self._preview_temp_dir = result.preview_dir
        self._last_pdf_path = result.pdf_path

        if result.pdf_path is not None and result.pdf_path.is_file():
            self.save_pdf_btn.setEnabled(True)
            if result.thumbnails and is_pymupdf_available():
                try:
                    self._pdf_renderer = PdfPreviewRenderer(result.pdf_path)
                    self.pdf_preview_panel.set_preview(self._pdf_renderer, result.thumbnails)
                    self.pdf_preview_panel.setVisible(self.show_pdf_preview_check.isChecked())
                except Exception as exc:  # noqa: BLE001
                    self.pdf_preview_panel.clear_preview(
                        f"Не удалось открыть PDF для предпросмотра: {exc}"
                    )
            elif result.preview_warning:
                self.pdf_preview_panel.clear_preview(result.preview_warning)

        lines = [f"Отчёт успешно сформирован: {self._last_docx_path}"]
        if result.companion_paths:
            comp_names = ", ".join(p.name for p in result.companion_paths)
            lines.append(f"Сопутствующие бланки: {comp_names}")
        post = result.postprocess
        all_warnings: list[str] = []

        if post is not None:
            details: list[str] = []
            if post.backend_used == "word":
                if post.toc_updated:
                    details.append("оглавление и поля обновлены в MS Word")
                elif self.use_word_postprocess_check.isChecked():
                    details.append("поля обновлены в MS Word")
                if post.tables_split > 0:
                    details.append(f"выполнено разбиений таблиц: {post.tables_split}")
                if post.pdf_path is not None:
                    if post.pdf_backend_used == "libreoffice":
                        details.append("предпросмотр PDF сформирован через LibreOffice")
                    else:
                        details.append("PDF сформирован через MS Word")
            elif post.backend_used == "libreoffice" and post.pdf_path is not None:
                details.append("предпросмотр PDF сформирован через LibreOffice")
            if details:
                lines.append("Постобработка: " + "; ".join(details) + ".")
            all_warnings.extend(post.warnings)

        if result.preview_warning:
            all_warnings.append(result.preview_warning)

        if (
            (result.pdf_path is None or not result.pdf_path.is_file())
            and all_warnings
            and self.show_pdf_preview_check.isChecked()
        ):
            self.pdf_preview_panel.clear_preview(all_warnings[0])
            self.pdf_preview_panel.setVisible(True)

        toc_was_updated = bool(post and post.toc_updated)
        if self.include_toc_check.isChecked() and not toc_was_updated:
            lines.append(
                "Подсказка: включено автооглавление — при открытии файла в Microsoft Word "
                "нажмите «Да» в диалоге обновления полей (или F9 на блоке Содержания)."
            )

        if all_warnings:
            for w in all_warnings:
                lines.append(f"Предупреждение: {w}")

        msg = "\n".join(lines)
        self.build_result_label.setText(msg)
        set_badge_style(
            self.build_result_label,
            "warning" if all_warnings else "ok",
            msg,
        )
        self.build_result_label.setVisible(True)
        if all_warnings:
            self.statusBar().showMessage(
                f"Сохранено: {self._last_docx_path.name} — {all_warnings[0]}", 8000
            )
        else:
            self.statusBar().showMessage(f"Сохранено: {self._last_docx_path.name}", 5000)

        used_external = bool(result.used_external_engine)
        if all_warnings:
            notify_text = (
                f"Отчёт сформирован с предупреждением: {self._last_docx_path.name}\n"
                f"{all_warnings[0]}"
            )
            self._notify_long_build_finished(
                used_external_engine=used_external,
                message=notify_text,
                is_warning=True,
            )
        else:
            self._notify_long_build_finished(
                used_external_engine=used_external,
                message=f"Отчёт готов: {self._last_docx_path.name}",
                is_warning=False,
            )

    def _on_build_failed(self, error_text: str) -> None:
        self._build_worker = None
        self.build_docx_btn.setEnabled(True)
        self.build_progress.setVisible(False)
        self._clear_pdf_preview("Сборка завершилась с ошибкой.")
        set_badge_style(self.build_result_label, "error", f"Ошибка сборки: {error_text}")
        self.build_result_label.setVisible(True)
        self.statusBar().showMessage("Ошибка сборки DOCX", 5000)
        self._notify_long_build_finished(
            used_external_engine=self._last_build_used_external_engine,
            message=f"Ошибка сборки отчёта: {error_text}",
            is_warning=True,
        )
        QMessageBox.critical(self, "Ошибка сборки DOCX", error_text)

    def _on_build_vkr_bundle(self) -> None:
        if self._build_worker is not None and self._build_worker.isRunning():
            return
        if self._vkr_bundle_worker is not None and self._vkr_bundle_worker.isRunning():
            return

        self.ensure_markdown_parsed()
        if self._parse_result is None:
            QMessageBox.warning(
                self,
                "Нет текста отчёта",
                "Сначала вставьте текст ВКР на вкладке «Текст отчёта» и нажмите «Разобрать текст».",
            )
            return

        doc = self.current_document()
        if doc is None or not doc.blocks:
            QMessageBox.warning(
                self,
                "Пустой отчёт",
                "В разобранном тексте нет ни одного блока документа.",
            )
            return

        issues = self._refresh_validation()
        if has_errors(issues):
            err_lines = [f"• {i.message}" for i in issues if i.level == IssueLevel.ERROR]
            QMessageBox.warning(
                self,
                "Сборка заблокирована",
                "Устраните ошибки перед сборкой пакета ВКР:\n\n" + "\n".join(err_lines[:10]),
            )
            return

        default_dir = str(self._last_docx_path.parent) if self._last_docx_path else ""
        chosen_dir = QFileDialog.getExistingDirectory(
            self,
            "Выберите папку для сохранения пакета ВКР",
            default_dir,
        )
        if not chosen_dir:
            return

        self.start_vkr_bundle_export(doc, Path(chosen_dir))

    def start_vkr_bundle_export(
        self,
        doc: ReportDocument,
        output_dir: Path,
        *,
        update_fields: bool | None = None,
    ) -> None:
        """Запустить фоновый экспорт комплекта ВКР в ``output_dir``."""
        if self._vkr_bundle_worker is not None and self._vkr_bundle_worker.isRunning():
            return

        base_dir = self._project_path.parent if self._project_path else None
        if update_fields is None:
            update_fields = bool(
                self.use_word_postprocess_check.isChecked() and self._office_status.word_available
            )

        self.build_docx_btn.setEnabled(False)
        self.build_vkr_bundle_btn.setEnabled(False)
        self.build_progress.setVisible(True)
        self.build_result_label.setVisible(True)
        set_badge_style(self.build_result_label, "neutral", "Идёт сборка пакета ВКР...")

        include_pptx = (
            self.include_pptx_in_vkr_check.isChecked()
            if hasattr(self, "include_pptx_in_vkr_check")
            else False
        )
        worker = VkrBundleWorker(
            report=doc,
            output_dir=output_dir,
            assets=self.assets_panel.get_assets(),
            base_dir=base_dir,
            office_status=self._office_status,
            update_fields=update_fields,
            include_pptx=include_pptx,
            presentation_spec=self._presentation_spec,
            extra_mermaid_cache_dirs=(
                [self._project_mermaid_cache_dir]
                if self._project_mermaid_cache_dir is not None
                else []
            ),
            parent=self,
        )
        worker.progress_text.connect(self._on_build_progress_text)
        worker.finished_ok.connect(self._on_vkr_bundle_finished)
        worker.failed.connect(self._on_vkr_bundle_failed)
        worker.finished.connect(worker.deleteLater)
        self._vkr_bundle_worker = worker
        worker.start()

    def _on_vkr_bundle_finished(self, result: VkrBundleResult) -> None:
        self._vkr_bundle_worker = None
        self.build_docx_btn.setEnabled(True)
        self.build_vkr_bundle_btn.setEnabled(True)
        self.build_progress.setVisible(False)
        self._last_docx_path = result.main_docx_path
        if getattr(result, "pptx_path", None) is not None:
            self._last_pptx_path = result.pptx_path
        self.open_docx_btn.setEnabled(True)
        self.open_folder_btn.setEnabled(True)

        lines = [f"Пакет ВКР собран в папку: {result.output_dir}"]
        for path, desc in result.created_files:
            lines.append(f"• {desc}: {path.name}")
        if result.fields_updated:
            lines.append("Поля и содержание основного .docx обновлены в MS Word.")
        if result.warnings:
            lines.append("Предупреждения:")
            lines.extend(f"• {w}" for w in result.warnings)
            set_badge_style(self.build_result_label, "warning", "\n".join(lines))
        else:
            set_badge_style(self.build_result_label, "ok", "\n".join(lines))
        self.build_result_label.setVisible(True)
        self.statusBar().showMessage(
            f"Пакет ВКР готов: {len(result.created_files)} файл(ов)", 8000
        )

    def _on_vkr_bundle_failed(self, error_text: str) -> None:
        self._vkr_bundle_worker = None
        self.build_docx_btn.setEnabled(True)
        self.build_vkr_bundle_btn.setEnabled(True)
        self.build_progress.setVisible(False)
        set_badge_style(self.build_result_label, "error", f"Ошибка сборки пакета ВКР: {error_text}")
        self.build_result_label.setVisible(True)
        self.statusBar().showMessage(f"Ошибка сборки пакета ВКР: {error_text}", 8000)
        QMessageBox.critical(self, "Ошибка сборки пакета ВКР", error_text)

    def _ensure_tray_icon(self) -> QSystemTrayIcon | None:
        """Лениво создать QSystemTrayIcon, если системный трей доступен."""
        if not QSystemTrayIcon.isSystemTrayAvailable():
            return None
        if self._tray_icon is None:
            tray = QSystemTrayIcon(self._app_icon, self)
            tray.setToolTip(f"{APP_NAME} v{APP_VERSION}")
            self._tray_icon = tray
        if not self._tray_icon.isVisible():
            self._tray_icon.show()
        return self._tray_icon

    def _cleanup_tray_icon(self) -> None:
        """Скрыть и освободить иконку трея при закрытии окна."""
        if self._tray_icon is not None:
            self._tray_icon.hide()
            self._tray_icon.deleteLater()
            self._tray_icon = None

    def _notify_long_build_finished(
        self,
        *,
        used_external_engine: bool,
        message: str,
        is_warning: bool = False,
    ) -> bool:
        """Показать нативное системное уведомление Windows и подсветить окно, если оно не в фокусе."""
        if not used_external_engine:
            return False
        if not (self.isMinimized() or not self.isActiveWindow()):
            return False

        QApplication.alert(self)
        tray = self._ensure_tray_icon()
        if tray is None:
            return False

        icon = (
            QSystemTrayIcon.MessageIcon.Warning
            if is_warning
            else QSystemTrayIcon.MessageIcon.Information
        )
        tray.showMessage(APP_NAME, message, icon, 6000)
        return True

    def _on_save_pdf(self) -> None:
        if self._last_pdf_path is None or not self._last_pdf_path.is_file():
            QMessageBox.information(
                self,
                "PDF не готов",
                "Сначала сформируйте отчёт с включённым предпросмотром PDF.",
            )
            return

        if self._last_docx_path is not None:
            default_pdf = str(self._last_docx_path.with_suffix(".pdf"))
        else:
            default_pdf = str(Path(self._suggested_docx_name()).with_suffix(".pdf"))

        target_path, _ = QFileDialog.getSaveFileName(
            self,
            "Сохранить отчёт PDF",
            default_pdf,
            "Документ PDF (*.pdf)",
        )
        if not target_path:
            return
        if not target_path.lower().endswith(".pdf"):
            target_path += ".pdf"

        try:
            shutil.copy2(self._last_pdf_path, target_path)
        except OSError as exc:
            QMessageBox.critical(self, "Ошибка сохранения PDF", str(exc))
            return
        self.statusBar().showMessage(f"PDF сохранён: {Path(target_path).name}", 5000)

    def _open_last_docx(self) -> None:
        target = (
            self._last_pptx_path
            if is_presentation_doc_type(self._doc_type) and self._last_pptx_path is not None
            else self._last_docx_path
        )
        if target and target.exists():
            if sys.platform == "win32" and hasattr(os, "startfile"):
                try:
                    os.startfile(str(target))  # type: ignore[attr-defined]
                    return
                except OSError:
                    pass
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(target)))

    def _open_last_folder(self) -> None:
        target = (
            self._last_pptx_path
            if is_presentation_doc_type(self._doc_type) and self._last_pptx_path is not None
            else self._last_docx_path
        )
        if target and target.parent.exists():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(target.parent)))

    # ------------------------------------------------------------------
    # Проекты .gostrep и отдельное окно титульника
    # ------------------------------------------------------------------

    def open_profile_editor_dialog(self) -> ProfileEditorDialog:
        """Открыть диалог управления JSON-профилями оформления."""
        dlg = ProfileEditorDialog(
            self._profile_manager,
            initial_profile_id=self.options_widget.active_profile_id(),
            parent=self,
        )
        dlg.profiles_changed.connect(self._on_profiles_updated)
        self._profile_editor_dialog = dlg
        dlg.exec()
        self._profile_editor_dialog = None
        return dlg

    def _on_profiles_updated(self) -> None:
        current_id = self.options_widget.active_profile_id()
        current_overrides = self.options_widget.active_profile_overrides()
        self.options_widget.reload_profiles(select_id=current_id)
        # Обновляем эффективные параметры из отредактированного профиля (сохраняя переопределения проекта)
        resolved = self._profile_manager.resolve_options(
            current_id,
            current_overrides,
            base_options=self.get_report_options(),
        )
        self.set_report_options(resolved)
        self.statusBar().showMessage("Профили оформления обновлены", 3000)

    def to_project_draft(self) -> ProjectDraft:
        opts = self.get_report_options()
        extra_meta = self.title_form.get_extra_meta() if hasattr(self, "title_form") else dict(self._extra_meta)
        return ProjectDraft(
            title=self.title_form.get_title_data(),
            options=opts,
            markdown=self.markdown_edit.toPlainText(),
            assets=self.assets_panel.get_assets(),
            asset_sources=self.assets_panel.get_asset_sources(),
            profile_id=opts.profile_id,
            profile_overrides=dict(opts.profile_overrides),
            doc_type=self._doc_type,
            extra_meta=extra_meta,
            source_project_dir=self.assets_panel.source_project_dir(),
            snapshots=list(self._snapshots),
            presentation_spec=dict(self._presentation_spec) if isinstance(self._presentation_spec, dict) else None,
        )

    def _replace_project_temp_dir(self, new_temp_dir: Path | None) -> None:
        old_dir = self._project_temp_dir
        self._project_temp_dir = new_temp_dir
        if old_dir is not None and old_dir != new_temp_dir:
            cleanup_temp_dir(old_dir)

    def load_project_draft(
        self,
        draft: ProjectDraft,
        project_path: Path | None = None,
        temp_dir: Path | None = None,
        mermaid_cache_dir: Path | None = None,
    ) -> None:
        prev_suppress = self._suppress_dirty
        self._suppress_dirty = True
        try:
            self._clear_pdf_preview()
            self._replace_project_temp_dir(temp_dir)
            self._project_mermaid_cache_dir = mermaid_cache_dir
            self._project_path = project_path
            self._snapshots = list(getattr(draft, "snapshots", None) or [])
            raw_pres = getattr(draft, "presentation_spec", None)
            self._presentation_spec = dict(raw_pres) if isinstance(raw_pres, dict) and raw_pres else None
            self._last_pptx_path = None
            self._doc_type = draft.doc_type or "lab"
            self._extra_meta = dict(draft.extra_meta or {})
            self._profile_manually_selected = bool(draft.profile_overrides)
            self._recommended_profile_id = None
            if hasattr(self, "profile_hint_bar"):
                self.profile_hint_bar.setVisible(False)
            self._syncing_doc_type = True
            try:
                if hasattr(self, "doc_type_combo"):
                    dt_idx = self.doc_type_combo.findData(self._doc_type)
                    if dt_idx >= 0:
                        self.doc_type_combo.setCurrentIndex(dt_idx)
            finally:
                self._syncing_doc_type = False
            draft.options.profile_id = draft.profile_id or draft.options.profile_id
            draft.options.profile_overrides = dict(
                draft.profile_overrides
                if draft.profile_overrides
                else draft.options.profile_overrides
            )
            self.title_form.set_title_data(draft.title)
            self.title_form.set_extra_meta(self._extra_meta)
            self.title_form.set_doc_type(self._doc_type)
            self.assets_panel.set_source_project_dir(draft.source_project_dir or "", emit_signal=False)
            self.set_report_options(draft.options)
            if hasattr(self, "prompt_tab"):
                extra = parse_extra_meta(self._extra_meta)
                self.prompt_tab.set_doc_type(
                    self._doc_type,
                    coursework_kind=extra.coursework_kind,
                    practice_kind=extra.practice_kind,
                    practice_type=extra.practice_type,
                )
            self.markdown_edit.setPlainText(draft.markdown)

            if draft.markdown.strip():
                result = parse_markdown(draft.markdown, work_num=draft.title.work_number or "1")
                result.document.title = draft.title
                result.document.options = draft.options
                self._parse_result = result
                self._last_parsed_markdown = draft.markdown
                self.title_form.set_title_hints(result.title_hints)
                self._populate_structure_tree(result)
                self.assets_panel.set_document(
                    result.document,
                    draft.assets,
                    draft.asset_sources,
                )
                set_badge_style(
                    self.parse_status_badge,
                    "ok" if result.document.blocks else "warning",
                    f"Блоков: {len(result.document.blocks)} | Слотов: {len(result.document.slots)}",
                )
            else:
                self._parse_result = None
                self._last_parsed_markdown = None
                self.structure_tree.clear()
                self.parser_warnings_list.clear()
                self.title_form.set_title_hints({})
                self.assets_panel.set_document(ReportDocument(), {})
                set_badge_style(self.parse_status_badge, "neutral", "Не разобран")

            self._refresh_validation()
        finally:
            self._suppress_dirty = prev_suppress
        self.set_dirty(False)

    # ------------------------------------------------------------------
    # Отслеживание несохранённых изменений (dirty) и автосохранение
    # ------------------------------------------------------------------

    def is_dirty(self) -> bool:
        return self._is_dirty

    def set_dirty(self, dirty: bool) -> None:
        self._is_dirty = bool(dirty)
        self._update_window_title()

    def _mark_dirty(self) -> None:
        if self._suppress_dirty:
            return
        if not self._is_dirty:
            self.set_dirty(True)

    def _has_project_content(self) -> bool:
        if self.markdown_edit.toPlainText().strip():
            return True
        t = self.title_form.get_title_data()
        return bool(t.work_title.strip() or t.course_name.strip() or t.teacher_name.strip())

    def _update_window_title(self) -> None:
        base = f"{APP_NAME} v{APP_VERSION} — Генератор отчётов ГУАП"
        prefix = "* " if self._is_dirty else ""
        if self._project_path:
            self.setWindowTitle(f"{prefix}{self._project_path.name} — {base}")
        else:
            self.setWindowTitle(f"{prefix}{base}")

    def _confirm_discard_changes(self) -> bool:
        """Спросить о сохранении несохранённых изменений. Возвращает True, если можно продолжать."""
        if not self._is_dirty:
            return True
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Question)
        box.setWindowTitle("Несохранённые изменения")
        box.setText("В проекте есть несохранённые изменения. Сохранить перед продолжением?")
        save_btn = box.addButton("Сохранить", QMessageBox.ButtonRole.AcceptRole)
        discard_btn = box.addButton("Не сохранять", QMessageBox.ButtonRole.DestructiveRole)
        box.addButton("Отмена", QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(save_btn)
        box.exec()
        clicked = box.clickedButton()
        if clicked is discard_btn:
            return True
        if clicked is save_btn:
            if self._project_path is not None:
                try:
                    self.save_project_to(self._project_path)
                    return True
                except OSError as exc:
                    QMessageBox.critical(self, "Ошибка сохранения проекта", str(exc))
                    return False
            self._on_save_project()
            return not self._is_dirty
        return False

    def run_autosave(self) -> bool:
        """Атомарно сохранить резервную копию проекта, если есть несохранённые правки."""
        if not self._is_dirty or not self._has_project_content():
            return False
        target = self._autosave_path
        tmp_path: Path | None = None
        try:
            target.parent.mkdir(parents=True, exist_ok=True)
            fd, tmp_name = tempfile.mkstemp(
                prefix=f".{target.name}.",
                suffix=PROJECT_EXTENSION,
                dir=str(target.parent),
            )
            os.close(fd)
            tmp_path = Path(tmp_name)
            base_dir = self._project_path.parent if self._project_path else None
            result = save_project_bundle(
                self.to_project_draft(),
                tmp_path,
                base_dir=base_dir,
                mermaid_cache_dirs=self._mermaid_cache_dirs(),
            )
            os.replace(result.path, target)
            self._autosave_manager.record_autosave(
                source_project_path=self._project_path
            )
            return True
        except Exception:  # noqa: BLE001
            if tmp_path is not None:
                tmp_path.unlink(missing_ok=True)
            return False

    def _on_autosave_tick(self) -> None:
        self.run_autosave()

    def _remove_autosave_file(self) -> None:
        self._autosave_manager.clear_autosave()

    def _sync_theme_menu_checks(self) -> None:
        active = get_current_theme()
        if hasattr(self, "action_theme_dark"):
            self.action_theme_dark.setChecked(active == "dark")
        if hasattr(self, "action_theme_light"):
            self.action_theme_light.setChecked(active == "light")

    def set_ui_theme(self, theme: str, *, persist: bool = True) -> str:
        """Мгновенно переключить тёмную/светлую тему и обновить открытые виджеты."""
        app = QApplication.instance()
        chosen = "light" if (theme or "").strip().lower() == "light" else "dark"
        if isinstance(app, QApplication):
            apply_theme(app, chosen)
        self._sync_theme_menu_checks()
        if persist:
            try:
                save_ui_settings({"theme": chosen}, self._ui_settings_path)
            except OSError:
                pass
        # Перекрашиваем динамические элементы дерева, валидатора, линтера и открытых диалогов
        if self._parse_result is not None:
            self._populate_structure_tree(self._parse_result)
        self._refresh_validation(force_rerender=True)
        for child_dlg in (
            self._title_window,
            self._pdf_extractor_dialog,
            self._bibliography_dialog,
            self._docx_import_dialog,
            self._normcontrol_dialog,
            self._presentation_dialog,
            self._profile_editor_dialog,
            self._cheatsheet_dialog,
        ):
            if child_dlg is not None:
                if hasattr(child_dlg, "refresh_theme"):
                    child_dlg.refresh_theme()
                elif hasattr(child_dlg, "apply_theme"):
                    child_dlg.apply_theme()
                child_dlg.update()
        if hasattr(self, "assets_panel") and hasattr(self.assets_panel, "refresh_theme"):
            self.assets_panel.refresh_theme()
        if hasattr(self, "prompt_tab") and hasattr(self.prompt_tab, "refresh_theme"):
            self.prompt_tab.refresh_theme()
        if hasattr(self, "pdf_preview_panel") and hasattr(self.pdf_preview_panel, "refresh_theme"):
            self.pdf_preview_panel.refresh_theme()
        if hasattr(self, "_spell_highlighter"):
            self._spell_highlighter.refresh_theme()
        if hasattr(self, "live_preview_browser"):
            self.refresh_live_preview()
        self._apply_zen_bar_style()
        self.update()
        label = "Светлая тема" if chosen == "light" else "Тёмная тема"
        self.statusBar().showMessage(f"Применена тема оформления: {label}", 3000)
        return chosen

    def _rebuild_recent_menu(self) -> None:
        if not hasattr(self, "recent_menu"):
            return
        self.recent_menu.clear()
        items = load_recent_projects(self._recent_projects_path, prune_missing=True)
        if not items:
            empty_action = QAction("(пусто)", self)
            empty_action.setEnabled(False)
            self.recent_menu.addAction(empty_action)
        else:
            for raw_path in items:
                p = Path(raw_path)
                act = QAction(p.name, self)
                act.setToolTip(str(p))
                act.setData(str(p))
                act.triggered.connect(lambda _checked=False, target=str(p): self._open_recent_project(target))
                self.recent_menu.addAction(act)
        self.recent_menu.addSeparator()
        clear_act = QAction("Очистить список", self)
        clear_act.setEnabled(bool(items))
        clear_act.triggered.connect(self._clear_recent_projects)
        self.recent_menu.addAction(clear_act)

    def _open_recent_project(self, path: str) -> None:
        if not self._confirm_discard_changes():
            return
        p = Path(path)
        if not p.is_file():
            load_recent_projects(self._recent_projects_path, prune_missing=True)
            self._rebuild_recent_menu()
            self.statusBar().showMessage(f"Файл не найден и удалён из списка: {p.name}", 5000)
            return
        try:
            self.open_project_from(p)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Ошибка открытия проекта", str(exc))

    def _clear_recent_projects(self) -> None:
        try:
            clear_recent_projects(self._recent_projects_path)
        except OSError:
            pass
        self._rebuild_recent_menu()
        self.statusBar().showMessage("Список недавних проектов очищен", 3000)

    def _on_quick_save_project(self) -> None:
        if self._project_path is not None:
            try:
                self.save_project_to(self._project_path)
            except OSError as exc:
                QMessageBox.critical(self, "Ошибка сохранения проекта", str(exc))
            return
        self._on_save_project()

    def maybe_prompt_autosave_recovery(self) -> bool:
        """При старте предложить восстановить резервную копию предыдущей сессии."""
        if not self._enable_autosave_recovery_prompt:
            self._autosave_manager.mark_session_started()
            return False
        candidate = self._autosave_manager.find_recovery_candidate()
        if candidate is None:
            self._autosave_manager.mark_session_started()
            return False
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Question)
        box.setWindowTitle("Восстановление сессии")
        detail = (
            f"\nИсходный проект: {candidate.source_project_path}"
            if candidate.source_project_path
            else ""
        )
        box.setText(
            f"Найдена резервная копия предыдущей сессии.{detail}\n"
            "Восстановить несохранённые изменения?"
        )
        restore_btn = box.addButton("Восстановить", QMessageBox.ButtonRole.AcceptRole)
        delete_btn = box.addButton("Игнорировать и удалить", QMessageBox.ButtonRole.DestructiveRole)
        box.setDefaultButton(restore_btn)
        box.exec()
        clicked = box.clickedButton()
        if clicked is restore_btn:
            try:
                result = load_project_bundle(candidate.draft_path)
                self.load_project_draft(
                    result.draft,
                    project_path=None,
                    temp_dir=result.temp_dir,
                    mermaid_cache_dir=result.mermaid_cache_dir,
                )
                self.set_dirty(True)
                self._autosave_manager.mark_session_started()
                self.statusBar().showMessage(
                    "Резервная копия сессии восстановлена (не забудьте сохранить проект)",
                    5000,
                )
                return True
            except Exception as exc:  # noqa: BLE001
                QMessageBox.warning(
                    self,
                    "Ошибка восстановления",
                    f"Не удалось открыть резервную копию:\n{exc}",
                )
                self._remove_autosave_file()
                self._autosave_manager.mark_session_started()
                return False
        if clicked is delete_btn:
            self._remove_autosave_file()
        self._autosave_manager.mark_session_started()
        return False

    # ------------------------------------------------------------------
    # Drag-and-Drop локальных файлов на главное окно
    # ------------------------------------------------------------------

    def _extract_droppable_paths(self, event) -> list[Path]:  # noqa: ANN001
        mime = event.mimeData()
        if mime is None or not mime.hasUrls():
            return []
        paths: list[Path] = []
        for url in mime.urls():
            if not url.isLocalFile():
                continue
            p = Path(url.toLocalFile())
            if p.is_file() and p.suffix.lower() in _DROP_SUPPORTED_EXTS:
                paths.append(p)
        return paths

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:  # noqa: N802
        if self._extract_droppable_paths(event):
            event.acceptProposedAction()
            return
        super().dragEnterEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:  # noqa: N802
        paths = self._extract_droppable_paths(event)
        if not paths:
            super().dropEvent(event)
            return
        event.acceptProposedAction()
        self.handle_dropped_files(paths)

    def handle_dropped_files(self, paths: Sequence[Path]) -> int:
        """Обработать перетащенные на окно локальные файлы по расширению."""
        handled = 0
        for p in paths:
            ext = p.suffix.lower()
            if ext == PROJECT_EXTENSION:
                if self._confirm_discard_changes():
                    try:
                        self.open_project_from(p)
                        handled += 1
                    except Exception as exc:  # noqa: BLE001
                        QMessageBox.critical(self, "Ошибка открытия проекта", str(exc))
            elif ext == ".pdf":
                dlg = self.open_pdf_extractor_dialog()
                if dlg.set_pdf_path(p):
                    self.statusBar().showMessage(f"Открыта PDF-методичка: {p.name}", 4000)
                    handled += 1
            elif ext == ".docx":
                dlg = self.open_docx_import_dialog()
                if dlg.set_docx_path(p, auto_analyze=True):
                    self.statusBar().showMessage(f"Открыт .docx для ГОСТ-аудита: {p.name}", 4000)
                    handled += 1
            elif ext in _DROP_IMAGE_EXTS:
                cards = [
                    c for c in self.assets_panel.slot_cards().values()
                    if c.block.block_type == BlockType.FIGURE and not c.files()
                ]
                if cards:
                    cards[0].set_files([str(p)])
                    self.tabs.setCurrentIndex(2)
                    self.assets_panel.focus_slot(cards[0].slot_id)
                    self.statusBar().showMessage(f"Скриншот прикреплён: {p.name}", 4000)
                    handled += 1
                else:
                    self.statusBar().showMessage(
                        f"Нет свободных слотов скриншотов для файла: {p.name}", 5000
                    )
            elif ext in _DROP_CODE_EXTS:
                listing_cards = [
                    c for c in self.assets_panel.slot_cards().values()
                    if c.block.block_type == BlockType.EXTERNAL_LISTING
                ]
                target = None
                fname_low = p.name.lower()
                for card in listing_cards:
                    hint = str(card.block.meta.get("file_hint") or "").strip()
                    if hint and Path(hint).name.lower() == fname_low:
                        target = card
                        break
                if target is None:
                    empty = [c for c in listing_cards if not c.files()]
                    target = empty[0] if empty else None
                if target is not None:
                    target.set_files([str(p)])
                    self.tabs.setCurrentIndex(2)
                    self.assets_panel.focus_slot(target.slot_id)
                    self.statusBar().showMessage(f"Файл кода прикреплён: {p.name}", 4000)
                    handled += 1
                else:
                    self.statusBar().showMessage(
                        f"Нет свободных слотов кода для файла: {p.name}", 5000
                    )
            elif ext in _DROP_TABLE_EXTS:
                table_cards = [
                    c for c in self.assets_panel.slot_cards().values()
                    if c.block.block_type == BlockType.EXTERNAL_TABLE and not c.files()
                ]
                if table_cards and hasattr(table_cards[0], "load_from_file"):
                    if table_cards[0].load_from_file(p):
                        self.tabs.setCurrentIndex(2)
                        self.assets_panel.focus_slot(table_cards[0].slot_id)
                        self.statusBar().showMessage(f"Таблица импортирована: {p.name}", 4000)
                        handled += 1
                else:
                    self.statusBar().showMessage(
                        f"Нет свободных слотов таблиц для файла: {p.name}", 5000
                    )
        return handled

    def _on_new_project(self) -> None:
        if not self._confirm_discard_changes():
            return
        self.new_project()

    def new_project(self) -> None:
        self._last_io_warnings = []
        default_title = TitleData(
            department=self._presets.student.department,
            student_group=self._presets.student.student_group,
            student_name=self._presets.student.student_name,
            year=self._presets.student.year,
        )
        self.load_project_draft(
            ProjectDraft(title=default_title, options=ReportOptions()),
            project_path=None,
            temp_dir=None,
        )
        self.build_result_label.setVisible(False)
        self.statusBar().showMessage("Создан новый проект", 3000)

    def save_project_to(self, path: Path | str) -> Path:
        base_dir = self._project_path.parent if self._project_path else None
        result = save_project_bundle(
            self.to_project_draft(),
            path,
            base_dir=base_dir,
            mermaid_cache_dirs=self._mermaid_cache_dirs(),
        )
        self._last_io_warnings = list(result.warnings)
        self._project_path = result.path
        self.set_dirty(False)
        self._remove_autosave_file()
        try:
            add_recent_project(result.path, self._recent_projects_path)
        except OSError:
            pass
        self._rebuild_recent_menu()
        if result.warnings:
            self.statusBar().showMessage(
                f"Проект сохранён с предупреждениями ({len(result.warnings)}): {result.path.name}",
                5000,
            )
        else:
            self.statusBar().showMessage(
                f"Проект сохранён ({result.packed_files} вложений): {result.path.name}",
                4000,
            )
        return result.path

    def open_project_from(self, path: Path | str) -> ProjectDraft:
        p = Path(path)
        result = load_project_bundle(p)
        self._last_io_warnings = list(result.warnings)
        self.load_project_draft(
            result.draft,
            project_path=p,
            temp_dir=result.temp_dir,
            mermaid_cache_dir=result.mermaid_cache_dir,
        )
        try:
            add_recent_project(p, self._recent_projects_path)
        except OSError:
            pass
        self._rebuild_recent_menu()
        if result.format_version == LEGACY_FORMAT_VERSION:
            self.statusBar().showMessage(
                f"Открыт проект старого формата (JSON): {p.name} — при сохранении обновится до ZIP",
                5000,
            )
        elif result.warnings:
            self.statusBar().showMessage(
                f"Проект загружен с предупреждениями ({len(result.warnings)}): {p.name}",
                5000,
            )
        else:
            self.statusBar().showMessage(f"Проект загружен: {p.name}", 4000)
        return result.draft

    def open_startup_project(
        self,
        path: Path | str,
        *,
        interactive: bool = True,
    ) -> bool:
        """Безопасно открыть проект ``.gostrep``, переданный аргументом командной строки."""
        p = Path(path)
        if not p.is_file():
            msg = f"Файл проекта не найден: {p}"
            self.statusBar().showMessage(msg, 6000)
            if interactive:
                QMessageBox.warning(self, "Файл проекта не найден", msg)
            return False
        try:
            self.open_project_from(p)
        except Exception as exc:  # noqa: BLE001
            msg = f"Не удалось открыть проект «{p.name}»: {exc}"
            self.statusBar().showMessage(msg, 6000)
            if interactive:
                QMessageBox.warning(self, "Ошибка открытия проекта", msg)
            return False
        if interactive and self._last_io_warnings:
            details = "\n".join(f"• {w}" for w in self._last_io_warnings[:15])
            if len(self._last_io_warnings) > 15:
                details += f"\n… и ещё {len(self._last_io_warnings) - 15}"
            QMessageBox.warning(
                self,
                "Недостающие файлы в проекте",
                "Проект открыт, но часть прикреплённых файлов не найдена:\n\n"
                + details,
            )
        return True

    def _on_save_project(self) -> None:
        default_name = str(self._project_path) if self._project_path else f"report{PROJECT_EXTENSION}"
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "Сохранить проект GostGUAP",
            default_name,
            f"Проект GostGUAP (*{PROJECT_EXTENSION})",
        )
        if not file_path:
            return
        try:
            self.save_project_to(file_path)
        except OSError as exc:
            QMessageBox.critical(self, "Ошибка сохранения проекта", str(exc))
            return
        if self._last_io_warnings:
            details = "\n".join(f"• {w}" for w in self._last_io_warnings[:15])
            if len(self._last_io_warnings) > 15:
                details += f"\n… и ещё {len(self._last_io_warnings) - 15}"
            QMessageBox.warning(
                self,
                "Проект сохранён не полностью",
                "Некоторые файлы не найдены на диске и не были упакованы в .gostrep:\n\n"
                + details,
            )

    def _on_open_project(self) -> None:
        if not self._confirm_discard_changes():
            return
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Открыть проект GostGUAP",
            "",
            f"Проект GostGUAP (*{PROJECT_EXTENSION});;Все файлы (*.*)",
        )
        if not file_path:
            return
        try:
            self.open_project_from(file_path)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Ошибка открытия проекта", str(exc))
            return
        if self._last_io_warnings:
            details = "\n".join(f"• {w}" for w in self._last_io_warnings[:15])
            if len(self._last_io_warnings) > 15:
                details += f"\n… и ещё {len(self._last_io_warnings) - 15}"
            QMessageBox.warning(
                self,
                "Недостающие файлы в проекте",
                "Проект открыт, но часть прикреплённых файлов не найдена:\n\n"
                + details,
            )

    # ------------------------------------------------------------------
    # Этап 2.2-1: Живое превью (A4), статистика/орфография (N8),
    # формулы/таблицы (N3), импорт .ipynb (N2), Zen-mode и Ctrl+K (N13)
    # ------------------------------------------------------------------

    def _setup_shortcuts(self) -> None:
        self._sc_live_preview = QShortcut(QKeySequence("Ctrl+Shift+P"), self)
        self._sc_live_preview.activated.connect(self.toggle_live_preview)

        self._sc_palette = QShortcut(QKeySequence("Ctrl+K"), self)
        self._sc_palette.activated.connect(self.open_command_palette)

        self._sc_zen_f11 = QShortcut(QKeySequence("F11"), self)
        self._sc_zen_f11.activated.connect(self.toggle_zen_mode)

        self._sc_zen_ctrl = QShortcut(QKeySequence("Ctrl+Shift+Z"), self)
        self._sc_zen_ctrl.activated.connect(self.toggle_zen_mode)

        self._sc_zen_esc = QShortcut(QKeySequence("Escape"), self)
        self._sc_zen_esc.setContext(Qt.ShortcutContext.WindowShortcut)
        self._sc_zen_esc.activated.connect(self.exit_zen_mode_if_active)

    def _apply_zen_bar_style(self) -> None:
        if not hasattr(self, "zen_exit_bar"):
            return
        colors = theme_colors()
        self.zen_exit_bar.setStyleSheet(
            f"QFrame {{ background-color: {colors['bg_card']}; "
            f"border: 1px solid {colors['border_card']}; border-radius: 6px; }}"
        )

    def _on_md_right_tab_changed(self, index: int) -> None:
        is_preview = index == 1
        self._live_preview_enabled = is_preview
        if hasattr(self, "toggle_preview_btn") and self.toggle_preview_btn.isChecked() != is_preview:
            self.toggle_preview_btn.blockSignals(True)
            self.toggle_preview_btn.setChecked(is_preview)
            self.toggle_preview_btn.blockSignals(False)
        if hasattr(self, "action_toggle_live_preview"):
            self.action_toggle_live_preview.setChecked(is_preview)
        if is_preview:
            self.refresh_live_preview()
        try:
            save_ui_settings({"live_preview_enabled": is_preview}, self._ui_settings_path)
        except OSError:
            pass

    def toggle_live_preview(self) -> bool:
        return self.set_live_preview_enabled(not self._live_preview_enabled)

    def set_live_preview_enabled(self, enabled: bool) -> bool:
        enabled = bool(enabled)
        self._live_preview_enabled = enabled
        if hasattr(self, "md_right_tabs"):
            target_idx = 1 if enabled else 0
            if self.md_right_tabs.currentIndex() != target_idx:
                self.md_right_tabs.blockSignals(True)
                self.md_right_tabs.setCurrentIndex(target_idx)
                self.md_right_tabs.blockSignals(False)
        if hasattr(self, "toggle_preview_btn"):
            self.toggle_preview_btn.blockSignals(True)
            self.toggle_preview_btn.setChecked(enabled)
            self.toggle_preview_btn.blockSignals(False)
        if hasattr(self, "action_toggle_live_preview"):
            self.action_toggle_live_preview.setChecked(enabled)
        if enabled:
            self.refresh_live_preview()
        try:
            save_ui_settings({"live_preview_enabled": enabled}, self._ui_settings_path)
        except OSError:
            pass
        return enabled

    def refresh_live_preview(self) -> None:
        if not hasattr(self, "live_preview_browser"):
            return
        text = self.markdown_edit.toPlainText() if hasattr(self, "markdown_edit") else ""
        opts = self.get_report_options()
        assets = self.assets_panel.get_assets() if hasattr(self, "assets_panel") else {}
        work_num = self.title_form.get_title_data().work_number if hasattr(self, "title_form") else "1"
        html_doc = render_preview_html(
            text,
            options=opts,
            assets=assets,
            theme=get_current_theme(),
            work_num=work_num or "1",
            body_font_size=opts.body_font_size,
        )
        vbar = self.live_preview_browser.verticalScrollBar()
        scroll_pos = vbar.value() if vbar is not None else 0
        self.live_preview_browser.setHtml(html_doc)
        if vbar is not None:
            vbar.setValue(scroll_pos)

    def refresh_doc_stats(self) -> None:
        if not hasattr(self, "doc_stats_label") or not hasattr(self, "markdown_edit"):
            return
        text = self.markdown_edit.toPlainText()
        opts = self.get_report_options()
        stats = compute_doc_stats(text, body_font_size=opts.body_font_size)
        self.doc_stats_label.setText(stats.format_summary())
        self.doc_stats_label.setToolTip(
            f"Слов: {stats.word_count} | Знаков (без пробелов): {stats.char_count_no_spaces} | "
            f"Строк кода: {stats.code_lines} | Строк таблиц: {stats.table_rows} | "
            f"Слотов рисунков: {stats.figure_slots} | Формул: {stats.formula_blocks}"
        )

    def _update_live_preview_and_stats(self) -> None:
        self.refresh_doc_stats()
        if self._live_preview_enabled:
            self.refresh_live_preview()

    def toggle_spellcheck(self) -> bool:
        return self.set_spellcheck_enabled(not self._spellcheck_enabled)

    def set_spellcheck_enabled(self, enabled: bool) -> bool:
        enabled = bool(enabled)
        self._spellcheck_enabled = enabled
        if hasattr(self, "action_toggle_spellcheck"):
            self.action_toggle_spellcheck.setChecked(enabled)
        if hasattr(self, "_spell_highlighter"):
            self._spell_highlighter.set_enabled(enabled)
        try:
            save_ui_settings({"spellcheck_enabled": enabled}, self._ui_settings_path)
        except OSError:
            pass
        state_lbl = "включена" if enabled else "выключена"
        self.statusBar().showMessage(f"Офлайн-проверка орфографии {state_lbl}", 2500)
        return enabled

    def _on_markdown_context_menu(self, pos) -> None:  # noqa: ANN001
        menu = self.markdown_edit.createStandardContextMenu()
        if hasattr(self, "_spell_highlighter") and self._spellcheck_enabled:
            cursor = self.markdown_edit.cursorForPosition(pos)
            block = cursor.block()
            col = cursor.positionInBlock()
            issue = self._spell_highlighter.issue_at_position(block, col)
            if issue is not None:
                menu.addSeparator()
                info_act = QAction(issue.message, menu)
                info_act.setEnabled(False)
                menu.addAction(info_act)

                if issue.suggestion:
                    def _apply_fix(_checked: bool = False, b=block, iss=issue) -> None:
                        c = QTextCursor(b)
                        c.setPosition(b.position() + iss.start)
                        c.setPosition(b.position() + iss.end, QTextCursor.MoveMode.KeepAnchor)
                        c.insertText(iss.suggestion)

                    fix_act = QAction(f"Заменить на «{issue.suggestion}»", menu)
                    fix_act.triggered.connect(_apply_fix)
                    menu.addAction(fix_act)

                def _ignore_word(_checked: bool = False, w=issue.word) -> None:
                    self._session_ignored_words.add(w.lower())
                    combined = load_user_dict(self._user_dict_path) | self._session_ignored_words
                    self._spell_highlighter.set_user_dict(combined)

                def _add_word(_checked: bool = False, w=issue.word) -> None:
                    updated = add_to_user_dict(w, self._user_dict_path)
                    self._spell_highlighter.set_user_dict(updated | self._session_ignored_words)
                    self.statusBar().showMessage(f"Слово «{w}» добавлено в пользовательский словарь", 3000)

                ign_act = QAction("Игнорировать в этой сессии", menu)
                ign_act.triggered.connect(_ignore_word)
                menu.addAction(ign_act)

                add_act = QAction("Добавить в словарь", menu)
                add_act.triggered.connect(_add_word)
                menu.addAction(add_act)

        menu.addSeparator()
        ai_menu = menu.addMenu("ИИ-помощник")
        for action in INLINE_AI_ACTIONS:
            act = QAction(action.label, ai_menu)
            act.setToolTip(action.description)
            act.triggered.connect(
                lambda _checked=False, k=action.key: self.trigger_inline_ai_action(k)
            )
            ai_menu.addAction(act)
        ai_menu.addSeparator()
        ai_cfg_act = QAction("Настройки API / Ollama / LM Studio...", ai_menu)
        ai_cfg_act.triggered.connect(self._open_ai_settings_from_editor)
        ai_menu.addAction(ai_cfg_act)

        menu.exec(self.markdown_edit.mapToGlobal(pos))

    def _open_ai_settings_from_editor(self) -> bool:
        store = self._ai_config_store or AIConfigStore()
        dlg = AISettingsDialog(store=store, parent=self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.statusBar().showMessage("Настройки API нейросети сохранены", 3000)
            return True
        return False

    def _apply_inline_ai_result(self, spec: InlinePromptSpec, new_text: str) -> None:
        cleaned = (new_text or "").strip()
        if not cleaned:
            return
        cursor = self.markdown_edit.textCursor()
        full_text = self.markdown_edit.toPlainText()
        cursor.beginEditBlock()
        try:
            if spec.insert_mode == "insert_after":
                ins_pos = max(0, min(len(full_text), spec.replace_end))
                cursor.setPosition(ins_pos)
                prefix = "\n\n" if ins_pos > 0 else ""
                cursor.insertText(f"{prefix}{cleaned}")
            else:
                s_pos = max(0, min(len(full_text), spec.replace_start))
                e_pos = max(s_pos, min(len(full_text), spec.replace_end))
                cursor.setPosition(s_pos)
                cursor.setPosition(e_pos, QTextCursor.MoveMode.KeepAnchor)
                cursor.insertText(cleaned)
        finally:
            cursor.endEditBlock()
        self.markdown_edit.setTextCursor(cursor)
        self.statusBar().showMessage(f"ИИ-помощник: применён результат ({spec.action_label})", 4000)

    def _run_inline_ai_worker(self, config: AIConfig, spec: InlinePromptSpec) -> None:
        if getattr(self, "_inline_ai_worker", None) is not None and self._inline_ai_worker.isRunning():
            self.statusBar().showMessage("Дождитесь завершения текущего запроса ИИ-помощника", 3000)
            return

        cancel_event = threading.Event()
        worker = InlineAIWorker(config, spec, cancel_event, parent=self)
        self._inline_ai_worker = worker

        progress = QProgressDialog(
            f"ИИ-помощник: {spec.action_label}…",
            "Отмена",
            0,
            0,
            self,
        )
        progress.setWindowTitle("ИИ-помощник")
        progress.setWindowModality(Qt.WindowModality.WindowModal)
        progress.setMinimumDuration(0)
        progress.setAutoClose(False)
        progress.setAutoReset(False)

        def _cancel() -> None:
            cancel_event.set()
            progress.setLabelText("Отмена запроса…")

        progress.canceled.connect(_cancel)

        def _finish_cleanup() -> None:
            progress.close()
            progress.deleteLater()
            if getattr(self, "_inline_ai_worker", None) is worker:
                self._inline_ai_worker = None
            worker.deleteLater()

        def _on_ok(result_text: str) -> None:
            _finish_cleanup()
            dlg = AIDiffDialog(spec, result_text, parent=self)
            dlg.exec()
            if dlg.outcome == AIDiffDialog.RESULT_APPLY:
                self._apply_inline_ai_result(spec, dlg.result_text())
            elif dlg.outcome == AIDiffDialog.RESULT_RETRY:
                self._run_inline_ai_worker(config, spec)

        def _on_cancelled() -> None:
            _finish_cleanup()
            self.statusBar().showMessage("Запрос к ИИ-помощнику отменён", 3000)

        def _on_failed(err: str) -> None:
            _finish_cleanup()
            self.statusBar().showMessage(f"Ошибка ИИ-помощника: {err}", 6000)

        worker.finished_ok.connect(_on_ok)
        worker.cancelled.connect(_on_cancelled)
        worker.failed.connect(_on_failed)
        progress.show()
        worker.start()

    def trigger_inline_ai_action(self, action_key: str, *, lint_message: str = "") -> bool:
        """Запустить точечное действие ИИ-помощника на вкладке 2 (строго по клику)."""
        md_text = self.markdown_edit.toPlainText()
        cursor = self.markdown_edit.textCursor()
        sel_text = cursor.selectedText().replace("\u2029", "\n")
        sel_start = cursor.selectionStart() if cursor.hasSelection() else None
        sel_end = cursor.selectionEnd() if cursor.hasSelection() else None

        try:
            spec = build_inline_prompt(
                action_key,
                markdown_text=md_text,
                cursor_pos=cursor.position(),
                selected_text=sel_text,
                selection_start=sel_start,
                selection_end=sel_end,
                lint_message=lint_message,
            )
        except ValueError as exc:
            self.statusBar().showMessage(str(exc), 5000)
            return False

        store = self._ai_config_store or AIConfigStore()
        cfg = store.load()
        if not cfg.is_ready():
            dlg = AIOfflinePromptDialog(spec, parent=self)
            dlg.exec()
            if dlg.chosen_action == AIOfflinePromptDialog.ACTION_COPIED:
                self.statusBar().showMessage(
                    "Промт скопирован в буфер обмена (офлайн-режим)",
                    4000,
                )
            elif dlg.chosen_action == AIOfflinePromptDialog.ACTION_OPEN_SETTINGS:
                if self._open_ai_settings_from_editor():
                    cfg_after = store.load()
                    if cfg_after.is_ready():
                        self._run_inline_ai_worker(cfg_after, spec)
            return False

        self._run_inline_ai_worker(cfg, spec)
        return True

    def open_experiment_wizard_dialog(self) -> bool:
        """Открыть мастер «Excel/CSV замеров → ГОСТ-таблица + график 300 DPI» (N6)."""
        dlg = ExperimentWizardDialog(output_dir=DEFAULT_IMPORTED_IMAGES_DIR, parent=self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return False
        if not dlg.generated_markdown:
            return False

        self.insert_text_into_editor(
            dlg.generated_markdown,
            status_message="Таблица замеров и слот графика вставлены",
        )
        parse_res = self.parse_current_markdown()
        doc = parse_res.document

        attached = False
        if dlg.saved_chart_path is not None and dlg.saved_chart_path.is_file():
            target_slot_id = ""
            if doc is not None:
                for b in doc.blocks:
                    if b.block_type == BlockType.FIGURE and b.slot_id:
                        aid = get_block_anchor_id(b) or ""
                        if dlg.figure_anchor and aid == dlg.figure_anchor:
                            target_slot_id = b.slot_id
                            break
                if not target_slot_id and dlg.figure_caption:
                    for s in doc.slots:
                        if s.kind == "figure" and s.label.strip() == dlg.figure_caption:
                            target_slot_id = s.slot_id
                            break
            if target_slot_id:
                cards = self.assets_panel.slot_cards()
                card = cards.get(target_slot_id)
                if card is not None and hasattr(card, "append_managed_file"):
                    card.append_managed_file(dlg.saved_chart_path)
                    attached = True

        if attached:
            self.statusBar().showMessage(
                "Таблица замеров вставлена, график 300 DPI прикреплён на вкладке «Вложения»",
                5000,
            )
        else:
            self.statusBar().showMessage(
                f"Таблица замеров вставлена; график 300 DPI сохранён: {dlg.saved_chart_path.name if dlg.saved_chart_path else ''}",
                5000,
            )
        return True

    def open_formula_dialog(self) -> bool:
        """Открыть визуальный конструктор LaTeX-формул (N3) и вставить результат."""
        dlg = FormulaDialog(parent=self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return False
        md = dlg.build_markdown()
        if not md:
            return False
        return self.insert_text_into_editor(md, status_message="Формула LaTeX вставлена в редактор")

    def open_table_editor_dialog(self) -> bool:
        """Открыть визуальный редактор Markdown-таблицы (N3).

        Если курсор стоит внутри таблицы — загружает её и заменяет на месте.
        """
        text = self.markdown_edit.toPlainText()
        cursor = self.markdown_edit.textCursor()
        existing = find_table_at_line(text, cursor.blockNumber())
        dlg = TableEditorDialog(initial_table=existing, parent=self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return False
        md = dlg.build_markdown()
        if not md:
            return False

        if existing is not None and existing.start_line is not None and existing.end_line is not None:
            lines = text.splitlines()
            updated_lines = lines[: existing.start_line] + md.splitlines() + lines[existing.end_line + 1 :]
            trailing = "\n" if text.endswith("\n") else ""
            new_text = "\n".join(updated_lines) + trailing
            self.tabs.setCurrentIndex(1)
            doc_cursor = self.markdown_edit.textCursor()
            doc_cursor.beginEditBlock()
            doc_cursor.select(QTextCursor.SelectionType.Document)
            doc_cursor.insertText(new_text)
            doc_cursor.endEditBlock()
            self.statusBar().showMessage("Таблица Markdown обновлена", 3500)
            return True

        return self.insert_text_into_editor(md, status_message="Таблица Markdown вставлена в редактор")

    def open_ipynb_import_dialog(self) -> bool:
        """Выбрать файл Jupyter Notebook (.ipynb), задать опции и импортировать (N2)."""
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Импорт из Jupyter Notebook (.ipynb)",
            "",
            "Jupyter Notebook (*.ipynb);;Все файлы (*)",
        )
        if not file_path:
            return False

        dlg = QDialog(self)
        dlg.setWindowTitle("Опции импорта .ipynb")
        dlg_layout = QVBoxLayout(dlg)
        dlg_layout.setContentsMargins(14, 14, 14, 14)
        dlg_layout.setSpacing(8)
        dlg_layout.addWidget(QLabel(f"Файл: {Path(file_path).name}"))

        chk_text = QCheckBox("Включать текстовые выводы ячеек")
        chk_text.setChecked(True)
        chk_images = QCheckBox("Извлекать встроенные графики (PNG/JPEG) и привязывать к слотам")
        chk_images.setChecked(True)
        chk_tables = QCheckBox("Преобразовывать HTML-таблицы pandas в Markdown")
        chk_tables.setChecked(True)
        chk_replace = QCheckBox("Заменить текущий текст отчёта (иначе дописать в конец)")
        chk_replace.setChecked(False)

        for chk in (chk_text, chk_images, chk_tables, chk_replace):
            dlg_layout.addWidget(chk)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.accepted.connect(dlg.accept)
        buttons.rejected.connect(dlg.reject)
        dlg_layout.addWidget(buttons)

        if dlg.exec() != QDialog.DialogCode.Accepted:
            return False

        opts = IpynbImportOptions(
            include_text_outputs=chk_text.isChecked(),
            include_images=chk_images.isChecked(),
            include_html_tables=chk_tables.isChecked(),
        )
        return self.import_ipynb_from_path(
            file_path,
            options=opts,
            replace_existing=chk_replace.isChecked(),
        )

    def import_ipynb_from_path(
        self,
        path: str | Path,
        *,
        options: IpynbImportOptions | None = None,
        replace_existing: bool = False,
    ) -> bool:
        """Импортировать ``.ipynb`` в редактор вкладки 2 и привязать извлечённые графики к слотам."""
        try:
            res = import_ipynb_file(
                path,
                options=options,
                images_dir=self._imported_images_dir,
            )
        except Exception as exc:
            QMessageBox.warning(self, "Ошибка импорта .ipynb", str(exc))
            return False

        if not res.markdown.strip():
            QMessageBox.information(self, "Импорт .ipynb", "В выбранном ноутбуке нет содержимого для импорта.")
            return False

        current = self.markdown_edit.toPlainText().strip()
        if replace_existing or not current:
            new_text = res.markdown
        else:
            new_text = current + "\n\n" + res.markdown

        self.tabs.setCurrentIndex(1)
        self.markdown_edit.setPlainText(new_text)
        parse_res = self.parse_current_markdown()

        # Автоматическая привязка извлечённых PNG/JPEG к созданным слотам рисунков
        attached = 0
        if res.image_paths and parse_res is not None:
            merged_assets = {k: list(v) for k, v in self.assets_panel.get_assets().items()}
            for slot in parse_res.document.slots:
                if slot.kind != "figure":
                    continue
                matched_path = res.image_paths.get(slot.label)
                if matched_path is None:
                    for key, img_path in res.image_paths.items():
                        if f"[ВСТАВИТЬ СКРИНШОТ: {key}]" in (slot.raw_marker or ""):
                            matched_path = img_path
                            break
                if matched_path:
                    merged_assets[slot.slot_id] = [matched_path]
                    attached += 1
            if attached:
                self.assets_panel.set_assets(merged_assets)
                self._refresh_validation()
                if self._live_preview_enabled:
                    self.refresh_live_preview()

        self.set_dirty(True)
        self.statusBar().showMessage(
            f"Импортирован .ipynb: ячеек кода {res.code_cells_count}, "
            f"таблиц {res.tables_count}, графиков {res.images_count} (привязано {attached})",
            5000,
        )
        return True

    def toggle_zen_mode(self) -> bool:
        return self.set_zen_mode(not self._zen_mode)

    def exit_zen_mode_if_active(self) -> None:
        if self._zen_mode:
            self.set_zen_mode(False)

    def set_zen_mode(self, enabled: bool) -> bool:
        enabled = bool(enabled)
        if enabled == self._zen_mode:
            return self._zen_mode
        if enabled:
            self._zen_prev_state = {
                "top_bar": not self.top_bar.isHidden(),
                "tab_bar": not self.tabs.tabBar().isHidden(),
                "toolbar": not self.md_toolbar_widget.isHidden(),
                "right_tabs": not self.md_right_tabs.isHidden(),
                "status_bar": not self.statusBar().isHidden(),
                "tab_index": self.tabs.currentIndex(),
            }
            self.tabs.setCurrentIndex(1)
            self.top_bar.setVisible(False)
            self.tabs.tabBar().setVisible(False)
            self.md_toolbar_widget.setVisible(False)
            self.md_right_tabs.setVisible(self._live_preview_enabled)
            self.statusBar().setVisible(False)
            self.zen_exit_bar.setVisible(True)
            self._apply_zen_bar_style()
            self.markdown_edit.setFocus()
        else:
            prev = self._zen_prev_state
            self.top_bar.setVisible(bool(prev.get("top_bar", True)))
            self.tabs.tabBar().setVisible(bool(prev.get("tab_bar", True)))
            self.md_toolbar_widget.setVisible(bool(prev.get("toolbar", True)))
            self.md_right_tabs.setVisible(bool(prev.get("right_tabs", True)))
            self.statusBar().setVisible(bool(prev.get("status_bar", True)))
            self.zen_exit_bar.setVisible(False)
            self._zen_prev_state = {}

        self._zen_mode = enabled
        if hasattr(self, "action_toggle_zen_mode"):
            self.action_toggle_zen_mode.setChecked(enabled)
        return self._zen_mode

    def _build_palette_commands(self) -> list[PaletteCommand]:
        return [
            PaletteCommand("tab_1", "Перейти на вкладку 1: Титульный лист", lambda: self.tabs.setCurrentIndex(0), category="Навигация"),
            PaletteCommand("tab_2", "Перейти на вкладку 2: Текст отчёта", lambda: self.tabs.setCurrentIndex(1), category="Навигация"),
            PaletteCommand("tab_3", "Перейти на вкладку 3: Вложения", lambda: self.tabs.setCurrentIndex(2), category="Навигация"),
            PaletteCommand("tab_4", "Перейти на вкладку 4: Проверка и сборка DOCX", lambda: self.tabs.setCurrentIndex(3), category="Навигация"),
            PaletteCommand("tab_5", "Перейти на вкладку 5: Промт для ИИ", lambda: self.tabs.setCurrentIndex(4), category="Навигация"),
            PaletteCommand("toggle_preview", "Переключить живое превью (A4)", self.toggle_live_preview, shortcut="Ctrl+Shift+P", category="Вид"),
            PaletteCommand("toggle_zen", "Переключить Zen-mode", self.toggle_zen_mode, shortcut="F11", category="Вид"),
            PaletteCommand("toggle_spell", "Вкл/выкл офлайн-орфографию", self.toggle_spellcheck, category="Вид"),
            PaletteCommand("theme_dark", "Включить тёмную тему", lambda: self.set_ui_theme("dark"), category="Вид"),
            PaletteCommand("theme_light", "Включить светлую тему", lambda: self.set_ui_theme("light"), category="Вид"),
            PaletteCommand("insert_formula", "Вставить формулу (LaTeX)...", self.open_formula_dialog, category="Вставка"),
            PaletteCommand("insert_table", "Вставить / редактировать таблицу Markdown...", self.open_table_editor_dialog, category="Вставка"),
            PaletteCommand("experiment_wizard", "Замеры (Excel/CSV) → таблица + график 300 DPI...", self.open_experiment_wizard_dialog, category="Вставка"),
            PaletteCommand("diagram_generator", "Генератор UML / ER-диаграмм (Python / SQL)...", self.open_diagram_generator_dialog, category="Вставка"),
            PaletteCommand("composite_figure", "Составной рисунок ГОСТ (а, б, в, г)...", self.assets_panel.open_composite_figure_dialog, category="Вложения"),
            *[
                PaletteCommand(
                    f"ai_{act.key}",
                    f"ИИ-помощник: {act.label}",
                    lambda k=act.key: self.trigger_inline_ai_action(k),
                    category="ИИ-помощник",
                )
                for act in INLINE_AI_ACTIONS
            ],
            PaletteCommand("ai_settings", "Настройки API / Ollama / LM Studio...", self._open_ai_settings_from_editor, category="ИИ-помощник"),
            PaletteCommand("import_ipynb", "Импорт из Jupyter Notebook (.ipynb)...", self.open_ipynb_import_dialog, category="Файл"),
            PaletteCommand("snapshots", "Снимки версий проекта (Snapshots & Diff)...", self.open_snapshots_dialog, category="Файл"),
            PaletteCommand("submission_zip", "Собрать ZIP для сдачи преподавателю...", self.open_submission_pack_dialog, category="Файл"),
            PaletteCommand("import_docx", "Переверстать .docx по ГОСТ...", self.open_docx_import_dialog, category="Инструменты"),
            PaletteCommand("normcontrol", "Нормоконтроль чужого .docx (ГОСТ)...", self.open_normcontrol_dialog, category="Инструменты"),
            PaletteCommand("presentation_pptx", "Презентация для защиты (.pptx)", lambda: self.open_presentation_dialog(0), category="Инструменты", keywords="защита слайды pptx"),
            PaletteCommand("defense_prep", "Подготовка к защите: речь и вопросы", lambda: self.open_presentation_dialog(1), category="Инструменты", keywords="защита речь вопросы комиссия"),
            PaletteCommand("pdf_extractor", "PDF-методичка...", self.open_pdf_extractor_dialog, category="Инструменты"),
            PaletteCommand("tree_dialog", "Сгенерировать дерево каталогов проекта...", self.assets_panel.open_directory_tree_dialog, category="Инструменты"),
            PaletteCommand("sync_project", "Синхронизировать слоты с папкой проекта", self.assets_panel.sync_with_project, category="Инструменты"),
            PaletteCommand("cheatsheet", "Шпаргалка ГОСТ ГУАП...", self.open_gost_cheatsheet_dialog, category="Справка"),
            PaletteCommand("autofix", "Автофикс типографики", self.apply_typography_autofix, category="Текст"),
            PaletteCommand("parse", "Разобрать текст отчёта", self.parse_current_markdown, category="Текст"),
            PaletteCommand("build_docx", "Собрать итоговый DOCX", self._on_build_docx, category="Файл"),
            PaletteCommand("semester_batch", "Создать серию работ на семестр...", self.open_semester_batch_dialog, category="Файл"),
            PaletteCommand("save", "Сохранить проект", self._on_quick_save_project, shortcut="Ctrl+S", category="Файл"),
        ]

    def open_command_palette(self) -> bool:
        """Открыть всплывающую палитру команд (Ctrl+K, N13)."""
        dlg = CommandPaletteDialog(self._build_palette_commands(), parent=self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return False
        cmd = dlg.selected_command()
        if cmd is not None:
            cmd.callback()
            return True
        return False

    def closeEvent(self, event: QCloseEvent) -> None:  # noqa: N802
        if self._confirm_on_close and not self._confirm_discard_changes():
            event.ignore()
            return
        if hasattr(self, "_autosave_timer"):
            self._autosave_timer.stop()
        if hasattr(self, "_preview_timer"):
            self._preview_timer.stop()
        self._autosave_manager.mark_session_closed()
        if hasattr(self, "prompt_tab") and self.prompt_tab._gen_worker is not None:
            if self.prompt_tab._gen_worker.isRunning():
                self.prompt_tab.cancel_ai_generation()
                self.prompt_tab._gen_worker.wait(1500)
        if self._build_worker is not None and self._build_worker.isRunning():
            self._build_worker.wait(3000)
        if self._update_worker is not None and self._update_worker.isRunning():
            self._update_worker.wait(1000)
        if self._pdf_extractor_dialog is not None:
            self._pdf_extractor_dialog.close()
        self._cleanup_tray_icon()
        self._clear_pdf_preview()
        self._replace_project_temp_dir(None)
        super().closeEvent(event)

    def check_for_updates_async(self) -> None:
        """Запустить проверку обновлений на GitHub в фоновом QThread (без блокировки UI)."""
        if self._update_worker is not None and self._update_worker.isRunning():
            self.statusBar().showMessage("Проверка обновлений уже выполняется...")
            return
        self.action_check_updates.setEnabled(False)
        self.statusBar().showMessage("Проверяю обновления на GitHub...")
        worker = UpdateCheckWorker(current_version=APP_VERSION, parent=self)
        worker.finished_check.connect(self._on_update_check_finished)
        worker.finished.connect(self._cleanup_update_worker)
        self._update_worker = worker
        worker.start()

    def _cleanup_update_worker(self) -> None:
        self.action_check_updates.setEnabled(True)
        self._update_worker = None

    def _on_update_check_finished(self, result: UpdateCheckResult) -> None:
        self.action_check_updates.setEnabled(True)
        if result.status == "update_available":
            self.statusBar().showMessage(f"Доступна новая версия v{result.latest_version}")
            box = QMessageBox(self)
            box.setIcon(QMessageBox.Icon.Information)
            box.setWindowTitle("Доступно обновление")
            text = (
                f"Доступна новая версия {APP_NAME} v{result.latest_version}\n"
                f"(текущая: v{result.current_version})."
            )
            if result.release_notes:
                text += f"\n\nЧто нового:\n{result.release_notes}"
            box.setText(text)
            open_btn = box.addButton(
                "Открыть страницу релиза",
                QMessageBox.ButtonRole.AcceptRole,
            )
            download_btn = None
            if result.asset_url:
                download_btn = box.addButton(
                    "Скачать архив",
                    QMessageBox.ButtonRole.ActionRole,
                )
            box.addButton("Позже", QMessageBox.ButtonRole.RejectRole)
            box.exec()
            clicked = box.clickedButton()
            if clicked is open_btn and result.release_url:
                QDesktopServices.openUrl(QUrl(result.release_url))
            elif download_btn is not None and clicked is download_btn and result.asset_url:
                QDesktopServices.openUrl(QUrl(result.asset_url))
            return

        if result.status == "up_to_date":
            self.statusBar().showMessage(f"Установлена актуальная версия v{result.current_version}")
            QMessageBox.information(
                self,
                "Обновления",
                f"У вас установлена актуальная версия {APP_NAME} v{result.current_version}.",
            )
            return

        self.statusBar().showMessage("Не удалось проверить обновления")
        QMessageBox.warning(
            self,
            "Проверка обновлений",
            result.error_message or "Не удалось проверить обновления. Попробуйте позже.",
        )

    def show_about_dialog(self) -> None:
        """Показать окно «О программе» с версией и ссылкой на репозиторий."""
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Information)
        box.setWindowTitle(f"О программе {APP_NAME}")
        box.setTextFormat(Qt.TextFormat.RichText)
        box.setTextInteractionFlags(Qt.TextInteractionFlag.TextBrowserInteraction)
        box.setText(
            f"<h3>{APP_NAME} v{APP_VERSION}</h3>"
            "<p>Автономное desktop-приложение для генерации, проверки и перевёрстки "
            "учебных отчётов ГУАП в формате <code>.docx</code> по требованиям ГОСТ.</p>"
            "<p><b>Возможности:</b> титульный лист, академический линтер и типографика, "
            "библиография ГОСТ Р 7.0.100-2018, перевёрстка и аудит <code>.docx</code>, "
            "графики, блок-схемы ГОСТ 19.701-90, формулы OMML, headless CLI.</p>"
            f'<p>Репозиторий: <a href="{GITHUB_REPO_URL}">{GITHUB_REPO_URL}</a></p>'
        )
        box.setStandardButtons(QMessageBox.StandardButton.Ok)
        box.exec()

    def open_semester_batch_dialog(self) -> SemesterBatchDialog:
        """Открыть диалог пакетной заготовки серии проектов на семестр (N14)."""
        opts = self.get_report_options()
        initial_dir = (
            self._current_project_path.parent
            if self._current_project_path is not None
            else None
        )
        dlg = SemesterBatchDialog(
            initial_title=self.title_form.get_title_data(),
            initial_doc_type=self._doc_type if self._doc_type != "presentation" else "lab",
            initial_profile_id=opts.profile_id,
            initial_extra_meta=self.title_form.get_extra_meta(),
            profile_manager=self._profile_manager,
            initial_output_dir=initial_dir,
            parent=self,
        )
        dlg.open_project_requested.connect(self.open_project_from)
        dlg.exec()
        return dlg

    def open_standalone_title_window(self) -> TitleStandaloneWindow:
        opts = self.get_report_options()
        win = TitleStandaloneWindow(
            initial_title=self.title_form.get_title_data(),
            presets=self._presets,
            presets_path=self._presets_path,
            header_mode=opts.title_header_mode,
            doc_type=self._doc_type,
            extra_meta=self.title_form.get_extra_meta(),
            custom_title_template=opts.custom_title_template,
            parent=self,
        )
        win.presets_updated.connect(self._on_presets_updated)
        win.show()
        self._title_window = win
        return win
