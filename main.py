"""Точка входа desktop-приложения GostGUAP Report."""

from __future__ import annotations

import ctypes
import os
import sys
from pathlib import Path
from typing import Sequence

from PySide6.QtWidgets import QApplication

from core.project_io import PROJECT_EXTENSION
from core.session_store import load_ui_settings
from core.version import APP_NAME, APP_VERSION
from ui.main_window import MainWindow, load_app_icon
from ui.theme import apply_theme

WINDOWS_APP_USER_MODEL_ID = "GostGUAP.Report.Desktop"

_QT_FLAGS_WITH_VALUE = frozenset(
    {
        "-platform",
        "-platformpluginpath",
        "-platformtheme",
        "-plugin",
        "-style",
        "-stylesheet",
        "-geometry",
        "-session",
        "-display",
        "-visual",
        "-qwindowtitle",
        "-qwindowicon",
        "-qwindowgeometry",
    }
)


def set_windows_app_user_model_id(app_id: str = WINDOWS_APP_USER_MODEL_ID) -> bool:
    """Задать AppUserModelID на Windows для корректной иконки на панели задач."""
    if sys.platform != "win32":
        return False
    try:
        shell32 = getattr(ctypes, "windll", None)
        if shell32 is None:
            return False
        res = shell32.shell32.SetCurrentProcessExplicitAppUserModelID(app_id)
        return int(res) == 0
    except Exception:  # noqa: BLE001
        return False


def extract_startup_project_path(argv: Sequence[str] | None) -> Path | None:
    """Извлечь путь к проекту ``.gostrep`` из аргументов командной строки."""
    if not argv or len(argv) < 2:
        return None
    positional: list[str] = []
    args = list(argv[1:])
    idx = 0
    after_double_dash = False
    while idx < len(args):
        token = str(args[idx]).strip()
        idx += 1
        if not token:
            continue
        if after_double_dash:
            positional.append(token)
            continue
        if token == "--":
            after_double_dash = True
            continue
        if token.lower() in _QT_FLAGS_WITH_VALUE:
            idx += 1
            continue
        if token.startswith("-"):
            continue
        positional.append(token)

    if not positional:
        return None
    for candidate in positional:
        if Path(candidate).suffix.lower() == PROJECT_EXTENSION:
            return Path(candidate)
    return Path(positional[0])


def create_application(
    argv: list[str] | None = None,
    *,
    enable_autosave_recovery_prompt: bool = False,
    confirm_on_close: bool = False,
    theme: str | None = None,
    startup_project_path: Path | str | None = None,
    interactive_startup_errors: bool = False,
    recent_projects_path: Path | str | None = None,
) -> tuple[QApplication, MainWindow]:
    """Инициализировать QApplication, иконку, тему оформления и главное окно."""
    set_windows_app_user_model_id()
    effective_argv = argv if argv is not None else sys.argv
    app = QApplication.instance()
    if app is None:
        app = QApplication(effective_argv)
    app.setApplicationName(APP_NAME)
    app.setApplicationVersion(APP_VERSION)
    app.setWindowIcon(load_app_icon())
    chosen_theme = theme if theme is not None else str(load_ui_settings().get("theme", "dark"))
    apply_theme(app, chosen_theme)
    window = MainWindow(
        enable_autosave_recovery_prompt=enable_autosave_recovery_prompt,
        confirm_on_close=confirm_on_close,
        recent_projects_path=recent_projects_path,
    )
    target_project = (
        Path(startup_project_path)
        if startup_project_path is not None
        else extract_startup_project_path(effective_argv)
    )
    if target_project is not None:
        window.open_startup_project(
            target_project,
            interactive=interactive_startup_errors,
        )
    return app, window


def run_smoke_check() -> int:
    """Проверить инициализацию GUI, ресурсов и генерации DOCX (для проверки .exe)."""
    from docx.oxml.ns import qn
    import lxml.etree  # noqa: F401
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.backends.backend_agg  # noqa: F401
    import openpyxl  # noqa: F401
    import pdf2docx  # noqa: F401
    import pptx  # noqa: F401
    import pygments  # noqa: F401
    import xlsxwriter  # noqa: F401
    from PySide6.QtSvg import QSvgRenderer

    from core.ai_client import AI_PROVIDER_PRESETS, AIConfigStore  # noqa: F401
    from core.chart_builder import ChartConfig, render_chart_png
    from core.defense_prep import build_offline_defense_draft  # noqa: F401
    from core.docx_builder import build_report_document
    from core.gost_flowchart import render_flowchart_png
    from core.mermaid_renderer import DEFAULT_MERMAID_CACHE_DIR  # noqa: F401
    from core.parser import parse_markdown
    from core.paths import get_asset_path
    from core.pdf_extractor import is_pdf2docx_available
    from core.pdf_preview import is_pymupdf_available
    from core.pptx_builder import build_presentation, list_institutes  # noqa: F401
    from core.pptx_extractor import extract_presentation_from_markdown  # noqa: F401
    from core.pptx_markdown import parse_presentation_markdown  # noqa: F401
    from core.presets import DEFAULT_PRESETS_PATH
    from core.semester_batch import generate_semester_batch  # noqa: F401
    from core.title_generator import DEFAULT_TEMPLATE_PATH, generate_title_page  # noqa: F401
    from ui.ai_settings_dialog import AISettingsDialog
    from ui.chart_dialog import ChartBuilderDialog
    from ui.flowchart_dialog import FlowchartDialog
    from ui.pdf_extractor_dialog import PdfExtractorDialog
    from ui.presentation_dialog import PresentationWizardDialog
    from ui.screenshot_editor import ScreenshotEditorDialog
    from ui.semester_batch_dialog import SemesterBatchDialog

    if not DEFAULT_TEMPLATE_PATH.is_file():
        raise FileNotFoundError(f"Missing template: {DEFAULT_TEMPLATE_PATH}")
    pptx_template = get_asset_path("templates", "pptx", "guap_16_9.pptx")
    if not pptx_template.is_file():
        raise FileNotFoundError(f"Missing PPTX template: {pptx_template}")
    icon_svg = get_asset_path("icons", "app_icon.svg")
    icon_ico = get_asset_path("icons", "app_icon.ico")
    if not icon_svg.is_file() or not icon_ico.is_file():
        raise FileNotFoundError(f"Missing app icons: {icon_svg}, {icon_ico}")

    app, window = create_application(["GostGUAP_Report"])
    try:
        assert not app.windowIcon().isNull()
        assert not window.windowIcon().isNull()
        assert QSvgRenderer(str(icon_svg)).isValid()
        parsed = parse_markdown(
            "## 1 Цель\n\nТекст — с формулой $O(\\log n)$ и `кодом — без замены`.\n\n"
            "Таблица 1.1 – Тест\n\n| A | B |\n|---|---|\n| $O(1)$ | $O(n^2)$ |\n\n"
            "Листинг 1.1 – Код\n\n```python\nx = '—'\n```\n",
            work_num="1",
        )
        doc = build_report_document(parsed.document)
        assert doc.paragraphs[0].text.strip() == "ГУАП"
        city_p = next(p for p in doc.paragraphs if "Санкт-Петербург" in p.text)
        assert city_p._p.find("./" + qn("w:pPr") + "/" + qn("w:framePr")) is not None
        flow_png = render_flowchart_png("start: начало\nproc: x := 1\nend: конец")
        assert flow_png.startswith(b"\x89PNG")
        chart_png = render_chart_png(
            [["N", "t"], ["10", "1"], ["20", "4"]],
            ChartConfig(title="Тест"),
        )
        assert chart_png.startswith(b"\x89PNG")
        assert ScreenshotEditorDialog is not None
        assert AISettingsDialog is not None
        assert ChartBuilderDialog is not None
        assert FlowchartDialog is not None
        assert PdfExtractorDialog is not None
        assert PresentationWizardDialog is not None
        assert SemesterBatchDialog is not None
        assert len(list_institutes()) == 12
        print(
            f"SMOKE_OK version={APP_VERSION} pptx=True pymupdf={is_pymupdf_available()} "
            f"pdf2docx={is_pdf2docx_available()} "
            f"template={DEFAULT_TEMPLATE_PATH} presets={DEFAULT_PRESETS_PATH}",
            flush=True,
        )
    finally:
        window.close()
        app.quit()
    return 0


def main() -> int:
    if "--smoke-test" in sys.argv[1:]:
        return run_smoke_check()
    is_offscreen = os.environ.get("QT_QPA_PLATFORM", "").strip().lower() == "offscreen"
    startup_path = extract_startup_project_path(sys.argv)
    app, window = create_application(
        sys.argv,
        enable_autosave_recovery_prompt=not is_offscreen and startup_path is None,
        confirm_on_close=not is_offscreen,
        startup_project_path=startup_path,
        interactive_startup_errors=not is_offscreen,
    )
    window.show()
    if not is_offscreen and startup_path is None:
        window.maybe_prompt_autosave_recovery()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
