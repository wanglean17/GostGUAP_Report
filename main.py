"""Точка входа desktop-приложения GostGUAP Report."""

from __future__ import annotations

import os
import sys

from PySide6.QtWidgets import QApplication

from core.session_store import load_ui_settings
from core.version import APP_NAME, APP_VERSION
from ui.main_window import MainWindow
from ui.theme import apply_theme


def create_application(
    argv: list[str] | None = None,
    *,
    enable_autosave_recovery_prompt: bool = False,
    confirm_on_close: bool = False,
    theme: str | None = None,
) -> tuple[QApplication, MainWindow]:
    """Инициализировать QApplication, тему оформления и главное окно."""
    app = QApplication.instance()
    if app is None:
        app = QApplication(argv if argv is not None else sys.argv)
    app.setApplicationName(APP_NAME)
    app.setApplicationVersion(APP_VERSION)
    chosen_theme = theme if theme is not None else str(load_ui_settings().get("theme", "dark"))
    apply_theme(app, chosen_theme)
    window = MainWindow(
        enable_autosave_recovery_prompt=enable_autosave_recovery_prompt,
        confirm_on_close=confirm_on_close,
    )
    return app, window


def run_smoke_check() -> int:
    """Проверить инициализацию GUI, ресурсов и генерации DOCX (для проверки .exe)."""
    from docx.oxml.ns import qn
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.backends.backend_agg  # noqa: F401
    import pdf2docx  # noqa: F401

    from core.ai_client import AI_PROVIDER_PRESETS, AIConfigStore  # noqa: F401
    from core.chart_builder import ChartConfig, render_chart_png
    from core.docx_builder import build_report_document
    from core.gost_flowchart import render_flowchart_png
    from core.mermaid_renderer import DEFAULT_MERMAID_CACHE_DIR  # noqa: F401
    from core.parser import parse_markdown
    from core.pdf_extractor import is_pdf2docx_available
    from core.pdf_preview import is_pymupdf_available
    from core.presets import DEFAULT_PRESETS_PATH
    from core.title_generator import DEFAULT_TEMPLATE_PATH
    from ui.ai_settings_dialog import AISettingsDialog
    from ui.chart_dialog import ChartBuilderDialog
    from ui.flowchart_dialog import FlowchartDialog
    from ui.pdf_extractor_dialog import PdfExtractorDialog
    from ui.screenshot_editor import ScreenshotEditorDialog

    if not DEFAULT_TEMPLATE_PATH.is_file():
        raise FileNotFoundError(f"Missing template: {DEFAULT_TEMPLATE_PATH}")

    app, window = create_application(["GostGUAP_Report"])
    try:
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
        print(
            f"SMOKE_OK version={APP_VERSION} pymupdf={is_pymupdf_available()} "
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
    app, window = create_application(
        sys.argv,
        enable_autosave_recovery_prompt=not is_offscreen,
        confirm_on_close=not is_offscreen,
    )
    window.show()
    if not is_offscreen:
        window.maybe_prompt_autosave_recovery()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
