"""Точка входа desktop-приложения GostGUAP Report."""

from __future__ import annotations

import sys

from PySide6.QtWidgets import QApplication

from core.version import APP_NAME, APP_VERSION
from ui.main_window import MainWindow
from ui.theme import apply_dark_theme


def create_application(argv: list[str] | None = None) -> tuple[QApplication, MainWindow]:
    """Инициализировать QApplication, тёмную тему и главное окно."""
    app = QApplication.instance()
    if app is None:
        app = QApplication(argv if argv is not None else sys.argv)
    app.setApplicationName(APP_NAME)
    app.setApplicationVersion(APP_VERSION)
    apply_dark_theme(app)
    window = MainWindow()
    return app, window


def run_smoke_check() -> int:
    """Проверить инициализацию GUI, ресурсов и генерации DOCX (для проверки .exe)."""
    from docx.oxml.ns import qn

    from core.docx_builder import build_report_document
    from core.parser import parse_markdown
    from core.pdf_preview import is_pymupdf_available
    from core.presets import DEFAULT_PRESETS_PATH
    from core.title_generator import DEFAULT_TEMPLATE_PATH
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
        assert ScreenshotEditorDialog is not None
        print(
            f"SMOKE_OK version={APP_VERSION} pymupdf={is_pymupdf_available()} "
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
    app, window = create_application(sys.argv)
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
