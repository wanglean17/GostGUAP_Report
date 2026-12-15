"""Точка входа desktop-приложения GostGUAP Report."""

from __future__ import annotations

import sys

from PySide6.QtWidgets import QApplication

from ui.main_window import MainWindow
from ui.theme import apply_dark_theme


def create_application(argv: list[str] | None = None) -> tuple[QApplication, MainWindow]:
    """Инициализировать QApplication, тёмную тему и главное окно."""
    app = QApplication.instance()
    if app is None:
        app = QApplication(argv if argv is not None else sys.argv)
    app.setApplicationName("GostGUAP Report")
    apply_dark_theme(app)
    window = MainWindow()
    return app, window


def run_smoke_check() -> int:
    """Проверить инициализацию GUI, ресурсов и генерации DOCX (для проверки .exe)."""
    from core.docx_builder import build_report_document
    from core.parser import parse_markdown
    from core.presets import DEFAULT_PRESETS_PATH
    from core.title_generator import DEFAULT_TEMPLATE_PATH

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
        print(
            f"SMOKE_OK template={DEFAULT_TEMPLATE_PATH} presets={DEFAULT_PRESETS_PATH}",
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
