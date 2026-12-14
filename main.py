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


def main() -> int:
    app, window = create_application(sys.argv)
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
