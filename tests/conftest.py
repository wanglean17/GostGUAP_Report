"""Общие фикстуры pytest: очистка созданных Qt top-level окон после каждого теста."""

from __future__ import annotations

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest


def _is_valid_qobject(obj: object) -> bool:
    try:
        import shiboken6

        return bool(shiboken6.isValid(obj))
    except Exception:
        return True


@pytest.fixture(autouse=True)
def _cleanup_qt_top_level_widgets():
    """Закрыть и удалить Qt top-level виджеты, созданные тестом.

    Без ``deleteLater()`` закрытые ``MainWindow`` остаются в
    ``QApplication.topLevelWidgets()``, и повторный ``apply_theme()`` /
    ``app.setStyleSheet()`` пересчитывает QSS на десятках утечённых окон.
    """
    try:
        from PySide6.QtWidgets import QApplication
    except ImportError:
        yield
        return

    app = QApplication.instance()
    before_ids = {id(w) for w in app.topLevelWidgets()} if app is not None else set()

    yield

    app = QApplication.instance()
    if app is None:
        return

    from PySide6.QtCore import QCoreApplication, QEvent, QTimer

    new_widgets = [
        w for w in list(app.topLevelWidgets()) if id(w) not in before_ids and _is_valid_qobject(w)
    ]
    for w in new_widgets:
        if not _is_valid_qobject(w):
            continue
        # Останавливаем активные таймеры внутри окна, чтобы они не стреляли во время удаления.
        try:
            for timer in w.findChildren(QTimer):
                if _is_valid_qobject(timer) and timer.isActive():
                    timer.stop()
        except RuntimeError:
            pass
        try:
            w.close()
        except RuntimeError:
            pass
        try:
            w.deleteLater()
        except RuntimeError:
            pass

    if new_widgets:
        QCoreApplication.sendPostedEvents(None, QEvent.Type.DeferredDelete)
        app.processEvents()
