"""Высококонтрастная тёмная тема для PySide6-интерфейса GostGUAP Report."""

from __future__ import annotations

from PySide6.QtGui import QColor, QFont, QPalette
from PySide6.QtWidgets import QApplication

from core.paths import get_asset_path

_DARK_STYLESHEET_TEMPLATE = """
QWidget {
    background-color: #13161C;
    color: #E8EDF5;
    font-family: "Segoe UI", "Inter", sans-serif;
    font-size: 13px;
}

QMenuBar {
    background-color: #161B24;
    color: #E8EDF5;
    border-bottom: 1px solid #283040;
    padding: 2px 6px;
}

QMenuBar::item {
    background: transparent;
    padding: 4px 10px;
    border-radius: 4px;
}

QMenuBar::item:selected {
    background-color: #2A3344;
    color: #FFFFFF;
}

QMenu {
    background-color: #1A202B;
    color: #E8EDF5;
    border: 1px solid #354054;
    padding: 4px;
}

QMenu::item {
    padding: 6px 20px 6px 12px;
    border-radius: 4px;
}

QMenu::item:selected {
    background-color: #2F6FEB;
    color: #FFFFFF;
}

QMenu::separator {
    height: 1px;
    background: #2C3648;
    margin: 4px 8px;
}

QMainWindow, QDialog {
    background-color: #13161C;
}

QLabel {
    background-color: transparent;
}

QWidget[transparentContainer="true"] {
    background-color: transparent;
}

QFrame#TopBar {
    background-color: #181C24;
    border-bottom: 1px solid #2A3140;
}

QFrame#EditorToolbar {
    background-color: #181C24;
    border-bottom: 1px solid #2A3140;
}

QFrame#EditorFooter {
    background-color: #181C24;
    border-top: 1px solid #2A3140;
}

QPushButton[tool="true"]:checked {
    background-color: #25334D;
    border: 1px solid #5893FF;
    color: #FFFFFF;
    font-weight: 600;
}

QLabel#AppTitle {
    font-size: 16px;
    font-weight: 700;
    color: #F4F7FC;
    background: transparent;
}

QLabel#SectionHint, QLabel#MutedLabel {
    color: #9AA5B8;
    font-size: 12px;
    background: transparent;
}

QLabel[badge="ok"] {
    background-color: #143524;
    border: 1px solid #2A8554;
    color: #77EBA9;
    border-radius: 6px;
    padding: 4px 10px;
    font-weight: 600;
}

QLabel[badge="warning"] {
    background-color: #3A2C12;
    border: 1px solid #A4761E;
    color: #FAD177;
    border-radius: 6px;
    padding: 4px 10px;
    font-weight: 600;
}

QLabel[badge="error"] {
    background-color: #3E1820;
    border: 1px solid #A83347;
    color: #FCA7B4;
    border-radius: 6px;
    padding: 4px 10px;
    font-weight: 600;
}

QLabel[badge="neutral"] {
    background-color: #212734;
    border: 1px solid #3A4458;
    color: #C2CCE0;
    border-radius: 6px;
    padding: 4px 10px;
    font-weight: 600;
}

QGroupBox {
    background-color: #1A1F28;
    border: 1px solid #2C3444;
    border-radius: 8px;
    margin-top: 14px;
    padding: 16px 12px 12px 12px;
    font-weight: 600;
    color: #DCE4F2;
}

QGroupBox::title {
    subcontrol-origin: margin;
    subcontrol-position: top left;
    left: 12px;
    top: 2px;
    padding: 1px 8px;
    background-color: #1A1F28;
    border: 1px solid #2C3444;
    border-radius: 4px;
    color: #8FB4FF;
}

QFrame#SlotCard {
    background-color: #1A1F28;
    border: 1px solid #2E3748;
    border-radius: 8px;
}

QFrame#SlotCard[filled="true"] {
    border: 1px solid #2A6F4B;
}

QFrame#SlotCard[filled="false"] {
    border: 1px solid #7C4E1D;
}

QFrame#SlotCard[active="true"] {
    border: 2px solid #5893FF;
    background-color: #1F2634;
}

QToolButton#PdfThumbCard {
    background-color: #1A1F28;
    border: 1px solid #2E3748;
    border-radius: 8px;
    padding: 8px;
    color: #DCE4F2;
    font-weight: 600;
}

QToolButton#PdfThumbCard:hover {
    border: 1px solid #5893FF;
    background-color: #202838;
}

QToolButton#PdfThumbCard:pressed {
    background-color: #263147;
}

QLineEdit, QPlainTextEdit, QTextEdit, QComboBox, QSpinBox, QDoubleSpinBox {
    background-color: #101318;
    color: #EEF2F8;
    border: 1px solid #333D50;
    border-radius: 6px;
    padding: 6px 8px;
    selection-background-color: #2F6FEB;
    selection-color: #FFFFFF;
}

QLineEdit:focus, QPlainTextEdit:focus, QTextEdit:focus, QComboBox:focus, QSpinBox:focus, QDoubleSpinBox:focus {
    border: 1px solid #5893FF;
    background-color: #0E1116;
}

QLineEdit:disabled, QPlainTextEdit:disabled, QComboBox:disabled, QSpinBox:disabled, QDoubleSpinBox:disabled {
    background-color: #171B22;
    color: #6B768A;
    border-color: #262D3B;
}

QComboBox {
    min-height: 20px;
    padding: 6px 26px 6px 8px;
}

QComboBox::drop-down {
    subcontrol-origin: padding;
    subcontrol-position: top right;
    border: none;
    width: 24px;
    background: transparent;
}

QComboBox::down-arrow {
    image: url("__ICON_CHEVRON_DOWN__");
    width: 12px;
    height: 12px;
}

QSpinBox, QDoubleSpinBox {
    padding: 6px 24px 6px 8px;
}

QSpinBox::up-button, QDoubleSpinBox::up-button {
    subcontrol-origin: border;
    subcontrol-position: top right;
    width: 20px;
    border-left: 1px solid #2A3242;
    border-top-right-radius: 5px;
    background: transparent;
}

QSpinBox::down-button, QDoubleSpinBox::down-button {
    subcontrol-origin: border;
    subcontrol-position: bottom right;
    width: 20px;
    border-left: 1px solid #2A3242;
    border-bottom-right-radius: 5px;
    background: transparent;
}

QSpinBox::up-button:hover, QSpinBox::down-button:hover,
QDoubleSpinBox::up-button:hover, QDoubleSpinBox::down-button:hover {
    background-color: #232A36;
}

QSpinBox::up-arrow, QDoubleSpinBox::up-arrow {
    image: url("__ICON_CHEVRON_UP__");
    width: 10px;
    height: 10px;
}

QSpinBox::down-arrow, QDoubleSpinBox::down-arrow {
    image: url("__ICON_CHEVRON_DOWN__");
    width: 10px;
    height: 10px;
}

QComboBox QAbstractItemView {
    background-color: #181D26;
    color: #EEF2F8;
    border: 1px solid #3A465C;
    selection-background-color: #2F6FEB;
    selection-color: #FFFFFF;
    outline: none;
}

QPushButton {
    background-color: #2A3344;
    color: #F4F7FC;
    border: 1px solid #4A5873;
    border-radius: 6px;
    padding: 6px 12px;
    font-weight: 600;
}

QPushButton:hover {
    background-color: #344056;
    border-color: #5D7094;
}

QPushButton:pressed {
    background-color: #1F2633;
}

QPushButton:disabled {
    background-color: #181C24;
    color: #606B7D;
    border-color: #262D3B;
}

QPushButton::menu-indicator {
    subcontrol-origin: padding;
    subcontrol-position: center right;
    right: 8px;
    width: 10px;
    height: 10px;
}

QToolButton {
    background-color: #2A3344;
    color: #F4F7FC;
    border: 1px solid #4A5873;
    border-radius: 6px;
    padding: 6px 28px 6px 12px;
    font-weight: 600;
}

QToolButton:hover {
    background-color: #344056;
    border-color: #5D7094;
}

QToolButton:pressed {
    background-color: #1F2633;
}

QToolButton::menu-indicator {
    subcontrol-origin: padding;
    subcontrol-position: center right;
    right: 8px;
    width: 10px;
    height: 10px;
}

QPushButton[variant="primary"] {
    background-color: #2F6FEB;
    border: 1px solid #4A85F5;
    color: #FFFFFF;
    font-weight: 600;
}

QPushButton[variant="primary"]:hover {
    background-color: #3C7BF5;
    border-color: #689DF8;
}

QPushButton[variant="primary"]:pressed {
    background-color: #245CC7;
}

QPushButton[variant="primary"]:disabled {
    background-color: #1F345C;
    border-color: #284273;
    color: #7D94BD;
}

QPushButton[variant="success"] {
    background-color: #1F7A4C;
    border: 1px solid #2E9B63;
    color: #FFFFFF;
    font-weight: 600;
}

QPushButton[variant="success"]:hover {
    background-color: #258F5A;
}

QPushButton[variant="danger"] {
    background-color: #4A1E26;
    border: 1px solid #7E303D;
    color: #FFD1D8;
}

QPushButton[variant="danger"]:hover {
    background-color: #612631;
    border-color: #A03D4E;
}

QTabWidget::pane {
    border: 1px solid #2A3242;
    border-radius: 8px;
    background-color: #151921;
    top: -1px;
}

QTabBar::tab {
    background-color: #1A1F28;
    color: #9FAAC0;
    border: 1px solid #2A3242;
    border-bottom: none;
    border-top-left-radius: 6px;
    border-top-right-radius: 6px;
    padding: 8px 14px;
    margin-right: 4px;
    font-weight: 500;
}

QTabBar::tab:hover {
    background-color: #222834;
    color: #E2E8F4;
}

QTabBar::tab:selected {
    background-color: #25334D;
    color: #FFFFFF;
    border-color: #4B7EE8;
    font-weight: 600;
}

QCheckBox {
    spacing: 8px;
    color: #E8EDF5;
    background: transparent;
}

QCheckBox::indicator {
    width: 16px;
    height: 16px;
    border-radius: 4px;
    border: 1px solid #4A566E;
    background-color: #101318;
}

QCheckBox::indicator:checked {
    background-color: #2F6FEB;
    border-color: #5893FF;
    image: url("__ICON_CHECK__");
}

QCheckBox::indicator:checked:hover {
    background-color: #3C7BF5;
    border-color: #689DF8;
}

QCheckBox::indicator:hover {
    border-color: #5893FF;
}

QTreeWidget, QListWidget, QTableWidget {
    background-color: #101318;
    alternate-background-color: #151922;
    color: #E8EDF5;
    border: 1px solid #2E3748;
    border-radius: 6px;
    gridline-color: #262E3D;
    outline: none;
}

QTreeWidget::item, QListWidget::item {
    padding: 4px 6px;
}

QTreeWidget::item:selected, QListWidget::item:selected, QTableWidget::item:selected {
    background-color: #244073;
    color: #FFFFFF;
}

QHeaderView::section {
    background-color: #1C222D;
    color: #D2DBEB;
    border: none;
    border-right: 1px solid #2E3748;
    border-bottom: 1px solid #2E3748;
    padding: 5px 8px;
    font-weight: 600;
}

QSplitter::handle {
    background-color: #262E3D;
    width: 4px;
    height: 4px;
}

QSplitter::handle:hover {
    background-color: #4B7EE8;
}

QScrollArea {
    border: none;
    background-color: transparent;
}

QWidget#ExportTabPage {
    background-color: transparent;
}

QScrollBar:vertical {
    background: #13161C;
    width: 10px;
    margin: 0;
}

QScrollBar::handle:vertical {
    background: #333D50;
    min-height: 28px;
    border-radius: 5px;
}

QScrollBar::handle:vertical:hover {
    background: #4B5973;
}

QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0;
}

QScrollBar:horizontal {
    background: #13161C;
    height: 10px;
    margin: 0;
}

QScrollBar::handle:horizontal {
    background: #333D50;
    min-width: 28px;
    border-radius: 5px;
}

QScrollBar::handle:horizontal:hover {
    background: #4B5973;
}

QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {
    width: 0;
}

QProgressBar {
    background-color: #101318;
    border: 1px solid #333D50;
    border-radius: 6px;
    text-align: center;
    color: #E8EDF5;
    min-height: 18px;
}

QProgressBar::chunk {
    background-color: #2F6FEB;
    border-radius: 5px;
}

QStatusBar {
    background-color: #181C24;
    border-top: 1px solid #2A3140;
    color: #A6B2C7;
}
"""


def build_dark_stylesheet() -> str:
    """Сформировать QSS с актуальными путями к SVG-иконкам (Python / PyInstaller)."""
    return (
        _DARK_STYLESHEET_TEMPLATE
        .replace("__ICON_CHEVRON_DOWN__", get_asset_path("icons", "chevron_down.svg").as_posix())
        .replace("__ICON_CHEVRON_UP__", get_asset_path("icons", "chevron_up.svg").as_posix())
        .replace("__ICON_CHECK__", get_asset_path("icons", "check.svg").as_posix())
    )


DARK_STYLESHEET = build_dark_stylesheet()


def set_badge_style(label, status: str, text: str | None = None) -> None:
    """Обновить визуальный бейдж статуса ('ok' | 'warning' | 'error' | 'neutral')."""
    label.setProperty("badge", status)
    if text is not None:
        label.setText(text)
    style = label.style()
    if style is not None:
        style.unpolish(label)
        style.polish(label)
    label.update()


def apply_dark_theme(app: QApplication) -> None:
    """Применить тёмную палитру и QSS ко всему приложению."""
    app.setStyle("Fusion")
    palette = QPalette()
    palette.setColor(QPalette.ColorRole.Window, QColor("#13161C"))
    palette.setColor(QPalette.ColorRole.WindowText, QColor("#E8EDF5"))
    palette.setColor(QPalette.ColorRole.Base, QColor("#101318"))
    palette.setColor(QPalette.ColorRole.AlternateBase, QColor("#151922"))
    palette.setColor(QPalette.ColorRole.ToolTipBase, QColor("#1C222D"))
    palette.setColor(QPalette.ColorRole.ToolTipText, QColor("#E8EDF5"))
    palette.setColor(QPalette.ColorRole.Text, QColor("#E8EDF5"))
    palette.setColor(QPalette.ColorRole.Button, QColor("#232A36"))
    palette.setColor(QPalette.ColorRole.ButtonText, QColor("#EDF2FA"))
    palette.setColor(QPalette.ColorRole.BrightText, QColor("#FFFFFF"))
    palette.setColor(QPalette.ColorRole.Highlight, QColor("#2F6FEB"))
    palette.setColor(QPalette.ColorRole.HighlightedText, QColor("#FFFFFF"))
    palette.setColor(QPalette.ColorRole.Link, QColor("#5893FF"))
    app.setPalette(palette)
    app.setFont(QFont("Segoe UI", 10))
    app.setStyleSheet(build_dark_stylesheet())
