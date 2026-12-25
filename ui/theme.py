"""Тёмная и светлая темы (поверх Fusion) для PySide6-интерфейса GostGUAP Report."""

from __future__ import annotations

from PySide6.QtGui import QColor, QFont, QPalette
from PySide6.QtWidgets import QApplication

from core.paths import get_asset_path

_DARK_TOKENS: dict[str, str] = {
    "bg_window": "#13161C",
    "bg_bar": "#181C24",
    "bg_menubar": "#161B24",
    "bg_menu": "#1A202B",
    "bg_tab_pane": "#151921",
    "bg_card": "#1A1F28",
    "bg_card_active": "#1F2634",
    "bg_thumb_hover": "#202838",
    "bg_thumb_pressed": "#263147",
    "bg_input": "#101318",
    "bg_input_focus": "#0E1116",
    "bg_input_disabled": "#171B22",
    "bg_alt_row": "#151922",
    "bg_combo_popup": "#181D26",
    "bg_header": "#1C222D",
    "bg_btn": "#2A3344",
    "bg_btn_hover": "#344056",
    "bg_btn_pressed": "#1F2633",
    "bg_btn_disabled": "#181C24",
    "bg_tab_hover": "#222834",
    "bg_tab_selected": "#25334D",
    "bg_spin_hover": "#232A36",
    "bg_selection": "#244073",
    "bg_scrollbar": "#333D50",
    "bg_scrollbar_hover": "#4B5973",
    "bg_splitter": "#262E3D",
    "border_bar": "#2A3140",
    "border_menubar": "#283040",
    "border_menu": "#354054",
    "border_menu_sep": "#2C3648",
    "border_card": "#2C3444",
    "border_slot": "#2E3748",
    "border_slot_filled": "#2A6F4B",
    "border_slot_empty": "#7C4E1D",
    "border_input": "#333D50",
    "border_input_disabled": "#262D3B",
    "border_spin_sep": "#2A3242",
    "border_combo_popup": "#3A465C",
    "border_btn": "#4A5873",
    "border_btn_hover": "#5D7094",
    "border_btn_disabled": "#262D3B",
    "border_tab": "#2A3242",
    "border_tab_selected": "#4B7EE8",
    "border_check": "#4A566E",
    "border_grid": "#262E3D",
    "text_primary": "#E8EDF5",
    "text_strong": "#F4F7FC",
    "text_input": "#EEF2F8",
    "text_card": "#DCE4F2",
    "text_header": "#D2DBEB",
    "text_muted": "#9AA5B8",
    "text_tab": "#9FAAC0",
    "text_tab_hover": "#E2E8F4",
    "text_status": "#A6B2C7",
    "text_disabled": "#6B768A",
    "text_btn_disabled": "#606B7D",
    "text_link": "#5893FF",
    "text_group_title": "#8FB4FF",
    "accent": "#2F6FEB",
    "accent_hover": "#3C7BF5",
    "accent_pressed": "#245CC7",
    "accent_border": "#4A85F5",
    "accent_focus": "#5893FF",
    "accent_border_hover": "#689DF8",
    "accent_disabled_bg": "#1F345C",
    "accent_disabled_border": "#284273",
    "accent_disabled_text": "#7D94BD",
    "btn_success_bg": "#1F7A4C",
    "btn_success_border": "#2E9B63",
    "btn_success_hover": "#258F5A",
    "btn_danger_bg": "#4A1E26",
    "btn_danger_border": "#7E303D",
    "btn_danger_text": "#FFD1D8",
    "btn_danger_hover": "#612631",
    "btn_danger_border_hover": "#A03D4E",
    "badge_ok_bg": "#143524",
    "badge_ok_border": "#2A8554",
    "badge_ok_text": "#77EBA9",
    "badge_warn_bg": "#3A2C12",
    "badge_warn_border": "#A4761E",
    "badge_warn_text": "#FAD177",
    "badge_err_bg": "#3E1820",
    "badge_err_border": "#A83347",
    "badge_err_text": "#FCA7B4",
    "badge_neutral_bg": "#212734",
    "badge_neutral_border": "#3A4458",
    "badge_neutral_text": "#C2CCE0",
    "palette_button": "#232A36",
    "palette_button_text": "#EDF2FA",
    "palette_tooltip_bg": "#1C222D",
    # Семантические цвета для динамических виджетов/диалогов
    "text_ok": "#77EBA9",
    "text_warning": "#FAD177",
    "text_error": "#FCA7B4",
    "text_info": "#9BB7F0",
    "slot_color": "#FACC6B",
    "heading_color": "#8FB4FF",
    "thumb_bg": "#181C24",
    "thumb_border": "#2A3140",
    "canvas_bg": "#20242D",
    "canvas_border": "#323A4A",
    "preview_border": "#3A4458",
    "icon_chevron_down": "chevron_down.svg",
    "icon_chevron_up": "chevron_up.svg",
    "icon_check": "check.svg",
}

_LIGHT_TOKENS: dict[str, str] = {
    "bg_window": "#F4F6FA",
    "bg_bar": "#FFFFFF",
    "bg_menubar": "#EEF2F7",
    "bg_menu": "#FFFFFF",
    "bg_tab_pane": "#FFFFFF",
    "bg_card": "#FFFFFF",
    "bg_card_active": "#EDF3FF",
    "bg_thumb_hover": "#EFF4FC",
    "bg_thumb_pressed": "#DFEAFC",
    "bg_input": "#FFFFFF",
    "bg_input_focus": "#FFFFFF",
    "bg_input_disabled": "#EEF1F6",
    "bg_alt_row": "#F6F8FC",
    "bg_combo_popup": "#FFFFFF",
    "bg_header": "#EDF1F7",
    "bg_btn": "#FFFFFF",
    "bg_btn_hover": "#EBF0F7",
    "bg_btn_pressed": "#DCE4F0",
    "bg_btn_disabled": "#F1F4F8",
    "bg_tab_hover": "#E7EDF6",
    "bg_tab_selected": "#FFFFFF",
    "bg_spin_hover": "#E7EDF6",
    "bg_selection": "#DCE8FC",
    "bg_scrollbar": "#B8C4D6",
    "bg_scrollbar_hover": "#8FA1BC",
    "bg_splitter": "#CBD5E1",
    "border_bar": "#D5DCE6",
    "border_menubar": "#D5DCE6",
    "border_menu": "#C5CFDE",
    "border_menu_sep": "#DDE3EC",
    "border_card": "#CFD7E3",
    "border_slot": "#CFD7E3",
    "border_slot_filled": "#1F8A52",
    "border_slot_empty": "#C2781A",
    "border_input": "#C2CCDB",
    "border_input_disabled": "#D8DFE9",
    "border_spin_sep": "#D1D9E6",
    "border_combo_popup": "#BFCAD9",
    "border_btn": "#BDC8D8",
    "border_btn_hover": "#8DA0BC",
    "border_btn_disabled": "#D8DFE9",
    "border_tab": "#CFD7E3",
    "border_tab_selected": "#2563EB",
    "border_check": "#8D9DB5",
    "border_grid": "#D5DCE6",
    "text_primary": "#1A2230",
    "text_strong": "#0F172A",
    "text_input": "#111827",
    "text_card": "#1E293B",
    "text_header": "#1E293B",
    "text_muted": "#556275",
    "text_tab": "#4A5668",
    "text_tab_hover": "#1A2230",
    "text_status": "#475569",
    "text_disabled": "#8A96A8",
    "text_btn_disabled": "#8A96A8",
    "text_link": "#1D4ED8",
    "text_group_title": "#1D4ED8",
    "accent": "#2563EB",
    "accent_hover": "#1D4ED8",
    "accent_pressed": "#1E40AF",
    "accent_border": "#2563EB",
    "accent_focus": "#2563EB",
    "accent_border_hover": "#1D4ED8",
    "accent_disabled_bg": "#C7D7F6",
    "accent_disabled_border": "#B2C8F0",
    "accent_disabled_text": "#5A729B",
    "btn_success_bg": "#15803D",
    "btn_success_border": "#166534",
    "btn_success_hover": "#16A34A",
    "btn_danger_bg": "#FEF2F2",
    "btn_danger_border": "#DC2626",
    "btn_danger_text": "#991B1B",
    "btn_danger_hover": "#FEE2E2",
    "btn_danger_border_hover": "#B91C1C",
    "badge_ok_bg": "#E8F7EE",
    "badge_ok_border": "#22A05B",
    "badge_ok_text": "#115E34",
    "badge_warn_bg": "#FFF6E0",
    "badge_warn_border": "#C98916",
    "badge_warn_text": "#7A4B04",
    "badge_err_bg": "#FDECEC",
    "badge_err_border": "#D14357",
    "badge_err_text": "#8B1E2E",
    "badge_neutral_bg": "#EDF1F7",
    "badge_neutral_border": "#C2CCDB",
    "badge_neutral_text": "#334155",
    "palette_button": "#EBF0F7",
    "palette_button_text": "#1A2230",
    "palette_tooltip_bg": "#FFFFFF",
    # Семантические цвета для динамических виджетов/диалогов
    "text_ok": "#116638",
    "text_warning": "#8A5305",
    "text_error": "#B42318",
    "text_info": "#1D4ED8",
    "slot_color": "#9A5B04",
    "heading_color": "#1D4ED8",
    "thumb_bg": "#EEF2F7",
    "thumb_border": "#CBD5E1",
    "canvas_bg": "#E8EDF4",
    "canvas_border": "#B8C4D6",
    "preview_border": "#B8C4D6",
    "icon_chevron_down": "chevron_down_light.svg",
    "icon_chevron_up": "chevron_up_light.svg",
    "icon_check": "check_light.svg",
}

_STYLESHEET_TEMPLATE = """
QWidget {
    background-color: __bg_window__;
    color: __text_primary__;
    font-family: "Segoe UI", "Inter", sans-serif;
    font-size: 13px;
}

QMenuBar {
    background-color: __bg_menubar__;
    color: __text_primary__;
    border-bottom: 1px solid __border_menubar__;
    padding: 2px 6px;
}

QMenuBar::item {
    background: transparent;
    padding: 4px 10px;
    border-radius: 4px;
}

QMenuBar::item:selected {
    background-color: __bg_btn_hover__;
    color: __text_strong__;
}

QMenu {
    background-color: __bg_menu__;
    color: __text_primary__;
    border: 1px solid __border_menu__;
    padding: 4px;
}

QMenu::item {
    padding: 6px 24px 6px 12px;
    border-radius: 4px;
}

QMenu::item:selected {
    background-color: __accent__;
    color: #FFFFFF;
}

QMenu::item:disabled {
    color: __text_disabled__;
}

QMenu::separator {
    height: 1px;
    background: __border_menu_sep__;
    margin: 4px 8px;
}

QMainWindow, QDialog {
    background-color: __bg_window__;
}

QLabel {
    background-color: transparent;
}

QWidget[transparentContainer="true"] {
    background-color: transparent;
}

QFrame#TopBar {
    background-color: __bg_bar__;
    border-bottom: 1px solid __border_bar__;
}

QFrame#EditorToolbar {
    background-color: __bg_bar__;
    border-bottom: 1px solid __border_bar__;
}

QFrame#EditorFooter {
    background-color: __bg_bar__;
    border-top: 1px solid __border_bar__;
}

QPushButton[tool="true"]:checked {
    background-color: __bg_selection__;
    border: 1px solid __accent_focus__;
    color: __text_strong__;
    font-weight: 600;
}

QLabel#AppTitle {
    font-size: 16px;
    font-weight: 700;
    color: __text_strong__;
    background: transparent;
}

QLabel#SectionHint, QLabel#MutedLabel {
    color: __text_muted__;
    font-size: 12px;
    background: transparent;
}

QLabel[badge="ok"] {
    background-color: __badge_ok_bg__;
    border: 1px solid __badge_ok_border__;
    color: __badge_ok_text__;
    border-radius: 6px;
    padding: 4px 10px;
    font-weight: 600;
}

QLabel[badge="warning"] {
    background-color: __badge_warn_bg__;
    border: 1px solid __badge_warn_border__;
    color: __badge_warn_text__;
    border-radius: 6px;
    padding: 4px 10px;
    font-weight: 600;
}

QLabel[badge="error"] {
    background-color: __badge_err_bg__;
    border: 1px solid __badge_err_border__;
    color: __badge_err_text__;
    border-radius: 6px;
    padding: 4px 10px;
    font-weight: 600;
}

QLabel[badge="neutral"] {
    background-color: __badge_neutral_bg__;
    border: 1px solid __badge_neutral_border__;
    color: __badge_neutral_text__;
    border-radius: 6px;
    padding: 4px 10px;
    font-weight: 600;
}

QGroupBox {
    background-color: __bg_card__;
    border: 1px solid __border_card__;
    border-radius: 8px;
    margin-top: 14px;
    padding: 16px 12px 12px 12px;
    font-weight: 600;
    color: __text_card__;
}

QGroupBox::title {
    subcontrol-origin: margin;
    subcontrol-position: top left;
    left: 12px;
    top: 2px;
    padding: 1px 8px;
    background-color: __bg_card__;
    border: 1px solid __border_card__;
    border-radius: 4px;
    color: __text_group_title__;
}

QFrame#SlotCard {
    background-color: __bg_card__;
    border: 1px solid __border_slot__;
    border-radius: 8px;
}

QFrame#SlotCard[filled="true"] {
    border: 1px solid __border_slot_filled__;
}

QFrame#SlotCard[filled="false"] {
    border: 1px solid __border_slot_empty__;
}

QFrame#SlotCard[active="true"] {
    border: 2px solid __accent_focus__;
    background-color: __bg_card_active__;
}

QToolButton#PdfThumbCard {
    background-color: __bg_card__;
    border: 1px solid __border_slot__;
    border-radius: 8px;
    padding: 8px;
    color: __text_card__;
    font-weight: 600;
}

QToolButton#PdfThumbCard:hover {
    border: 1px solid __accent_focus__;
    background-color: __bg_thumb_hover__;
}

QToolButton#PdfThumbCard:pressed {
    background-color: __bg_thumb_pressed__;
}

QLineEdit, QPlainTextEdit, QTextEdit, QComboBox, QSpinBox, QDoubleSpinBox {
    background-color: __bg_input__;
    color: __text_input__;
    border: 1px solid __border_input__;
    border-radius: 6px;
    padding: 6px 8px;
    selection-background-color: __accent__;
    selection-color: #FFFFFF;
}

QLineEdit:focus, QPlainTextEdit:focus, QTextEdit:focus, QComboBox:focus, QSpinBox:focus, QDoubleSpinBox:focus {
    border: 1px solid __accent_focus__;
    background-color: __bg_input_focus__;
}

QLineEdit:disabled, QPlainTextEdit:disabled, QComboBox:disabled, QSpinBox:disabled, QDoubleSpinBox:disabled {
    background-color: __bg_input_disabled__;
    color: __text_disabled__;
    border-color: __border_input_disabled__;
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
    border-left: 1px solid __border_spin_sep__;
    border-top-right-radius: 5px;
    background: transparent;
}

QSpinBox::down-button, QDoubleSpinBox::down-button {
    subcontrol-origin: border;
    subcontrol-position: bottom right;
    width: 20px;
    border-left: 1px solid __border_spin_sep__;
    border-bottom-right-radius: 5px;
    background: transparent;
}

QSpinBox::up-button:hover, QSpinBox::down-button:hover,
QDoubleSpinBox::up-button:hover, QDoubleSpinBox::down-button:hover {
    background-color: __bg_spin_hover__;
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
    background-color: __bg_combo_popup__;
    color: __text_input__;
    border: 1px solid __border_combo_popup__;
    selection-background-color: __accent__;
    selection-color: #FFFFFF;
    outline: none;
}

QPushButton {
    background-color: __bg_btn__;
    color: __text_strong__;
    border: 1px solid __border_btn__;
    border-radius: 6px;
    padding: 6px 12px;
    font-weight: 600;
}

QPushButton:hover {
    background-color: __bg_btn_hover__;
    border-color: __border_btn_hover__;
}

QPushButton:pressed {
    background-color: __bg_btn_pressed__;
}

QPushButton:disabled {
    background-color: __bg_btn_disabled__;
    color: __text_btn_disabled__;
    border-color: __border_btn_disabled__;
}

QPushButton::menu-indicator {
    subcontrol-origin: padding;
    subcontrol-position: center right;
    right: 8px;
    width: 10px;
    height: 10px;
}

QToolButton {
    background-color: __bg_btn__;
    color: __text_strong__;
    border: 1px solid __border_btn__;
    border-radius: 6px;
    padding: 6px 28px 6px 12px;
    font-weight: 600;
}

QToolButton:hover {
    background-color: __bg_btn_hover__;
    border-color: __border_btn_hover__;
}

QToolButton:pressed {
    background-color: __bg_btn_pressed__;
}

QToolButton::menu-indicator {
    subcontrol-origin: padding;
    subcontrol-position: center right;
    right: 8px;
    width: 10px;
    height: 10px;
}

QPushButton[variant="primary"] {
    background-color: __accent__;
    border: 1px solid __accent_border__;
    color: #FFFFFF;
    font-weight: 600;
}

QPushButton[variant="primary"]:hover {
    background-color: __accent_hover__;
    border-color: __accent_border_hover__;
}

QPushButton[variant="primary"]:pressed {
    background-color: __accent_pressed__;
}

QPushButton[variant="primary"]:disabled {
    background-color: __accent_disabled_bg__;
    border-color: __accent_disabled_border__;
    color: __accent_disabled_text__;
}

QPushButton[variant="success"] {
    background-color: __btn_success_bg__;
    border: 1px solid __btn_success_border__;
    color: #FFFFFF;
    font-weight: 600;
}

QPushButton[variant="success"]:hover {
    background-color: __btn_success_hover__;
}

QPushButton[variant="danger"] {
    background-color: __btn_danger_bg__;
    border: 1px solid __btn_danger_border__;
    color: __btn_danger_text__;
}

QPushButton[variant="danger"]:hover {
    background-color: __btn_danger_hover__;
    border-color: __btn_danger_border_hover__;
}

QTabWidget::pane {
    border: 1px solid __border_tab__;
    border-radius: 8px;
    background-color: __bg_tab_pane__;
    top: -1px;
}

QTabBar::tab {
    background-color: __bg_card__;
    color: __text_tab__;
    border: 1px solid __border_tab__;
    border-bottom: none;
    border-top-left-radius: 6px;
    border-top-right-radius: 6px;
    padding: 8px 14px;
    margin-right: 4px;
    font-weight: 500;
}

QTabBar::tab:hover {
    background-color: __bg_tab_hover__;
    color: __text_tab_hover__;
}

QTabBar::tab:selected {
    background-color: __bg_tab_selected__;
    color: __text_strong__;
    border-color: __border_tab_selected__;
    font-weight: 600;
}

QCheckBox {
    spacing: 8px;
    color: __text_primary__;
    background: transparent;
}

QCheckBox::indicator {
    width: 16px;
    height: 16px;
    border-radius: 4px;
    border: 1px solid __border_check__;
    background-color: __bg_input__;
}

QCheckBox::indicator:checked {
    background-color: __accent__;
    border-color: __accent_focus__;
    image: url("__ICON_CHECK__");
}

QCheckBox::indicator:checked:hover {
    background-color: __accent_hover__;
    border-color: __accent_border_hover__;
}

QCheckBox::indicator:hover {
    border-color: __accent_focus__;
}

QTreeWidget, QListWidget, QTableWidget {
    background-color: __bg_input__;
    alternate-background-color: __bg_alt_row__;
    color: __text_primary__;
    border: 1px solid __border_slot__;
    border-radius: 6px;
    gridline-color: __border_grid__;
    outline: none;
}

QTreeWidget::item, QListWidget::item {
    padding: 4px 6px;
}

QTreeWidget::item:selected, QListWidget::item:selected, QTableWidget::item:selected {
    background-color: __bg_selection__;
    color: __text_strong__;
}

QHeaderView::section {
    background-color: __bg_header__;
    color: __text_header__;
    border: none;
    border-right: 1px solid __border_slot__;
    border-bottom: 1px solid __border_slot__;
    padding: 5px 8px;
    font-weight: 600;
}

QTableCornerButton::section {
    background-color: __bg_header__;
    border: none;
    border-right: 1px solid __border_slot__;
    border-bottom: 1px solid __border_slot__;
}

QSplitter::handle {
    background-color: __bg_splitter__;
    width: 4px;
    height: 4px;
}

QSplitter::handle:hover {
    background-color: __border_tab_selected__;
}

QScrollArea {
    border: none;
    background-color: transparent;
}

QWidget#ExportTabPage {
    background-color: transparent;
}

QScrollBar:vertical {
    background: __bg_window__;
    width: 10px;
    margin: 0;
}

QScrollBar::handle:vertical {
    background: __bg_scrollbar__;
    min-height: 28px;
    border-radius: 5px;
}

QScrollBar::handle:vertical:hover {
    background: __bg_scrollbar_hover__;
}

QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0;
}

QScrollBar:horizontal {
    background: __bg_window__;
    height: 10px;
    margin: 0;
}

QScrollBar::handle:horizontal {
    background: __bg_scrollbar__;
    min-width: 28px;
    border-radius: 5px;
}

QScrollBar::handle:horizontal:hover {
    background: __bg_scrollbar_hover__;
}

QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {
    width: 0;
}

QProgressBar {
    background-color: __bg_input__;
    border: 1px solid __border_input__;
    border-radius: 6px;
    text-align: center;
    color: __text_primary__;
    min-height: 18px;
}

QProgressBar::chunk {
    background-color: __accent__;
    border-radius: 5px;
}

QStatusBar {
    background-color: __bg_bar__;
    border-top: 1px solid __border_bar__;
    color: __text_status__;
}
"""

_CURRENT_THEME = "dark"


def _normalize_theme_name(theme: str | None) -> str:
    val = (theme or _CURRENT_THEME).strip().lower()
    return "light" if val == "light" else "dark"


def _tokens_for(theme: str | None = None) -> dict[str, str]:
    return _LIGHT_TOKENS if _normalize_theme_name(theme) == "light" else _DARK_TOKENS


def get_current_theme() -> str:
    """Вернуть активное имя темы ('dark' | 'light')."""
    return _CURRENT_THEME


def theme_colors(theme: str | None = None) -> dict[str, str]:
    """Вернуть копию словаря цветовых токенов для активной или указанной темы."""
    return dict(_tokens_for(theme))


def build_stylesheet(theme: str = "dark") -> str:
    """Сформировать QSS с актуальными путями к SVG-иконкам (Python / PyInstaller)."""
    tokens = _tokens_for(theme)
    qss = _STYLESHEET_TEMPLATE
    for key, value in tokens.items():
        if key.startswith("icon_"):
            continue
        qss = qss.replace(f"__{key}__", value)
    return (
        qss
        .replace("__ICON_CHEVRON_DOWN__", get_asset_path("icons", tokens["icon_chevron_down"]).as_posix())
        .replace("__ICON_CHEVRON_UP__", get_asset_path("icons", tokens["icon_chevron_up"]).as_posix())
        .replace("__ICON_CHECK__", get_asset_path("icons", tokens["icon_check"]).as_posix())
    )


def build_dark_stylesheet() -> str:
    """Сформировать QSS тёмной темы (совместимость с API v2.0.x)."""
    return build_stylesheet("dark")


def build_light_stylesheet() -> str:
    """Сформировать QSS светлой темы поверх стиля Fusion."""
    return build_stylesheet("light")


DARK_STYLESHEET = build_dark_stylesheet()
LIGHT_STYLESHEET = build_light_stylesheet()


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


def _build_palette(tokens: dict[str, str]) -> QPalette:
    palette = QPalette()
    palette.setColor(QPalette.ColorRole.Window, QColor(tokens["bg_window"]))
    palette.setColor(QPalette.ColorRole.WindowText, QColor(tokens["text_primary"]))
    palette.setColor(QPalette.ColorRole.Base, QColor(tokens["bg_input"]))
    palette.setColor(QPalette.ColorRole.AlternateBase, QColor(tokens["bg_alt_row"]))
    palette.setColor(QPalette.ColorRole.ToolTipBase, QColor(tokens["palette_tooltip_bg"]))
    palette.setColor(QPalette.ColorRole.ToolTipText, QColor(tokens["text_primary"]))
    palette.setColor(QPalette.ColorRole.Text, QColor(tokens["text_primary"]))
    palette.setColor(QPalette.ColorRole.Button, QColor(tokens["palette_button"]))
    palette.setColor(QPalette.ColorRole.ButtonText, QColor(tokens["palette_button_text"]))
    palette.setColor(QPalette.ColorRole.BrightText, QColor("#FFFFFF"))
    palette.setColor(QPalette.ColorRole.Highlight, QColor(tokens["accent"]))
    palette.setColor(QPalette.ColorRole.HighlightedText, QColor("#FFFFFF"))
    palette.setColor(QPalette.ColorRole.Link, QColor(tokens["text_link"]))
    return palette


def apply_theme(app: QApplication, theme: str = "dark") -> str:
    """Применить тёмную или светлую тему строго поверх стиля Fusion."""
    global _CURRENT_THEME
    chosen = "light" if (theme or "").strip().lower() == "light" else "dark"
    _CURRENT_THEME = chosen
    tokens = _tokens_for(chosen)
    app.setStyle("Fusion")
    app.setPalette(_build_palette(tokens))
    app.setFont(QFont("Segoe UI", 10))
    app.setStyleSheet(build_stylesheet(chosen))
    return chosen


def apply_dark_theme(app: QApplication) -> None:
    """Применить тёмную палитру и QSS ко всему приложению."""
    apply_theme(app, "dark")


def apply_light_theme(app: QApplication) -> None:
    """Применить светлую палитру и QSS ко всему приложению."""
    apply_theme(app, "light")
