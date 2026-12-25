"""Встроенное офлайн-окно «Шпаргалка ГОСТ ГУАП» (N12)."""

from __future__ import annotations

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPlainTextEdit,
    QPushButton,
    QSizePolicy,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

from core.gost_cheatsheet import (
    CheatsheetEntry,
    list_cheatsheet_categories,
    search_cheatsheet,
)
from ui.theme import set_badge_style, theme_colors


class GostCheatsheetDialog(QDialog):
    """Немодальная офлайн-шпаргалка правил ГОСТ ГУАП и синтаксиса GostGUAP Report."""

    insert_example_requested = Signal(str)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Шпаргалка ГОСТ ГУАП (офлайн)")
        self.setModal(False)
        self.setMinimumSize(680, 440)
        self.resize(860, 560)
        self._entries: list[CheatsheetEntry] = []
        self._current_entry: CheatsheetEntry | None = None
        self._build_ui()
        self.refresh_theme()
        self._apply_filter()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        # Верхняя панель поиска и фильтра по категории
        top_row = QHBoxLayout()
        top_row.setSpacing(8)

        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText(
            "Поиск по правилам, тегам и синтаксису (например: кросс-ссылки, gost-flow, ГУАП)..."
        )
        self.search_edit.setClearButtonEnabled(True)
        self.search_edit.textChanged.connect(self._apply_filter)
        top_row.addWidget(self.search_edit, 2)

        self.category_combo = QComboBox()
        self.category_combo.setSizeAdjustPolicy(
            QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon
        )
        self.category_combo.setMinimumContentsLength(14)
        self.category_combo.setMinimumWidth(180)
        self.category_combo.addItem("Все категории", "")
        for cat in list_cheatsheet_categories():
            self.category_combo.addItem(cat, cat)
        if self.category_combo.view() is not None:
            self.category_combo.view().setMinimumWidth(250)
        self.category_combo.currentIndexChanged.connect(self._apply_filter)
        top_row.addWidget(self.category_combo, 1)

        self.count_badge = QLabel("0 правил")
        set_badge_style(self.count_badge, "neutral")
        top_row.addWidget(self.count_badge)

        root.addLayout(top_row)

        # Основной сплиттер: список правил слева + описание и пример справа
        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.setChildrenCollapsible(False)
        root.addWidget(splitter, 1)

        self.entries_list = QListWidget()
        self.entries_list.setMinimumWidth(210)
        self.entries_list.setWordWrap(True)
        self.entries_list.currentRowChanged.connect(self._on_entry_selected)
        splitter.addWidget(self.entries_list)

        detail_widget = QWidget()
        detail_layout = QVBoxLayout(detail_widget)
        detail_layout.setContentsMargins(8, 0, 0, 0)
        detail_layout.setSpacing(8)

        title_row = QHBoxLayout()
        title_row.setSpacing(8)
        self.entry_title_label = QLabel("")
        self.entry_title_label.setWordWrap(True)
        self.entry_title_label.setSizePolicy(
            QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred
        )
        self.entry_category_badge = QLabel("")
        set_badge_style(self.entry_category_badge, "neutral")
        title_row.addWidget(self.entry_title_label, 1)
        title_row.addWidget(self.entry_category_badge)
        detail_layout.addLayout(title_row)

        self.entry_summary_label = QLabel("")
        self.entry_summary_label.setObjectName("MutedLabel")
        self.entry_summary_label.setWordWrap(True)
        detail_layout.addWidget(self.entry_summary_label)

        self.rules_heading_label = QLabel("Ключевые правила:")
        detail_layout.addWidget(self.rules_heading_label)

        self.rules_edit = QPlainTextEdit()
        self.rules_edit.setReadOnly(True)
        self.rules_edit.setMinimumHeight(95)
        self.rules_edit.setMaximumHeight(155)
        detail_layout.addWidget(self.rules_edit)

        self.example_heading_label = QLabel("Готовый пример в синтаксисе GostGUAP Report:")
        detail_layout.addWidget(self.example_heading_label)

        self.example_edit = QPlainTextEdit()
        self.example_edit.setReadOnly(True)
        mono = QFont("Consolas", 10)
        mono.setStyleHint(QFont.StyleHint.Monospace)
        self.example_edit.setFont(mono)
        detail_layout.addWidget(self.example_edit, 1)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        self.action_status_badge = QLabel("")
        self.action_status_badge.setVisible(False)
        btn_row.addWidget(self.action_status_badge)
        btn_row.addStretch(1)

        self.copy_example_btn = QPushButton("Копировать пример")
        self.copy_example_btn.clicked.connect(self.copy_current_example)
        btn_row.addWidget(self.copy_example_btn)

        self.insert_example_btn = QPushButton("Вставить пример в редактор")
        self.insert_example_btn.setProperty("variant", "primary")
        self.insert_example_btn.clicked.connect(self.insert_current_example)
        btn_row.addWidget(self.insert_example_btn)

        detail_layout.addLayout(btn_row)

        splitter.addWidget(detail_widget)
        splitter.setSizes([270, 560])

    def refresh_theme(self) -> None:
        """Обновить динамические цвета из активной темы (dark / light)."""
        c = theme_colors()
        self.entry_title_label.setStyleSheet(
            f"font-size: 14px; font-weight: 600; color: {c['text_strong']};"
        )
        self.rules_heading_label.setStyleSheet(
            f"font-weight: 600; color: {c['text_group_title']};"
        )
        self.example_heading_label.setStyleSheet(
            f"font-weight: 600; color: {c['text_group_title']};"
        )
        set_badge_style(self.count_badge, "ok" if self._entries else "warning")
        set_badge_style(self.entry_category_badge, "neutral")
        if self.action_status_badge.isVisible():
            set_badge_style(self.action_status_badge, "ok")

    def _apply_filter(self) -> None:
        query = self.search_edit.text().strip()
        category = str(self.category_combo.currentData() or "")
        self._entries = search_cheatsheet(query=query, category=category or None)

        self.entries_list.blockSignals(True)
        self.entries_list.clear()
        for entry in self._entries:
            item = QListWidgetItem(f"{entry.title}\n[{entry.category}]")
            item.setData(Qt.ItemDataRole.UserRole, entry.id)
            item.setToolTip(entry.summary)
            self.entries_list.addItem(item)
        self.entries_list.blockSignals(False)

        set_badge_style(
            self.count_badge,
            "ok" if self._entries else "warning",
            f"Найдено: {len(self._entries)}",
        )

        if self._entries:
            self.entries_list.setCurrentRow(0)
            self._show_entry(self._entries[0])
        else:
            self._show_entry(None)

    def _on_entry_selected(self, row: int) -> None:
        if 0 <= row < len(self._entries):
            self._show_entry(self._entries[row])
        else:
            self._show_entry(None)

    def _show_entry(self, entry: CheatsheetEntry | None) -> None:
        self._current_entry = entry
        if entry is None:
            self.entry_title_label.setText("Ничего не найдено")
            self.entry_category_badge.setText("")
            self.entry_category_badge.setVisible(False)
            self.entry_summary_label.setText(
                "Попробуйте изменить поисковый запрос или выбрать «Все категории»."
            )
            self.rules_edit.clear()
            self.example_edit.clear()
            self.copy_example_btn.setEnabled(False)
            self.insert_example_btn.setEnabled(False)
            return

        self.entry_title_label.setText(entry.title)
        self.entry_category_badge.setVisible(True)
        set_badge_style(self.entry_category_badge, "neutral", entry.category)
        self.entry_summary_label.setText(entry.summary)
        self.rules_edit.setPlainText("\n".join(f"• {r}" for r in entry.rules))
        self.example_edit.setPlainText(entry.example_md.strip())
        self.copy_example_btn.setEnabled(True)
        self.insert_example_btn.setEnabled(True)

    def current_entry(self) -> CheatsheetEntry | None:
        return self._current_entry

    def copy_current_example(self) -> str:
        if self._current_entry is None:
            return ""
        text = self._current_entry.example_md.strip()
        clipboard = QApplication.clipboard()
        if clipboard is not None:
            clipboard.setText(text)
        self._flash_status("Пример скопирован ✓")
        return text

    def insert_current_example(self) -> str:
        if self._current_entry is None:
            return ""
        text = self._current_entry.example_md.strip()
        self.insert_example_requested.emit(text)
        self._flash_status("Пример вставлен в редактор ✓")
        return text

    def _flash_status(self, message: str) -> None:
        self.action_status_badge.setVisible(True)
        set_badge_style(self.action_status_badge, "ok", message)
        QTimer.singleShot(2200, self._hide_status)

    def _hide_status(self) -> None:
        self.action_status_badge.setVisible(False)
