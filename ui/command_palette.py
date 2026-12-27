"""Быстрая палитра команд (Ctrl+K) в стиле IDE с поддержкой dark/light тем (N13)."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Callable

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QVBoxLayout,
    QWidget,
)

from ui.theme import theme_colors


@dataclass(frozen=True)
class PaletteCommand:
    id: str
    title: str
    callback: Callable[[], object]
    shortcut: str = ""
    category: str = ""
    keywords: str = ""


class CommandPaletteDialog(QDialog):
    """Модальный всплывающий поиск и запуск команд приложения (``Ctrl+K``)."""

    def __init__(
        self,
        commands: list[PaletteCommand],
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Палитра команд")
        self.resize(520, 380)
        self.setModal(True)
        self._commands = list(commands)
        self._selected_command: PaletteCommand | None = None

        self._build_ui()
        self._apply_theme_styles()
        self._populate("")

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(8)

        hint = QLabel("Поиск команды (↑/↓ выбор, Enter запуск, Esc закрыть)")
        hint.setObjectName("MutedLabel")
        root.addWidget(hint)

        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("Введите название команды...")
        self.search_edit.textChanged.connect(self._populate)
        self.search_edit.installEventFilter(self)
        root.addWidget(self.search_edit)

        self.command_list = QListWidget()
        self.command_list.setAlternatingRowColors(True)
        self.command_list.itemActivated.connect(self._on_item_activated)
        self.command_list.itemDoubleClicked.connect(self._on_item_activated)
        root.addWidget(self.command_list, 1)

        self.search_edit.setFocus()

    def _apply_theme_styles(self) -> None:
        colors = theme_colors()
        self.setStyleSheet(
            f"CommandPaletteDialog {{ background-color: {colors['bg_card']}; "
            f"border: 1px solid {colors['border_menu']}; }}"
        )

    def refresh_theme(self) -> None:
        self._apply_theme_styles()

    def _populate(self, query: str) -> None:
        q = (query or "").strip().lower()
        self.command_list.clear()
        for cmd in self._commands:
            haystack = f"{cmd.category} {cmd.title} {cmd.shortcut} {cmd.keywords}".lower()
            if q and q not in haystack:
                continue
            prefix = f"[{cmd.category}] " if cmd.category else ""
            suffix = f"   ({cmd.shortcut})" if cmd.shortcut else ""
            item = QListWidgetItem(f"{prefix}{cmd.title}{suffix}")
            item.setData(Qt.ItemDataRole.UserRole, cmd)
            self.command_list.addItem(item)
        if self.command_list.count() > 0:
            self.command_list.setCurrentRow(0)

    def selected_command(self) -> PaletteCommand | None:
        return self._selected_command

    def _on_item_activated(self, item: QListWidgetItem) -> None:
        cmd = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(cmd, PaletteCommand):
            self._selected_command = cmd
            self.accept()

    def eventFilter(self, obj, event):  # noqa: N802
        if obj is self.search_edit and event.type() == event.Type.KeyPress:
            key = event.key()
            if key == Qt.Key.Key_Down:
                row = self.command_list.currentRow()
                if row + 1 < self.command_list.count():
                    self.command_list.setCurrentRow(row + 1)
                return True
            if key == Qt.Key.Key_Up:
                row = self.command_list.currentRow()
                if row > 0:
                    self.command_list.setCurrentRow(row - 1)
                return True
            if key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
                item = self.command_list.currentItem()
                if item is not None:
                    self._on_item_activated(item)
                return True
        return super().eventFilter(obj, event)
