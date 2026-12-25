"""Компактный диалог генерации дерева каталогов для вставки как ГОСТ-листинг."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QCheckBox,
    QDialog,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from core.project_sync import build_directory_tree, format_directory_tree_listing
from ui.theme import theme_colors


class DirectoryTreeDialog(QDialog):
    """Настройка и предпросмотр дерева каталогов перед вставкой во вкладку 2."""

    def __init__(
        self,
        root_dir: Path | str,
        *,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Вставить дерево каталогов")
        self.resize(760, 540)
        self.setMinimumSize(620, 420)

        self._root_dir = Path(root_dir).resolve()
        self._result_markdown = ""
        self._build_ui()
        self._refresh_preview()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        dir_row = QHBoxLayout()
        dir_row.setSpacing(8)
        dir_row.addWidget(QLabel("Папка:"))
        self.dir_input = QLineEdit(str(self._root_dir))
        self.dir_input.setReadOnly(True)
        self.browse_btn = QPushButton("Выбрать подпапку...")
        self.browse_btn.clicked.connect(self._on_pick_dir)
        dir_row.addWidget(self.dir_input, 1)
        dir_row.addWidget(self.browse_btn)
        root.addLayout(dir_row)

        opts_row = QHBoxLayout()
        opts_row.setSpacing(12)
        opts_row.addWidget(QLabel("Глубина:"))
        self.depth_spin = QSpinBox()
        self.depth_spin.setRange(1, 8)
        self.depth_spin.setValue(3)
        self.depth_spin.valueChanged.connect(self._refresh_preview)
        opts_row.addWidget(self.depth_spin)

        opts_row.addWidget(QLabel("Лимит строк:"))
        self.max_lines_spin = QSpinBox()
        self.max_lines_spin.setRange(20, 1000)
        self.max_lines_spin.setSingleStep(20)
        self.max_lines_spin.setValue(200)
        self.max_lines_spin.valueChanged.connect(self._refresh_preview)
        opts_row.addWidget(self.max_lines_spin)

        self.gitignore_check = QCheckBox("Учитывать .gitignore")
        self.gitignore_check.setChecked(True)
        self.gitignore_check.toggled.connect(self._refresh_preview)
        opts_row.addWidget(self.gitignore_check)

        self.ascii_check = QCheckBox("ASCII (|--, \\--)")
        self.ascii_check.setChecked(False)
        self.ascii_check.toggled.connect(self._refresh_preview)
        opts_row.addWidget(self.ascii_check)
        opts_row.addStretch(1)
        root.addLayout(opts_row)

        cap_row = QHBoxLayout()
        cap_row.setSpacing(8)
        cap_row.addWidget(QLabel("Подпись листинга:"))
        self.caption_input = QLineEdit("Структура каталогов проекта")
        self.caption_input.textChanged.connect(self._refresh_preview)
        cap_row.addWidget(self.caption_input, 1)
        root.addLayout(cap_row)

        self.preview_edit = QPlainTextEdit()
        self.preview_edit.setReadOnly(True)
        mono = QFont("Courier New", 10)
        self.preview_edit.setFont(mono)
        root.addWidget(self.preview_edit, 1)

        self.status_label = QLabel("")
        self.status_label.setWordWrap(True)
        root.addWidget(self.status_label)

        btns = QHBoxLayout()
        btns.addStretch(1)
        self.insert_btn = QPushButton("Вставить листинг во вкладку 2")
        self.insert_btn.setProperty("variant", "primary")
        self.insert_btn.clicked.connect(self._on_accept)
        self.cancel_btn = QPushButton("Отмена")
        self.cancel_btn.clicked.connect(self.reject)
        btns.addWidget(self.insert_btn)
        btns.addWidget(self.cancel_btn)
        root.addLayout(btns)

    def _on_pick_dir(self) -> None:
        chosen = QFileDialog.getExistingDirectory(
            self,
            "Выберите папку для построения дерева",
            str(self._root_dir),
        )
        if not chosen:
            return
        self._root_dir = Path(chosen).resolve()
        self.dir_input.setText(str(self._root_dir))
        self._refresh_preview()

    def _refresh_preview(self) -> None:
        try:
            tree = build_directory_tree(
                self._root_dir,
                max_depth=self.depth_spin.value(),
                max_lines=self.max_lines_spin.value(),
                use_gitignore=self.gitignore_check.isChecked(),
                ascii_mode=self.ascii_check.isChecked(),
            )
        except OSError as exc:
            self.preview_edit.clear()
            self.status_label.setText(f"Ошибка чтения каталога: {exc}")
            self.status_label.setStyleSheet(f"color: {theme_colors()['text_error']};")
            self.insert_btn.setEnabled(False)
            self._result_markdown = ""
            return

        caption = self.caption_input.text().strip() or "Структура каталогов проекта"
        self._result_markdown = format_directory_tree_listing(tree, caption=caption)
        self.preview_edit.setPlainText(tree)
        line_count = len(tree.splitlines())
        self.status_label.setText(f"Строк в дереве: {line_count}")
        self.status_label.setStyleSheet(f"color: {theme_colors()['text_muted']};")
        self.insert_btn.setEnabled(True)

    def _on_accept(self) -> None:
        if self._result_markdown:
            self.accept()

    def result_markdown(self) -> str:
        return self._result_markdown
