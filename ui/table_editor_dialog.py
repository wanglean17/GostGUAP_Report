"""Визуальный редактор табличной сетки Markdown (QTableWidget, N3)."""

from __future__ import annotations

from PySide6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.table_markdown import MarkdownTableModel, serialize_markdown_table


class TableEditorDialog(QDialog):
    """Диалог создания/редактирования Markdown-таблицы с подписью, меткой и источником."""

    def __init__(
        self,
        initial_table: MarkdownTableModel | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._is_editing = initial_table is not None
        self.setWindowTitle(
            "Редактирование таблицы Markdown" if self._is_editing else "Вставка таблицы Markdown"
        )
        self.resize(680, 480)
        self.setMinimumSize(520, 380)

        self._build_ui()
        if initial_table is not None:
            self._load_model(initial_table)
        else:
            self._load_model(
                MarkdownTableModel(
                    headers=["Параметр", "Значение", "Примечание"],
                    rows=[["", "", ""], ["", "", ""]],
                )
            )

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(14, 14, 14, 14)
        root.setSpacing(10)

        form = QFormLayout()
        form.setSpacing(8)
        self.caption_edit = QLineEdit()
        self.caption_edit.setPlaceholderText("Сравнительные характеристики алгоритмов")
        self.anchor_edit = QLineEdit()
        self.anchor_edit.setPlaceholderText("tbl_compare (необязательно)")
        self.source_edit = QLineEdit()
        self.source_edit.setPlaceholderText("составлено автором по данным ... (необязательно)")
        form.addRow("Подпись (Таблица – ...):", self.caption_edit)
        form.addRow("Метка {#id}:", self.anchor_edit)
        form.addRow("Источник:", self.source_edit)
        root.addLayout(form)

        # Панель управления сеткой
        bar = QHBoxLayout()
        bar.setSpacing(6)
        self.add_row_btn = QPushButton("+ Строка")
        self.del_row_btn = QPushButton("− Строка")
        self.add_col_btn = QPushButton("+ Столбец")
        self.del_col_btn = QPushButton("− Столбец")
        self.rename_col_btn = QPushButton("Заголовок столбца...")

        self.add_row_btn.clicked.connect(self._on_add_row)
        self.del_row_btn.clicked.connect(self._on_del_row)
        self.add_col_btn.clicked.connect(self._on_add_col)
        self.del_col_btn.clicked.connect(self._on_del_col)
        self.rename_col_btn.clicked.connect(self._on_rename_col)

        for btn in (
            self.add_row_btn,
            self.del_row_btn,
            self.add_col_btn,
            self.del_col_btn,
            self.rename_col_btn,
        ):
            bar.addWidget(btn)
        bar.addStretch(1)
        root.addLayout(bar)

        hint = QLabel("Подсказка: двойной клик по ячейке — редактирование значения.")
        hint.setObjectName("MutedLabel")
        root.addWidget(hint)

        self.table = QTableWidget()
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table.setAlternatingRowColors(True)
        root.addWidget(self.table, 1)

        buttons = QDialogButtonBox()
        ok_label = "Применить" if self._is_editing else "Вставить в редактор"
        self.ok_btn = buttons.addButton(ok_label, QDialogButtonBox.ButtonRole.AcceptRole)
        self.ok_btn.setProperty("variant", "primary")
        self.cancel_btn = buttons.addButton("Отмена", QDialogButtonBox.ButtonRole.RejectRole)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    def _load_model(self, model: MarkdownTableModel) -> None:
        self.caption_edit.setText(model.caption)
        self.anchor_edit.setText(model.anchor_id)
        self.source_edit.setText(model.source)

        headers = list(model.headers) or ["Параметр", "Значение"]
        self.table.setColumnCount(len(headers))
        self.table.setHorizontalHeaderLabels(headers)
        self.table.setRowCount(len(model.rows))
        for r_idx, row in enumerate(model.rows):
            for c_idx in range(len(headers)):
                val = row[c_idx] if c_idx < len(row) else ""
                self.table.setItem(r_idx, c_idx, QTableWidgetItem(val))

    def _on_add_row(self) -> None:
        row = self.table.currentRow()
        insert_at = row + 1 if row >= 0 else self.table.rowCount()
        self.table.insertRow(insert_at)
        for c in range(self.table.columnCount()):
            self.table.setItem(insert_at, c, QTableWidgetItem(""))

    def _on_del_row(self) -> None:
        if self.table.rowCount() <= 1:
            return
        row = self.table.currentRow()
        if row < 0:
            row = self.table.rowCount() - 1
        self.table.removeRow(row)

    def _on_add_col(self) -> None:
        col = self.table.columnCount()
        self.table.insertColumn(col)
        self.table.setHorizontalHeaderItem(col, QTableWidgetItem(f"Столбец {col + 1}"))
        for r in range(self.table.rowCount()):
            self.table.setItem(r, col, QTableWidgetItem(""))

    def _on_del_col(self) -> None:
        if self.table.columnCount() <= 1:
            return
        col = self.table.currentColumn()
        if col < 0:
            col = self.table.columnCount() - 1
        self.table.removeColumn(col)

    def _on_rename_col(self) -> None:
        col = self.table.currentColumn()
        if col < 0:
            col = 0
        hdr = self.table.horizontalHeaderItem(col)
        current_name = hdr.text() if hdr is not None else f"Столбец {col + 1}"
        new_name, ok = QInputDialog.getText(
            self, "Переименовать столбец", "Новый заголовок столбца:", text=current_name
        )
        if ok and new_name.strip():
            self.table.setHorizontalHeaderItem(col, QTableWidgetItem(new_name.strip()))

    def to_model(self) -> MarkdownTableModel:
        headers: list[str] = []
        for c in range(self.table.columnCount()):
            hdr = self.table.horizontalHeaderItem(c)
            headers.append(hdr.text().strip() if hdr is not None else f"Столбец {c + 1}")
        rows: list[list[str]] = []
        for r in range(self.table.rowCount()):
            row: list[str] = []
            for c in range(self.table.columnCount()):
                item = self.table.item(r, c)
                row.append(item.text().strip() if item is not None else "")
            rows.append(row)
        return MarkdownTableModel(
            headers=headers,
            rows=rows,
            caption=self.caption_edit.text().strip(),
            anchor_id=self.anchor_edit.text().strip(),
            source=self.source_edit.text().strip(),
        )

    def build_markdown(self) -> str:
        return serialize_markdown_table(self.to_model())
