"""Двухвкладочный офлайн-диалог «Генератор UML / ER-диаграмм» (N7)."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Callable

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QPixmap
from PySide6.QtWidgets import (
    QCheckBox,
    QDialog,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QScrollArea,
    QSplitter,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from core.diagram_builder import (
    DiagramParseError,
    ErRenderOptions,
    UmlRenderOptions,
    parse_python_uml,
    parse_python_uml_path,
    parse_sql_er,
    parse_sql_er_path,
    render_er_png,
    render_uml_png,
)
from core.docx_importer import DEFAULT_IMPORTED_IMAGES_DIR
from ui.theme import theme_colors

_SAMPLE_PYTHON_UML = '''from dataclasses import dataclass

class Entity:
    id: int
    def validate(self) -> bool:
        return self.id > 0

@dataclass
class OrderItem:
    title: str
    price: float

class Order(Entity):
    items: list[OrderItem]
    def total(self) -> float:
        return sum(i.price for i in self.items)
'''

_SAMPLE_SQL_ER = '''CREATE TABLE departments (
    id INTEGER PRIMARY KEY,
    name VARCHAR(120) NOT NULL UNIQUE
);

CREATE TABLE students (
    id INTEGER PRIMARY KEY,
    full_name VARCHAR(200) NOT NULL,
    group_code VARCHAR(20) NOT NULL,
    department_id INTEGER NOT NULL REFERENCES departments(id)
);

CREATE TABLE reports (
    id INTEGER PRIMARY KEY,
    title VARCHAR(255) NOT NULL,
    student_id INTEGER NOT NULL,
    FOREIGN KEY (student_id) REFERENCES students(id)
);
'''


class DiagramGeneratorDialog(QDialog):
    """Офлайн-генератор UML-диаграмм классов (Python) и ER-диаграмм (SQL) 300 DPI."""

    diagram_ready = Signal(str, str)  # (png_path, caption)

    def __init__(
        self,
        *,
        output_dir: Path | str | None = None,
        on_insert: Callable[[str, str], None] | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Генератор UML / ER-диаграмм (офлайн, 300 DPI)")
        self.resize(960, 640)
        self.setMinimumSize(780, 520)

        self._output_dir = Path(output_dir) if output_dir else Path(DEFAULT_IMPORTED_IMAGES_DIR)
        self._on_insert = on_insert
        self._last_png_bytes: bytes = b""
        self._last_saved_path: Path | None = None

        self._build_ui()
        self.apply_theme()
        # Первый рендер примера, чтобы превью сразу было наглядным
        self.render_preview()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        splitter = QSplitter(Qt.Orientation.Horizontal)

        # ---- Левая часть: вкладки UML / ER ----
        left_w = QWidget()
        left_lay = QVBoxLayout(left_w)
        left_lay.setContentsMargins(0, 0, 0, 0)
        left_lay.setSpacing(8)

        self.tabs = QTabWidget()

        # Вкладка 1: UML из Python
        uml_tab = QWidget()
        uml_lay = QVBoxLayout(uml_tab)
        uml_lay.setContentsMargins(8, 8, 8, 8)
        uml_lay.setSpacing(6)

        uml_btns = QHBoxLayout()
        self.load_py_file_btn = QPushButton("Загрузить .py…")
        self.load_py_file_btn.clicked.connect(self._on_load_py_file)
        self.load_py_dir_btn = QPushButton("Папка с .py…")
        self.load_py_dir_btn.clicked.connect(self._on_load_py_dir)
        uml_btns.addWidget(self.load_py_file_btn)
        uml_btns.addWidget(self.load_py_dir_btn)
        uml_btns.addStretch(1)
        uml_lay.addLayout(uml_btns)

        self.py_edit = QPlainTextEdit(_SAMPLE_PYTHON_UML)
        self.py_edit.setPlaceholderText("Вставьте исходный код Python с классами (class ...)…")
        uml_lay.addWidget(self.py_edit, 1)

        uml_opts = QHBoxLayout()
        self.uml_types_check = QCheckBox("Типы данных")
        self.uml_types_check.setChecked(True)
        self.uml_private_check = QCheckBox("Приватные (__x)")
        self.uml_dunder_check = QCheckBox("Dunder-методы")
        self.uml_shade_check = QCheckBox("Тонировка шапки")
        self.uml_shade_check.setChecked(True)
        for cb in (
            self.uml_types_check,
            self.uml_private_check,
            self.uml_dunder_check,
            self.uml_shade_check,
        ):
            cb.stateChanged.connect(lambda _s: self.render_preview())
            uml_opts.addWidget(cb)
        uml_opts.addStretch(1)
        uml_lay.addLayout(uml_opts)

        self.tabs.addTab(uml_tab, "UML из Python")

        # Вкладка 2: ER из SQL
        er_tab = QWidget()
        er_lay = QVBoxLayout(er_tab)
        er_lay.setContentsMargins(8, 8, 8, 8)
        er_lay.setSpacing(6)

        er_btns = QHBoxLayout()
        self.load_sql_btn = QPushButton("Загрузить .sql…")
        self.load_sql_btn.clicked.connect(self._on_load_sql_file)
        er_btns.addWidget(self.load_sql_btn)
        er_btns.addStretch(1)
        er_lay.addLayout(er_btns)

        self.sql_edit = QPlainTextEdit(_SAMPLE_SQL_ER)
        self.sql_edit.setPlaceholderText("Вставьте SQL DDL (CREATE TABLE ..., FOREIGN KEY ...)…")
        er_lay.addWidget(self.sql_edit, 1)

        er_opts = QHBoxLayout()
        self.er_types_check = QCheckBox("Типы столбцов")
        self.er_types_check.setChecked(True)
        self.er_constraints_check = QCheckBox("Ограничения (NN/UQ)")
        self.er_constraints_check.setChecked(True)
        self.er_shade_check = QCheckBox("Тонировка шапки")
        self.er_shade_check.setChecked(True)
        for cb in (self.er_types_check, self.er_constraints_check, self.er_shade_check):
            cb.stateChanged.connect(lambda _s: self.render_preview())
            er_opts.addWidget(cb)
        er_opts.addStretch(1)
        er_lay.addLayout(er_opts)

        self.tabs.addTab(er_tab, "ER из SQL")
        left_lay.addWidget(self.tabs, 1)

        # Подпись рисунка + кнопка обновить превью
        cap_row = QHBoxLayout()
        cap_row.addWidget(QLabel("Подпись:"))
        self.caption_edit = QLineEdit("Диаграмма классов программного модуля")
        self.tabs.currentChanged.connect(self._on_tab_changed)
        self.render_btn = QPushButton("Обновить превью")
        self.render_btn.clicked.connect(self.render_preview)
        cap_row.addWidget(self.caption_edit, 1)
        cap_row.addWidget(self.render_btn)
        left_lay.addLayout(cap_row)

        splitter.addWidget(left_w)

        # ---- Правая часть: живой превью ----
        right_w = QWidget()
        right_lay = QVBoxLayout(right_w)
        right_lay.setContentsMargins(0, 0, 0, 0)
        right_lay.setSpacing(6)

        self.preview_status = QLabel("Превью 300 DPI")
        right_lay.addWidget(self.preview_status)

        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.preview_label = QLabel()
        self.preview_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.scroll_area.setWidget(self.preview_label)
        right_lay.addWidget(self.scroll_area, 1)

        splitter.addWidget(right_w)
        splitter.setSizes([450, 480])
        root.addWidget(splitter, 1)

        # Нижняя панель кнопок
        bottom = QHBoxLayout()
        bottom.setSpacing(8)
        self.save_png_btn = QPushButton("Сохранить PNG…")
        self.save_png_btn.clicked.connect(self._on_save_png_clicked)

        self.insert_btn = QPushButton("Вставить в отчёт (слот + PNG)")
        self.insert_btn.setObjectName("PrimaryButton")
        self.insert_btn.clicked.connect(self._on_insert_clicked)

        self.close_btn = QPushButton("Закрыть")
        self.close_btn.clicked.connect(self.close)

        bottom.addWidget(self.save_png_btn)
        bottom.addStretch(1)
        bottom.addWidget(self.insert_btn)
        bottom.addWidget(self.close_btn)
        root.addLayout(bottom)

    def apply_theme(self, theme_name: str | None = None) -> None:
        colors = theme_colors(theme_name)
        self.scroll_area.setStyleSheet(
            f"QScrollArea {{ background: {colors['canvas_bg']}; "
            f"border: 1px solid {colors['canvas_border']}; border-radius: 6px; }}"
        )
        self.preview_status.setStyleSheet(f"color: {colors['text_muted']};")

    def _on_tab_changed(self, idx: int) -> None:
        if not hasattr(self, "caption_edit"):
            return
        cur_cap = self.caption_edit.text().strip()
        if idx == 0 and cur_cap in ("", "ER-диаграмма базы данных"):
            self.caption_edit.setText("Диаграмма классов программного модуля")
        elif idx == 1 and cur_cap in ("", "Диаграмма классов программного модуля"):
            self.caption_edit.setText("ER-диаграмма базы данных")
        self.render_preview()

    def _on_load_py_file(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, "Выберите файл Python", "", "Python (*.py)"
        )
        if not path:
            return
        try:
            self.py_edit.setPlainText(Path(path).read_text(encoding="utf-8", errors="replace"))
            self.caption_edit.setText(f"Диаграмма классов модуля {Path(path).stem}")
            self.render_preview()
        except OSError as exc:
            QMessageBox.critical(self, "Ошибка чтения файла", str(exc))

    def _on_load_py_dir(self) -> None:
        folder = QFileDialog.getExistingDirectory(self, "Выберите папку с .py файлами")
        if not folder:
            return
        try:
            diag = parse_python_uml_path(
                folder,
                show_private=self.uml_private_check.isChecked(),
                show_dunder=self.uml_dunder_check.isChecked(),
            )
            # Загрузим исходники в редактор для прозрачности (или отрендерим напрямую)
            py_files = sorted(
                f for f in Path(folder).rglob("*.py")
                if not any(part in {".venv", "venv", "__pycache__", ".git"} for part in f.parts)
            )[:40]
            chunks = [
                f"# --- {f.name} ---\n" + f.read_text(encoding="utf-8", errors="replace")
                for f in py_files
            ]
            self.py_edit.setPlainText("\n\n".join(chunks))
            self.caption_edit.setText(f"Диаграмма классов пакета {Path(folder).name}")
            self._render_uml_diagram(diag)
        except (DiagramParseError, OSError) as exc:
            QMessageBox.warning(self, "UML из папки", str(exc))

    def _on_load_sql_file(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, "Выберите SQL-файл", "", "SQL (*.sql *.ddl *.txt)"
        )
        if not path:
            return
        try:
            self.sql_edit.setPlainText(Path(path).read_text(encoding="utf-8", errors="replace"))
            self.caption_edit.setText(f"ER-диаграмма схемы {Path(path).stem}")
            self.render_preview()
        except OSError as exc:
            QMessageBox.critical(self, "Ошибка чтения SQL", str(exc))

    def _render_uml_diagram(self, diag: object) -> bool:
        opts = UmlRenderOptions(
            show_private=self.uml_private_check.isChecked(),
            show_dunder=self.uml_dunder_check.isChecked(),
            show_types=self.uml_types_check.isChecked(),
            shaded_header=self.uml_shade_check.isChecked(),
        )
        png_bytes = render_uml_png(diag, options=opts)  # type: ignore[arg-type]
        self._apply_preview_bytes(
            png_bytes,
            f"UML: классов {len(diag.classes)}, связей {len(diag.relations)} (300 DPI)",  # type: ignore[attr-defined]
        )
        return True

    def render_preview(self) -> bool:
        """Построить текущую диаграмму и обновить QPixmap превью."""
        colors = theme_colors()
        try:
            if self.tabs.currentIndex() == 0:
                diag = parse_python_uml(
                    self.py_edit.toPlainText(),
                    show_private=self.uml_private_check.isChecked(),
                    show_dunder=self.uml_dunder_check.isChecked(),
                )
                return self._render_uml_diagram(diag)
            else:
                er_diag = parse_sql_er(self.sql_edit.toPlainText())
                opts = ErRenderOptions(
                    show_types=self.er_types_check.isChecked(),
                    show_constraints=self.er_constraints_check.isChecked(),
                    shaded_header=self.er_shade_check.isChecked(),
                )
                png_bytes = render_er_png(er_diag, options=opts)
                self._apply_preview_bytes(
                    png_bytes,
                    f"ER: таблиц {len(er_diag.tables)}, связей {len(er_diag.relations)} (300 DPI)",
                )
                return True
        except DiagramParseError as exc:
            self._last_png_bytes = b""
            self.preview_label.setPixmap(QPixmap())
            self.preview_label.setText(str(exc))
            self.preview_status.setText(f"Ошибка разбора: {exc}")
            self.preview_status.setStyleSheet(f"color: {colors['text_error']};")
            return False

    def _apply_preview_bytes(self, png_bytes: bytes, status_text: str) -> None:
        self._last_png_bytes = png_bytes
        pix = QPixmap()
        pix.loadFromData(png_bytes, "PNG")
        if not pix.isNull():
            max_w = max(380, self.scroll_area.viewport().width() - 24)
            scaled = pix.scaledToWidth(min(max_w, pix.width()), Qt.TransformationMode.SmoothTransformation)
            self.preview_label.setPixmap(scaled)
        colors = theme_colors()
        self.preview_status.setText(f"{status_text} · {pix.width()}×{pix.height()} px")
        self.preview_status.setStyleSheet(f"color: {colors['text_ok']};")

    def save_to_managed_png(self) -> Path | None:
        """Сохранить текущую диаграмму в ``data/imported_images/`` и вернуть путь."""
        if not self._last_png_bytes and not self.render_preview():
            return None
        self._output_dir.mkdir(parents=True, exist_ok=True)
        prefix = "uml_diagram" if self.tabs.currentIndex() == 0 else "er_diagram"
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        out_path = self._output_dir / f"{prefix}_{stamp}.png"
        out_path.write_bytes(self._last_png_bytes)
        self._last_saved_path = out_path
        return out_path

    def last_saved_path(self) -> Path | None:
        return self._last_saved_path

    def _on_save_png_clicked(self) -> None:
        if not self._last_png_bytes and not self.render_preview():
            QMessageBox.warning(self, "Диаграмма", "Сначала исправьте ошибки в исходном коде.")
            return
        default_name = "uml_classes.png" if self.tabs.currentIndex() == 0 else "er_schema.png"
        out_path, _ = QFileDialog.getSaveFileName(
            self, "Сохранить диаграмму PNG (300 DPI)", default_name, "Изображение PNG (*.png)"
        )
        if not out_path:
            return
        try:
            Path(out_path).write_bytes(self._last_png_bytes)
            self._last_saved_path = Path(out_path)
            QMessageBox.information(self, "Сохранено", f"Диаграмма сохранена:\n{out_path}")
        except OSError as exc:
            QMessageBox.critical(self, "Ошибка сохранения", str(exc))

    def _on_insert_clicked(self) -> None:
        saved = self.save_to_managed_png()
        if saved is None:
            QMessageBox.warning(self, "Диаграмма", "Не удалось построить диаграмму. Проверьте исходный код.")
            return
        caption = self.caption_edit.text().strip() or (
            "Диаграмма классов" if self.tabs.currentIndex() == 0 else "ER-диаграмма базы данных"
        )
        self.diagram_ready.emit(str(saved), caption)
        if self._on_insert is not None:
            self._on_insert(str(saved), caption)
        self.accept()
