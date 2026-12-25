"""Диалог редактора блок-схем алгоритмов по ГОСТ 19.701-90 (gost-flow + Python AST)."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Sequence

from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QFont, QPixmap, QResizeEvent, QShowEvent
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSizePolicy,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

from core.gost_flowchart import (
    FLOWCHART_TEMPLATES,
    FlowchartSyntaxError,
    list_python_functions,
    python_function_to_gost_flow,
    render_flowchart_png,
    render_flowchart_svg,
)
from core.models import FLOWCHART_ARROW_STYLES
from core.paths import get_data_path
from ui.theme import set_badge_style, theme_colors

_NEW_SLOT_SENTINEL = "__CREATE_NEW_FIGURE_SLOT__"


class FlowchartDialog(QDialog):
    """Интерактивный редактор блок-схем ГОСТ 19.701-90 с живым предпросмотром."""

    def __init__(
        self,
        *,
        initial_code: str = "",
        initial_caption: str = "",
        arrow_style: str = "gost",
        figure_slots: Sequence[tuple[str, str]] = (),
        default_slot_id: str | None = None,
        pasted_images_dir: Path | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._figure_slots = list(figure_slots)
        self._default_slot_id = default_slot_id
        self._pasted_images_dir = pasted_images_dir
        self._action_mode: str | None = None  # "insert_block" | "save_png"
        self._saved_png_path: Path | None = None
        self._last_pixmap: QPixmap = QPixmap()
        self._last_error: FlowchartSyntaxError | None = None

        self.setWindowTitle("Конструктор блок-схем ГОСТ 19.701-90")
        self.resize(1120, 720)
        self.setMinimumSize(880, 560)

        self._preview_timer = QTimer(self)
        self._preview_timer.setSingleShot(True)
        self._preview_timer.setInterval(220)
        self._preview_timer.timeout.connect(self.update_preview)

        self._build_ui()
        self._init_values(initial_code, initial_caption, arrow_style)
        self.update_preview()

    # ------------------------------------------------------------------
    # Построение интерфейса
    # ------------------------------------------------------------------

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(14, 14, 14, 14)
        root.setSpacing(10)

        # Верхняя панель инструментов: шаблоны, импорт из Python, стрелки
        toolbar = QHBoxLayout()
        toolbar.setSpacing(6)

        toolbar.addWidget(QLabel("Шаблон:"))
        self.template_combo = QComboBox()
        self.template_combo.setSizeAdjustPolicy(
            QComboBox.SizeAdjustPolicy.AdjustToContents
        )
        for name in FLOWCHART_TEMPLATES:
            self.template_combo.addItem(name, FLOWCHART_TEMPLATES[name])
        if self.template_combo.view() is not None:
            self.template_combo.view().setMinimumWidth(240)
        toolbar.addWidget(self.template_combo)

        self.apply_template_btn = QPushButton("Подставить")
        self.apply_template_btn.clicked.connect(self._on_apply_template)
        toolbar.addWidget(self.apply_template_btn)

        self.import_py_btn = QPushButton("Импорт из .py...")
        self.import_py_btn.setToolTip(
            "Сгенерировать редактируемый gost-flow из функции или модуля Python через AST"
        )
        self.import_py_btn.clicked.connect(self._on_import_python)
        toolbar.addWidget(self.import_py_btn)

        toolbar.addSpacing(4)
        toolbar.addWidget(QLabel("Стрелки:"))
        self.arrow_style_combo = QComboBox()
        self.arrow_style_combo.setSizeAdjustPolicy(
            QComboBox.SizeAdjustPolicy.AdjustToContents
        )
        for key, label in FLOWCHART_ARROW_STYLES:
            self.arrow_style_combo.addItem(label, key)
        if self.arrow_style_combo.view() is not None:
            self.arrow_style_combo.view().setMinimumWidth(240)
        self.arrow_style_combo.currentIndexChanged.connect(self.update_preview)
        toolbar.addWidget(self.arrow_style_combo, 1)

        root.addLayout(toolbar)

        # Основной сплиттер: слева редактор DSL, справа живой предпросмотр
        splitter = QSplitter(Qt.Orientation.Horizontal)
        root.addWidget(splitter, 1)

        # Левая панель
        left_panel = QWidget()
        left_layout = QVBoxLayout(left_panel)
        left_layout.setContentsMargins(0, 0, 6, 0)
        left_layout.setSpacing(8)

        meta_form = QFormLayout()
        meta_form.setSpacing(6)

        self.caption_edit = QLineEdit()
        self.caption_edit.setPlaceholderText("Например: Схема алгоритма сортировки массива")
        meta_form.addRow("Подпись рисунка:", self.caption_edit)

        self.target_slot_combo = QComboBox()
        for slot_id, label in self._figure_slots:
            self.target_slot_combo.addItem(label, slot_id)
        self.target_slot_combo.addItem(
            "+ Создать новый слот (при сохранении PNG)",
            _NEW_SLOT_SENTINEL,
        )
        meta_form.addRow("Слот для PNG:", self.target_slot_combo)
        left_layout.addLayout(meta_form)

        editor_lbl = QLabel("Описание алгоритма в формате gost-flow:")
        editor_lbl.setObjectName("SectionHint")
        left_layout.addWidget(editor_lbl)

        self.code_edit = QPlainTextEdit()
        mono = QFont("Consolas", 10)
        mono.setStyleHint(QFont.StyleHint.Monospace)
        self.code_edit.setFont(mono)
        self.code_edit.setPlaceholderText(
            "start: начало\n"
            "io: Ввод n\n"
            "proc: s := 0\n"
            "for i: 1 .. n {\n"
            "    proc: s := s + i\n"
            "}\n"
            "io: Вывод s\n"
            "end: конец"
        )
        self.code_edit.textChanged.connect(self._schedule_preview)
        left_layout.addWidget(self.code_edit, 1)

        syntax_hint = QLabel(
            "Команды: start:, end:, io:, proc:, call:, conn:, // комментарий, "
            "if <усл> { ... } else { ... }, for i: 1 .. n { ... }, "
            "while <усл> [Цикл А] { ... }, do [Цикл А] { ... } while <усл>, "
            "switch <x> { case 1: { ... } default: { ... } }"
        )
        syntax_hint.setObjectName("MutedLabel")
        syntax_hint.setWordWrap(True)
        left_layout.addWidget(syntax_hint)

        splitter.addWidget(left_panel)

        # Правая панель: предпросмотр
        preview_frame = QFrame()
        preview_frame.setObjectName("SlotCard")
        preview_layout = QVBoxLayout(preview_frame)
        preview_layout.setContentsMargins(12, 12, 12, 12)
        preview_layout.setSpacing(8)

        preview_top = QHBoxLayout()
        preview_title = QLabel("Живой предпросмотр (ч/б ГОСТ 19.701-90)")
        preview_title.setObjectName("SectionHint")
        self.status_badge = QLabel("Готово")
        set_badge_style(self.status_badge, "ok")
        preview_top.addWidget(preview_title, 1)
        preview_top.addWidget(self.status_badge)
        preview_layout.addLayout(preview_top)

        self.preview_label = QLabel("Введите описание схемы слева")
        self.preview_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.preview_label.setMinimumSize(360, 320)
        self.preview_label.setSizePolicy(
            QSizePolicy.Policy.Ignored,
            QSizePolicy.Policy.Ignored,
        )
        self.preview_label.setStyleSheet(
            f"background-color: #FFFFFF; color: #222222; border: 1px solid {theme_colors()['preview_border']}; "
            "border-radius: 6px; padding: 8px;"
        )
        preview_layout.addWidget(self.preview_label, 1)

        self.error_label = QLabel("")
        self.error_label.setWordWrap(True)
        self.error_label.setVisible(False)
        self.error_label.setStyleSheet(f"color: {theme_colors()['text_error']}; font-weight: 500;")
        preview_layout.addWidget(self.error_label)

        splitter.addWidget(preview_frame)
        splitter.setSizes([470, 610])

        # Нижняя панель кнопок
        footer = QHBoxLayout()
        footer.setSpacing(8)

        self.export_btn = QPushButton("Экспорт PNG / SVG...")
        self.export_btn.clicked.connect(self._on_export_file)
        footer.addWidget(self.export_btn)

        footer.addStretch(1)

        self.cancel_btn = QPushButton("Отмена")
        self.cancel_btn.clicked.connect(self.reject)

        self.save_png_btn = QPushButton("Сохранить как PNG в проект")
        self.save_png_btn.clicked.connect(self._on_save_png_clicked)

        self.insert_block_btn = QPushButton("Вставить как блок gost-flow в текст")
        self.insert_block_btn.setProperty("variant", "primary")
        self.insert_block_btn.clicked.connect(self._on_insert_block_clicked)

        footer.addWidget(self.cancel_btn)
        footer.addWidget(self.save_png_btn)
        footer.addWidget(self.insert_block_btn)
        root.addLayout(footer)

    def _init_values(
        self,
        initial_code: str,
        initial_caption: str,
        arrow_style: str,
    ) -> None:
        idx = self.arrow_style_combo.findData(arrow_style)
        if idx >= 0:
            self.arrow_style_combo.setCurrentIndex(idx)

        if self._default_slot_id:
            s_idx = self.target_slot_combo.findData(self._default_slot_id)
            if s_idx >= 0:
                self.target_slot_combo.setCurrentIndex(s_idx)

        self.caption_edit.setText(initial_caption.strip() or "Схема алгоритма")
        if initial_code.strip():
            self.code_edit.setPlainText(initial_code)
        else:
            first_template = next(iter(FLOWCHART_TEMPLATES.values()))
            self.code_edit.setPlainText(first_template)

    # ------------------------------------------------------------------
    # События и предпросмотр
    # ------------------------------------------------------------------

    def _schedule_preview(self) -> None:
        self._preview_timer.start()

    def arrow_style(self) -> str:
        return str(self.arrow_style_combo.currentData() or "gost")

    def flowchart_code(self) -> str:
        return self.code_edit.toPlainText().strip()

    def flowchart_caption(self) -> str:
        return self.caption_edit.text().strip() or "Схема алгоритма"

    def selected_target_slot_id(self) -> str | None:
        val = self.target_slot_combo.currentData()
        if val == _NEW_SLOT_SENTINEL or not val:
            return None
        return str(val)

    def action_mode(self) -> str | None:
        return self._action_mode

    def saved_png_path(self) -> Path | None:
        return self._saved_png_path

    def _apply_preview_pixmap(self) -> None:
        if self._last_pixmap.isNull():
            return
        rect = self.preview_label.contentsRect()
        avail_w = max(120, rect.width() - 16)
        avail_h = max(120, rect.height() - 16)
        scaled = self._last_pixmap.scaled(
            avail_w,
            avail_h,
            Qt.AspectRatioMode.KeepAspectRatio,
            Qt.TransformationMode.SmoothTransformation,
        )
        self.preview_label.setPixmap(scaled)

    def resizeEvent(self, event: QResizeEvent) -> None:  # noqa: N802
        super().resizeEvent(event)
        self._apply_preview_pixmap()

    def showEvent(self, event: QShowEvent) -> None:  # noqa: N802
        super().showEvent(event)
        self._apply_preview_pixmap()

    def update_preview(self) -> bool:
        """Пересчитать и отобразить предпросмотр блок-схемы."""
        self._preview_timer.stop()
        code = self.code_edit.toPlainText()
        try:
            png_bytes = render_flowchart_png(
                code,
                arrow_style=self.arrow_style(),
                dpi=144,
            )
        except FlowchartSyntaxError as exc:
            self._last_error = exc
            self._last_pixmap = QPixmap()
            self.preview_label.setPixmap(QPixmap())
            self.preview_label.setText(f"Ошибка синтаксиса (строка {exc.line_no})")
            self.error_label.setText(f"⚠ Строка {exc.line_no}: {exc.message}")
            self.error_label.setVisible(True)
            set_badge_style(self.status_badge, "error", f"Ошибка (стр. {exc.line_no})")
            self._set_actions_enabled(False)
            return False

        self._last_error = None
        self.error_label.setVisible(False)
        pix = QPixmap()
        pix.loadFromData(png_bytes, "PNG")
        self._last_pixmap = pix
        self._apply_preview_pixmap()
        set_badge_style(self.status_badge, "ok", "ГОСТ 19.701-90 ✓")
        self._set_actions_enabled(True)
        return True

    def _set_actions_enabled(self, enabled: bool) -> None:
        self.export_btn.setEnabled(enabled)
        self.save_png_btn.setEnabled(enabled)
        self.insert_block_btn.setEnabled(enabled)

    # ------------------------------------------------------------------
    # Шаблоны и импорт из Python
    # ------------------------------------------------------------------

    def _on_apply_template(self) -> None:
        tpl = self.template_combo.currentData()
        if isinstance(tpl, str) and tpl.strip():
            self.code_edit.setPlainText(tpl)
            self.update_preview()

    def import_from_python_source(
        self,
        source: str,
        func_name: str | None = None,
    ) -> bool:
        """Транслировать код Python в gost-flow и загрузить в редактор."""
        try:
            flow_code = python_function_to_gost_flow(source, func_name=func_name)
        except (SyntaxError, ValueError) as exc:
            QMessageBox.warning(
                self,
                "Ошибка разбора Python",
                f"Не удалось разобрать исходный код Python:\n{exc}",
            )
            return False
        self.code_edit.setPlainText(flow_code)
        if func_name and func_name != "<Весь модуль>":
            self.caption_edit.setText(f"Схема алгоритма функции {func_name}")
        return self.update_preview()

    def _on_import_python(self) -> None:
        path_str, _ = QFileDialog.getOpenFileName(
            self,
            "Выберите файл Python (.py)",
            "",
            "Исходный код Python (*.py);;Все файлы (*.*)",
        )
        if not path_str:
            return
        try:
            source = Path(path_str).read_text(encoding="utf-8-sig")
        except UnicodeDecodeError:
            source = Path(path_str).read_text(encoding="cp1251", errors="replace")
        except OSError as exc:
            QMessageBox.warning(self, "Ошибка чтения файла", str(exc))
            return

        try:
            funcs = list_python_functions(source)
        except SyntaxError as exc:
            QMessageBox.warning(
                self,
                "Синтаксическая ошибка Python",
                f"Не удалось разобрать файл Python:\n{exc}",
            )
            return

        chosen: str | None = funcs[0] if funcs else None
        if len(funcs) > 1:
            selected, ok = QInputDialog.getItem(
                self,
                "Выбор функции Python",
                "Выберите функцию или метод для генерации блок-схемы:",
                funcs,
                1,  # по умолчанию первая функция
                False,
            )
            if not ok or not selected:
                return
            chosen = selected

        self.import_from_python_source(source, func_name=chosen)

    # ------------------------------------------------------------------
    # Экспорт и завершение диалога
    # ------------------------------------------------------------------

    def save_project_png(self) -> Path:
        """Сохранить 300 DPI PNG в управляемую папку data/pasted_images/."""
        target_dir = (
            self._pasted_images_dir
            if self._pasted_images_dir is not None
            else get_data_path("pasted_images")
        )
        target_dir.mkdir(parents=True, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        out_path = target_dir / f"flowchart_{ts}.png"
        counter = 1
        while out_path.exists():
            out_path = target_dir / f"flowchart_{ts}_{counter}.png"
            counter += 1

        render_flowchart_png(
            self.flowchart_code(),
            arrow_style=self.arrow_style(),
            dpi=300,
            output_path=out_path,
        )
        self._saved_png_path = out_path.resolve()
        return self._saved_png_path

    def _on_export_file(self) -> None:
        if not self.update_preview():
            return
        file_path, selected_filter = QFileDialog.getSaveFileName(
            self,
            "Экспорт блок-схемы ГОСТ",
            "flowchart.png",
            "Изображение PNG 300 DPI (*.png);;Векторная графика SVG (*.svg)",
        )
        if not file_path:
            return
        out = Path(file_path)
        is_svg = out.suffix.lower() == ".svg" or ("*.svg" in selected_filter and not out.suffix)
        if is_svg and out.suffix.lower() != ".svg":
            out = out.with_suffix(".svg")
        elif not is_svg and out.suffix.lower() != ".png":
            out = out.with_suffix(".png")

        try:
            if is_svg:
                svg_text = render_flowchart_svg(
                    self.flowchart_code(),
                    arrow_style=self.arrow_style(),
                )
                out.parent.mkdir(parents=True, exist_ok=True)
                out.write_text(svg_text, encoding="utf-8")
            else:
                render_flowchart_png(
                    self.flowchart_code(),
                    arrow_style=self.arrow_style(),
                    dpi=300,
                    output_path=out,
                )
        except (FlowchartSyntaxError, OSError) as exc:
            QMessageBox.warning(self, "Ошибка экспорта", str(exc))
            return

        QMessageBox.information(
            self,
            "Экспорт выполнен",
            f"Блок-схема сохранена в:\n{out}",
        )

    def _on_save_png_clicked(self) -> None:
        if not self.update_preview():
            return
        try:
            self.save_project_png()
        except (FlowchartSyntaxError, OSError) as exc:
            QMessageBox.warning(self, "Ошибка сохранения PNG", str(exc))
            return
        self._action_mode = "save_png"
        self.accept()

    def _on_insert_block_clicked(self) -> None:
        if not self.update_preview():
            return
        self._action_mode = "insert_block"
        self.accept()
