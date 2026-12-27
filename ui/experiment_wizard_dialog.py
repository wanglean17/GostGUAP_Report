"""Мастер «Excel/CSV замеров → ГОСТ-таблица + график 300 DPI» (обе темы, 1024×700)."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
import uuid

from PySide6.QtCore import Qt
from PySide6.QtGui import QPixmap
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QSizePolicy,
    QSpinBox,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.chart_builder import ChartBuildError, get_table_headers
from core.experiment_wizard import (
    ExperimentSpec,
    ExperimentWizardError,
    build_experiment_markdown,
    detect_numeric_columns,
    format_rounded_table,
    list_xlsx_sheet_names,
    load_experiment_table_clipboard,
    load_experiment_table_file,
    render_experiment_chart,
    sanitize_anchor_id,
)
from core.paths import get_data_path
from core.tables_import import Table, TableImportError
from ui.theme import theme_colors

DEFAULT_CHARTS_DIR: Path = get_data_path("imported_images")

_CHART_TYPE_CHOICES: tuple[tuple[str, str], ...] = (
    ("line", "Линейный график"),
    ("bar", "Столбчатая диаграмма"),
    ("scatter", "Точечная диаграмма"),
)


class ExperimentWizardDialog(QDialog):
    """Компактный мастер импорта замеров и генерации ГОСТ-таблицы + графика 300 DPI."""

    def __init__(
        self,
        *,
        output_dir: str | Path | None = None,
        initial_rows: Table | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Замеры Excel/CSV → ГОСТ-таблица + график 300 DPI")
        self.setMinimumSize(860, 560)
        self.resize(960, 630)
        self._output_dir = Path(output_dir) if output_dir is not None else DEFAULT_CHARTS_DIR
        self._source_path: Path | None = None
        self._raw_rows: Table = []
        self._col_decimals: dict[int, int] = {}
        self._last_chart_bytes: bytes | None = None

        self.generated_markdown: str = ""
        self.saved_chart_path: Path | None = None
        self.figure_anchor: str = ""
        self.figure_caption: str = ""

        self._build_ui()
        if initial_rows:
            self._set_rows(initial_rows)

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(8)

        # Верхняя строка загрузки источника
        src_row = QHBoxLayout()
        src_row.setSpacing(8)
        self.load_file_btn = QPushButton("Загрузить Excel / CSV...")
        self.load_file_btn.clicked.connect(self._on_load_file)
        self.load_clip_btn = QPushButton("Из буфера обмена")
        self.load_clip_btn.clicked.connect(self._on_load_clipboard)
        self.sheet_label = QLabel("Лист:")
        self.sheet_label.setVisible(False)
        self.sheet_combo = QComboBox()
        self.sheet_combo.setVisible(False)
        self.sheet_combo.currentTextChanged.connect(self._on_sheet_changed)
        self.source_label = QLabel("Источник не выбран")
        self.source_label.setObjectName("MutedLabel")
        src_row.addWidget(self.load_file_btn)
        src_row.addWidget(self.load_clip_btn)
        src_row.addWidget(self.sheet_label)
        src_row.addWidget(self.sheet_combo)
        src_row.addWidget(self.source_label, 1)
        root.addLayout(src_row)

        splitter = QSplitter(Qt.Orientation.Horizontal)

        # Левая колонка: настройки таблицы и графика
        left = QWidget()
        left_lay = QVBoxLayout(left)
        left_lay.setContentsMargins(0, 0, 6, 0)
        left_lay.setSpacing(8)

        form = QFormLayout()
        form.setSpacing(6)

        self.tbl_caption_edit = QLineEdit("Результаты измерений")
        form.addRow("Подпись табл.:", self.tbl_caption_edit)

        self.tbl_anchor_edit = QLineEdit("tbl_exp_1")
        form.addRow("Метка таблицы:", self.tbl_anchor_edit)

        self.fig_caption_edit = QLineEdit("График результатов измерений")
        self.fig_caption_edit.textChanged.connect(self._schedule_refresh)
        form.addRow("Подпись графика:", self.fig_caption_edit)

        self.fig_anchor_edit = QLineEdit("fig_exp_1")
        form.addRow("Метка графика:", self.fig_anchor_edit)

        round_row = QHBoxLayout()
        round_row.setSpacing(6)
        self.decimals_spin = QSpinBox()
        self.decimals_spin.setRange(0, 6)
        self.decimals_spin.setValue(2)
        self.decimals_spin.valueChanged.connect(self._refresh_table_preview)
        self.comma_check = QCheckBox("Запятая (ГОСТ)")
        self.comma_check.setChecked(True)
        self.comma_check.toggled.connect(self._refresh_table_preview)
        round_row.addWidget(self.decimals_spin)
        round_row.addWidget(self.comma_check)
        round_row.addStretch(1)
        form.addRow("Знаков после зпт:", round_row)

        col_round_row = QHBoxLayout()
        col_round_row.setSpacing(6)
        self.col_round_combo = QComboBox()
        self.col_round_combo.setMinimumWidth(80)
        self.col_round_combo.currentIndexChanged.connect(self._sync_col_decimal_spin)
        self.col_round_spin = QSpinBox()
        self.col_round_spin.setRange(0, 6)
        self.col_round_spin.setValue(2)
        self.col_round_spin.setFixedWidth(56)
        self.col_round_apply_btn = QPushButton("Задать")
        self.col_round_apply_btn.setToolTip("Применить точность округления к выбранному столбцу")
        self.col_round_apply_btn.setMinimumWidth(72)
        self.col_round_apply_btn.setSizePolicy(QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Fixed)
        self.col_round_apply_btn.clicked.connect(self._on_apply_col_decimal)
        col_round_row.addWidget(self.col_round_combo, 1)
        col_round_row.addWidget(self.col_round_spin)
        col_round_row.addWidget(self.col_round_apply_btn)
        form.addRow("Точность столбца:", col_round_row)

        self.chart_type_combo = QComboBox()
        for key, label in _CHART_TYPE_CHOICES:
            self.chart_type_combo.addItem(label, key)
        self.chart_type_combo.currentIndexChanged.connect(self._refresh_chart_preview)
        form.addRow("Тип графика:", self.chart_type_combo)

        self.x_col_combo = QComboBox()
        self.x_col_combo.currentIndexChanged.connect(self._refresh_chart_preview)
        form.addRow("Ось X:", self.x_col_combo)

        self.y_cols_list = QListWidget()
        self.y_cols_list.setMaximumHeight(90)
        self.y_cols_list.itemChanged.connect(lambda _it: self._refresh_chart_preview())
        form.addRow("Серии Y:", self.y_cols_list)

        self.x_label_edit = QLineEdit()
        self.x_label_edit.setPlaceholderText("авто из заголовка X")
        self.x_label_edit.editingFinished.connect(self._refresh_chart_preview)
        form.addRow("Подпись оси X:", self.x_label_edit)

        self.y_label_edit = QLineEdit()
        self.y_label_edit.setPlaceholderText("авто из заголовка Y")
        self.y_label_edit.editingFinished.connect(self._refresh_chart_preview)
        form.addRow("Подпись оси Y:", self.y_label_edit)

        self.intro_check = QCheckBox("Добавить вводную фразу со ссылками [табл:...] и [рис:...]")
        self.intro_check.setChecked(True)
        form.addRow(self.intro_check)

        left_lay.addLayout(form)
        left_lay.addStretch(1)
        left.setMinimumWidth(370)
        splitter.addWidget(left)

        # Правая колонка: превью таблицы + превью графика
        right_split = QSplitter(Qt.Orientation.Vertical)

        tbl_frame = QWidget()
        tbl_lay = QVBoxLayout(tbl_frame)
        tbl_lay.setContentsMargins(0, 0, 0, 0)
        tbl_lay.setSpacing(4)
        tbl_lbl = QLabel("Предпросмотр ГОСТ-таблицы (с округлением):")
        tbl_lbl.setObjectName("SectionHint")
        self.table_preview = QTableWidget()
        self.table_preview.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table_preview.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        tbl_lay.addWidget(tbl_lbl)
        tbl_lay.addWidget(self.table_preview, 1)
        right_split.addWidget(tbl_frame)

        chart_frame = QFrame()
        chart_lay = QVBoxLayout(chart_frame)
        chart_lay.setContentsMargins(0, 4, 0, 0)
        chart_lay.setSpacing(4)
        chart_lbl = QLabel("Предпросмотр графика (300 DPI при сохранении):")
        chart_lbl.setObjectName("SectionHint")
        self.chart_preview_label = QLabel("Загрузите таблицу замеров для построения графика")
        self.chart_preview_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.chart_preview_label.setWordWrap(True)
        self.chart_preview_label.setMinimumHeight(200)
        chart_lay.addWidget(chart_lbl)
        chart_lay.addWidget(self.chart_preview_label, 1)
        right_split.addWidget(chart_frame)
        right_split.setSizes([200, 290])

        splitter.addWidget(right_split)
        splitter.setSizes([400, 520])
        root.addWidget(splitter, 1)

        # Низ: статус + кнопки
        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        self.status_label = QLabel("")
        self.status_label.setObjectName("MutedLabel")
        self.insert_btn = QPushButton("Вставить в отчёт")
        self.insert_btn.setProperty("variant", "primary")
        self.insert_btn.setEnabled(False)
        self.insert_btn.clicked.connect(self._on_insert)
        self.cancel_btn = QPushButton("Отмена")
        self.cancel_btn.clicked.connect(self.reject)
        btn_row.addWidget(self.status_label, 1)
        btn_row.addWidget(self.insert_btn)
        btn_row.addWidget(self.cancel_btn)
        root.addLayout(btn_row)

        self.refresh_theme()

    def refresh_theme(self) -> None:
        c = theme_colors()
        self.chart_preview_label.setStyleSheet(
            f"background-color: {c['bg_input']}; color: {c['text_muted']}; "
            f"border: 1px solid {c['border_card']}; border-radius: 6px; padding: 6px;"
        )

    def _on_load_file(self) -> None:
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Выберите файл замеров (Excel или CSV)",
            "",
            "Таблицы (*.xlsx *.xlsm *.csv *.tsv *.txt);;Все файлы (*.*)",
        )
        if not file_path:
            return
        self.load_file(file_path)

    def load_file(self, path: str | Path, sheet_name: str | None = None) -> bool:
        src = Path(path)
        try:
            sheets = list_xlsx_sheet_names(src)
            self._source_path = src
            self.sheet_combo.blockSignals(True)
            self.sheet_combo.clear()
            if len(sheets) > 1:
                self.sheet_combo.addItems(sheets)
                if sheet_name and sheet_name in sheets:
                    self.sheet_combo.setCurrentText(sheet_name)
                self.sheet_label.setVisible(True)
                self.sheet_combo.setVisible(True)
                chosen_sheet = self.sheet_combo.currentText()
            else:
                self.sheet_label.setVisible(False)
                self.sheet_combo.setVisible(False)
                chosen_sheet = sheet_name or (sheets[0] if sheets else None)
            self.sheet_combo.blockSignals(False)

            rows = load_experiment_table_file(src, sheet_name=chosen_sheet)
            self.source_label.setText(src.name)
            self._set_rows(rows)
            return True
        except (TableImportError, OSError, ValueError) as exc:
            self.status_label.setText(f"Ошибка загрузки: {exc}")
            return False

    def _on_sheet_changed(self, sheet_name: str) -> None:
        if not self._source_path or not sheet_name:
            return
        try:
            rows = load_experiment_table_file(self._source_path, sheet_name=sheet_name)
            self._set_rows(rows)
        except (TableImportError, OSError, ValueError) as exc:
            self.status_label.setText(f"Ошибка листа: {exc}")

    def _on_load_clipboard(self) -> None:
        cb = QApplication.clipboard()
        text = cb.text() if cb is not None else ""
        try:
            rows = load_experiment_table_clipboard(text)
            self._source_path = None
            self.sheet_label.setVisible(False)
            self.sheet_combo.setVisible(False)
            self.source_label.setText("Буфер обмена")
            self._set_rows(rows)
        except TableImportError as exc:
            self.status_label.setText(f"Буфер обмена: {exc}")

    def _set_rows(self, rows: Table) -> None:
        self._raw_rows = [list(r) for r in rows]
        self._col_decimals.clear()
        headers = get_table_headers(self._raw_rows)
        numeric_cols = detect_numeric_columns(self._raw_rows)

        self.x_col_combo.blockSignals(True)
        self.col_round_combo.blockSignals(True)
        self.y_cols_list.blockSignals(True)
        self.x_col_combo.clear()
        self.col_round_combo.clear()
        self.y_cols_list.clear()

        for idx, h in enumerate(headers):
            label = h or f"Столбец {idx + 1}"
            self.x_col_combo.addItem(label, idx)
            self.col_round_combo.addItem(label, idx)
            item = QListWidgetItem(label)
            item.setData(Qt.ItemDataRole.UserRole, idx)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            checked = idx in numeric_cols and idx != 0
            item.setCheckState(Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked)
            self.y_cols_list.addItem(item)

        if self.x_col_combo.count() > 0:
            self.x_col_combo.setCurrentIndex(0)
        # Если ни один Y не отмечен, но столбцов >= 2, отметим второй столбец.
        if (
            self.y_cols_list.count() >= 2
            and not any(
                self.y_cols_list.item(i).checkState() == Qt.CheckState.Checked
                for i in range(self.y_cols_list.count())
            )
        ):
            self.y_cols_list.item(1).setCheckState(Qt.CheckState.Checked)

        self.x_col_combo.blockSignals(False)
        self.col_round_combo.blockSignals(False)
        self.y_cols_list.blockSignals(False)

        self._refresh_table_preview()
        self._refresh_chart_preview()

    def _sync_col_decimal_spin(self) -> None:
        col_idx = int(self.col_round_combo.currentData() or 0)
        val = self._col_decimals.get(col_idx, int(self.decimals_spin.value()))
        self.col_round_spin.setValue(val)

    def _on_apply_col_decimal(self) -> None:
        if self.col_round_combo.count() == 0:
            return
        col_idx = int(self.col_round_combo.currentData() or 0)
        self._col_decimals[col_idx] = int(self.col_round_spin.value())
        self._refresh_table_preview()

    def _selected_y_cols(self) -> list[int]:
        out: list[int] = []
        for i in range(self.y_cols_list.count()):
            it = self.y_cols_list.item(i)
            if it is not None and it.checkState() == Qt.CheckState.Checked:
                out.append(int(it.data(Qt.ItemDataRole.UserRole)))
        return out

    def current_spec(self) -> ExperimentSpec:
        return ExperimentSpec(
            rows=self._raw_rows,
            table_caption=self.tbl_caption_edit.text().strip() or "Результаты измерений",
            table_anchor=sanitize_anchor_id(self.tbl_anchor_edit.text(), "tbl_exp_1"),
            figure_caption=self.fig_caption_edit.text().strip() or "График результатов измерений",
            figure_anchor=sanitize_anchor_id(self.fig_anchor_edit.text(), "fig_exp_1"),
            decimals=int(self.decimals_spin.value()),
            column_decimals=dict(self._col_decimals),
            decimal_comma=self.comma_check.isChecked(),
            chart_type=str(self.chart_type_combo.currentData() or "line"),
            x_col=int(self.x_col_combo.currentData() or 0),
            y_cols=self._selected_y_cols(),
            x_label=self.x_label_edit.text().strip(),
            y_label=self.y_label_edit.text().strip(),
            include_intro_sentence=self.intro_check.isChecked(),
        )

    def _schedule_refresh(self) -> None:
        if len(self._raw_rows) >= 2:
            self.status_label.setText(
                f"Строк данных: {len(self._raw_rows) - 1} · столбцов: {len(self._raw_rows[0])}"
            )

    def _refresh_table_preview(self) -> None:
        if not self._raw_rows:
            self.table_preview.setRowCount(0)
            self.table_preview.setColumnCount(0)
            return
        rounded = format_rounded_table(
            self._raw_rows,
            decimals=int(self.decimals_spin.value()),
            column_decimals=self._col_decimals,
            decimal_comma=self.comma_check.isChecked(),
        )
        headers = rounded[0]
        data = rounded[1:]
        self.table_preview.setColumnCount(len(headers))
        self.table_preview.setHorizontalHeaderLabels([str(h) for h in headers])
        self.table_preview.setRowCount(len(data))
        for r_idx, row in enumerate(data):
            for c_idx, val in enumerate(row):
                self.table_preview.setItem(r_idx, c_idx, QTableWidgetItem(str(val)))

    def _refresh_chart_preview(self) -> None:
        if len(self._raw_rows) < 2:
            self._last_chart_bytes = None
            self.chart_preview_label.setPixmap(QPixmap())
            self.chart_preview_label.setText("Загрузите таблицу замеров для построения графика")
            self.insert_btn.setEnabled(False)
            return
        spec = self.current_spec()
        if not spec.y_cols:
            self._last_chart_bytes = None
            self.chart_preview_label.setPixmap(QPixmap())
            self.chart_preview_label.setText("Выберите хотя бы одну серию Y")
            self.insert_btn.setEnabled(False)
            return
        try:
            png_bytes = render_experiment_chart(spec, dpi=120)
        except (ChartBuildError, ValueError) as exc:
            self._last_chart_bytes = None
            self.chart_preview_label.setPixmap(QPixmap())
            self.chart_preview_label.setText(f"Не удалось построить график: {exc}")
            self.status_label.setText(str(exc))
            self.insert_btn.setEnabled(False)
            return
        self._last_chart_bytes = png_bytes
        pm = QPixmap()
        pm.loadFromData(png_bytes, "PNG")
        w = max(320, self.chart_preview_label.width() - 12)
        h = max(180, self.chart_preview_label.height() - 12)
        self.chart_preview_label.setPixmap(
            pm.scaled(w, h, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
        )
        self.insert_btn.setEnabled(True)
        self.status_label.setText(
            f"Готово к вставке: {len(self._raw_rows) - 1} строк, серий Y: {len(spec.y_cols)}"
        )

    def _on_insert(self) -> None:
        spec = self.current_spec()
        try:
            md = build_experiment_markdown(spec)
            self._output_dir.mkdir(parents=True, exist_ok=True)
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            short = uuid.uuid4().hex[:6]
            out_path = self._output_dir / f"experiment_chart_{stamp}_{short}.png"
            render_experiment_chart(spec, output_path=out_path, dpi=300)
        except (ExperimentWizardError, ChartBuildError, OSError, ValueError) as exc:
            self.status_label.setText(f"Ошибка генерации: {exc}")
            return
        self.generated_markdown = md
        self.saved_chart_path = out_path
        self.figure_anchor = sanitize_anchor_id(spec.figure_anchor, "fig_exp_1")
        self.figure_caption = spec.figure_caption.strip()
        self.accept()
