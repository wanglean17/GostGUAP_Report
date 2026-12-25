"""Диалог-конструктор академических графиков из таблиц (matplotlib, 300 DPI)."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Sequence

from PySide6.QtCore import Qt
from PySide6.QtGui import QPixmap, QResizeEvent, QShowEvent
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QFormLayout,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
)

from ui.theme import theme_colors

from core.chart_builder import (
    CHART_TYPES,
    ChartBuildError,
    ChartConfig,
    get_table_headers,
    parse_numeric,
    render_chart_png,
)
from core.paths import get_data_path
from core.tables_import import Table

_NEW_SLOT_SENTINEL = "__CREATE_NEW_FIGURE_SLOT__"


class ChartBuilderDialog(QDialog):
    """Окно настройки и предпросмотра академического графика для вставки в отчёт."""

    def __init__(
        self,
        rows: Table,
        *,
        source_name: str = "",
        figure_slots: Sequence[tuple[str, str]] = (),
        pasted_images_dir: Path | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._rows: Table = [list(r) for r in rows]
        self._headers: list[str] = get_table_headers(self._rows)
        self._source_name = source_name.strip()
        self._figure_slots = list(figure_slots)
        self._pasted_images_dir = pasted_images_dir
        self._saved_path: Path | None = None
        self._updating = False
        self._legend_user_overridden = False
        self._last_preview_png: bytes = b""
        self._last_pixmap: QPixmap = QPixmap()

        title_suffix = f" — {self._source_name}" if self._source_name else ""
        self.setWindowTitle(f"Конструктор академических графиков{title_suffix}")
        self.resize(980, 660)
        self.setMinimumSize(820, 520)

        self._build_ui()
        self._init_defaults()
        self.update_preview()

    # ------------------------------------------------------------------
    # Построение интерфейса
    # ------------------------------------------------------------------

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(14, 14, 14, 14)
        root.setSpacing(12)

        body = QHBoxLayout()
        body.setSpacing(14)

        # Левая колонка: настройки (в QScrollArea для компактных экранов и 125% DPI)
        controls_scroll = QScrollArea()
        controls_scroll.setWidgetResizable(True)
        controls_scroll.setFrameShape(QFrame.Shape.NoFrame)
        controls_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        controls_scroll.setMinimumWidth(365)
        controls_scroll.setMaximumWidth(420)

        controls_widget = QWidget()
        controls_widget.setMinimumWidth(0)
        controls = QVBoxLayout(controls_widget)
        controls.setContentsMargins(0, 0, 12, 0)
        controls.setSpacing(10)

        data_group = QGroupBox("Данные и тип графика")
        data_group.setMinimumWidth(0)
        data_form = QFormLayout(data_group)
        data_form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
        data_form.setSpacing(8)

        self.chart_type_combo = QComboBox()
        self.chart_type_combo.setMinimumWidth(0)
        self.chart_type_combo.setSizeAdjustPolicy(
            QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon
        )
        self.chart_type_combo.setMinimumContentsLength(10)
        for key, label in CHART_TYPES:
            self.chart_type_combo.addItem(label, key)
        self.chart_type_combo.currentIndexChanged.connect(self._on_controls_changed)
        data_form.addRow("Тип графика:", self.chart_type_combo)

        self.x_col_combo = QComboBox()
        self.x_col_combo.setMinimumWidth(0)
        self.x_col_combo.setSizeAdjustPolicy(
            QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon
        )
        self.x_col_combo.setMinimumContentsLength(10)
        for idx, name in enumerate(self._headers):
            self.x_col_combo.addItem(f"{idx + 1}. {name}", idx)
        self.x_col_combo.currentIndexChanged.connect(self._on_x_col_changed)
        data_form.addRow("Ось X (столбец):", self.x_col_combo)

        self.y_cols_list = QListWidget()
        self.y_cols_list.setMinimumWidth(0)
        self.y_cols_list.setMinimumHeight(112)
        self.y_cols_list.setMaximumHeight(168)
        for idx, name in enumerate(self._headers):
            item = QListWidgetItem(f"{idx + 1}. {name}")
            item.setData(Qt.ItemDataRole.UserRole, idx)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(Qt.CheckState.Unchecked)
            self.y_cols_list.addItem(item)
        self.y_cols_list.itemChanged.connect(self._on_y_cols_changed)
        data_form.addRow("Ось Y (серии):", self.y_cols_list)

        controls.addWidget(data_group)

        style_group = QGroupBox("Оформление (ГОСТ / 300 DPI)")
        style_form = QFormLayout(style_group)
        style_form.setSpacing(8)

        self.x_label_edit = QLineEdit()
        self.x_label_edit.setPlaceholderText("Подпись оси X")
        self.x_label_edit.textChanged.connect(self._on_controls_changed)
        style_form.addRow("Подпись X:", self.x_label_edit)

        self.y_label_edit = QLineEdit()
        self.y_label_edit.setPlaceholderText("Подпись оси Y")
        self.y_label_edit.textChanged.connect(self._on_controls_changed)
        style_form.addRow("Подпись Y:", self.y_label_edit)

        self.grid_check = QCheckBox("Показывать сетку")
        self.grid_check.setChecked(True)
        self.grid_check.toggled.connect(self._on_controls_changed)
        style_form.addRow(self.grid_check)

        self.markers_check = QCheckBox("Маркеры на точках (линейный)")
        self.markers_check.setChecked(True)
        self.markers_check.toggled.connect(self._on_controls_changed)
        style_form.addRow(self.markers_check)

        self.legend_check = QCheckBox("Показывать легенду")
        self.legend_check.setChecked(False)
        self.legend_check.toggled.connect(self._on_legend_toggled)
        style_form.addRow(self.legend_check)

        self.show_title_check = QCheckBox("Заголовок внутри графика (обычно выкл.)")
        self.show_title_check.setChecked(False)
        self.show_title_check.toggled.connect(self._on_title_toggled)
        style_form.addRow(self.show_title_check)

        self.title_edit = QLineEdit()
        self.title_edit.setPlaceholderText("Необязательный заголовок внутри рисунка")
        self.title_edit.setEnabled(False)
        self.title_edit.textChanged.connect(self._on_controls_changed)
        style_form.addRow("Заголовок:", self.title_edit)

        controls.addWidget(style_group)

        target_group = QGroupBox("Куда сохранить рисунок")
        target_form = QFormLayout(target_group)
        target_form.setSpacing(8)

        self.target_slot_combo = QComboBox()
        self.target_slot_combo.setMinimumWidth(0)
        self.target_slot_combo.setSizeAdjustPolicy(
            QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon
        )
        self.target_slot_combo.setMinimumContentsLength(10)
        for slot_id, label in self._figure_slots:
            self.target_slot_combo.addItem(label, slot_id)
        self.target_slot_combo.addItem(
            "+ Создать новый слот (вставить плейсхолдер в текст)",
            _NEW_SLOT_SENTINEL,
        )
        self.target_slot_combo.currentIndexChanged.connect(self._sync_target_controls)
        target_form.addRow("Слот рисунка:", self.target_slot_combo)

        self.caption_edit = QLineEdit()
        self.caption_edit.setPlaceholderText("Подпись нового рисунка (для плейсхолдера)")
        target_form.addRow("Название рисунка:", self.caption_edit)

        controls.addWidget(target_group)
        controls.addStretch(1)

        controls_scroll.setWidget(controls_widget)
        body.addWidget(controls_scroll)

        # Правая колонка: живой предпросмотр
        preview_frame = QFrame()
        preview_frame.setObjectName("SlotCard")
        preview_layout = QVBoxLayout(preview_frame)
        preview_layout.setContentsMargins(12, 12, 12, 12)
        preview_layout.setSpacing(8)

        preview_header = QLabel("Предпросмотр графика (при сохранении экспортируется в 300 DPI)")
        preview_header.setObjectName("SectionHint")
        preview_layout.addWidget(preview_header)

        self.preview_label = QLabel("Настройте параметры для предпросмотра")
        self.preview_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.preview_label.setMinimumSize(440, 320)
        self.preview_label.setSizePolicy(
            QSizePolicy.Policy.Ignored,
            QSizePolicy.Policy.Ignored,
        )
        self.preview_label.setStyleSheet(
            f"background-color: #FFFFFF; color: #222222; border: 1px solid {theme_colors()['preview_border']}; border-radius: 6px; padding: 8px;"
        )
        preview_layout.addWidget(self.preview_label, 1)

        self.preview_status_label = QLabel("")
        self.preview_status_label.setObjectName("MutedLabel")
        self.preview_status_label.setWordWrap(True)
        preview_layout.addWidget(self.preview_status_label)

        body.addWidget(preview_frame, 1)
        root.addLayout(body, 1)

        # Нижняя панель кнопок
        footer = QHBoxLayout()
        footer.addStretch(1)

        self.cancel_btn = QPushButton("Отмена")
        self.cancel_btn.clicked.connect(self.reject)

        self.save_btn = QPushButton("Сохранить как рисунок в проект")
        self.save_btn.setProperty("variant", "primary")
        self.save_btn.clicked.connect(self._on_save_clicked)

        footer.addWidget(self.cancel_btn)
        footer.addWidget(self.save_btn)
        root.addLayout(footer)

    def _init_defaults(self) -> None:
        self._updating = True
        try:
            if self._headers:
                self.x_col_combo.setCurrentIndex(0)
                self.x_label_edit.setText(self._headers[0])

            # Выбираем первый числовой столбец (желательно не X) по умолчанию
            default_y = self._detect_default_y_col()
            if default_y is not None and 0 <= default_y < self.y_cols_list.count():
                self.y_cols_list.item(default_y).setCheckState(Qt.CheckState.Checked)
                self.y_label_edit.setText(self._headers[default_y])

            default_cap = (
                f"График по данным ({self._source_name})"
                if self._source_name
                else "График экспериментальных данных"
            )
            self.caption_edit.setText(default_cap)
            self._sync_target_controls()
        finally:
            self._updating = False

    def _detect_default_y_col(self) -> int | None:
        if len(self._headers) < 2:
            return 0 if self._headers else None
        for col in range(1, len(self._headers)):
            for row in self._rows[1:]:
                if col < len(row) and parse_numeric(row[col]) is not None:
                    return col
        return 1

    # ------------------------------------------------------------------
    # Обработчики событий
    # ------------------------------------------------------------------

    def _sync_target_controls(self) -> None:
        is_new = self.target_slot_combo.currentData() == _NEW_SLOT_SENTINEL
        self.caption_edit.setEnabled(is_new)

    def _on_x_col_changed(self) -> None:
        if self._updating:
            return
        idx = self.x_col_combo.currentData()
        if isinstance(idx, int) and 0 <= idx < len(self._headers):
            self._updating = True
            self.x_label_edit.setText(self._headers[idx])
            self._updating = False
        self.update_preview()

    def _on_y_cols_changed(self, _item: QListWidgetItem) -> None:
        if self._updating:
            return
        y_cols = self.selected_y_cols()
        self._updating = True
        try:
            if len(y_cols) == 1:
                self.y_label_edit.setText(self._headers[y_cols[0]])
            if not self._legend_user_overridden:
                self.legend_check.setChecked(len(y_cols) > 1)
        finally:
            self._updating = False
        self.update_preview()

    def _on_legend_toggled(self) -> None:
        if not self._updating:
            self._legend_user_overridden = True
            self.update_preview()

    def _on_title_toggled(self, checked: bool) -> None:
        self.title_edit.setEnabled(checked)
        self._on_controls_changed()

    def _on_controls_changed(self) -> None:
        if self._updating:
            return
        chart_type = str(self.chart_type_combo.currentData() or "line")
        self.markers_check.setEnabled(chart_type == "line")
        self.update_preview()

    # ------------------------------------------------------------------
    # Конфигурация, предпросмотр и сохранение
    # ------------------------------------------------------------------

    def selected_y_cols(self) -> list[int]:
        cols: list[int] = []
        for i in range(self.y_cols_list.count()):
            item = self.y_cols_list.item(i)
            if item.checkState() == Qt.CheckState.Checked:
                idx = item.data(Qt.ItemDataRole.UserRole)
                if isinstance(idx, int):
                    cols.append(idx)
        return cols

    def build_config(self, *, dpi: int = 300) -> ChartConfig:
        x_col = self.x_col_combo.currentData()
        return ChartConfig(
            chart_type=str(self.chart_type_combo.currentData() or "line"),
            x_col=int(x_col) if isinstance(x_col, int) else 0,
            y_cols=self.selected_y_cols(),
            x_label=self.x_label_edit.text().strip(),
            y_label=self.y_label_edit.text().strip(),
            title=self.title_edit.text().strip(),
            show_title=self.show_title_check.isChecked(),
            show_grid=self.grid_check.isChecked(),
            show_markers=self.markers_check.isChecked(),
            show_legend=self.legend_check.isChecked(),
            dpi=dpi,
        )

    def _apply_preview_pixmap(self) -> None:
        """Отмасштабировать исходный превью-pixmap строго под доступную область preview_label."""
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
        """Перерисовать живой предпросмотр графика."""
        cfg = self.build_config(dpi=120)
        try:
            png_bytes = render_chart_png(self._rows, cfg)
        except ChartBuildError as exc:
            self._last_preview_png = b""
            self._last_pixmap = QPixmap()
            self.preview_label.setPixmap(QPixmap())
            self.preview_label.setText(str(exc))
            self.preview_status_label.setText(f"⚠ {exc}")
            self.save_btn.setEnabled(False)
            return False

        self._last_preview_png = png_bytes
        pix = QPixmap()
        pix.loadFromData(png_bytes, "PNG")
        self._last_pixmap = pix
        self._apply_preview_pixmap()
        self.preview_status_label.setText(
            f"Готово к экспорту (300 DPI) • Серий Y: {len(cfg.y_cols)}"
        )
        self.save_btn.setEnabled(True)
        return True

    def save_chart_png(self) -> Path | None:
        """Сохранить график 300 DPI в data/pasted_images/ и вернуть путь."""
        target_dir = (
            self._pasted_images_dir
            if self._pasted_images_dir is not None
            else get_data_path("pasted_images")
        )
        target_dir.mkdir(parents=True, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        out_path = target_dir / f"chart_{ts}.png"
        counter = 1
        while out_path.exists():
            out_path = target_dir / f"chart_{ts}_{counter}.png"
            counter += 1

        cfg = self.build_config(dpi=300)
        render_chart_png(self._rows, cfg, output_path=out_path)
        self._saved_path = out_path.resolve()
        return self._saved_path

    def _on_save_clicked(self) -> None:
        try:
            self.save_chart_png()
        except (ChartBuildError, OSError) as exc:
            QMessageBox.warning(self, "Ошибка построения графика", str(exc))
            return
        self.accept()

    def saved_png_path(self) -> Path | None:
        return self._saved_path

    def selected_target_slot_id(self) -> str | None:
        val = self.target_slot_combo.currentData()
        if val == _NEW_SLOT_SENTINEL or not val:
            return None
        return str(val)

    def new_figure_caption(self) -> str:
        return self.caption_edit.text().strip() or "График экспериментальных данных"
