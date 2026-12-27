"""UI-мастер фирменных презентаций ГУАП (.pptx) и подготовки к защите (N1).

Полностью офлайн по умолчанию: использует ``core.pptx_extractor``,
``core.pptx_builder`` и ``core.defense_prep``. Поддерживает живое переключение
тем ``dark ↔ light`` через ``ui.theme.theme_colors()`` и вёрстку под ``1024×700``.
"""

from __future__ import annotations

import os
from pathlib import Path
import sys
from typing import Any, Callable, Iterable, Mapping

from PySide6.QtCore import QRectF, QThread, Qt, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices, QFont, QPainter, QPainterPath, QPen
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QSplitter,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from core.ai_client import AIConfigStore, AIError
from core.defense_prep import (
    ALLOWED_DURATIONS,
    DEFAULT_DURATION_MIN,
    DEFAULT_QUESTION_COUNT,
    DefensePrepResult,
    MAX_QUESTIONS,
    MIN_QUESTIONS,
    apply_speech_to_speaker_notes,
    build_defense_prep_prompt,
    build_offline_defense_draft,
    format_defense_prep_markdown,
    generate_defense_prep_via_ai,
    parse_defense_prep_response,
)
from core.doc_types import DocExtraMeta, parse_extra_meta
from core.models import TitleData
from core.pptx_builder import (
    GUAP_BLUE,
    GUAP_CYAN,
    GUAP_DARK_BLUE,
    GUAP_DARK_TEXT,
    GUAP_MAGENTA,
    GUAP_RED,
    GUAP_WHITE,
    PresentationBuildError,
    PresentationConfig,
    PresentationSpec,
    SLIDE_KINDS,
    SlideSpec,
    build_presentation,
    list_institutes,
)
from core.pptx_extractor import (
    extract_presentation_from_markdown,
    spec_from_project_or_extract,
    suggest_presentation_filename,
)
from core.pptx_markdown import parse_presentation_markdown
from ui.theme import set_badge_style, theme_colors

_KIND_LABELS: dict[str, str] = {
    "title": "Титульный",
    "goal_tasks": "Цель и задачи",
    "text_1col": "Текст (1 блок)",
    "text_2col": "Текст (2 колонки)",
    "table": "Таблица",
    "figure": "Рисунок / график",
    "diagram": "Схема / диаграмма",
    "section": "Разделитель раздела",
    "closing": "Завершающий",
}


class _DefensePrepAIWorker(QThread):
    """Фоновая генерация речи и вопросов комиссии через настроенный BYOK API."""

    finished_ok = Signal(object)  # DefensePrepResult
    failed = Signal(str)

    def __init__(self, config: Any, prompt: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._config = config
        self._prompt = prompt

    def run(self) -> None:
        try:
            res = generate_defense_prep_via_ai(self._config, self._prompt)
            self.finished_ok.emit(res)
        except Exception as exc:  # noqa: BLE001
            self.failed.emit(str(exc))


class SlideBlueprintPreview(QWidget):
    """Компактное схематическое превью 16:9 структуры выбранного слайда (без QtWebEngine)."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._slide: SlideSpec | None = None
        self._config: PresentationConfig = PresentationConfig()
        self._theme: str | None = None
        self.setMinimumHeight(138)
        self.setMaximumHeight(168)

    def set_data(self, slide: SlideSpec | None, config: PresentationConfig) -> None:
        self._slide = slide
        self._config = config
        self.update()

    def set_theme(self, theme_name: str | None) -> None:
        self._theme = theme_name
        self.update()

    def paintEvent(self, event) -> None:  # noqa: N802
        super().paintEvent(event)
        colors = theme_colors(self._theme)
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)

        # Центрируем прямоугольник 16:9
        pad = 6.0
        avail_w = max(80.0, self.width() - pad * 2)
        avail_h = max(45.0, self.height() - pad * 2)
        ratio = 16.0 / 9.0
        if avail_w / avail_h > ratio:
            h = avail_h
            w = h * ratio
        else:
            w = avail_w
            h = w / ratio
        x0 = (self.width() - w) / 2.0
        y0 = (self.height() - h) / 2.0
        card = QRectF(x0, y0, w, h)

        slide = self._slide
        is_blue_cover = (
            slide is not None
            and slide.kind == "title"
            and self._config.title_theme == "blue"
        )
        is_white_arcs_cover = (
            slide is not None
            and slide.kind == "title"
            and self._config.title_theme != "blue"
        )
        is_section = slide is not None and slide.kind == "section"
        is_closing = slide is not None and slide.kind == "closing"
        is_dark_slide = is_blue_cover or is_section

        bg_hex = GUAP_BLUE if is_dark_slide else (GUAP_WHITE if (is_white_arcs_cover or is_closing) else colors["bg_card"])
        fg_hex = GUAP_WHITE if is_dark_slide else (GUAP_BLUE if (is_white_arcs_cover or is_closing) else colors["text_primary"])
        accent_hex = "#7DD3FC" if is_dark_slide else GUAP_BLUE
        box_hex = "#1E4B85" if is_dark_slide else colors["bg_input"]
        border_hex = colors["border_card"]

        painter.setPen(QPen(QColor(border_hex), 1.2))
        painter.setBrush(QColor(bg_hex))
        painter.drawRoundedRect(card, 6, 6)

        if slide is None:
            painter.setPen(QColor(colors["text_muted"]))
            painter.drawText(card, Qt.AlignmentFlag.AlignCenter, "Выберите слайд")
            return

        # Симуляция фирменных дуг на белой обложке L01 и финальном слайде L13
        if is_white_arcs_cover:
            painter.save()
            painter.setClipRect(card)
            painter.setBrush(Qt.BrushStyle.NoBrush)
            arc_m = QPainterPath()
            arc_m.moveTo(x0 + w * 0.25, y0 + h * 1.05)
            arc_m.quadTo(x0 + w * 0.68, y0 + h * 0.72, x0 + w * 0.90, y0 - h * 0.05)
            painter.setPen(QPen(QColor(GUAP_MAGENTA), 3.0))
            painter.drawPath(arc_m)
            arc_b = QPainterPath()
            arc_b.moveTo(x0 - w * 0.05, y0 + h * 0.80)
            arc_b.quadTo(x0 + w * 0.55, y0 + h * 0.88, x0 + w * 1.05, y0 + h * 0.48)
            painter.setPen(QPen(QColor(GUAP_CYAN), 2.8))
            painter.drawPath(arc_b)
            painter.restore()
        elif is_closing:
            painter.save()
            painter.setClipRect(card)
            painter.setBrush(Qt.BrushStyle.NoBrush)
            arc_m = QPainterPath()
            arc_m.moveTo(x0 + w * 0.10, y0 - h * 0.05)
            arc_m.quadTo(x0 + w * 0.32, y0 + h * 0.72, x0 + w * 0.74, y0 + h * 1.05)
            painter.setPen(QPen(QColor(GUAP_MAGENTA), 3.0))
            painter.drawPath(arc_m)
            arc_b = QPainterPath()
            arc_b.moveTo(x0 - w * 0.05, y0 + h * 0.50)
            arc_b.quadTo(x0 + w * 0.45, y0 + h * 0.88, x0 + w * 1.05, y0 + h * 0.80)
            painter.setPen(QPen(QColor(GUAP_CYAN), 2.8))
            painter.drawPath(arc_b)
            # Мини QR-код в правом верхнем углу L13
            qr_r = QRectF(x0 + w - 26, y0 + 12, 16, 16)
            painter.setPen(QPen(QColor(GUAP_MAGENTA), 1.0))
            painter.setBrush(QColor("#F1F5F9"))
            painter.drawRect(qr_r)
            painter.restore()

        # Мини-логотип
        if not is_closing:
            logo_rect = QRectF(x0 + 10 if is_white_arcs_cover else x0 + w - 34, y0 + 7, 26, 9)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(GUAP_WHITE if is_dark_slide else GUAP_DARK_BLUE))
            painter.drawRoundedRect(logo_rect, 2, 2)
        else:
            logo_rect = QRectF(x0 + w * 0.24, y0 + 7, 22, 8)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(GUAP_DARK_BLUE))
            painter.drawRoundedRect(logo_rect, 2, 2)

        # Заголовочная полоса
        painter.setPen(QColor(fg_hex))
        f_title = QFont(self.font())
        f_title.setPointSize(max(7, int(h * 0.058)))
        f_title.setBold(True)
        painter.setFont(f_title)

        kind = slide.kind
        title_txt = (slide.title or self._config.title or _KIND_LABELS.get(kind, kind))[:42]
        inner_x = x0 + 10
        inner_w = w - 20

        if kind == "title":
            t_w = inner_w * 0.62 if is_white_arcs_cover else inner_w * 0.85
            painter.drawText(
                QRectF(inner_x, y0 + h * 0.26, t_w, h * 0.26),
                Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter,
                title_txt,
            )
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(GUAP_BLUE if is_white_arcs_cover else GUAP_CYAN))
            painter.drawRect(QRectF(inner_x, y0 + h * 0.20, t_w * 0.35, 2.5))
            if is_white_arcs_cover:
                painter.setBrush(QColor(GUAP_RED))
                painter.drawRect(QRectF(inner_x + t_w * 0.35, y0 + h * 0.20, t_w * 0.10, 2.5))
            f_sub = QFont(self.font())
            f_sub.setPointSize(max(6, int(h * 0.042)))
            painter.setFont(f_sub)
            painter.setPen(QColor(GUAP_DARK_TEXT if is_white_arcs_cover else GUAP_WHITE))
            painter.drawText(QRectF(inner_x, y0 + h * 0.56, t_w, h * 0.18), Qt.AlignmentFlag.AlignLeft, (self._config.author or "Автор")[:36])
            return

        if kind == "section":
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(GUAP_CYAN))
            painter.drawRect(QRectF(x0, y0, 5, h))
            painter.setPen(QColor(fg_hex))
            painter.drawText(QRectF(inner_x + 6, y0 + h * 0.38, inner_w - 8, h * 0.26), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, title_txt)
            return

        if kind == "closing":
            painter.setPen(QColor(GUAP_BLUE))
            painter.drawText(
                QRectF(inner_x + inner_w * 0.30, y0 + h * 0.38, inner_w * 0.68, h * 0.18),
                Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter,
                title_txt,
            )
            f_sub = QFont(self.font())
            f_sub.setPointSize(max(6, int(h * 0.042)))
            painter.setFont(f_sub)
            painter.setPen(QColor(GUAP_DARK_TEXT))
            painter.drawText(
                QRectF(inner_x + inner_w * 0.35, y0 + h * 0.58, inner_w * 0.63, h * 0.24),
                Qt.AlignmentFlag.AlignRight,
                "\n".join(slide.contacts[:2]) or "Контакты",
            )
            return

        # Стандартный заголовок сверху
        painter.drawText(QRectF(inner_x, y0 + 6, inner_w - 30, 18), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, title_txt)
        body_y = y0 + 28
        body_h = h - 38

        painter.setPen(QPen(QColor(border_hex), 0.8))
        painter.setBrush(QColor(box_hex))

        if kind == "goal_tasks":
            goal_r = QRectF(inner_x, body_y, inner_w, body_h * 0.32)
            painter.setBrush(QColor(accent_hex))
            painter.setOpacity(0.22)
            painter.drawRoundedRect(goal_r, 3, 3)
            painter.setOpacity(1.0)
            painter.setPen(QColor(accent_hex))
            painter.drawRect(QRectF(inner_x, body_y, 3, body_h * 0.32))
            painter.setPen(QPen(QColor(border_hex), 0.8))
            painter.setBrush(QColor(box_hex))
            for i in range(3):
                ry = body_y + body_h * 0.42 + i * (body_h * 0.18)
                painter.drawRoundedRect(QRectF(inner_x, ry, inner_w * 0.88, max(5, body_h * 0.10)), 2, 2)
        elif kind == "text_1col":
            block_w = inner_w * 0.75  # правило 3/4 колонки ГУАП
            for i in range(4):
                ry = body_y + 4 + i * (body_h * 0.22)
                painter.drawRoundedRect(QRectF(inner_x, ry, block_w, max(6, body_h * 0.12)), 2, 2)
        elif kind == "text_2col":
            col_w = (inner_w - 8) / 2.0
            painter.drawRoundedRect(QRectF(inner_x, body_y, col_w, body_h), 3, 3)
            painter.drawRoundedRect(QRectF(inner_x + col_w + 8, body_y, col_w, body_h), 3, 3)
        elif kind == "table":
            rows, cols = 4, 3
            cw = inner_w / cols
            rh = body_h / rows
            for r in range(rows):
                for c in range(cols):
                    if r == 0:
                        painter.setBrush(QColor(accent_hex))
                        painter.setOpacity(0.35)
                    else:
                        painter.setBrush(QColor(box_hex))
                        painter.setOpacity(1.0)
                    painter.drawRect(QRectF(inner_x + c * cw, body_y + r * rh, cw, rh))
            painter.setOpacity(1.0)
        elif kind in ("figure", "diagram"):
            has_side = kind == "figure" and bool([b for b in slide.bullets if b.strip()])
            img_w = inner_w * 0.62 if has_side else inner_w
            img_r = QRectF(inner_x, body_y, img_w, body_h * 0.85)
            use_round = (
                slide.round_top_left
                if slide.round_top_left is not None
                else (self._config.round_image_corner and kind == "figure")
            )
            path = QPainterPath()
            if use_round:
                rad = 14.0
                path.moveTo(img_r.left() + rad, img_r.top())
                path.lineTo(img_r.right(), img_r.top())
                path.lineTo(img_r.right(), img_r.bottom())
                path.lineTo(img_r.left(), img_r.bottom())
                path.lineTo(img_r.left(), img_r.top() + rad)
                path.quadTo(img_r.left(), img_r.top(), img_r.left() + rad, img_r.top())
            else:
                path.addRect(img_r)
            painter.setBrush(QColor(accent_hex))
            painter.setOpacity(0.18)
            painter.drawPath(path)
            painter.setOpacity(1.0)
            painter.setPen(QColor(colors["text_muted"]))
            lbl = "Схема" if kind == "diagram" else "Рисунок"
            painter.drawText(img_r, Qt.AlignmentFlag.AlignCenter, lbl)
            if has_side:
                sx = inner_x + img_w + 8
                sw = inner_w - img_w - 8
                painter.setPen(QPen(QColor(border_hex), 0.8))
                painter.setBrush(QColor(box_hex))
                for i in range(3):
                    painter.drawRoundedRect(QRectF(sx, body_y + i * (body_h * 0.25), sw, body_h * 0.14), 2, 2)


class PresentationWizardDialog(QDialog):
    """Окно редактирования презентации ГУАП (.pptx) и подготовки к защите (N1)."""

    def __init__(
        self,
        *,
        markdown: str = "",
        title_data: TitleData | None = None,
        extra_meta: DocExtraMeta | Mapping[str, Any] | None = None,
        doc_type: str = "lab",
        assets: Mapping[str, Iterable[str]] | None = None,
        base_dir: Path | str | None = None,
        presentation_spec: dict[str, Any] | PresentationSpec | None = None,
        initial_tab: int = 0,
        default_dir: Path | str | None = None,
        on_save_plan: Callable[[dict[str, Any]], None] | None = None,
        on_pptx_exported: Callable[[Path], None] | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Презентация для защиты (.pptx) и подготовка к защите")
        self.resize(960, 640)
        self.setMinimumSize(780, 520)

        self._markdown = markdown or ""
        self._title_data = title_data or TitleData()
        self._extra_meta = parse_extra_meta(extra_meta)
        self._doc_type = doc_type or "lab"
        self._assets: dict[str, list[str]] = {
            k: [str(p) for p in v] for k, v in (assets or {}).items()
        }
        self._base_dir = Path(base_dir) if base_dir else None
        self._default_dir = Path(default_dir) if default_dir else (self._base_dir or Path.cwd())
        self._on_save_plan = on_save_plan
        self._on_pptx_exported = on_pptx_exported
        self._last_pptx_path: Path | None = None
        self._ai_worker: _DefensePrepAIWorker | None = None
        self._last_defense_result: DefensePrepResult | None = None
        self._loading_slide = False
        self._loading_config = False

        self._spec = spec_from_project_or_extract(
            presentation_spec=presentation_spec,
            markdown=self._markdown,
            title_data=self._title_data,
            extra_meta=self._extra_meta,
            doc_type=self._doc_type,
            assets=self._assets,
            base_dir=self._base_dir,
        )

        self._build_ui()
        self._sync_config_widgets()
        self._rebuild_slides_list(select_index=0)
        if 0 <= initial_tab < self.tabs.count():
            self.tabs.setCurrentIndex(initial_tab)
        self.apply_theme()

    # ------------------------------------------------------------------
    # Построение UI
    # ------------------------------------------------------------------

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(10, 10, 10, 10)
        root.setSpacing(8)

        # Верхняя панель настроек презентации — 2 компактные строки (без обрезания на 1024×700 @ 125% DPI)
        top_bar = QFrame()
        top_bar.setObjectName("CardFrame")
        top_outer = QVBoxLayout(top_bar)
        top_outer.setContentsMargins(8, 6, 8, 6)
        top_outer.setSpacing(6)

        top_row1 = QHBoxLayout()
        top_row1.setSpacing(8)

        self.institute_combo = QComboBox()
        self.institute_combo.addItem("Общеуниверситетский (ГУАП)", "")
        for info in list_institutes():
            self.institute_combo.addItem(f"{info.code.upper()} — {info.name_ru}", info.code)
        self.institute_combo.setMinimumWidth(180)
        self.institute_combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.institute_combo.currentIndexChanged.connect(self._on_config_changed)

        self.lang_combo = QComboBox()
        self.lang_combo.addItem("RU", "ru")
        self.lang_combo.addItem("EN", "en")
        self.lang_combo.currentIndexChanged.connect(self._on_config_changed)

        self.font_combo = QComboBox()
        self.font_combo.addItem("Arial", "Arial")
        self.font_combo.addItem("Roboto", "Roboto")
        self.font_combo.currentIndexChanged.connect(self._on_config_changed)

        self.cover_combo = QComboBox()
        self.cover_combo.addItem("Фирменная с дугами (белая)", "white")
        self.cover_combo.addItem("Синяя обложка", "blue")
        self.cover_combo.setMinimumWidth(185)
        self.cover_combo.currentIndexChanged.connect(self._on_config_changed)

        top_row1.addWidget(QLabel("Подразд.:"))
        top_row1.addWidget(self.institute_combo, 1)
        top_row1.addWidget(QLabel("Язык:"))
        top_row1.addWidget(self.lang_combo)
        top_row1.addWidget(QLabel("Шрифт:"))
        top_row1.addWidget(self.font_combo)
        top_row1.addWidget(QLabel("Обложка:"))
        top_row1.addWidget(self.cover_combo)

        top_row2 = QHBoxLayout()
        top_row2.setSpacing(8)

        self.source_mode_combo = QComboBox()
        self.source_mode_combo.addItem("По отчёту", "from_report")
        self.source_mode_combo.addItem("С нуля", "from_scratch")
        self.source_mode_combo.setMinimumWidth(120)
        self.source_mode_combo.setMaximumWidth(180)
        self.source_mode_combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)

        self.round_corner_check = QCheckBox("Скруглять углы")
        self.round_corner_check.setToolTip("Фирменное скругление верхнего левого угла рисунков")
        self.round_corner_check.stateChanged.connect(self._on_config_changed)

        self.extract_btn = QPushButton("Собрать слайды из отчёта")
        self.extract_btn.setToolTip("Заново сформировать 8–14 слайдов из текущего отчёта")
        self.extract_btn.clicked.connect(self.extract_from_report)

        self.load_md_slides_btn = QPushButton("Загрузить из Markdown слайдов")
        self.load_md_slides_btn.setToolTip("Разобрать слайды из текста с разделителем '---' (вкладка 2)")
        self.load_md_slides_btn.clicked.connect(self.load_from_slide_markdown)

        top_row2.addWidget(QLabel("Режим:"))
        top_row2.addWidget(self.source_mode_combo)
        top_row2.addWidget(self.round_corner_check)
        top_row2.addStretch(1)
        top_row2.addWidget(self.extract_btn)
        top_row2.addWidget(self.load_md_slides_btn)

        top_outer.addLayout(top_row1)
        top_outer.addLayout(top_row2)
        root.addWidget(top_bar)

        # Главные вкладки
        self.tabs = QTabWidget()
        self.tabs.addTab(self._build_slides_tab(), "1. Слайды и экспорт .pptx")
        self.tabs.addTab(self._build_defense_tab(), "2. Подготовка к защите (Речь и вопросы)")
        root.addWidget(self.tabs, 1)

        # Нижняя панель действий
        bottom = QHBoxLayout()
        bottom.setSpacing(8)
        self.status_badge = QLabel("Готово")
        self.status_badge.setWordWrap(True)

        self.save_plan_btn = QPushButton("Сохранить план в проект")
        self.save_plan_btn.clicked.connect(self.save_plan_to_project)

        self.export_pptx_btn = QPushButton("Экспорт .pptx...")
        self.export_pptx_btn.setProperty("variant", "primary")
        self.export_pptx_btn.clicked.connect(self._on_export_pptx_clicked)

        self.open_pptx_btn = QPushButton("Открыть .pptx")
        self.open_pptx_btn.setEnabled(False)
        self.open_pptx_btn.clicked.connect(self._on_open_pptx_clicked)

        self.open_folder_btn = QPushButton("Открыть папку")
        self.open_folder_btn.setEnabled(False)
        self.open_folder_btn.clicked.connect(self._on_open_folder_clicked)

        self.close_btn = QPushButton("Закрыть")
        self.close_btn.clicked.connect(self.close)

        bottom.addWidget(self.status_badge, 1)
        bottom.addWidget(self.save_plan_btn)
        bottom.addWidget(self.export_pptx_btn)
        bottom.addWidget(self.open_pptx_btn)
        bottom.addWidget(self.open_folder_btn)
        bottom.addWidget(self.close_btn)
        root.addLayout(bottom)

    def _build_slides_tab(self) -> QWidget:
        page = QWidget()
        layout = QHBoxLayout(page)
        layout.setContentsMargins(6, 6, 6, 6)
        splitter = QSplitter(Qt.Orientation.Horizontal)

        # Левая панель: список слайдов
        left = QWidget()
        left_lay = QVBoxLayout(left)
        left_lay.setContentsMargins(0, 0, 0, 0)
        left_lay.setSpacing(6)

        self.slides_list = QListWidget()
        self.slides_list.currentRowChanged.connect(self._on_slide_selected)
        left_lay.addWidget(self.slides_list, 1)

        list_btns = QHBoxLayout()
        list_btns.setSpacing(4)
        self.add_slide_btn = QPushButton("+ Добавить")
        self.add_slide_btn.clicked.connect(self.add_slide)
        self.del_slide_btn = QPushButton("Удалить")
        self.del_slide_btn.clicked.connect(self.delete_current_slide)
        self.up_slide_btn = QPushButton("↑")
        self.up_slide_btn.setMaximumWidth(32)
        self.up_slide_btn.clicked.connect(lambda: self.move_current_slide(-1))
        self.down_slide_btn = QPushButton("↓")
        self.down_slide_btn.setMaximumWidth(32)
        self.down_slide_btn.clicked.connect(lambda: self.move_current_slide(1))
        self.dup_slide_btn = QPushButton("Дубл.")
        self.dup_slide_btn.clicked.connect(self.duplicate_current_slide)
        for b in (
            self.add_slide_btn,
            self.del_slide_btn,
            self.up_slide_btn,
            self.down_slide_btn,
            self.dup_slide_btn,
        ):
            list_btns.addWidget(b)
        left_lay.addLayout(list_btns)

        # Правая панель: превью 16:9 + динамический редактор полей
        right_scroll = QScrollArea()
        right_scroll.setWidgetResizable(True)
        right_scroll.setFrameShape(QFrame.Shape.NoFrame)
        right_widget = QWidget()
        right_lay = QVBoxLayout(right_widget)
        right_lay.setContentsMargins(6, 0, 2, 0)
        right_lay.setSpacing(6)

        self.preview_widget = SlideBlueprintPreview()
        right_lay.addWidget(self.preview_widget)

        form = QFormLayout()
        form.setSpacing(6)
        form.setLabelAlignment(Qt.AlignmentFlag.AlignRight)

        self.kind_combo = QComboBox()
        for k in SLIDE_KINDS:
            self.kind_combo.addItem(f"{_KIND_LABELS.get(k, k)} ({k})", k)
        self.kind_combo.currentIndexChanged.connect(self._on_slide_field_changed)
        form.addRow("Макет:", self.kind_combo)

        self.title_edit = QLineEdit()
        self.title_edit.textChanged.connect(self._on_slide_field_changed)
        form.addRow("Заголовок:", self.title_edit)

        self.subtitle_edit = QLineEdit()
        self.subtitle_edit.textChanged.connect(self._on_slide_field_changed)
        self.lbl_subtitle = QLabel("Подзаголовок:")
        form.addRow(self.lbl_subtitle, self.subtitle_edit)

        self.goal_edit = QPlainTextEdit()
        self.goal_edit.setFixedHeight(54)
        self.goal_edit.textChanged.connect(self._on_slide_field_changed)
        self.lbl_goal = QLabel("Цель работы:")
        form.addRow(self.lbl_goal, self.goal_edit)

        self.tasks_edit = QPlainTextEdit()
        self.tasks_edit.setFixedHeight(78)
        self.tasks_edit.setPlaceholderText("По одной задаче на строку…")
        self.tasks_edit.textChanged.connect(self._on_slide_field_changed)
        self.lbl_tasks = QLabel("Задачи:")
        form.addRow(self.lbl_tasks, self.tasks_edit)

        self.left_heading_edit = QLineEdit()
        self.left_heading_edit.textChanged.connect(self._on_slide_field_changed)
        self.lbl_left_heading = QLabel("Заголовок лев.:")
        form.addRow(self.lbl_left_heading, self.left_heading_edit)

        self.bullets_edit = QPlainTextEdit()
        self.bullets_edit.setFixedHeight(86)
        self.bullets_edit.setPlaceholderText("По одному пункту на строку…")
        self.bullets_edit.textChanged.connect(self._on_slide_field_changed)
        self.lbl_bullets = QLabel("Тезисы:")
        form.addRow(self.lbl_bullets, self.bullets_edit)

        self.right_heading_edit = QLineEdit()
        self.right_heading_edit.textChanged.connect(self._on_slide_field_changed)
        self.lbl_right_heading = QLabel("Заголовок прав.:")
        form.addRow(self.lbl_right_heading, self.right_heading_edit)

        self.right_bullets_edit = QPlainTextEdit()
        self.right_bullets_edit.setFixedHeight(78)
        self.right_bullets_edit.setPlaceholderText("Пункты правой колонки (по строке)…")
        self.right_bullets_edit.textChanged.connect(self._on_slide_field_changed)
        self.lbl_right_bullets = QLabel("Колонка 2:")
        form.addRow(self.lbl_right_bullets, self.right_bullets_edit)

        self.table_caption_edit = QLineEdit()
        self.table_caption_edit.textChanged.connect(self._on_slide_field_changed)
        self.lbl_table_caption = QLabel("Подпись табл.:")
        form.addRow(self.lbl_table_caption, self.table_caption_edit)

        self.table_headers_edit = QLineEdit()
        self.table_headers_edit.setPlaceholderText("Столбец 1 | Столбец 2 | Столбец 3")
        self.table_headers_edit.textChanged.connect(self._on_slide_field_changed)
        self.lbl_table_headers = QLabel("Заголовки табл.:")
        form.addRow(self.lbl_table_headers, self.table_headers_edit)

        self.table_rows_edit = QPlainTextEdit()
        self.table_rows_edit.setFixedHeight(88)
        self.table_rows_edit.setPlaceholderText("Знач. 1 | Знач. 2 | Знач. 3 (по строке)")
        self.table_rows_edit.textChanged.connect(self._on_slide_field_changed)
        self.lbl_table_rows = QLabel("Строки табл.:")
        form.addRow(self.lbl_table_rows, self.table_rows_edit)

        # Выбор изображения
        img_row = QHBoxLayout()
        img_row.setSpacing(4)
        self.image_path_edit = QLineEdit()
        self.image_path_edit.setPlaceholderText("Путь к PNG/JPG…")
        self.image_path_edit.textChanged.connect(self._on_slide_field_changed)
        self.image_browse_btn = QPushButton("Файл…")
        self.image_browse_btn.clicked.connect(self._on_browse_image)
        self.image_asset_combo = QComboBox()
        self.image_asset_combo.addItem("Из вложений…", "")
        for sid, paths in self._assets.items():
            for p in paths:
                if p and Path(p).suffix.lower() in {".png", ".jpg", ".jpeg", ".webp", ".bmp"}:
                    self.image_asset_combo.addItem(f"{sid}: {Path(p).name}", p)
        self.image_asset_combo.currentIndexChanged.connect(self._on_pick_asset_image)
        img_row.addWidget(self.image_path_edit, 1)
        img_row.addWidget(self.image_asset_combo)
        img_row.addWidget(self.image_browse_btn)
        self.img_row_widget = QWidget()
        self.img_row_widget.setLayout(img_row)
        self.lbl_image_path = QLabel("Изображение:")
        form.addRow(self.lbl_image_path, self.img_row_widget)

        self.image_caption_edit = QLineEdit()
        self.image_caption_edit.textChanged.connect(self._on_slide_field_changed)
        self.lbl_image_caption = QLabel("Подпись рис.:")
        form.addRow(self.lbl_image_caption, self.image_caption_edit)

        self.slide_round_check = QCheckBox("Скруглять верхний левый угол на этом слайде")
        self.slide_round_check.stateChanged.connect(self._on_slide_field_changed)
        self.lbl_slide_round = QLabel("")
        form.addRow(self.lbl_slide_round, self.slide_round_check)

        self.contacts_edit = QPlainTextEdit()
        self.contacts_edit.setFixedHeight(74)
        self.contacts_edit.setPlaceholderText("ФИО, группа\nИнститут\nГород, год")
        self.contacts_edit.textChanged.connect(self._on_slide_field_changed)
        self.lbl_contacts = QLabel("Контакты:")
        form.addRow(self.lbl_contacts, self.contacts_edit)

        self.speaker_notes_edit = QPlainTextEdit()
        self.speaker_notes_edit.setFixedHeight(76)
        self.speaker_notes_edit.setPlaceholderText("Текст выступления для этого слайда (попадёт в Заметки докладчика .pptx)…")
        self.speaker_notes_edit.textChanged.connect(self._on_slide_field_changed)
        form.addRow("Заметки (Notes):", self.speaker_notes_edit)

        right_lay.addLayout(form)
        right_lay.addStretch(1)
        right_scroll.setWidget(right_widget)

        splitter.addWidget(left)
        splitter.addWidget(right_scroll)
        splitter.setSizes([310, 620])
        layout.addWidget(splitter)
        return page

    def _build_defense_tab(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(8, 8, 8, 8)
        layout.setSpacing(8)

        # Панель параметров
        ctrl_row = QHBoxLayout()
        ctrl_row.setSpacing(8)
        ctrl_row.addWidget(QLabel("Длительность речи:"))
        self.duration_combo = QComboBox()
        for mins in ALLOWED_DURATIONS:
            self.duration_combo.addItem(f"{mins} мин", mins)
        self.duration_combo.setCurrentIndex(1)  # 5 мин
        ctrl_row.addWidget(self.duration_combo)

        ctrl_row.addWidget(QLabel("Вопросов комиссии:"))
        self.questions_spin = QSpinBox()
        self.questions_spin.setRange(MIN_QUESTIONS, MAX_QUESTIONS)
        self.questions_spin.setValue(DEFAULT_QUESTION_COUNT)
        ctrl_row.addWidget(self.questions_spin)
        ctrl_row.addStretch(1)
        layout.addLayout(ctrl_row)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(6)
        self.gen_prompt_btn = QPushButton("Сгенерировать промт (офлайн)")
        self.gen_prompt_btn.clicked.connect(self.generate_defense_prompt)
        self.copy_prompt_btn = QPushButton("Скопировать промт")
        self.copy_prompt_btn.clicked.connect(self.copy_defense_prompt)
        self.gen_ai_btn = QPushButton("Сгенерировать через ИИ (BYOK)")
        self.gen_ai_btn.clicked.connect(self._on_generate_defense_via_ai)
        self.offline_draft_btn = QPushButton("Черновик без ИИ")
        self.offline_draft_btn.clicked.connect(self.generate_offline_defense_draft)
        for b in (
            self.gen_prompt_btn,
            self.copy_prompt_btn,
            self.gen_ai_btn,
            self.offline_draft_btn,
        ):
            btn_row.addWidget(b)
        btn_row.addStretch(1)
        layout.addLayout(btn_row)

        splitter = QSplitter(Qt.Orientation.Vertical)

        prompt_box = QWidget()
        pb_lay = QVBoxLayout(prompt_box)
        pb_lay.setContentsMargins(0, 0, 0, 0)
        pb_lay.setSpacing(3)
        pb_lay.addWidget(QLabel("Промт для внешнего чата (100% офлайн):"))
        self.defense_prompt_edit = QPlainTextEdit()
        self.defense_prompt_edit.setPlaceholderText("Нажмите «Сгенерировать промт (офлайн)»…")
        pb_lay.addWidget(self.defense_prompt_edit)

        resp_box = QWidget()
        rb_lay = QVBoxLayout(resp_box)
        rb_lay.setContentsMargins(0, 0, 0, 0)
        rb_lay.setSpacing(3)
        rb_lay.addWidget(QLabel("Речь по слайдам и вопросы комиссии (вставьте ответ ИИ или нажмите «Черновик без ИИ»):"))
        self.defense_response_edit = QPlainTextEdit()
        self.defense_response_edit.setPlaceholderText(
            "[Слайд 1] (0:00–0:25) Здравствуйте, уважаемая комиссия…\n\n"
            "БЛОК 2. ВОПРОСЫ КОМИССИИ И ОТВЕТЫ\n1. Вопрос: …\n   Ответ: …"
        )
        rb_lay.addWidget(self.defense_response_edit)

        splitter.addWidget(prompt_box)
        splitter.addWidget(resp_box)
        splitter.setSizes([180, 260])
        layout.addWidget(splitter, 1)

        apply_row = QHBoxLayout()
        apply_row.setSpacing(8)
        self.apply_notes_btn = QPushButton("Разобрать и разнести речь в заметки слайдов")
        self.apply_notes_btn.setProperty("variant", "primary")
        self.apply_notes_btn.clicked.connect(self.apply_defense_response_to_notes)
        self.export_defense_md_btn = QPushButton("Экспорт речи и вопросов (.md)")
        self.export_defense_md_btn.clicked.connect(self._on_export_defense_md)
        apply_row.addWidget(self.apply_notes_btn)
        apply_row.addWidget(self.export_defense_md_btn)
        apply_row.addStretch(1)
        layout.addLayout(apply_row)
        return page

    # ------------------------------------------------------------------
    # Тема и состояние
    # ------------------------------------------------------------------

    def apply_theme(self, theme_name: str | None = None) -> None:
        colors = theme_colors(theme_name)
        set_badge_style(self.status_badge, self.status_badge.property("badge") or "neutral")
        self.preview_widget.set_theme(theme_name)
        self.update()
        _ = colors  # цвета применяются через QSS темы + SlideBlueprintPreview

    def _set_status(self, status: str, text: str) -> None:
        valid = status if status in ("ok", "warning", "error", "neutral") else "neutral"
        set_badge_style(self.status_badge, valid, text)

    def current_spec(self) -> PresentationSpec:
        return self._spec

    def last_pptx_path(self) -> Path | None:
        return self._last_pptx_path

    def open_tab(self, index: int) -> None:
        if 0 <= index < self.tabs.count():
            self.tabs.setCurrentIndex(index)

    # ------------------------------------------------------------------
    # Синхронизация конфигурации и списка слайдов
    # ------------------------------------------------------------------

    def _sync_config_widgets(self) -> None:
        self._loading_config = True
        try:
            cfg = self._spec.config
            idx = self.institute_combo.findData(cfg.institute_code)
            self.institute_combo.setCurrentIndex(idx if idx >= 0 else 0)
            idx = self.lang_combo.findData(cfg.language)
            self.lang_combo.setCurrentIndex(idx if idx >= 0 else 0)
            idx = self.font_combo.findData(cfg.font_family)
            self.font_combo.setCurrentIndex(idx if idx >= 0 else 0)
            theme_key = "blue" if cfg.title_theme == "blue" else "white"
            idx = self.cover_combo.findData(theme_key)
            self.cover_combo.setCurrentIndex(idx if idx >= 0 else 0)
            self.round_corner_check.setChecked(bool(cfg.round_image_corner))
        finally:
            self._loading_config = False

    def _on_config_changed(self) -> None:
        if self._loading_config:
            return
        cfg = self._spec.config
        cfg.institute_code = str(self.institute_combo.currentData() or "")
        cfg.language = str(self.lang_combo.currentData() or "ru")
        cfg.font_family = str(self.font_combo.currentData() or "Arial")
        cfg.title_theme = str(self.cover_combo.currentData() or "white")
        cfg.round_image_corner = self.round_corner_check.isChecked()
        self.preview_widget.set_data(self._current_slide(), cfg)
        self._set_status("neutral", f"Слайдов: {len(self._spec.slides)} | Шрифт: {cfg.font_family}")

    def _current_slide_index(self) -> int:
        return self.slides_list.currentRow()

    def _current_slide(self) -> SlideSpec | None:
        idx = self._current_slide_index()
        if 0 <= idx < len(self._spec.slides):
            return self._spec.slides[idx]
        return None

    def _format_list_label(self, idx: int, slide: SlideSpec) -> str:
        t = (slide.title or self._spec.config.title or "Без заголовка").strip()
        if len(t) > 36:
            t = t[:35] + "…"
        return f"{idx + 1:02d} | {slide.kind} | {t}"

    def _rebuild_slides_list(self, select_index: int = 0) -> None:
        self.slides_list.blockSignals(True)
        self.slides_list.clear()
        for i, sl in enumerate(self._spec.slides):
            self.slides_list.addItem(QListWidgetItem(self._format_list_label(i, sl)))
        self.slides_list.blockSignals(False)
        if self._spec.slides:
            eff = max(0, min(select_index, len(self._spec.slides) - 1))
            self.slides_list.setCurrentRow(eff)
            self._load_slide_into_editor(self._spec.slides[eff])
        else:
            self._load_slide_into_editor(None)
        self._set_status("ok", f"Слайдов: {len(self._spec.slides)}")

    def _update_field_visibility(self, kind: str) -> None:
        def _set_vis(label: QWidget, field: QWidget, vis: bool) -> None:
            label.setVisible(vis)
            field.setVisible(vis)

        _set_vis(self.lbl_subtitle, self.subtitle_edit, kind in ("title", "text_1col", "section", "closing", "diagram"))
        _set_vis(self.lbl_goal, self.goal_edit, kind == "goal_tasks")
        _set_vis(self.lbl_tasks, self.tasks_edit, kind == "goal_tasks")
        _set_vis(self.lbl_left_heading, self.left_heading_edit, kind == "text_2col")
        _set_vis(self.lbl_bullets, self.bullets_edit, kind in ("text_1col", "text_2col", "figure"))
        _set_vis(self.lbl_right_heading, self.right_heading_edit, kind in ("text_2col", "figure"))
        _set_vis(self.lbl_right_bullets, self.right_bullets_edit, kind == "text_2col")
        _set_vis(self.lbl_table_caption, self.table_caption_edit, kind == "table")
        _set_vis(self.lbl_table_headers, self.table_headers_edit, kind == "table")
        _set_vis(self.lbl_table_rows, self.table_rows_edit, kind == "table")
        _set_vis(self.lbl_image_path, self.img_row_widget, kind in ("figure", "diagram"))
        _set_vis(self.lbl_image_caption, self.image_caption_edit, kind in ("figure", "diagram"))
        _set_vis(self.lbl_slide_round, self.slide_round_check, kind in ("figure", "diagram"))
        _set_vis(self.lbl_contacts, self.contacts_edit, kind == "closing")

    def _load_slide_into_editor(self, slide: SlideSpec | None) -> None:
        self._loading_slide = True
        try:
            if slide is None:
                self.preview_widget.set_data(None, self._spec.config)
                return
            k_idx = self.kind_combo.findData(slide.kind)
            self.kind_combo.setCurrentIndex(k_idx if k_idx >= 0 else 0)
            self.title_edit.setText(slide.title)
            self.subtitle_edit.setText(slide.subtitle)
            self.goal_edit.setPlainText(slide.goal_text)
            self.tasks_edit.setPlainText("\n".join(slide.tasks))
            self.left_heading_edit.setText(slide.left_heading)
            self.bullets_edit.setPlainText("\n".join(slide.bullets))
            self.right_heading_edit.setText(slide.right_heading)
            self.right_bullets_edit.setPlainText("\n".join(slide.right_bullets))
            self.table_caption_edit.setText(slide.table_caption)
            self.table_headers_edit.setText(" | ".join(slide.table_headers))
            self.table_rows_edit.setPlainText(
                "\n".join(" | ".join(r) for r in slide.table_rows)
            )
            self.image_path_edit.setText(slide.image_path)
            self.image_caption_edit.setText(slide.image_caption)
            eff_round = (
                slide.round_top_left
                if slide.round_top_left is not None
                else (self._spec.config.round_image_corner and slide.kind == "figure")
            )
            self.slide_round_check.setChecked(bool(eff_round))
            self.contacts_edit.setPlainText("\n".join(slide.contacts))
            self.speaker_notes_edit.setPlainText(slide.speaker_notes)
            self._update_field_visibility(slide.kind)
            self.preview_widget.set_data(slide, self._spec.config)
        finally:
            self._loading_slide = False

    def _on_slide_selected(self, row: int) -> None:
        if 0 <= row < len(self._spec.slides):
            self._load_slide_into_editor(self._spec.slides[row])

    def _on_slide_field_changed(self) -> None:
        if self._loading_slide:
            return
        slide = self._current_slide()
        if slide is None:
            return
        old_kind = slide.kind
        new_kind = str(self.kind_combo.currentData() or slide.kind)
        slide.kind = new_kind
        slide.title = self.title_edit.text()
        slide.subtitle = self.subtitle_edit.text()
        slide.goal_text = self.goal_edit.toPlainText().strip()
        slide.tasks = [ln.strip() for ln in self.tasks_edit.toPlainText().splitlines() if ln.strip()]
        slide.left_heading = self.left_heading_edit.text()
        slide.bullets = [ln.strip() for ln in self.bullets_edit.toPlainText().splitlines() if ln.strip()]
        slide.right_heading = self.right_heading_edit.text()
        slide.right_bullets = [ln.strip() for ln in self.right_bullets_edit.toPlainText().splitlines() if ln.strip()]
        slide.table_caption = self.table_caption_edit.text()
        hdr_raw = self.table_headers_edit.text().strip()
        slide.table_headers = [c.strip() for c in hdr_raw.split("|")] if hdr_raw else []
        rows: list[list[str]] = []
        for ln in self.table_rows_edit.toPlainText().splitlines():
            if ln.strip():
                rows.append([c.strip() for c in ln.split("|")])
        slide.table_rows = rows
        slide.image_path = self.image_path_edit.text().strip()
        slide.image_caption = self.image_caption_edit.text()
        if new_kind in ("figure", "diagram"):
            slide.round_top_left = self.slide_round_check.isChecked()
        slide.contacts = [ln.strip() for ln in self.contacts_edit.toPlainText().splitlines() if ln.strip()]
        slide.speaker_notes = self.speaker_notes_edit.toPlainText()

        if old_kind != new_kind:
            self._update_field_visibility(new_kind)
        row = self._current_slide_index()
        item = self.slides_list.item(row)
        if item is not None:
            item.setText(self._format_list_label(row, slide))
        self.preview_widget.set_data(slide, self._spec.config)

    # ------------------------------------------------------------------
    # Операции над списком слайдов
    # ------------------------------------------------------------------

    def select_slide(self, index: int) -> None:
        if 0 <= index < len(self._spec.slides):
            self.slides_list.setCurrentRow(index)

    def set_slide_kind(self, kind: str) -> None:
        idx = self.kind_combo.findData(kind)
        if idx >= 0:
            self.kind_combo.setCurrentIndex(idx)

    def add_slide(self) -> None:
        insert_at = max(0, self._current_slide_index() + 1)
        new_slide = SlideSpec(kind="text_1col", title="Новый слайд", bullets=["Тезис 1"])
        self._spec.slides.insert(insert_at, new_slide)
        self._rebuild_slides_list(select_index=insert_at)

    def delete_current_slide(self) -> None:
        if len(self._spec.slides) <= 1:
            self._set_status("warning", "В презентации должен оставаться хотя бы один слайд")
            return
        idx = self._current_slide_index()
        if 0 <= idx < len(self._spec.slides):
            self._spec.slides.pop(idx)
            self._rebuild_slides_list(select_index=min(idx, len(self._spec.slides) - 1))

    def move_current_slide(self, delta: int) -> None:
        idx = self._current_slide_index()
        target = idx + delta
        if 0 <= idx < len(self._spec.slides) and 0 <= target < len(self._spec.slides):
            self._spec.slides[idx], self._spec.slides[target] = (
                self._spec.slides[target],
                self._spec.slides[idx],
            )
            self._rebuild_slides_list(select_index=target)

    def duplicate_current_slide(self) -> None:
        idx = self._current_slide_index()
        if 0 <= idx < len(self._spec.slides):
            clone = SlideSpec.from_dict(self._spec.slides[idx].to_dict())
            self._spec.slides.insert(idx + 1, clone)
            self._rebuild_slides_list(select_index=idx + 1)

    def extract_from_report(self) -> PresentationSpec:
        cfg = self._spec.config
        self._spec = extract_presentation_from_markdown(
            self._markdown,
            title_data=self._title_data,
            extra_meta=self._extra_meta,
            doc_type=self._doc_type,
            assets=self._assets,
            base_dir=self._base_dir,
            language=cfg.language,
            font_family=cfg.font_family,
            title_theme=cfg.title_theme,
            round_image_corner=cfg.round_image_corner,
            institute_code=cfg.institute_code,
        )
        self._sync_config_widgets()
        self._rebuild_slides_list(select_index=0)
        self._set_status("ok", f"Собрано слайдов из отчёта: {len(self._spec.slides)}")
        return self._spec

    def _on_browse_image(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Выберите изображение для слайда",
            str(self._default_dir),
            "Изображения (*.png *.jpg *.jpeg *.webp *.bmp)",
        )
        if path:
            self.image_path_edit.setText(path)

    def _on_pick_asset_image(self, index: int) -> None:
        if index <= 0:
            return
        path = str(self.image_asset_combo.itemData(index) or "")
        if path:
            self.image_path_edit.setText(path)
        self.image_asset_combo.setCurrentIndex(0)

    # ------------------------------------------------------------------
    # Подготовка к защите (N1)
    # ------------------------------------------------------------------

    def generate_defense_prompt(self) -> str:
        dur = int(self.duration_combo.currentData() or DEFAULT_DURATION_MIN)
        qcount = int(self.questions_spin.value())
        prompt = build_defense_prep_prompt(
            self._markdown,
            title_data=self._title_data,
            extra_meta=self._extra_meta,
            spec=self._spec,
            doc_type=self._doc_type,
            duration_min=dur,
            question_count=qcount,
        )
        self.defense_prompt_edit.setPlainText(prompt)
        self._set_status("ok", f"Промт сформирован ({dur} мин, {qcount} вопросов)")
        return prompt

    def copy_defense_prompt(self) -> None:
        text = self.defense_prompt_edit.toPlainText().strip()
        if not text:
            text = self.generate_defense_prompt()
        cb = QApplication.clipboard()
        if cb is not None:
            cb.setText(text)
        self._set_status("ok", "Промт скопирован в буфер обмена")

    def generate_offline_defense_draft(self) -> DefensePrepResult:
        dur = int(self.duration_combo.currentData() or DEFAULT_DURATION_MIN)
        qcount = int(self.questions_spin.value())
        res = build_offline_defense_draft(
            self._spec,
            title_data=self._title_data,
            duration_min=dur,
            question_count=qcount,
        )
        self._last_defense_result = res
        self.defense_response_edit.setPlainText(res.raw_text)
        self._set_status(
            "ok",
            f"Черновик без ИИ готов: речь ({len(res.speech_by_slide)} сл.), вопросов: {len(res.qa_list)}",
        )
        return res

    def _on_generate_defense_via_ai(self) -> None:
        if self._ai_worker is not None and self._ai_worker.isRunning():
            return
        prompt = self.defense_prompt_edit.toPlainText().strip() or self.generate_defense_prompt()
        cfg = AIConfigStore().load()
        if not cfg.is_ready():
            self._set_status(
                "warning",
                "BYOK API не настроен — сформирован офлайн-промт (можно скопировать во внешний чат).",
            )
            return

        self.gen_ai_btn.setEnabled(False)
        self._set_status("neutral", "Запрос к ИИ для подготовки речи и вопросов…")
        worker = _DefensePrepAIWorker(cfg, prompt, parent=self)
        worker.finished_ok.connect(self._on_ai_defense_ok)
        worker.failed.connect(self._on_ai_defense_failed)
        worker.finished.connect(worker.deleteLater)
        self._ai_worker = worker
        worker.start()

    def _on_ai_defense_ok(self, res: DefensePrepResult) -> None:
        self._ai_worker = None
        self.gen_ai_btn.setEnabled(True)
        self._last_defense_result = res
        self.defense_response_edit.setPlainText(res.raw_text)
        self._set_status(
            "ok",
            f"Ответ ИИ получен: слайдов с речью — {len(res.speech_by_slide)}, вопросов — {len(res.qa_list)}",
        )

    def _on_ai_defense_failed(self, err: str) -> None:
        self._ai_worker = None
        self.gen_ai_btn.setEnabled(True)
        self._set_status("warning", f"ИИ недоступен ({err[:80]}). Используйте офлайн-промт или черновик.")

    def apply_defense_response_to_notes(self) -> int:
        raw = self.defense_response_edit.toPlainText().strip()
        if not raw:
            self._set_status("warning", "Сначала вставьте ответ ИИ или создайте черновик без ИИ")
            return 0
        parsed = parse_defense_prep_response(raw)
        self._last_defense_result = parsed
        updated = apply_speech_to_speaker_notes(self._spec, parsed.speech_by_slide)
        cur = self._current_slide()
        if cur is not None:
            self._load_slide_into_editor(cur)
        if updated > 0:
            self._set_status(
                "ok",
                f"Обновлено заметок: {updated} слайдов | Вопросов: {len(parsed.qa_list)}",
            )
        else:
            self._set_status(
                "warning",
                "Не найдены маркеры [Слайд N] в тексте ответа",
            )
        return updated

    def _on_export_defense_md(self) -> None:
        raw = self.defense_response_edit.toPlainText().strip()
        if not raw:
            self._set_status("warning", "Нет текста речи и вопросов для экспорта")
            return
        parsed = parse_defense_prep_response(raw)
        md_text = format_defense_prep_markdown(parsed, self._spec, self._title_data)
        default_name = suggest_presentation_filename(self._title_data, extension=".md").replace(
            "_Презентация", "_Подготовка_к_защите"
        )
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            "Экспорт речи и вопросов (.md)",
            str(self._default_dir / default_name),
            "Markdown (*.md)",
        )
        if not out_path:
            return
        try:
            Path(out_path).write_text(md_text, encoding="utf-8")
            self._set_status("ok", f"Сохранено: {Path(out_path).name}")
        except OSError as exc:
            self._set_status("error", f"Ошибка сохранения: {exc}")

    # ------------------------------------------------------------------
    # Сохранение плана и экспорт .pptx
    # ------------------------------------------------------------------

    def save_plan_to_project(self) -> dict[str, Any]:
        payload = self._spec.to_dict()
        if self._on_save_plan is not None:
            self._on_save_plan(payload)
        self._set_status("ok", f"План презентации сохранён в проект ({len(self._spec.slides)} сл.)")
        return payload

    def load_from_slide_markdown(self, md_override: str | None = None) -> PresentationSpec:
        text = self._markdown if md_override is None else md_override
        cfg = self._spec.config
        self._spec = parse_presentation_markdown(
            text,
            config=cfg,
            assets=self._assets,
            base_dir=self._base_dir,
            title_data=self._title_data,
        )
        self._sync_config_widgets()
        self._rebuild_slides_list(select_index=0)
        self._set_status("ok", f"Загружено слайдов из Markdown: {len(self._spec.slides)}")
        return self._spec

    def _open_local_path(self, target: Path) -> None:
        if not target.exists():
            self._set_status("error", f"Путь не найден: {target.name}")
            return
        if sys.platform == "win32" and hasattr(os, "startfile"):
            try:
                os.startfile(str(target))  # type: ignore[attr-defined]
                return
            except OSError:
                pass
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(target)))

    def _on_open_pptx_clicked(self) -> None:
        if self._last_pptx_path is not None:
            self._open_local_path(self._last_pptx_path)

    def _on_open_folder_clicked(self) -> None:
        if self._last_pptx_path is not None:
            self._open_local_path(self._last_pptx_path.parent)

    def export_pptx_to(self, output_path: Path | str) -> Path:
        saved = build_presentation(self._spec, output_path, base_dir=self._base_dir)
        self._last_pptx_path = saved
        if hasattr(self, "open_pptx_btn"):
            self.open_pptx_btn.setEnabled(True)
        if hasattr(self, "open_folder_btn"):
            self.open_folder_btn.setEnabled(True)
        if self._on_save_plan is not None:
            self._on_save_plan(self._spec.to_dict())
        if self._on_pptx_exported is not None:
            self._on_pptx_exported(saved)
        self._set_status("ok", f"Презентация сохранена: {saved.name}")
        return saved

    def _on_export_pptx_clicked(self) -> None:
        suggested = suggest_presentation_filename(self._title_data)
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            "Экспорт презентации ГУАП (.pptx)",
            str(self._default_dir / suggested),
            "PowerPoint (*.pptx)",
        )
        if not out_path:
            return
        try:
            self.export_pptx_to(out_path)
        except (PresentationBuildError, OSError, ValueError) as exc:
            self._set_status("error", f"Ошибка сборки .pptx: {exc}")
            QMessageBox.warning(self, "Экспорт презентации", str(exc))

    def closeEvent(self, event) -> None:  # noqa: N802
        if self._ai_worker is not None and self._ai_worker.isRunning():
            self._ai_worker.wait(500)
        super().closeEvent(event)
