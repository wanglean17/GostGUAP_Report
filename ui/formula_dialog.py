"""Визуальный конструктор LaTeX-формул с живым офлайн-превью через matplotlib (N3)."""

from __future__ import annotations

import io
import re

from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure
from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QPixmap
from PySide6.QtWidgets import (
    QButtonGroup,
    QDialog,
    QDialogButtonBox,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QRadioButton,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from ui.theme import set_badge_style, theme_colors

_PALETTE_GROUPS: list[tuple[str, list[tuple[str, str]]]] = [
    (
        "Дроби и корни",
        [
            ("a / b", r"\frac{a}{b}"),
            ("xⁿ", r"x^{n}"),
            ("xᵢ", r"x_{i}"),
            ("xᵢⁿ", r"x_{i}^{n}"),
            ("√x", r"\sqrt{x}"),
            ("ⁿ√x", r"\sqrt[n]{x}"),
            ("( ... )", r"\left( \right)"),
            ("|x|", r"|x|"),
        ],
    ),
    (
        "Суммы и матрицы",
        [
            ("Σ", r"\sum_{i=1}^{n} x_i"),
            ("Π", r"\prod_{i=1}^{n} x_i"),
            ("∫", r"\int_{a}^{b} f(x)\,dx"),
            ("lim", r"\lim_{n \to \infty} a_n"),
            ("матрица 2×2", r"\begin{pmatrix} a & b \\ c & d \end{pmatrix}"),
            ("vec", r"\vec{v}"),
            ("bar", r"\bar{x}"),
            ("hat", r"\hat{y}"),
        ],
    ),
    (
        "Греческие",
        [
            ("α", r"\alpha"),
            ("β", r"\beta"),
            ("γ", r"\gamma"),
            ("δ", r"\delta"),
            ("ε", r"\varepsilon"),
            ("θ", r"\theta"),
            ("λ", r"\lambda"),
            ("μ", r"\mu"),
            ("π", r"\pi"),
            ("ρ", r"\rho"),
            ("σ", r"\sigma"),
            ("φ", r"\varphi"),
            ("ω", r"\omega"),
            ("Δ", r"\Delta"),
            ("Σ", r"\Sigma"),
            ("Ω", r"\Omega"),
        ],
    ),
    (
        "Операторы",
        [
            ("≤", r"\le"),
            ("≥", r"\ge"),
            ("≠", r"\ne"),
            ("≈", r"\approx"),
            ("≡", r"\equiv"),
            ("±", r"\pm"),
            ("×", r"\times"),
            ("·", r"\cdot"),
            ("÷", r"\div"),
            ("∞", r"\infty"),
            ("→", r"\to"),
            ("⇒", r"\Rightarrow"),
            ("∈", r"\in"),
            ("∉", r"\notin"),
            ("∀", r"\forall"),
            ("∃", r"\exists"),
        ],
    ),
]


def render_formula_png_bytes(
    latex: str,
    *,
    fg_color: str = "#111827",
    bg_color: str = "#FFFFFF",
    fontsize: int = 16,
    dpi: int = 140,
) -> bytes:
    """Отрендерить LaTeX mathtext в PNG-байты через matplotlib (``backend_agg``)."""
    expr = (latex or "").strip()
    if not expr:
        raise ValueError("Введите формулу LaTeX.")
    # Если пользователь обернул формулу в $...$ или $$...$$ — аккуратно снимаем внешние знаки.
    if expr.startswith("$$") and expr.endswith("$$") and len(expr) > 4:
        expr = expr[2:-2].strip()
    elif expr.startswith("$") and expr.endswith("$") and len(expr) > 2:
        expr = expr[1:-1].strip()

    fig = Figure(figsize=(4.6, 1.1), dpi=dpi)
    FigureCanvasAgg(fig)
    fig.patch.set_facecolor(bg_color)
    ax = fig.add_axes([0.0, 0.0, 1.0, 1.0])
    ax.set_facecolor(bg_color)
    ax.axis("off")
    ax.text(0.5, 0.5, f"${expr}$", ha="center", va="center", fontsize=fontsize, color=fg_color)

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, facecolor=bg_color, bbox_inches="tight", pad_inches=0.14)
    return buf.getvalue()


class FormulaDialog(QDialog):
    """Диалог визуального конструирования и вставки LaTeX-формулы."""

    def __init__(self, initial_latex: str = "", parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Конструктор формул (LaTeX)")
        self.resize(620, 480)
        self.setMinimumSize(500, 400)

        self._preview_timer = QTimer(self)
        self._preview_timer.setSingleShot(True)
        self._preview_timer.setInterval(200)
        self._preview_timer.timeout.connect(self._render_preview)

        self._build_ui()
        if initial_latex:
            self.latex_edit.setPlainText(initial_latex)
        self._render_preview()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(14, 14, 14, 14)
        root.setSpacing(10)

        # Палитра шаблонов по вкладкам
        self.palette_tabs = QTabWidget()
        for group_name, items in _PALETTE_GROUPS:
            tab = QWidget()
            grid = QGridLayout(tab)
            grid.setContentsMargins(8, 8, 8, 8)
            grid.setSpacing(6)
            cols = 4 if len(items) <= 8 else 8
            for idx, (label, snippet) in enumerate(items):
                btn = QPushButton(label)
                btn.setToolTip(snippet)
                btn.setMinimumHeight(30)
                btn.clicked.connect(lambda _c=False, s=snippet: self.insert_snippet(s))
                grid.addWidget(btn, idx // cols, idx % cols)
            grid.setRowStretch((len(items) + cols - 1) // cols, 1)
            self.palette_tabs.addTab(tab, group_name)
        root.addWidget(self.palette_tabs)

        # Поле LaTeX
        lbl = QLabel("Выражение LaTeX:")
        lbl.setObjectName("SectionHint")
        root.addWidget(lbl)

        self.latex_edit = QPlainTextEdit()
        self.latex_edit.setPlaceholderText(r"Например: \frac{a + b}{c} = \sqrt{x^2 + y^2}")
        self.latex_edit.setMaximumHeight(92)
        self.latex_edit.textChanged.connect(self._schedule_preview)
        root.addWidget(self.latex_edit)

        # Режим вставки и метка {#eq_...}
        opts_row = QHBoxLayout()
        opts_row.setSpacing(12)
        self.mode_group = QButtonGroup(self)
        self.inline_radio = QRadioButton("В строке ($...$)")
        self.block_radio = QRadioButton("Выносная ($$...$$)")
        self.block_radio.setChecked(True)
        self.mode_group.addButton(self.inline_radio)
        self.mode_group.addButton(self.block_radio)
        self.inline_radio.toggled.connect(self._sync_anchor_enabled)

        opts_row.addWidget(self.inline_radio)
        opts_row.addWidget(self.block_radio)
        opts_row.addSpacing(12)

        anchor_lbl = QLabel("Метка {#id}:")
        anchor_lbl.setObjectName("MutedLabel")
        self.anchor_edit = QLineEdit()
        self.anchor_edit.setPlaceholderText("eq_main (необязательно)")
        self.anchor_edit.setMaximumWidth(200)
        opts_row.addWidget(anchor_lbl)
        opts_row.addWidget(self.anchor_edit)
        opts_row.addStretch(1)
        root.addLayout(opts_row)

        # Живое превью
        preview_header = QHBoxLayout()
        p_lbl = QLabel("Предпросмотр (matplotlib mathtext):")
        p_lbl.setObjectName("SectionHint")
        self.status_badge = QLabel("Ожидание ввода")
        set_badge_style(self.status_badge, "neutral")
        preview_header.addWidget(p_lbl)
        preview_header.addStretch(1)
        preview_header.addWidget(self.status_badge)
        root.addLayout(preview_header)

        self.preview_label = QLabel("Введите формулу выше для предпросмотра")
        self.preview_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.preview_label.setMinimumHeight(96)
        self._apply_preview_frame_style()
        root.addWidget(self.preview_label, 1)

        # Кнопки
        buttons = QDialogButtonBox()
        self.insert_btn = buttons.addButton("Вставить в редактор", QDialogButtonBox.ButtonRole.AcceptRole)
        self.insert_btn.setProperty("variant", "primary")
        self.cancel_btn = buttons.addButton("Отмена", QDialogButtonBox.ButtonRole.RejectRole)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    def _apply_preview_frame_style(self) -> None:
        colors = theme_colors()
        self.preview_label.setStyleSheet(
            f"background-color: {colors['bg_input']};"
            f"border: 1px solid {colors['preview_border']};"
            f"border-radius: 6px;"
            f"color: {colors['text_muted']};"
            f"padding: 8px;"
        )

    def refresh_theme(self) -> None:
        self._apply_preview_frame_style()
        self._render_preview()

    def _sync_anchor_enabled(self) -> None:
        self.anchor_edit.setEnabled(self.block_radio.isChecked())

    def insert_snippet(self, snippet: str) -> None:
        cursor = self.latex_edit.textCursor()
        cursor.insertText(snippet)
        self.latex_edit.setTextCursor(cursor)
        self.latex_edit.setFocus()

    def _schedule_preview(self) -> None:
        self._preview_timer.start()

    def _render_preview(self) -> None:
        latex = self.latex_edit.toPlainText().strip()
        if not latex:
            self.preview_label.clear()
            self.preview_label.setText("Введите формулу выше для предпросмотра")
            set_badge_style(self.status_badge, "neutral", "Пусто")
            return
        colors = theme_colors()
        try:
            png = render_formula_png_bytes(
                latex,
                fg_color=colors["text_primary"],
                bg_color=colors["bg_input"],
            )
        except Exception as exc:
            self.preview_label.clear()
            msg = str(exc).splitlines()[0][:140]
            self.preview_label.setText(f"Синтаксическая ошибка или неподдерживаемая команда mathtext:\n{msg}")
            set_badge_style(self.status_badge, "warning", "Ошибка LaTeX")
            return

        pix = QPixmap()
        if pix.loadFromData(png, "PNG"):
            scaled = pix.scaled(
                max(260, self.preview_label.width() - 24),
                120,
                Qt.AspectRatioMode.KeepAspectRatio,
                Qt.TransformationMode.SmoothTransformation,
            )
            self.preview_label.setPixmap(scaled)
            set_badge_style(self.status_badge, "ok", "OK")
        else:
            self.preview_label.setText("Не удалось отобразить изображение формулы.")
            set_badge_style(self.status_badge, "warning", "Ошибка")

    def build_markdown(self) -> str:
        """Сформировать итоговую Markdown-строку формулы для вставки в редактор."""
        raw = self.latex_edit.toPlainText().strip()
        if not raw:
            return ""
        if self.inline_radio.isChecked():
            return f"${raw}$"
        anchor = re.sub(r"[^A-Za-z0-9_-]+", "_", self.anchor_edit.text().strip()).strip("_")
        suffix = f" {{#{anchor}}}" if anchor else ""
        return f"$$\n{raw}\n$${suffix}"

    def closeEvent(self, event) -> None:  # noqa: N802
        self._preview_timer.stop()
        super().closeEvent(event)
