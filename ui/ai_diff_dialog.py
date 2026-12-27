"""Диалоги точечного ИИ-помощника: Diff «Было / Стало» и офлайн-fallback (dark/light)."""

from __future__ import annotations

import difflib
import html

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QApplication,
    QDialog,
    QHBoxLayout,
    QLabel,
    QPlainTextEdit,
    QPushButton,
    QSplitter,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

from core.inline_ai import InlinePromptSpec, format_prompt_for_clipboard
from ui.theme import theme_colors


def build_diff_html(before: str, after: str) -> str:
    """Сформировать наглядное HTML-сравнение «Было / Стало» с цветами активной темы."""
    c = theme_colors()
    is_light = str(c["bg_window"]).lower().startswith(("#f", "#e"))
    del_bg = "#FEE2E2" if is_light else "#4A1E26"
    del_fg = "#991B1B" if is_light else "#FCA7B4"
    add_bg = "#DCFCE7" if is_light else "#143524"
    add_fg = "#166534" if is_light else "#77EBA9"

    lines_before = (before or "").splitlines()
    lines_after = (after or "").splitlines()
    if not lines_before and lines_after:
        body = "".join(
            f'<div style="background-color:{add_bg};color:{add_fg};padding:2px 6px;">+ {html.escape(ln)}</div>'
            for ln in lines_after
        )
    else:
        parts: list[str] = []
        for raw in difflib.ndiff(lines_before, lines_after):
            if raw.startswith("? "):
                continue
            esc = html.escape(raw[2:]) or "&nbsp;"
            if raw.startswith("- "):
                parts.append(
                    f'<div style="background-color:{del_bg};color:{del_fg};padding:1px 6px;">− {esc}</div>'
                )
            elif raw.startswith("+ "):
                parts.append(
                    f'<div style="background-color:{add_bg};color:{add_fg};padding:1px 6px;">+ {esc}</div>'
                )
            else:
                parts.append(f'<div style="color:{c["text_muted"]};padding:1px 6px;">&nbsp; {esc}</div>')
        body = "".join(parts)

    return (
        f'<html><body style="background-color:{c["bg_input"]};color:{c["text_primary"]};'
        f'font-family:\'Times New Roman\',serif;font-size:10.5pt;margin:0;padding:6px;">'
        f"{body}</body></html>"
    )


class AIOfflinePromptDialog(QDialog):
    """Неблокирующее окно при отсутствии API: копирование промта или переход в настройки."""

    ACTION_CANCEL = 0
    ACTION_OPEN_SETTINGS = 1
    ACTION_COPIED = 2

    def __init__(self, spec: InlinePromptSpec, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._spec = spec
        self.chosen_action = self.ACTION_CANCEL
        self.setWindowTitle(f"ИИ-помощник: {spec.action_label}")
        self.setMinimumSize(540, 360)
        self._build_ui()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(14, 14, 14, 14)
        root.setSpacing(10)

        hint = QLabel(
            "API нейросети не настроен — приложение работает в 100% офлайн-режиме. "
            "Вы можете скопировать готовый промт в буфер обмена (для веб-чата ИИ) "
            "или открыть настройки BYOK / локальной модели (Ollama, LM Studio)."
        )
        hint.setWordWrap(True)
        hint.setObjectName("MutedLabel")
        root.addWidget(hint)

        self.prompt_preview = QPlainTextEdit()
        self.prompt_preview.setReadOnly(True)
        self.prompt_preview.setPlainText(format_prompt_for_clipboard(self._spec))
        self.prompt_preview.setFont(QFont("Consolas", 9))
        root.addWidget(self.prompt_preview, 1)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        self.copy_btn = QPushButton("Копировать промт (офлайн)")
        self.copy_btn.setProperty("variant", "primary")
        self.copy_btn.clicked.connect(self._on_copy)
        self.settings_btn = QPushButton("Открыть настройки API")
        self.settings_btn.clicked.connect(self._on_open_settings)
        self.cancel_btn = QPushButton("Отмена")
        self.cancel_btn.clicked.connect(self.reject)
        btn_row.addWidget(self.copy_btn)
        btn_row.addWidget(self.settings_btn)
        btn_row.addStretch(1)
        btn_row.addWidget(self.cancel_btn)
        root.addLayout(btn_row)

    def _on_copy(self) -> None:
        cb = QApplication.clipboard()
        if cb is not None:
            cb.setText(self.prompt_preview.toPlainText())
        self.chosen_action = self.ACTION_COPIED
        self.accept()

    def _on_open_settings(self) -> None:
        self.chosen_action = self.ACTION_OPEN_SETTINGS
        self.accept()


class AIDiffDialog(QDialog):
    """Окно сравнения «Было / Стало» с возможностью ручной правки перед применением."""

    RESULT_CANCEL = "cancel"
    RESULT_APPLY = "apply"
    RESULT_RETRY = "retry"

    def __init__(
        self,
        spec: InlinePromptSpec,
        proposed_text: str,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._spec = spec
        self.outcome = self.RESULT_CANCEL
        title_suffix = "вставка после таблицы" if spec.insert_mode == "insert_after" else "замена фрагмента"
        self.setWindowTitle(f"ИИ-помощник: {spec.action_label} ({title_suffix})")
        self.setMinimumSize(720, 480)
        self._build_ui(proposed_text)
        self._refresh_diff()

    def _build_ui(self, proposed_text: str) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(14, 14, 14, 14)
        root.setSpacing(10)

        hint = QLabel(
            "Проверьте изменения ниже. Поле «Стало» можно подправить вручную перед применением. "
            "Замена выполняется одним шагом истории (отмена через Ctrl+Z)."
        )
        hint.setWordWrap(True)
        hint.setObjectName("MutedLabel")
        root.addWidget(hint)

        splitter = QSplitter(Qt.Orientation.Vertical)

        diff_wrap = QWidget()
        diff_lay = QVBoxLayout(diff_wrap)
        diff_lay.setContentsMargins(0, 0, 0, 0)
        diff_lay.setSpacing(4)
        diff_lbl = QLabel("Сравнение «Было / Стало»")
        diff_lbl.setObjectName("SectionHint")
        self.diff_view = QTextBrowser()
        self.diff_view.setOpenExternalLinks(False)
        diff_lay.addWidget(diff_lbl)
        diff_lay.addWidget(self.diff_view, 1)
        splitter.addWidget(diff_wrap)

        edit_wrap = QWidget()
        edit_lay = QVBoxLayout(edit_wrap)
        edit_lay.setContentsMargins(0, 0, 0, 0)
        edit_lay.setSpacing(4)
        edit_lbl = QLabel("Стало (редактируемый вариант)")
        edit_lbl.setObjectName("SectionHint")
        self.after_edit = QPlainTextEdit()
        self.after_edit.setPlainText(proposed_text)
        self.after_edit.textChanged.connect(self._refresh_diff)
        edit_lay.addWidget(edit_lbl)
        edit_lay.addWidget(self.after_edit, 1)
        splitter.addWidget(edit_wrap)

        splitter.setSizes([240, 180])
        root.addWidget(splitter, 1)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        self.apply_btn = QPushButton("Применить замену" if self._spec.insert_mode == "replace" else "Вставить вывод")
        self.apply_btn.setProperty("variant", "primary")
        self.apply_btn.clicked.connect(self._on_apply)

        self.retry_btn = QPushButton("Повторить")
        self.retry_btn.clicked.connect(self._on_retry)

        self.copy_prompt_btn = QPushButton("Копировать промт (офлайн)")
        self.copy_prompt_btn.clicked.connect(self._on_copy_prompt)

        self.cancel_btn = QPushButton("Отмена")
        self.cancel_btn.clicked.connect(self.reject)

        btn_row.addWidget(self.apply_btn)
        btn_row.addWidget(self.retry_btn)
        btn_row.addWidget(self.copy_prompt_btn)
        btn_row.addStretch(1)
        btn_row.addWidget(self.cancel_btn)
        root.addLayout(btn_row)

    def _refresh_diff(self) -> None:
        self.diff_view.setHtml(build_diff_html(self._spec.original_text, self.after_edit.toPlainText()))

    def refresh_theme(self) -> None:
        self._refresh_diff()

    def result_text(self) -> str:
        return self.after_edit.toPlainText()

    def _on_apply(self) -> None:
        self.outcome = self.RESULT_APPLY
        self.accept()

    def _on_retry(self) -> None:
        self.outcome = self.RESULT_RETRY
        self.accept()

    def _on_copy_prompt(self) -> None:
        cb = QApplication.clipboard()
        if cb is not None:
            cb.setText(format_prompt_for_clipboard(self._spec))
        self.copy_prompt_btn.setText("Промт скопирован")
