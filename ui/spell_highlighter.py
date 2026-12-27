"""Подсветка орфографии через QSyntaxHighlighter (WaveUnderline, без конфликта с ExtraSelections)."""

from __future__ import annotations

import re

from PySide6.QtGui import QColor, QSyntaxHighlighter, QTextBlock, QTextCharFormat, QTextDocument

from core.spellcheck import SpellIssue, check_line
from ui.theme import theme_colors

_FENCE_RE = re.compile(r"^\s*(?:`{3,}|~{3,})")

_STATE_NORMAL = 0
_STATE_FENCE = 1
_STATE_DISPLAY_MATH = 2


class SpellSyntaxHighlighter(QSyntaxHighlighter):
    """Мягко подчёркивает возможные опечатки, повторы и ошибки жи/ши, ча/ща."""

    def __init__(
        self,
        document: QTextDocument,
        *,
        enabled: bool = True,
        user_dict: set[str] | None = None,
    ) -> None:
        super().__init__(document)
        self._enabled = enabled
        self._user_dict: set[str] = set(user_dict or set())
        self._typo_format = QTextCharFormat()
        self._repeat_format = QTextCharFormat()
        self._refresh_formats()

    def _refresh_formats(self) -> None:
        colors = theme_colors()
        typo_fmt = QTextCharFormat()
        typo_fmt.setUnderlineStyle(QTextCharFormat.UnderlineStyle.WaveUnderline)
        typo_fmt.setUnderlineColor(QColor(colors["text_error"]))
        self._typo_format = typo_fmt

        rep_fmt = QTextCharFormat()
        rep_fmt.setUnderlineStyle(QTextCharFormat.UnderlineStyle.WaveUnderline)
        rep_fmt.setUnderlineColor(QColor(colors["text_warning"]))
        self._repeat_format = rep_fmt

    def refresh_theme(self) -> None:
        self._refresh_formats()
        self.rehighlight()

    def set_enabled(self, enabled: bool) -> None:
        enabled = bool(enabled)
        if self._enabled == enabled:
            return
        self._enabled = enabled
        self.rehighlight()

    def is_enabled(self) -> bool:
        return self._enabled

    def set_user_dict(self, words: set[str]) -> None:
        self._user_dict = {w.strip().lower() for w in words if w.strip()}
        self.rehighlight()

    def _is_skipped_state(self, block: QTextBlock) -> bool:
        prev = block.previous()
        return prev.isValid() and prev.userState() in (_STATE_FENCE, _STATE_DISPLAY_MATH)

    def highlightBlock(self, text: str) -> None:  # noqa: N802
        prev_state = self.previousBlockState()
        if prev_state < 0:
            prev_state = _STATE_NORMAL

        stripped = text.strip()
        if prev_state == _STATE_FENCE:
            if _FENCE_RE.match(text):
                self.setCurrentBlockState(_STATE_NORMAL)
            else:
                self.setCurrentBlockState(_STATE_FENCE)
            return

        if prev_state == _STATE_DISPLAY_MATH:
            if stripped == "$$":
                self.setCurrentBlockState(_STATE_NORMAL)
            else:
                self.setCurrentBlockState(_STATE_DISPLAY_MATH)
            return

        if _FENCE_RE.match(text):
            self.setCurrentBlockState(_STATE_FENCE)
            return

        if stripped == "$$":
            self.setCurrentBlockState(_STATE_DISPLAY_MATH)
            return

        self.setCurrentBlockState(_STATE_NORMAL)
        if not self._enabled:
            return

        for issue in check_line(text, line_number=self.currentBlock().blockNumber() + 1, user_dict=self._user_dict):
            fmt = self._repeat_format if issue.kind == "repeat" else self._typo_format
            length = max(0, issue.end - issue.start)
            if length > 0:
                self.setFormat(issue.start, length, fmt)

    def issue_at_position(self, block: QTextBlock, column: int) -> SpellIssue | None:
        """Вернуть SpellIssue под позицией курсора в блоке (или None)."""
        if not self._enabled or not block.isValid():
            return None
        if self._is_skipped_state(block):
            return None
        text = block.text()
        stripped = text.strip()
        if _FENCE_RE.match(text) or stripped == "$$":
            return None
        for issue in check_line(text, line_number=block.blockNumber() + 1, user_dict=self._user_dict):
            if issue.start <= column <= issue.end:
                return issue
        return None
