"""Диалог «Снимки версий (Snapshots) и Diff» внутри проекта .gostrep (N9)."""

from __future__ import annotations

import html as html_mod
from typing import Any, Callable

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QSizePolicy,
    QSplitter,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

from core.snapshots import (
    MAX_SNAPSHOTS,
    ProjectSnapshot,
    compute_side_by_side_diff,
    compute_unified_diff,
    create_snapshot,
    delete_snapshot,
    diff_stats,
    get_snapshot,
    restore_snapshot,
)
from ui.theme import set_badge_style, theme_colors

_COMPARE_CURRENT_KEY = "__CURRENT__"


class SnapshotsDialog(QDialog):
    """Управление именованными снимками версий и цветной Diff (Unified / Side-by-Side)."""

    snapshot_restored = Signal(str)  # восстановленный markdown
    snapshots_changed = Signal()

    def __init__(
        self,
        *,
        snapshots: list[ProjectSnapshot],
        current_markdown_provider: Callable[[], str],
        current_title_provider: Callable[[], Any] | None = None,
        on_restore: Callable[[str], None] | None = None,
        on_changed: Callable[[], None] | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Снимки версий проекта (Snapshots & Diff)")
        self.resize(960, 640)
        self.setMinimumSize(780, 520)

        self._snapshots = snapshots
        self._current_markdown_provider = current_markdown_provider
        self._current_title_provider = current_title_provider
        self._on_restore = on_restore
        self._on_changed = on_changed

        self._build_ui()
        self.refresh_list()
        self.apply_theme()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        # ---- Верхняя панель создания снимка ----
        create_row = QHBoxLayout()
        create_row.setSpacing(8)
        self.name_edit = QLineEdit()
        self.name_edit.setPlaceholderText("Название снимка (например: До правок научрука)…")
        self.note_edit = QLineEdit()
        self.note_edit.setPlaceholderText("Комментарий (опционально)…")
        self.create_btn = QPushButton("Создать снимок")
        self.create_btn.setObjectName("PrimaryButton")
        self.create_btn.clicked.connect(self._on_create_clicked)
        create_row.addWidget(self.name_edit, 2)
        create_row.addWidget(self.note_edit, 2)
        create_row.addWidget(self.create_btn)
        root.addLayout(create_row)

        # ---- Основной сплиттер ----
        splitter = QSplitter(Qt.Orientation.Horizontal)

        # Левая панель: список снимков
        left_w = QWidget()
        left_lay = QVBoxLayout(left_w)
        left_lay.setContentsMargins(0, 0, 0, 0)
        left_lay.setSpacing(6)

        self.count_label = QLabel()
        left_lay.addWidget(self.count_label)

        self.snap_list = QListWidget()
        self.snap_list.currentItemChanged.connect(lambda _c, _p: self._refresh_diff())
        left_lay.addWidget(self.snap_list, 1)

        left_btns = QHBoxLayout()
        self.restore_btn = QPushButton("Восстановить эту версию")
        self.restore_btn.setEnabled(False)
        self.restore_btn.clicked.connect(self._on_restore_clicked)
        self.delete_btn = QPushButton("Удалить")
        self.delete_btn.setEnabled(False)
        self.delete_btn.clicked.connect(self._on_delete_clicked)
        left_btns.addWidget(self.restore_btn)
        left_btns.addWidget(self.delete_btn)
        left_lay.addLayout(left_btns)

        splitter.addWidget(left_w)

        # Правая панель: Diff
        right_w = QWidget()
        right_lay = QVBoxLayout(right_w)
        right_lay.setContentsMargins(0, 0, 0, 0)
        right_lay.setSpacing(6)

        diff_ctrl = QHBoxLayout()
        diff_ctrl.setSpacing(8)
        diff_ctrl.addWidget(QLabel("Сравнить с:"))
        self.compare_combo = QComboBox()
        self.compare_combo.currentIndexChanged.connect(lambda _i: self._refresh_diff())
        diff_ctrl.addWidget(self.compare_combo, 1)

        self.mode_combo = QComboBox()
        self.mode_combo.addItem("Unified Diff", "unified")
        self.mode_combo.addItem("Рядом (Side-by-Side)", "sbs")
        self.mode_combo.setMaximumWidth(175)
        self.mode_combo.currentIndexChanged.connect(lambda _i: self._refresh_diff())
        diff_ctrl.addWidget(self.mode_combo)

        self.diff_stats_badge = QLabel("Без изменений")
        self.diff_stats_badge.setSizePolicy(
            QSizePolicy.Policy.Minimum,
            QSizePolicy.Policy.Fixed,
        )
        self.diff_stats_badge.setMinimumWidth(110)
        self.diff_stats_badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        diff_ctrl.addWidget(self.diff_stats_badge)
        right_lay.addLayout(diff_ctrl)

        self.diff_browser = QTextBrowser()
        self.diff_browser.setOpenExternalLinks(False)
        right_lay.addWidget(self.diff_browser, 1)

        splitter.addWidget(right_w)
        splitter.setSizes([310, 620])
        root.addWidget(splitter, 1)

        # Нижняя панель
        bottom = QHBoxLayout()
        self.hint_label = QLabel(
            f"Снимки хранятся внутри .gostrep (до {MAX_SNAPSHOTS} шт.). "
            "При откате автоматически создаётся страховочный снимок."
        )
        self.close_btn = QPushButton("Закрыть")
        self.close_btn.clicked.connect(self.close)
        bottom.addWidget(self.hint_label, 1)
        bottom.addWidget(self.close_btn)
        root.addLayout(bottom)

    def apply_theme(self, theme_name: str | None = None) -> None:
        colors = theme_colors(theme_name)
        self.hint_label.setStyleSheet(f"color: {colors['text_muted']}; font-size: 11px;")
        self.count_label.setStyleSheet(f"color: {colors['text_strong']}; font-weight: 600;")
        self._refresh_diff(theme_name=theme_name)

    def refresh_list(self, select_id: str | None = None) -> None:
        self.snap_list.blockSignals(True)
        self.snap_list.clear()
        # Показываем новые снимки сверху
        ordered = list(reversed(self._snapshots))
        selected_row = -1
        for row_idx, snap in enumerate(ordered):
            ts = snap.created_at.replace("T", " ")[:19]
            label = f"{snap.name}\n{ts} · {snap.line_count} стр. · {snap.char_count} симв."
            if snap.note:
                label += f"\n{snap.note}"
            item = QListWidgetItem(label)
            item.setData(Qt.ItemDataRole.UserRole, snap.id)
            self.snap_list.addItem(item)
            if select_id and snap.id == select_id:
                selected_row = row_idx
        self.snap_list.blockSignals(False)

        self.count_label.setText(f"Снимки ({len(self._snapshots)}/{MAX_SNAPSHOTS})")

        # Обновляем комбобокс цели сравнения
        prev_target = self.compare_combo.currentData()
        self.compare_combo.blockSignals(True)
        self.compare_combo.clear()
        self.compare_combo.addItem("Текущий редактор", _COMPARE_CURRENT_KEY)
        for snap in ordered:
            self.compare_combo.addItem(f"Снимок: {snap.name}", snap.id)
        if prev_target:
            idx = self.compare_combo.findData(prev_target)
            if idx >= 0:
                self.compare_combo.setCurrentIndex(idx)
        self.compare_combo.blockSignals(False)

        if self.snap_list.count() > 0:
            self.snap_list.setCurrentRow(selected_row if selected_row >= 0 else 0)
        self._refresh_diff()

    def selected_snapshot(self) -> ProjectSnapshot | None:
        item = self.snap_list.currentItem()
        if item is None:
            return None
        snap_id = str(item.data(Qt.ItemDataRole.UserRole) or "")
        return get_snapshot(self._snapshots, snap_id)

    def create_snapshot_now(self, name: str = "", note: str = "") -> ProjectSnapshot:
        """Создать снимок программно (удобно для UI и автотестов без модальных окон)."""
        title_obj = self._current_title_provider() if self._current_title_provider else None
        snap = create_snapshot(
            self._snapshots,
            name or self.name_edit.text().strip(),
            self._current_markdown_provider(),
            note=note or self.note_edit.text().strip(),
            title=title_obj,
        )
        self.name_edit.clear()
        self.note_edit.clear()
        self.refresh_list(select_id=snap.id)
        self.snapshots_changed.emit()
        if self._on_changed is not None:
            self._on_changed()
        return snap

    def restore_selected_snapshot(self) -> tuple[ProjectSnapshot, ProjectSnapshot | None] | None:
        """Восстановить выбранный снимок с авто-бэкапом (без модальных диалогов)."""
        snap = self.selected_snapshot()
        if snap is None:
            return None
        title_obj = self._current_title_provider() if self._current_title_provider else None
        target, backup = restore_snapshot(
            self._snapshots,
            snap.id,
            self._current_markdown_provider(),
            current_title=title_obj,
            create_backup=True,
        )
        self.snapshot_restored.emit(target.markdown)
        if self._on_restore is not None:
            self._on_restore(target.markdown)
        self.snapshots_changed.emit()
        if self._on_changed is not None:
            self._on_changed()
        self.refresh_list(select_id=target.id)
        return target, backup

    def delete_selected_snapshot(self) -> bool:
        snap = self.selected_snapshot()
        if snap is None:
            return False
        ok = delete_snapshot(self._snapshots, snap.id)
        if ok:
            self.refresh_list()
            self.snapshots_changed.emit()
            if self._on_changed is not None:
                self._on_changed()
        return ok

    def _refresh_diff(self, *, theme_name: str | None = None) -> None:
        colors = theme_colors(theme_name)
        snap = self.selected_snapshot()
        has_sel = snap is not None
        self.restore_btn.setEnabled(has_sel)
        self.delete_btn.setEnabled(has_sel)

        if snap is None:
            self.diff_browser.setHtml(
                f"<p style='color:{colors['text_muted']}; padding:16px;'>"
                "Создайте первый снимок проекта, чтобы отслеживать историю изменений и сравнивать версии."
                "</p>"
            )
            self.diff_stats_badge.setText("Нет снимков")
            set_badge_style(self.diff_stats_badge, "neutral")
            return

        target_key = str(self.compare_combo.currentData() or _COMPARE_CURRENT_KEY)
        if target_key == _COMPARE_CURRENT_KEY:
            new_text = self._current_markdown_provider()
            to_label = "Текущий редактор"
        else:
            other = get_snapshot(self._snapshots, target_key)
            new_text = other.markdown if other is not None else self._current_markdown_provider()
            to_label = other.name if other is not None else "Текущий редактор"

        stats = diff_stats(snap.markdown, new_text)
        total_chg = stats["added"] + stats["removed"] + stats["changed"]
        if total_chg == 0:
            self.diff_stats_badge.setText("Идентичны")
            set_badge_style(self.diff_stats_badge, "ok")
        else:
            self.diff_stats_badge.setText(
                f"+{stats['added']} / -{stats['removed']} / ~{stats['changed']}"
            )
            set_badge_style(self.diff_stats_badge, "warning")

        mode = str(self.mode_combo.currentData() or "unified")
        esc = html_mod.escape
        add_bg = colors["badge_ok_bg"]
        add_fg = colors["badge_ok_text"]
        del_bg = colors["badge_err_bg"]
        del_fg = colors["badge_err_text"]
        chg_bg = colors["badge_warn_bg"]
        chg_fg = colors["badge_warn_text"]
        text_fg = colors["text_primary"]
        muted_fg = colors["text_muted"]
        border_c = colors["border_grid"]
        bg_c = colors["bg_input"]

        if mode == "unified":
            diff_text = compute_unified_diff(
                snap.markdown, new_text, from_label=snap.name, to_label=to_label
            )
            if not diff_text.strip():
                body = f"<div style='color:{muted_fg}; padding:12px;'>Различий между версиями нет.</div>"
            else:
                html_lines: list[str] = []
                for line in diff_text.splitlines():
                    e_line = esc(line) or "&nbsp;"
                    if line.startswith("+++") or line.startswith("---"):
                        html_lines.append(
                            f"<div style='color:{muted_fg}; font-weight:bold;'>{e_line}</div>"
                        )
                    elif line.startswith("@@"):
                        html_lines.append(
                            f"<div style='color:{colors['text_info']}; margin-top:6px;'>{e_line}</div>"
                        )
                    elif line.startswith("+"):
                        html_lines.append(
                            f"<div style='background:{add_bg}; color:{add_fg};'>{e_line}</div>"
                        )
                    elif line.startswith("-"):
                        html_lines.append(
                            f"<div style='background:{del_bg}; color:{del_fg};'>{e_line}</div>"
                        )
                    else:
                        html_lines.append(f"<div style='color:{text_fg};'>{e_line}</div>")
                body = (
                    "<pre style='font-family:Consolas, monospace; font-size:12px; margin:0; "
                    f"white-space:pre-wrap;'>{''.join(html_lines)}</pre>"
                )
        else:
            rows = compute_side_by_side_diff(snap.markdown, new_text)
            tr_list: list[str] = []
            for r in rows[:800]:
                l_bg, l_fg = bg_c, text_fg
                r_bg, r_fg = bg_c, text_fg
                if r.tag == "delete":
                    l_bg, l_fg = del_bg, del_fg
                elif r.tag == "insert":
                    r_bg, r_fg = add_bg, add_fg
                elif r.tag == "replace":
                    l_bg, l_fg = chg_bg, chg_fg
                    r_bg, r_fg = add_bg, add_fg
                ln_old = str(r.old_line_no) if r.old_line_no is not None else ""
                ln_new = str(r.new_line_no) if r.new_line_no is not None else ""
                tr_list.append(
                    "<tr>"
                    f"<td style='color:{muted_fg}; width:34px; text-align:right; padding:1px 4px;'>{ln_old}</td>"
                    f"<td style='background:{l_bg}; color:{l_fg}; padding:1px 6px; white-space:pre-wrap;'>{esc(r.old_text)}</td>"
                    f"<td style='color:{muted_fg}; width:34px; text-align:right; padding:1px 4px;'>{ln_new}</td>"
                    f"<td style='background:{r_bg}; color:{r_fg}; padding:1px 6px; white-space:pre-wrap;'>{esc(r.new_text)}</td>"
                    "</tr>"
                )
            body = (
                f"<table style='width:100%; border-collapse:collapse; font-family:Consolas, monospace; font-size:11.5px;'>"
                f"<thead><tr><th colspan='2' style='border-bottom:1px solid {border_c}; text-align:left; color:{muted_fg};'>{esc(snap.name)}</th>"
                f"<th colspan='2' style='border-bottom:1px solid {border_c}; text-align:left; color:{muted_fg};'>{esc(to_label)}</th></tr></thead>"
                f"<tbody>{''.join(tr_list)}</tbody></table>"
            )

        self.diff_browser.setHtml(
            f"<html><body style='background:{bg_c}; color:{text_fg}; margin:6px;'>{body}</body></html>"
        )

    def _on_create_clicked(self) -> None:
        self.create_snapshot_now()

    def _on_restore_clicked(self) -> None:
        snap = self.selected_snapshot()
        if snap is None:
            return
        reply = QMessageBox.question(
            self,
            "Восстановить снимок",
            f"Восстановить текст редактора из снимка «{snap.name}»?\n"
            "Текущая версия текста будет автоматически сохранена как страховочный снимок.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.Yes,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        self.restore_selected_snapshot()

    def _on_delete_clicked(self) -> None:
        snap = self.selected_snapshot()
        if snap is None:
            return
        reply = QMessageBox.question(
            self,
            "Удалить снимок",
            f"Удалить снимок «{snap.name}»?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        self.delete_selected_snapshot()
