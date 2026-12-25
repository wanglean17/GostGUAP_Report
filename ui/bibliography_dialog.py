"""Интерактивный диалог-конструктор библиографии по ГОСТ Р 7.0.100-2018."""

from __future__ import annotations

from datetime import date
from typing import Any, Callable

from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtGui import QCloseEvent
from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QPlainTextEdit,
    QPushButton,
    QScrollArea,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

from core.bibliography import (
    SOURCE_TYPES,
    BibliographyFetchError,
    FetchedSourceMetadata,
    FieldSpec,
    check_bibliography_consistency,
    fetch_url_or_doi_metadata,
    format_bibliography_entry,
    get_source_type_spec,
    parse_bibliography_section,
    reorder_bibliography_by_citations,
    upsert_bibliography_section,
    validate_source_fields,
)
from ui.theme import set_badge_style, theme_colors


class _BibFetchWorker(QThread):
    """Фоновый поток загрузки метаданных библиографии по URL/DOI (строго по клику)."""

    fetched = Signal(object)  # FetchedSourceMetadata
    failed = Signal(str)

    def __init__(self, query: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._query = query

    def run(self) -> None:
        try:
            meta = fetch_url_or_doi_metadata(self._query)
        except BibliographyFetchError as exc:
            self.failed.emit(str(exc))
            return
        except Exception as exc:  # pragma: no cover - защитный перехват
            self.failed.emit(f"Непредвиденная ошибка загрузки: {exc}")
            return
        self.fetched.emit(meta)


class BibliographyDialog(QDialog):
    """Конструктор списка использованных источников ГОСТ Р 7.0.100-2018."""

    apply_requested = Signal(str, bool)  # (new_markdown, enable_references)
    insert_citation_requested = Signal(int)  # number N -> [N]

    def __init__(
        self,
        markdown_text: str = "",
        *,
        on_apply: Callable[[str, bool], None] | None = None,
        on_insert_citation: Callable[[int], None] | None = None,
        markdown_provider: Callable[[], str] | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Библиография — ГОСТ Р 7.0.100-2018")
        self.resize(1040, 680)
        self.setMinimumSize(860, 560)

        self._on_apply = on_apply
        self._on_insert_citation = on_insert_citation
        self._markdown_provider = markdown_provider
        self._working_markdown: str = markdown_text or ""
        self._last_provider_snapshot: str = self._working_markdown
        self._has_pending_reordered_body: bool = False
        self._entries: list[str] = []
        self._field_widgets: dict[str, QWidget] = {}
        self._current_type_id: str = SOURCE_TYPES[0].type_id
        self._current_subtype_id: str = ""
        self._syncing_list = False
        self._fetch_worker: _BibFetchWorker | None = None

        self._build_ui()
        self.load_from_markdown(self._working_markdown)
        self._rebuild_form()
        self._update_preview()

    # ------------------------------------------------------------------
    # Построение интерфейса
    # ------------------------------------------------------------------

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        header = QHBoxLayout()
        title_lbl = QLabel("Конструктор библиографии по ГОСТ Р 7.0.100-2018")
        self._title_lbl = title_lbl
        title_lbl.setStyleSheet(
            f"font-size: 14px; font-weight: 700; color: {theme_colors()['text_strong']};"
        )
        self.status_badge = QLabel("Готово")
        set_badge_style(self.status_badge, "neutral")
        header.addWidget(title_lbl)
        header.addStretch(1)
        header.addWidget(self.status_badge)
        root.addLayout(header)

        splitter = QSplitter(Qt.Orientation.Horizontal)
        root.addWidget(splitter, 1)

        # ---- Левая панель: список источников текущего отчёта ----
        left_group = QGroupBox("Источники в текущем отчёте")
        left_layout = QVBoxLayout(left_group)
        left_layout.setContentsMargins(10, 12, 10, 10)
        left_layout.setSpacing(8)

        self.entries_list = QListWidget()
        self.entries_list.setAlternatingRowColors(True)
        self.entries_list.currentRowChanged.connect(self._on_entry_selected)
        left_layout.addWidget(self.entries_list, 1)

        edit_row = QHBoxLayout()
        edit_row.setSpacing(6)
        self.edit_entry_input = QLineEdit()
        self.edit_entry_input.setPlaceholderText("Выберите источник для правки текста…")
        self.save_edit_btn = QPushButton("Сохранить правку")
        self.save_edit_btn.clicked.connect(self.save_selected_entry_edit)
        edit_row.addWidget(self.edit_entry_input, 1)
        edit_row.addWidget(self.save_edit_btn)
        left_layout.addLayout(edit_row)

        btns_row1 = QHBoxLayout()
        btns_row1.setSpacing(6)
        self.move_up_btn = QPushButton("Вверх")
        self.move_up_btn.clicked.connect(self.move_selected_up)
        self.move_down_btn = QPushButton("Вниз")
        self.move_down_btn.clicked.connect(self.move_selected_down)
        self.delete_btn = QPushButton("Удалить")
        self.delete_btn.clicked.connect(self.delete_selected_entry)
        btns_row1.addWidget(self.move_up_btn)
        btns_row1.addWidget(self.move_down_btn)
        btns_row1.addWidget(self.delete_btn)
        left_layout.addLayout(btns_row1)

        btns_row2 = QHBoxLayout()
        btns_row2.setSpacing(6)
        self.insert_cite_btn = QPushButton("Вставить ссылку [N] в текст")
        self.insert_cite_btn.clicked.connect(self.insert_selected_citation)
        self.reorder_btn = QPushButton("Упорядочить по ссылкам в тексте")
        self.reorder_btn.clicked.connect(self.reorder_by_citations)
        btns_row2.addWidget(self.insert_cite_btn)
        btns_row2.addWidget(self.reorder_btn)
        left_layout.addLayout(btns_row2)

        self.list_status_label = QLabel("")
        self.list_status_label.setWordWrap(True)
        self.list_status_label.setObjectName("MutedLabel")
        left_layout.addWidget(self.list_status_label)

        splitter.addWidget(left_group)

        # ---- Правая панель: конструктор новой записи ----
        right_group = QGroupBox("Конструктор записи ГОСТ Р 7.0.100-2018")
        right_layout = QVBoxLayout(right_group)
        right_layout.setContentsMargins(10, 12, 10, 10)
        right_layout.setSpacing(8)

        fetch_row = QHBoxLayout()
        fetch_row.setSpacing(6)
        self.fetch_url_input = QLineEdit()
        self.fetch_url_input.setPlaceholderText("URL (https://...) или DOI (10.xxxx/...)")
        self.fetch_url_input.returnPressed.connect(self.fetch_metadata_from_input)
        self.fetch_url_btn = QPushButton("Заполнить по URL / DOI")
        self.fetch_url_btn.setToolTip(
            "Разово загрузить метаданные источника (Crossref API для DOI или HTML-заголовки для URL). "
            "Запрос выполняется только по нажатию этой кнопки."
        )
        self.fetch_url_btn.clicked.connect(self.fetch_metadata_from_input)
        fetch_row.addWidget(self.fetch_url_input, 1)
        fetch_row.addWidget(self.fetch_url_btn)
        right_layout.addLayout(fetch_row)

        self.fetch_status_label = QLabel("")
        self.fetch_status_label.setWordWrap(True)
        self.fetch_status_label.setVisible(False)
        right_layout.addWidget(self.fetch_status_label)

        type_row = QHBoxLayout()
        type_row.setSpacing(8)
        type_row.addWidget(QLabel("Тип источника:"))
        self.type_combo = QComboBox()
        for spec in SOURCE_TYPES:
            self.type_combo.addItem(spec.label, spec.type_id)
        self.type_combo.currentIndexChanged.connect(self._on_type_changed)
        type_row.addWidget(self.type_combo, 1)
        right_layout.addLayout(type_row)

        self.subtype_row_widget = QWidget()
        subtype_row = QHBoxLayout(self.subtype_row_widget)
        subtype_row.setContentsMargins(0, 0, 0, 0)
        subtype_row.setSpacing(8)
        subtype_row.addWidget(QLabel("Подтип:"))
        self.subtype_combo = QComboBox()
        self.subtype_combo.currentIndexChanged.connect(self._on_subtype_changed)
        subtype_row.addWidget(self.subtype_combo, 1)
        right_layout.addWidget(self.subtype_row_widget)

        self.form_scroll = QScrollArea()
        self.form_scroll.setWidgetResizable(True)
        self.form_container = QWidget()
        self.form_layout = QFormLayout(self.form_container)
        self.form_layout.setContentsMargins(6, 6, 6, 6)
        self.form_layout.setSpacing(8)
        self.form_layout.setLabelAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignTop)
        self.form_scroll.setWidget(self.form_container)
        right_layout.addWidget(self.form_scroll, 1)

        preview_lbl = QLabel("Живой предпросмотр записи:")
        self._preview_lbl = preview_lbl
        preview_lbl.setStyleSheet(
            f"font-weight: 600; color: {theme_colors()['text_card']};"
        )
        right_layout.addWidget(preview_lbl)

        self.preview_edit = QPlainTextEdit()
        self.preview_edit.setReadOnly(True)
        self.preview_edit.setMaximumHeight(82)
        self.preview_edit.setPlaceholderText("Заполните поля выше, чтобы увидеть готовую ГОСТ-запись…")
        right_layout.addWidget(self.preview_edit)

        self.validation_label = QLabel("")
        self.validation_label.setWordWrap(True)
        right_layout.addWidget(self.validation_label)

        ctor_btns = QHBoxLayout()
        ctor_btns.setSpacing(8)
        self.add_entry_btn = QPushButton("Добавить в список")
        self.add_entry_btn.setProperty("variant", "primary")
        self.add_entry_btn.clicked.connect(self.add_constructed_entry)
        self.copy_entry_btn = QPushButton("Копировать строку")
        self.copy_entry_btn.clicked.connect(self.copy_preview_to_clipboard)
        self.clear_form_btn = QPushButton("Очистить форму")
        self.clear_form_btn.clicked.connect(self.clear_form)
        ctor_btns.addWidget(self.add_entry_btn)
        ctor_btns.addWidget(self.copy_entry_btn)
        ctor_btns.addWidget(self.clear_form_btn)
        ctor_btns.addStretch(1)
        right_layout.addLayout(ctor_btns)

        splitter.addWidget(right_group)
        splitter.setStretchFactor(0, 4)
        splitter.setStretchFactor(1, 6)

        # ---- Нижняя панель диалога ----
        bottom = QHBoxLayout()
        bottom.setSpacing(8)
        self.footer_hint = QLabel("Изменения применяются во вкладку 2 одним действием (отмена — Ctrl+Z).")
        self.footer_hint.setObjectName("MutedLabel")
        self.apply_btn = QPushButton("Применить в отчёт")
        self.apply_btn.setProperty("variant", "primary")
        self.apply_btn.clicked.connect(self.apply_to_report)
        self.close_btn = QPushButton("Закрыть")
        self.close_btn.clicked.connect(self.close)
        bottom.addWidget(self.footer_hint)
        bottom.addStretch(1)
        bottom.addWidget(self.apply_btn)
        bottom.addWidget(self.close_btn)
        root.addLayout(bottom)

    # ------------------------------------------------------------------
    # Загрузка и синхронизация списка источников
    # ------------------------------------------------------------------

    def load_from_markdown(self, markdown_text: str) -> None:
        self._working_markdown = markdown_text or ""
        self._last_provider_snapshot = self._working_markdown
        self._has_pending_reordered_body = False
        section = parse_bibliography_section(self._working_markdown)
        self._entries = [e.text for e in section.entries]
        self._refresh_entries_list()
        self._update_consistency_status()

    def get_entries(self) -> list[str]:
        return list(self._entries)

    def _get_current_base_markdown(self) -> str:
        """Получить актуальный Markdown-основу (из живого редактора, если доступен)."""
        if self._markdown_provider is not None:
            live_md = self._markdown_provider()
            if self._has_pending_reordered_body and live_md == self._last_provider_snapshot:
                return self._working_markdown
            self._working_markdown = live_md
            self._last_provider_snapshot = live_md
            self._has_pending_reordered_body = False
            return live_md
        return self._working_markdown

    def build_result_markdown(self) -> str:
        return upsert_bibliography_section(self._get_current_base_markdown(), self._entries)

    def _refresh_entries_list(self, select_row: int | None = None) -> None:
        self._syncing_list = True
        try:
            current = self.entries_list.currentRow() if select_row is None else select_row
            self.entries_list.clear()
            for idx, entry in enumerate(self._entries, start=1):
                self.entries_list.addItem(f"{idx}. {entry}")
            if self._entries:
                target = max(0, min(current if current >= 0 else 0, len(self._entries) - 1))
                self.entries_list.setCurrentRow(target)
                self.edit_entry_input.setText(self._entries[target])
            else:
                self.edit_entry_input.clear()
        finally:
            self._syncing_list = False
        self._update_list_buttons()

    def _update_list_buttons(self) -> None:
        row = self.entries_list.currentRow()
        has_sel = 0 <= row < len(self._entries)
        self.move_up_btn.setEnabled(has_sel and row > 0)
        self.move_down_btn.setEnabled(has_sel and row < len(self._entries) - 1)
        self.delete_btn.setEnabled(has_sel)
        self.save_edit_btn.setEnabled(has_sel)
        self.insert_cite_btn.setEnabled(has_sel)
        self.reorder_btn.setEnabled(bool(self._entries))

    def _update_consistency_status(self) -> None:
        preview_md = self.build_result_markdown()
        issues = check_bibliography_consistency(preview_md)
        if not self._entries:
            set_badge_style(self.status_badge, "neutral", "Список пуст")
            self.list_status_label.setText("Добавьте источники справа или загрузите отчёт с разделом литературы.")
            return
        if not issues:
            set_badge_style(self.status_badge, "ok", f"Источников: {len(self._entries)} · OK")
            self.list_status_label.setText("Ссылки и порядок источников согласованы (п. 8.1).")
            self.list_status_label.setStyleSheet(f"color: {theme_colors()['text_ok']};")
        else:
            set_badge_style(self.status_badge, "warning", f"Источников: {len(self._entries)} · замечаний: {len(issues)}")
            self.list_status_label.setText(issues[0].message)
            self.list_status_label.setStyleSheet(f"color: {theme_colors()['text_warning']};")

    def _on_entry_selected(self, row: int) -> None:
        if self._syncing_list:
            return
        if 0 <= row < len(self._entries):
            self.edit_entry_input.setText(self._entries[row])
        else:
            self.edit_entry_input.clear()
        self._update_list_buttons()

    def save_selected_entry_edit(self) -> bool:
        row = self.entries_list.currentRow()
        if not (0 <= row < len(self._entries)):
            return False
        new_text = self.edit_entry_input.text().strip()
        if not new_text:
            return False
        self._entries[row] = new_text
        self._refresh_entries_list(select_row=row)
        self._update_consistency_status()
        return True

    def move_selected_up(self) -> bool:
        row = self.entries_list.currentRow()
        if row <= 0 or row >= len(self._entries):
            return False
        self._entries[row - 1], self._entries[row] = self._entries[row], self._entries[row - 1]
        self._refresh_entries_list(select_row=row - 1)
        self._update_consistency_status()
        return True

    def move_selected_down(self) -> bool:
        row = self.entries_list.currentRow()
        if not (0 <= row < len(self._entries) - 1):
            return False
        self._entries[row + 1], self._entries[row] = self._entries[row], self._entries[row + 1]
        self._refresh_entries_list(select_row=row + 1)
        self._update_consistency_status()
        return True

    def delete_selected_entry(self) -> bool:
        row = self.entries_list.currentRow()
        if not (0 <= row < len(self._entries)):
            return False
        del self._entries[row]
        self._refresh_entries_list(select_row=min(row, len(self._entries) - 1))
        self._update_consistency_status()
        return True

    def insert_selected_citation(self) -> int | None:
        row = self.entries_list.currentRow()
        if not (0 <= row < len(self._entries)):
            return None
        num = row + 1
        self.insert_citation_requested.emit(num)
        if self._on_insert_citation is not None:
            self._on_insert_citation(num)
        if self._markdown_provider is not None:
            live_md = self._markdown_provider()
            self._working_markdown = live_md
            self._last_provider_snapshot = live_md
            self._has_pending_reordered_body = False
        self._update_consistency_status()
        self.list_status_label.setText(f"Ссылка [{num}] вставлена в текст отчёта.")
        self.list_status_label.setStyleSheet(f"color: {theme_colors()['text_info']};")
        return num

    def reorder_by_citations(self) -> dict[str, Any]:
        # Если открыт живой редактор, подтягиваем свежий текст до переупорядочивания
        base_md = self._get_current_base_markdown()
        merged_md = upsert_bibliography_section(base_md, self._entries)
        new_md, stats = reorder_bibliography_by_citations(merged_md)
        self._working_markdown = new_md
        if self._markdown_provider is not None:
            self._last_provider_snapshot = base_md
            self._has_pending_reordered_body = bool(stats["reordered"])
        section = parse_bibliography_section(new_md)
        self._entries = [e.text for e in section.entries]
        self._refresh_entries_list(select_row=0 if self._entries else None)
        if stats["reordered"]:
            self.list_status_label.setText(
                f"Упорядочено по ссылкам: обновлено ссылок в тексте — {stats['updated_citations']}, "
                f"неиспользованных в конце — {stats['unused_count']}. Нажмите «Применить в отчёт»."
            )
            self.list_status_label.setStyleSheet(f"color: {theme_colors()['text_ok']};")
            set_badge_style(self.status_badge, "ok", f"Источников: {len(self._entries)} · упорядочено")
        else:
            self.list_status_label.setText(
                "Порядок источников уже соответствует ссылкам в тексте."
            )
            self.list_status_label.setStyleSheet(f"color: {theme_colors()['text_info']};")
        return stats

    # ------------------------------------------------------------------
    # Конструктор записи ГОСТ Р 7.0.100-2018
    # ------------------------------------------------------------------

    def _on_type_changed(self, index: int) -> None:
        type_id = self.type_combo.itemData(index)
        if not type_id:
            return
        self._current_type_id = str(type_id)
        self._current_subtype_id = ""
        self._rebuild_form()
        self._update_preview()

    def _on_subtype_changed(self, index: int) -> None:
        subtype_id = self.subtype_combo.itemData(index)
        self._current_subtype_id = str(subtype_id or "")
        self._rebuild_fields_only(preserve_values=True)
        self._update_preview()

    def _rebuild_form(self) -> None:
        spec = get_source_type_spec(self._current_type_id)
        self.subtype_combo.blockSignals(True)
        try:
            self.subtype_combo.clear()
            if spec.subtypes:
                for sub in spec.subtypes:
                    self.subtype_combo.addItem(sub.label, sub.subtype_id)
                self._current_subtype_id = spec.subtypes[0].subtype_id
                self.subtype_row_widget.setVisible(True)
            else:
                self._current_subtype_id = ""
                self.subtype_row_widget.setVisible(False)
        finally:
            self.subtype_combo.blockSignals(False)
        self._rebuild_fields_only(preserve_values=False)

    def _reset_form_scroll(self) -> None:
        scroll_bar = self.form_scroll.verticalScrollBar()
        if scroll_bar is not None:
            scroll_bar.setValue(0)

    def _rebuild_fields_only(self, *, preserve_values: bool = False) -> None:
        # Сохраняем уже введённые значения только при смене подтипа внутри той же категории
        prev_values = self.get_form_data() if preserve_values else {}

        while self.form_layout.rowCount() > 0:
            self.form_layout.removeRow(0)
        self._field_widgets.clear()

        spec = get_source_type_spec(self._current_type_id)
        active_subtype = self._current_subtype_id

        for fld in spec.fields:
            if fld.subtypes is not None and active_subtype and active_subtype not in fld.subtypes:
                continue
            label_text = f"{fld.label} *" if fld.required else fld.label
            widget = self._create_field_widget(fld, str(prev_values.get(fld.key) or fld.default or ""))
            self.form_layout.addRow(label_text, widget)
        self._reset_form_scroll()

    def _create_field_widget(self, fld: FieldSpec, initial: str) -> QWidget:
        if fld.widget == "multiline":
            edit = QPlainTextEdit()
            edit.setPlaceholderText(fld.placeholder)
            edit.setMaximumHeight(64)
            edit.setPlainText(initial)
            edit.textChanged.connect(self._update_preview)
            self._field_widgets[fld.key] = edit
            return edit

        if fld.widget == "date_today":
            row = QWidget()
            hl = QHBoxLayout(row)
            hl.setContentsMargins(0, 0, 0, 0)
            hl.setSpacing(6)
            line = QLineEdit()
            line.setPlaceholderText(fld.placeholder or "ДД.ММ.ГГГГ")
            line.setText(initial)
            line.textChanged.connect(self._update_preview)
            today_btn = QPushButton("Сегодня")
            today_btn.clicked.connect(
                lambda _=False, target=line: target.setText(date.today().strftime("%d.%m.%Y"))
            )
            hl.addWidget(line, 1)
            hl.addWidget(today_btn)
            self._field_widgets[fld.key] = line
            return row

        line = QLineEdit()
        line.setPlaceholderText(fld.placeholder)
        line.setText(initial)
        line.textChanged.connect(self._update_preview)
        self._field_widgets[fld.key] = line
        return line

    def get_form_data(self) -> dict[str, str]:
        data: dict[str, str] = {}
        if self._current_subtype_id:
            data["subtype"] = self._current_subtype_id
        for key, widget in self._field_widgets.items():
            if isinstance(widget, QPlainTextEdit):
                data[key] = widget.toPlainText().strip()
            elif isinstance(widget, QLineEdit):
                data[key] = widget.text().strip()
        return data

    def set_field_value(self, key: str, value: str) -> None:
        widget = self._field_widgets.get(key)
        if isinstance(widget, QPlainTextEdit):
            widget.setPlainText(value)
        elif isinstance(widget, QLineEdit):
            widget.setText(value)

    def _update_preview(self) -> None:
        data = self.get_form_data()
        entry = format_bibliography_entry(self._current_type_id, data)
        self.preview_edit.setPlainText(entry)
        warnings = validate_source_fields(self._current_type_id, data)
        if warnings:
            self.validation_label.setText(" • " + "\n • ".join(warnings))
            self.validation_label.setStyleSheet(f"color: {theme_colors()['text_warning']};")
        elif entry:
            self.validation_label.setText("✓ Все обязательные поля заполнены корректно.")
            self.validation_label.setStyleSheet(f"color: {theme_colors()['text_ok']};")
        else:
            self.validation_label.setText("")

    def clear_form(self) -> None:
        for widget in self._field_widgets.values():
            if isinstance(widget, QPlainTextEdit):
                widget.clear()
            elif isinstance(widget, QLineEdit):
                widget.clear()
        self._reset_form_scroll()
        self._update_preview()

    def add_constructed_entry(self) -> str | None:
        entry = self.preview_edit.toPlainText().strip()
        if not entry:
            return None
        self._entries.append(entry)
        self._refresh_entries_list(select_row=len(self._entries) - 1)
        self._update_consistency_status()
        self.clear_form()
        return entry

    def copy_preview_to_clipboard(self) -> None:
        entry = self.preview_edit.toPlainText().strip()
        if entry:
            clipboard = QApplication.clipboard()
            if clipboard is not None:
                clipboard.setText(entry)
            self.validation_label.setText("✓ Строка скопирована в буфер обмена.")
            self.validation_label.setStyleSheet(f"color: {theme_colors()['text_info']};")

    # ------------------------------------------------------------------
    # Автозаполнение по URL / DOI (строго по явному клику)
    # ------------------------------------------------------------------

    def fetch_metadata_from_input(self) -> None:
        query = self.fetch_url_input.text().strip()
        if not query:
            self.fetch_status_label.setText("Введите URL (http/https) или DOI (10.xxxx/...).")
            self.fetch_status_label.setStyleSheet(f"color: {theme_colors()['text_warning']};")
            self.fetch_status_label.setVisible(True)
            return
        if self._fetch_worker is not None and self._fetch_worker.isRunning():
            return

        self.fetch_url_btn.setEnabled(False)
        self.fetch_url_btn.setText("Загрузка…")
        self.fetch_status_label.setText("Загружаю метаданные источника…")
        self.fetch_status_label.setStyleSheet(f"color: {theme_colors()['text_info']};")
        self.fetch_status_label.setVisible(True)

        worker = _BibFetchWorker(query, parent=self)
        worker.fetched.connect(self._on_fetch_succeeded)
        worker.failed.connect(self._on_fetch_failed)
        worker.finished.connect(self._on_fetch_finished)
        self._fetch_worker = worker
        worker.start()

    def _on_fetch_succeeded(self, meta: FetchedSourceMetadata) -> None:
        self.apply_fetched_metadata(meta)
        if meta.resolved_from == "url->crossref":
            msg = f"✓ Заполнено по Crossref (на странице найден DOI: {meta.doi}). Проверьте поля перед добавлением."
        elif meta.resolved_from == "crossref":
            msg = f"✓ Заполнено по Crossref (DOI: {meta.doi}). Проверьте поля перед добавлением."
        else:
            msg = "✓ Заполнено по метаданным страницы (URL). Проверьте поля перед добавлением."
        self.fetch_status_label.setText(msg)
        self.fetch_status_label.setStyleSheet(f"color: {theme_colors()['text_ok']};")
        self.fetch_status_label.setVisible(True)

    def _on_fetch_failed(self, message: str) -> None:
        self.fetch_status_label.setText(f"✗ {message}")
        self.fetch_status_label.setStyleSheet(f"color: {theme_colors()['text_error']};")
        self.fetch_status_label.setVisible(True)

    def _on_fetch_finished(self) -> None:
        self.fetch_url_btn.setEnabled(True)
        self.fetch_url_btn.setText("Заполнить по URL / DOI")
        self._fetch_worker = None

    def apply_fetched_metadata(self, meta: FetchedSourceMetadata) -> None:
        """Переключить тип/подтип источника и заполнить поля формы из ``meta``."""
        type_idx = self.type_combo.findData(meta.source_type)
        if type_idx >= 0:
            self.type_combo.blockSignals(True)
            try:
                self.type_combo.setCurrentIndex(type_idx)
            finally:
                self.type_combo.blockSignals(False)
            self._current_type_id = meta.source_type
            self._current_subtype_id = ""
            self._rebuild_form()

        if meta.subtype:
            sub_idx = self.subtype_combo.findData(meta.subtype)
            if sub_idx >= 0:
                self.subtype_combo.blockSignals(True)
                try:
                    self.subtype_combo.setCurrentIndex(sub_idx)
                finally:
                    self.subtype_combo.blockSignals(False)
                self._current_subtype_id = meta.subtype
                self._rebuild_fields_only(preserve_values=False)

        for key, value in meta.fields.items():
            self.set_field_value(key, value)
        self._update_preview()

    def closeEvent(self, event: QCloseEvent) -> None:  # noqa: N802
        if self._fetch_worker is not None and self._fetch_worker.isRunning():
            self._fetch_worker.wait(1500)
        super().closeEvent(event)

    # ------------------------------------------------------------------
    # Применение изменений в отчёт
    # ------------------------------------------------------------------

    def apply_to_report(self) -> str:
        new_md = self.build_result_markdown()
        enable_refs = bool(self._entries)
        self._working_markdown = new_md
        self._last_provider_snapshot = new_md
        self._has_pending_reordered_body = False
        self.apply_requested.emit(new_md, enable_refs)
        if self._on_apply is not None:
            self._on_apply(new_md, enable_refs)
        self.footer_hint.setText("✓ Список источников применён во вкладку 2.")
        self.footer_hint.setStyleSheet(f"color: {theme_colors()['text_ok']};")
        return new_md
