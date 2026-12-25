"""Диалог просмотра и редактирования JSON-профилей оформления (v2.0.0)."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QSplitter,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from core.models import (
    BODY_FONT_SIZES,
    BULLET_STYLES,
    CAPTION_DASHES,
    CONCLUSION_TITLES,
    DEFAULT_STYLE_NAMES,
    EM_DASH_MODES,
    NUMBERING_MODES,
    REFERENCES_TITLES,
    TABLE_CAPTION_ALIGNS,
    TABLE_CONTINUATION_ALIGNS,
)
from core.profiles import (
    STYLE_ROLE_LABELS,
    ProfileError,
    ProfileManager,
    StyleProfile,
)
from ui.theme import set_badge_style, theme_colors


class ProfileEditorDialog(QDialog):
    """Редактор встроенных (read-only) и пользовательских профилей оформления."""

    profiles_changed = Signal()

    def __init__(
        self,
        manager: ProfileManager | None = None,
        *,
        initial_profile_id: str | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Редактор профилей оформления")
        self.resize(980, 675)
        self.setMinimumSize(860, 560)

        self._manager = manager or ProfileManager()
        self._current_profile: StyleProfile | None = None
        self._loading = False
        self._style_edits: dict[str, QLineEdit] = {}

        self._build_ui()
        self._reload_list(select_id=initial_profile_id)

    def manager(self) -> ProfileManager:
        return self._manager

    def selected_profile_id(self) -> str | None:
        return self._current_profile.id if self._current_profile is not None else None

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(14, 14, 14, 14)
        root.setSpacing(10)

        header = QLabel(
            "Встроенные профили защищены от изменений: для настройки создайте копию "
            "кнопкой «Клонировать / Новый». Пользовательские профили хранятся в data/profiles/."
        )
        header.setObjectName("SectionHint")
        header.setWordWrap(True)
        root.addWidget(header)

        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.setChildrenCollapsible(False)

        # -- Левая панель: список профилей --
        left = QWidget()
        left.setMinimumWidth(330)
        left_lay = QVBoxLayout(left)
        left_lay.setContentsMargins(0, 0, 8, 0)
        left_lay.setSpacing(8)

        left_lbl = QLabel("Доступные профили")
        left_lay.addWidget(left_lbl)

        self.profiles_list = QListWidget()
        self.profiles_list.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.profiles_list.setTextElideMode(Qt.TextElideMode.ElideRight)
        self.profiles_list.currentItemChanged.connect(self._on_list_selection_changed)
        left_lay.addWidget(self.profiles_list, 1)

        btn_row_1 = QHBoxLayout()
        btn_row_1.setSpacing(6)
        self.clone_btn = QPushButton("Клонировать / Новый")
        self.clone_btn.setToolTip("Создать редактируемую копию выбранного профиля")
        self.clone_btn.clicked.connect(self.clone_current_profile)
        self.delete_btn = QPushButton("Удалить")
        self.delete_btn.setToolTip("Удалить выбранный пользовательский профиль")
        self.delete_btn.clicked.connect(self.delete_current_profile)
        btn_row_1.addWidget(self.clone_btn, 1)
        btn_row_1.addWidget(self.delete_btn)
        left_lay.addLayout(btn_row_1)

        btn_row_2 = QHBoxLayout()
        btn_row_2.setSpacing(6)
        self.import_btn = QPushButton("Импорт JSON...")
        self.import_btn.clicked.connect(self._on_import_clicked)
        self.export_btn = QPushButton("Экспорт JSON...")
        self.export_btn.clicked.connect(self._on_export_clicked)
        btn_row_2.addWidget(self.import_btn, 1)
        btn_row_2.addWidget(self.export_btn, 1)
        left_lay.addLayout(btn_row_2)

        splitter.addWidget(left)

        # -- Правая панель: редактор --
        right = QWidget()
        right_lay = QVBoxLayout(right)
        right_lay.setContentsMargins(8, 0, 0, 0)
        right_lay.setSpacing(8)

        # Баннер режима (встроенный / пользовательский)
        self.mode_banner = QFrame()
        self.mode_banner.setObjectName("EditorToolbar")
        banner_lay = QHBoxLayout(self.mode_banner)
        banner_lay.setContentsMargins(10, 6, 10, 6)
        banner_lay.setSpacing(8)
        self.mode_badge = QLabel("Встроенный")
        set_badge_style(self.mode_badge, "neutral", "Встроенный")
        self.mode_hint = QLabel("Только чтение — клонируйте для правок.")
        self.mode_hint.setObjectName("SectionHint")
        self.mode_hint.setWordWrap(True)
        self.banner_clone_btn = QPushButton("Клонировать")
        self.banner_clone_btn.setToolTip("Клонировать выбранный профиль для редактирования")
        self.banner_clone_btn.clicked.connect(self.clone_current_profile)
        banner_lay.addWidget(self.mode_badge)
        banner_lay.addWidget(self.mode_hint, 1)
        banner_lay.addWidget(self.banner_clone_btn)
        right_lay.addWidget(self.mode_banner)

        self.tabs = QTabWidget()
        self.tabs.addTab(self._build_page_text_tab(), "Страница и текст")
        self.tabs.addTab(self._build_headings_tab(), "Заголовки")
        self.tabs.addTab(self._build_objects_code_tab(), "Таблицы и код")
        self.tabs.addTab(self._build_style_names_tab(), "Стили Word")
        right_lay.addWidget(self.tabs, 1)

        self.status_label = QLabel("")
        self.status_label.setWordWrap(True)
        self.status_label.setObjectName("SectionHint")
        right_lay.addWidget(self.status_label)

        footer = QHBoxLayout()
        footer.setSpacing(8)
        self.save_btn = QPushButton("Сохранить профиль")
        self.save_btn.setProperty("accent", True)
        self.save_btn.clicked.connect(self.save_current_profile)
        self.close_btn = QPushButton("Закрыть")
        self.close_btn.clicked.connect(self.accept)
        footer.addStretch(1)
        footer.addWidget(self.save_btn)
        footer.addWidget(self.close_btn)
        right_lay.addLayout(footer)

        splitter.addWidget(right)
        splitter.setStretchFactor(0, 0)
        splitter.setStretchFactor(1, 1)
        splitter.setSizes([345, 615])
        root.addWidget(splitter, 1)

    def _build_page_text_tab(self) -> QWidget:
        tab = QWidget()
        form = QFormLayout(tab)
        form.setSpacing(8)
        form.setContentsMargins(12, 12, 12, 12)

        self.id_edit = QLineEdit()
        self.id_edit.setReadOnly(True)
        form.addRow("Идентификатор (id):", self.id_edit)

        self.name_edit = QLineEdit()
        form.addRow("Название:", self.name_edit)

        self.desc_edit = QLineEdit()
        form.addRow("Описание:", self.desc_edit)

        margins_row = QHBoxLayout()
        margins_row.setSpacing(6)
        self.margin_top_spin = self._make_cm_spin(2.0)
        self.margin_bottom_spin = self._make_cm_spin(2.0)
        self.margin_left_spin = self._make_cm_spin(3.0)
        self.margin_right_spin = self._make_cm_spin(1.5)
        for lbl, sp in (
            ("В:", self.margin_top_spin),
            ("Н:", self.margin_bottom_spin),
            ("Л:", self.margin_left_spin),
            ("П:", self.margin_right_spin),
        ):
            margins_row.addWidget(QLabel(lbl))
            margins_row.addWidget(sp)
        form.addRow("Поля A4 (см):", margins_row)

        self.font_name_edit = QLineEdit("Times New Roman")
        form.addRow("Шрифт основного текста:", self.font_name_edit)

        self.body_font_size_combo = QComboBox()
        for size in BODY_FONT_SIZES:
            self.body_font_size_combo.addItem(f"{size} пт", size)
        form.addRow("Кегль основного текста:", self.body_font_size_combo)

        self.line_spacing_spin = QDoubleSpinBox()
        self.line_spacing_spin.setRange(1.0, 2.5)
        self.line_spacing_spin.setSingleStep(0.05)
        self.line_spacing_spin.setDecimals(2)
        self.line_spacing_spin.setValue(1.5)
        form.addRow("Межстрочный интервал:", self.line_spacing_spin)

        self.first_line_spin = QDoubleSpinBox()
        self.first_line_spin.setRange(0.0, 4.0)
        self.first_line_spin.setSingleStep(0.05)
        self.first_line_spin.setDecimals(2)
        self.first_line_spin.setSuffix(" см")
        self.first_line_spin.setValue(1.25)
        form.addRow("Красная строка:", self.first_line_spin)

        self.em_dash_combo = QComboBox()
        for val, lbl in EM_DASH_MODES:
            self.em_dash_combo.addItem(lbl, val)
        form.addRow("Тире в тексте:", self.em_dash_combo)

        self.caption_dash_combo = QComboBox()
        for dash in CAPTION_DASHES:
            label = "Короткое тире «–»" if dash == "–" else "Длинное тире «—»"
            self.caption_dash_combo.addItem(label, dash)
        form.addRow("Разделитель в подписях:", self.caption_dash_combo)

        self.bullet_style_combo = QComboBox()
        for val, lbl in BULLET_STYLES:
            self.bullet_style_combo.addItem(lbl, val)
        form.addRow("Маркер списка:", self.bullet_style_combo)

        return tab

    def _build_headings_tab(self) -> QWidget:
        tab = QWidget()
        lay = QVBoxLayout(tab)
        lay.setContentsMargins(12, 12, 12, 12)
        lay.setSpacing(10)

        self.use_guap_styles_check = QCheckBox(
            "Создавать и применять официальные именованные стили Word ГУАП"
        )
        self.section_page_breaks_check = QCheckBox(
            "Начинать каждый раздел H1 с новой страницы"
        )
        self.suppress_hyphens_check = QCheckBox(
            "Запрещать автоматические переносы в заголовках (w:suppressAutoHyphens)"
        )
        for chk in (
            self.use_guap_styles_check,
            self.section_page_breaks_check,
            self.suppress_hyphens_check,
        ):
            lay.addWidget(chk)

        form = QFormLayout()
        form.setSpacing(8)
        self.conclusion_title_combo = QComboBox()
        for title in CONCLUSION_TITLES:
            self.conclusion_title_combo.addItem(title, title)
        form.addRow("Итоговый раздел:", self.conclusion_title_combo)

        self.references_title_combo = QComboBox()
        self.references_title_combo.setEditable(True)
        for title in REFERENCES_TITLES:
            self.references_title_combo.addItem(title)
        form.addRow("Заголовок списка источников:", self.references_title_combo)
        lay.addLayout(form)
        lay.addStretch(1)
        return tab

    def _build_objects_code_tab(self) -> QWidget:
        tab = QWidget()
        lay = QVBoxLayout(tab)
        lay.setContentsMargins(12, 12, 12, 12)
        lay.setSpacing(10)

        form = QFormLayout()
        form.setSpacing(8)

        self.numbering_mode_combo = QComboBox()
        for val, lbl in NUMBERING_MODES:
            self.numbering_mode_combo.addItem(lbl, val)
        form.addRow("Нумерация объектов:", self.numbering_mode_combo)

        self.table_caption_align_combo = QComboBox()
        for val, lbl in TABLE_CAPTION_ALIGNS:
            self.table_caption_align_combo.addItem(lbl, val)
        form.addRow("Выравнивание подписи таблицы:", self.table_caption_align_combo)

        self.table_continuation_check = QCheckBox(
            "Повтор шапки и нумерация столбцов при переносе длинных таблиц"
        )
        form.addRow(self.table_continuation_check)

        self.table_continuation_align_combo = QComboBox()
        for val, lbl in TABLE_CONTINUATION_ALIGNS:
            self.table_continuation_align_combo.addItem(lbl, val)
        form.addRow("Выравнивание «Продолжение таблицы»:", self.table_continuation_align_combo)

        self.code_font_name_edit = QLineEdit("Courier New")
        form.addRow("Шрифт листингов кода:", self.code_font_name_edit)

        self.code_font_size_spin = QSpinBox()
        self.code_font_size_spin.setRange(6, 16)
        self.code_font_size_spin.setSuffix(" пт")
        self.code_font_size_spin.setValue(10)
        form.addRow("Кегль кода:", self.code_font_size_spin)

        self.auto_move_code_check = QCheckBox(
            "Автоматически выносить длинный код в приложение"
        )
        form.addRow(self.auto_move_code_check)

        self.code_appendix_threshold_spin = QSpinBox()
        self.code_appendix_threshold_spin.setRange(10, 1000)
        self.code_appendix_threshold_spin.setSuffix(" строк")
        self.code_appendix_threshold_spin.setValue(60)
        form.addRow("Порог переноса кода:", self.code_appendix_threshold_spin)

        lay.addLayout(form)
        lay.addStretch(1)
        return tab

    def _build_style_names_tab(self) -> QWidget:
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        inner = QWidget()
        form = QFormLayout(inner)
        form.setContentsMargins(12, 12, 12, 12)
        form.setSpacing(6)
        self._style_edits.clear()
        for role, label in STYLE_ROLE_LABELS:
            edit = QLineEdit(DEFAULT_STYLE_NAMES[role])
            self._style_edits[role] = edit
            form.addRow(f"{label}:", edit)
        scroll.setWidget(inner)
        return scroll

    @staticmethod
    def _make_cm_spin(default: float) -> QDoubleSpinBox:
        sp = QDoubleSpinBox()
        sp.setRange(0.5, 6.0)
        sp.setSingleStep(0.1)
        sp.setDecimals(2)
        sp.setValue(default)
        return sp

    def _set_status(self, message: str, *, error: bool = False) -> None:
        self.status_label.setText(message)
        colors = theme_colors()
        color = colors["text_error"] if error else colors["text_ok"]
        self.status_label.setStyleSheet(f"color: {color};" if message else "")

    def _reload_list(self, select_id: str | None = None) -> None:
        self._loading = True
        try:
            self.profiles_list.clear()
            profiles = self._manager.list_profiles()
            target_row = 0

            builtins = [p for p in profiles if p.builtin]
            users = [p for p in profiles if not p.builtin]

            def _add_header(text: str) -> None:
                hdr = QListWidgetItem(text)
                hdr.setFlags(Qt.ItemFlag.NoItemFlags)
                font = hdr.font()
                font.setBold(True)
                hdr.setFont(font)
                self.profiles_list.addItem(hdr)

            def _add_profile_item(p: StyleProfile) -> int:
                prefix = "[Встр.] " if p.builtin else "[Польз.] "
                item = QListWidgetItem(f"{prefix}{p.name}")
                item.setData(Qt.ItemDataRole.UserRole, p.id)
                item.setToolTip(p.description or p.id)
                self.profiles_list.addItem(item)
                return self.profiles_list.count() - 1

            first_selectable = -1
            if builtins:
                _add_header("— Встроенные профили —")
                for p in builtins:
                    row = _add_profile_item(p)
                    if first_selectable < 0:
                        first_selectable = row
                    if select_id and p.id == select_id:
                        target_row = row

            if users:
                _add_header("— Пользовательские профили —")
                for p in users:
                    row = _add_profile_item(p)
                    if first_selectable < 0:
                        first_selectable = row
                    if select_id and p.id == select_id:
                        target_row = row

            if target_row == 0 and first_selectable >= 0:
                target_row = first_selectable
            if self.profiles_list.count() > 0 and target_row >= 0:
                self.profiles_list.setCurrentRow(target_row)
        finally:
            self._loading = False
        self._on_list_selection_changed(self.profiles_list.currentItem(), None)

    def _on_list_selection_changed(
        self,
        current: QListWidgetItem | None,
        _previous: QListWidgetItem | None,
    ) -> None:
        if self._loading or current is None:
            return
        profile_id = current.data(Qt.ItemDataRole.UserRole)
        if not profile_id:
            return
        profile = self._manager.get(str(profile_id))
        if profile is None:
            return
        self._load_profile_into_form(profile)

    def _load_profile_into_form(self, profile: StyleProfile) -> None:
        self._loading = True
        try:
            self._current_profile = profile
            self.id_edit.setText(profile.id)
            self.name_edit.setText(profile.name)
            self.desc_edit.setText(profile.description)
            self.desc_edit.setCursorPosition(0)
            self.margin_top_spin.setValue(profile.margin_top_cm)
            self.margin_bottom_spin.setValue(profile.margin_bottom_cm)
            self.margin_left_spin.setValue(profile.margin_left_cm)
            self.margin_right_spin.setValue(profile.margin_right_cm)
            self.font_name_edit.setText(profile.font_name)
            self._set_combo(self.body_font_size_combo, profile.body_font_size)
            self.line_spacing_spin.setValue(profile.line_spacing)
            self.first_line_spin.setValue(profile.first_line_indent_cm)
            self._set_combo(self.em_dash_combo, profile.em_dash_mode)
            self._set_combo(self.caption_dash_combo, profile.caption_dash)
            self._set_combo(self.bullet_style_combo, profile.bullet_style)
            self.use_guap_styles_check.setChecked(profile.use_guap_styles)
            self.section_page_breaks_check.setChecked(profile.section_page_breaks)
            self.suppress_hyphens_check.setChecked(profile.suppress_heading_hyphens)
            self._set_combo(self.conclusion_title_combo, profile.conclusion_title)
            self.references_title_combo.setCurrentText(profile.references_title)
            self._set_combo(self.numbering_mode_combo, profile.numbering_mode)
            self._set_combo(self.table_caption_align_combo, profile.table_caption_align)
            self.table_continuation_check.setChecked(profile.table_continuation)
            self._set_combo(
                self.table_continuation_align_combo, profile.table_continuation_align
            )
            self.code_font_name_edit.setText(profile.code_font_name)
            self.code_font_size_spin.setValue(profile.code_font_size)
            self.auto_move_code_check.setChecked(profile.auto_move_long_code_to_appendix)
            self.code_appendix_threshold_spin.setValue(profile.code_appendix_line_threshold)
            for role, edit in self._style_edits.items():
                edit.setText(profile.style_names.get(role, DEFAULT_STYLE_NAMES[role]))

            editable = not profile.builtin
            self._set_form_editable(editable)
            if profile.builtin:
                set_badge_style(self.mode_badge, "neutral", "Встроенный")
                self.mode_hint.setText("Режим просмотра — нажмите «Клонировать для редактирования».")
                self.banner_clone_btn.setVisible(True)
            else:
                set_badge_style(self.mode_badge, "ok", "Пользовательский")
                self.mode_hint.setText("Можно редактировать, сохранять, экспортировать и удалять.")
                self.banner_clone_btn.setVisible(False)
            self.delete_btn.setEnabled(editable)
            self.save_btn.setEnabled(editable)
        finally:
            self._loading = False
        self._set_status("")

    def _set_form_editable(self, editable: bool) -> None:
        widgets = (
            self.name_edit,
            self.desc_edit,
            self.margin_top_spin,
            self.margin_bottom_spin,
            self.margin_left_spin,
            self.margin_right_spin,
            self.font_name_edit,
            self.body_font_size_combo,
            self.line_spacing_spin,
            self.first_line_spin,
            self.em_dash_combo,
            self.caption_dash_combo,
            self.bullet_style_combo,
            self.use_guap_styles_check,
            self.section_page_breaks_check,
            self.suppress_hyphens_check,
            self.conclusion_title_combo,
            self.references_title_combo,
            self.numbering_mode_combo,
            self.table_caption_align_combo,
            self.table_continuation_check,
            self.table_continuation_align_combo,
            self.code_font_name_edit,
            self.code_font_size_spin,
            self.auto_move_code_check,
            self.code_appendix_threshold_spin,
            *self._style_edits.values(),
        )
        for w in widgets:
            w.setEnabled(editable)

    @staticmethod
    def _set_combo(combo: QComboBox, value: object) -> None:
        idx = combo.findData(value)
        if idx >= 0:
            combo.setCurrentIndex(idx)

    def _build_profile_from_form(self) -> StyleProfile:
        if self._current_profile is None:
            raise ProfileError("Профиль не выбран.")
        style_names = {
            role: edit.text().strip() or DEFAULT_STYLE_NAMES[role]
            for role, edit in self._style_edits.items()
        }
        return StyleProfile.from_dict(
            {
                "id": self._current_profile.id,
                "name": self.name_edit.text().strip(),
                "description": self.desc_edit.text().strip(),
                "builtin": False,
                "schema_version": 1,
                "margin_top_cm": self.margin_top_spin.value(),
                "margin_bottom_cm": self.margin_bottom_spin.value(),
                "margin_left_cm": self.margin_left_spin.value(),
                "margin_right_cm": self.margin_right_spin.value(),
                "font_name": self.font_name_edit.text().strip(),
                "body_font_size": int(self.body_font_size_combo.currentData() or 12),
                "line_spacing": round(self.line_spacing_spin.value(), 2),
                "first_line_indent_cm": round(self.first_line_spin.value(), 2),
                "em_dash_mode": str(self.em_dash_combo.currentData() or "en_dash"),
                "caption_dash": str(self.caption_dash_combo.currentData() or "–"),
                "bullet_style": str(self.bullet_style_combo.currentData() or "hyphen"),
                "use_guap_styles": self.use_guap_styles_check.isChecked(),
                "section_page_breaks": self.section_page_breaks_check.isChecked(),
                "suppress_heading_hyphens": self.suppress_hyphens_check.isChecked(),
                "conclusion_title": str(self.conclusion_title_combo.currentData() or "Выводы"),
                "references_title": self.references_title_combo.currentText().strip(),
                "numbering_mode": str(self.numbering_mode_combo.currentData() or "continuous"),
                "table_caption_align": str(
                    self.table_caption_align_combo.currentData() or "right"
                ),
                "table_continuation": self.table_continuation_check.isChecked(),
                "table_continuation_align": str(
                    self.table_continuation_align_combo.currentData() or "left"
                ),
                "code_font_name": self.code_font_name_edit.text().strip(),
                "code_font_size": self.code_font_size_spin.value(),
                "auto_move_long_code_to_appendix": self.auto_move_code_check.isChecked(),
                "code_appendix_line_threshold": self.code_appendix_threshold_spin.value(),
                "style_names": style_names,
            },
            force_builtin=False,
        )

    def clone_current_profile(self) -> StyleProfile | None:
        source_id = self._current_profile.id if self._current_profile else None
        if not source_id:
            source_id = self._manager.get_default().id
        try:
            cloned = self._manager.clone_profile(source_id)
        except ProfileError as exc:
            self._set_status(str(exc), error=True)
            return None
        self._reload_list(select_id=cloned.id)
        self._set_status(f"Создан пользовательский профиль «{cloned.name}».")
        self.profiles_changed.emit()
        return cloned

    def save_current_profile(self) -> bool:
        if self._current_profile is None or self._current_profile.builtin:
            self._set_status("Встроенный профиль нельзя перезаписывать — клонируйте его.", error=True)
            return False
        try:
            updated = self._build_profile_from_form()
            self._manager.save_profile(updated)
        except ProfileError as exc:
            self._set_status(str(exc), error=True)
            return False
        self._reload_list(select_id=updated.id)
        self._set_status(f"Профиль «{updated.name}» сохранён.")
        self.profiles_changed.emit()
        return True

    def delete_current_profile(self) -> bool:
        if self._current_profile is None or self._current_profile.builtin:
            self._set_status("Встроенный профиль нельзя удалить.", error=True)
            return False
        target_id = self._current_profile.id
        target_name = self._current_profile.name
        try:
            self._manager.delete_profile(target_id)
        except ProfileError as exc:
            self._set_status(str(exc), error=True)
            return False
        self._reload_list(select_id=self._manager.get_default().id)
        self._set_status(f"Профиль «{target_name}» удалён.")
        self.profiles_changed.emit()
        return True

    def import_profile_from_path(self, path: str | Path) -> StyleProfile | None:
        try:
            imported = self._manager.import_profile(path)
        except ProfileError as exc:
            self._set_status(f"Ошибка импорта: {exc}", error=True)
            return None
        self._reload_list(select_id=imported.id)
        self._set_status(f"Импортирован профиль «{imported.name}».")
        self.profiles_changed.emit()
        return imported

    def export_profile_to_path(self, path: str | Path) -> bool:
        if self._current_profile is None:
            return False
        try:
            self._manager.export_profile(self._current_profile.id, path)
        except ProfileError as exc:
            self._set_status(f"Ошибка экспорта: {exc}", error=True)
            return False
        self._set_status(f"Экспортирован в {path}.")
        return True

    def _on_import_clicked(self) -> None:
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Импорт профиля оформления",
            "",
            "JSON-профиль (*.json);;Все файлы (*.*)",
        )
        if not file_path:
            return
        result = self.import_profile_from_path(file_path)
        if result is None:
            QMessageBox.warning(self, "Импорт профиля", self.status_label.text())

    def _on_export_clicked(self) -> None:
        if self._current_profile is None:
            return
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "Экспорт профиля оформления",
            f"{self._current_profile.id}.json",
            "JSON-профиль (*.json)",
        )
        if not file_path:
            return
        ok = self.export_profile_to_path(file_path)
        if not ok:
            QMessageBox.warning(self, "Экспорт профиля", self.status_label.text())
