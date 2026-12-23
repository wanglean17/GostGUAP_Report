"""Переиспользуемый виджет формы титульного листа ГУАП."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Signal
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from core.models import (
    BODY_FONT_SIZES,
    BULLET_STYLES,
    CONCLUSION_TITLES,
    COURSE_LABELS,
    DEFAULT_PROFILE_ID,
    DEFAULT_STYLE_NAMES,
    EM_DASH_MODES,
    FLOWCHART_ARROW_STYLES,
    NUMBERING_MODES,
    TABLE_CAPTION_ALIGNS,
    TABLE_CONTINUATION_ALIGNS,
    TEACHER_POSITIONS,
    TITLE_HEADER_MODES,
    WORK_TYPES,
    ReportOptions,
    TitleData,
)
from core.profiles import ProfileManager
from core.presets import DEFAULT_PRESETS_PATH, PresetsStore, load_presets, save_presets


class TitleFormWidget(QWidget):
    """Форма редактирования всех полей титульного листа (AGENTS.md §3.10)."""

    data_changed = Signal()
    presets_updated = Signal(object)

    def __init__(
        self,
        presets: PresetsStore | None = None,
        presets_path: Path | str = DEFAULT_PRESETS_PATH,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._presets_path = Path(presets_path)
        self._presets = presets if presets is not None else load_presets(self._presets_path)
        self._title_hints: dict[str, str] = {}
        self._updating = False

        self._build_ui()
        self._reload_preset_combos()
        self.apply_student_defaults()

    # ------------------------------------------------------------------
    # Построение UI
    # ------------------------------------------------------------------

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(10)

        # Панель подсказок из Markdown (появляется, если парсер извлёк ## Титульный лист)
        hints_bar = QHBoxLayout()
        hints_bar.setSpacing(8)
        self.hints_label = QLabel("Подсказки из текста: не найдены")
        self.hints_label.setObjectName("MutedLabel")
        self.apply_hints_btn = QPushButton("Применить подсказки из текста")
        self.apply_hints_btn.setEnabled(False)
        self.apply_hints_btn.clicked.connect(self.apply_title_hints)
        hints_bar.addWidget(self.hints_label, 1)
        hints_bar.addWidget(self.apply_hints_btn)
        root.addLayout(hints_bar)

        # 1. Блок «Работа и дисциплина»
        work_group = QGroupBox("Работа и дисциплина")
        work_form = QFormLayout(work_group)
        work_form.setSpacing(8)

        type_num_row = QHBoxLayout()
        type_num_row.setSpacing(8)
        self.work_type_combo = QComboBox()
        self.work_type_combo.addItems(list(WORK_TYPES))
        self.work_number_edit = QLineEdit("1")
        self.work_number_edit.setPlaceholderText("№")
        self.work_number_edit.setMaximumWidth(90)
        type_num_row.addWidget(self.work_type_combo, 1)
        type_num_row.addWidget(QLabel("№"))
        type_num_row.addWidget(self.work_number_edit)
        work_form.addRow("Тип и номер работы:", type_num_row)

        self.work_title_edit = QLineEdit()
        self.work_title_edit.setPlaceholderText("Например: Исследование алгоритмов сортировки")
        work_form.addRow("Название работы:", self.work_title_edit)

        course_preset_row = QHBoxLayout()
        course_preset_row.setSpacing(6)
        self.course_preset_combo = QComboBox()
        self.course_preset_combo.currentIndexChanged.connect(self._on_course_preset_selected)
        self.save_course_btn = QPushButton("Сохранить в пресеты")
        self.save_course_btn.clicked.connect(self._save_course_preset)
        course_preset_row.addWidget(self.course_preset_combo, 1)
        course_preset_row.addWidget(self.save_course_btn)
        work_form.addRow("Пресет дисциплины:", course_preset_row)

        course_row = QHBoxLayout()
        course_row.setSpacing(8)
        self.course_label_combo = QComboBox()
        self.course_label_combo.addItems(list(COURSE_LABELS))
        self.course_label_combo.setMaximumWidth(155)
        self.course_name_edit = QLineEdit()
        self.course_name_edit.setPlaceholderText("Название дисциплины (без кавычек «»)")
        course_row.addWidget(self.course_label_combo)
        course_row.addWidget(self.course_name_edit, 1)
        work_form.addRow("Дисциплина / курс:", course_row)

        root.addWidget(work_group)

        # 2. Блок «Преподаватель и кафедра»
        teacher_group = QGroupBox("Преподаватель и кафедра")
        teacher_form = QFormLayout(teacher_group)
        teacher_form.setSpacing(8)

        self.department_edit = QLineEdit("41")
        self.department_edit.setPlaceholderText("41")
        self.department_edit.setMaximumWidth(120)
        teacher_form.addRow("Номер кафедры:", self.department_edit)

        teacher_preset_row = QHBoxLayout()
        teacher_preset_row.setSpacing(6)
        self.teacher_preset_combo = QComboBox()
        self.teacher_preset_combo.currentIndexChanged.connect(self._on_teacher_preset_selected)
        self.save_teacher_btn = QPushButton("Сохранить в пресеты")
        self.save_teacher_btn.clicked.connect(self._save_teacher_preset)
        teacher_preset_row.addWidget(self.teacher_preset_combo, 1)
        teacher_preset_row.addWidget(self.save_teacher_btn)
        teacher_form.addRow("Пресет преподавателя:", teacher_preset_row)

        self.teacher_position_combo = QComboBox()
        self.teacher_position_combo.setEditable(True)
        self.teacher_position_combo.addItems(list(TEACHER_POSITIONS))
        self.teacher_position_combo.setCurrentText("Старший преподаватель")
        teacher_form.addRow("Должность:", self.teacher_position_combo)

        self.teacher_name_edit = QLineEdit()
        self.teacher_name_edit.setPlaceholderText("И. О. Фамилия")
        teacher_form.addRow("ФИО преподавателя:", self.teacher_name_edit)

        root.addWidget(teacher_group)

        # 3. Блок «Студент и год»
        student_group = QGroupBox("Студент и год")
        student_form = QFormLayout(student_group)
        student_form.setSpacing(8)

        group_year_row = QHBoxLayout()
        group_year_row.setSpacing(8)
        self.student_group_edit = QLineEdit()
        self.student_group_edit.setPlaceholderText("4517")
        self.year_edit = QLineEdit()
        self.year_edit.setPlaceholderText("2026")
        self.year_edit.setMaximumWidth(100)
        group_year_row.addWidget(self.student_group_edit, 1)
        group_year_row.addWidget(QLabel("Год:"))
        group_year_row.addWidget(self.year_edit)
        student_form.addRow("Группа:", group_year_row)

        student_row = QHBoxLayout()
        student_row.setSpacing(6)
        self.student_name_edit = QLineEdit()
        self.student_name_edit.setPlaceholderText("И. О. Фамилия")
        self.save_student_btn = QPushButton("Сохранить в пресеты")
        self.save_student_btn.setToolTip(
            "Сохранить ФИО, группу, кафедру и год как значения по умолчанию"
        )
        self.save_student_btn.clicked.connect(self._save_student_defaults)
        student_row.addWidget(self.student_name_edit, 1)
        student_row.addWidget(self.save_student_btn)
        student_form.addRow("ФИО студента:", student_row)

        root.addWidget(student_group)

        # Подключение сигналов изменения
        for edit in (
            self.work_number_edit,
            self.work_title_edit,
            self.course_name_edit,
            self.department_edit,
            self.teacher_name_edit,
            self.student_group_edit,
            self.student_name_edit,
            self.year_edit,
        ):
            edit.textChanged.connect(self._emit_changed)

        for combo in (
            self.work_type_combo,
            self.course_label_combo,
            self.teacher_position_combo,
        ):
            combo.currentTextChanged.connect(self._emit_changed)

    def _emit_changed(self) -> None:
        if not self._updating:
            self.data_changed.emit()

    # ------------------------------------------------------------------
    # Пресеты
    # ------------------------------------------------------------------

    def presets(self) -> PresetsStore:
        return self._presets

    def set_presets(self, presets: PresetsStore) -> None:
        self._presets = presets
        self._reload_preset_combos()

    def apply_student_defaults(self) -> None:
        self._updating = True
        try:
            s = self._presets.student
            self.department_edit.setText(s.department)
            self.student_group_edit.setText(s.student_group)
            self.student_name_edit.setText(s.student_name)
            self.year_edit.setText(s.year)
        finally:
            self._updating = False

    def _reload_preset_combos(self) -> None:
        self._updating = True
        try:
            self.teacher_preset_combo.clear()
            self.teacher_preset_combo.addItem("— Выбрать преподавателя —", None)
            for teacher in self._presets.teachers:
                label = f"{teacher.name} ({teacher.position})"
                self.teacher_preset_combo.addItem(label, teacher)

            self.course_preset_combo.clear()
            self.course_preset_combo.addItem("— Выбрать дисциплину —", None)
            for course in self._presets.courses:
                self.course_preset_combo.addItem(course.name, course)
        finally:
            self._updating = False

    def _on_teacher_preset_selected(self, index: int) -> None:
        if self._updating or index <= 0:
            return
        teacher = self.teacher_preset_combo.itemData(index)
        if teacher is None:
            return
        self._updating = True
        try:
            self.teacher_name_edit.setText(teacher.name)
            self.teacher_position_combo.setCurrentText(teacher.position)
        finally:
            self._updating = False
        self.data_changed.emit()

    def _on_course_preset_selected(self, index: int) -> None:
        if self._updating or index <= 0:
            return
        course = self.course_preset_combo.itemData(index)
        if course is None:
            return
        self._updating = True
        try:
            self.course_name_edit.setText(course.name)
            idx = self.course_label_combo.findText(course.label)
            if idx >= 0:
                self.course_label_combo.setCurrentIndex(idx)
        finally:
            self._updating = False
        self.data_changed.emit()

    def _save_teacher_preset(self) -> None:
        name = self.teacher_name_edit.text().strip()
        position = self.teacher_position_combo.currentText().strip() or "Старший преподаватель"
        if not name:
            QMessageBox.warning(self, "Пресет преподавателя", "Введите ФИО преподавателя.")
            return
        self._presets.add_teacher(name, position)
        save_presets(self._presets, self._presets_path)
        self._reload_preset_combos()
        self.presets_updated.emit(self._presets)

    def _save_course_preset(self) -> None:
        name = self.course_name_edit.text().strip()
        label = self.course_label_combo.currentText().strip() or "по дисциплине:"
        if not name:
            QMessageBox.warning(self, "Пресет дисциплины", "Введите название дисциплины.")
            return
        self._presets.add_course(name, label)
        save_presets(self._presets, self._presets_path)
        self._reload_preset_combos()
        self.presets_updated.emit(self._presets)

    def _save_student_defaults(self) -> None:
        self._presets.student.department = self.department_edit.text().strip() or "41"
        self._presets.student.student_group = self.student_group_edit.text().strip()
        self._presets.student.student_name = self.student_name_edit.text().strip()
        self._presets.student.year = self.year_edit.text().strip() or "2026"
        save_presets(self._presets, self._presets_path)
        self.presets_updated.emit(self._presets)

    # ------------------------------------------------------------------
    # Подсказки из Markdown (## Титульный лист)
    # ------------------------------------------------------------------

    def set_title_hints(self, hints: dict[str, str] | None) -> None:
        self._title_hints = dict(hints or {})
        count = len(self._title_hints)
        if count > 0:
            self.hints_label.setText(
                f"Из блока «## Титульный лист» найдено полей: {count}"
            )
            self.apply_hints_btn.setEnabled(True)
        else:
            self.hints_label.setText("Подсказки из текста: не найдены")
            self.apply_hints_btn.setEnabled(False)

    def apply_title_hints(self) -> int:
        if not self._title_hints:
            return 0
        applied = 0
        self._updating = True
        try:
            h = self._title_hints
            if "department" in h:
                self.department_edit.setText(h["department"])
                applied += 1
            if "teacher_position" in h:
                self.teacher_position_combo.setCurrentText(h["teacher_position"])
                applied += 1
            if "teacher_name" in h:
                self.teacher_name_edit.setText(h["teacher_name"])
                applied += 1
            if "work_type" in h:
                idx = self.work_type_combo.findText(h["work_type"])
                if idx >= 0:
                    self.work_type_combo.setCurrentIndex(idx)
                    applied += 1
            if "work_number" in h:
                self.work_number_edit.setText(h["work_number"])
                applied += 1
            if "work_title" in h:
                self.work_title_edit.setText(h["work_title"])
                applied += 1
            if "course_label" in h:
                idx = self.course_label_combo.findText(h["course_label"])
                if idx >= 0:
                    self.course_label_combo.setCurrentIndex(idx)
                    applied += 1
            if "course_name" in h:
                self.course_name_edit.setText(h["course_name"])
                applied += 1
            if "student_group" in h:
                self.student_group_edit.setText(h["student_group"])
                applied += 1
            if "student_name" in h:
                self.student_name_edit.setText(h["student_name"])
                applied += 1
            if "year" in h:
                self.year_edit.setText(h["year"])
                applied += 1
        finally:
            self._updating = False
        if applied:
            self.data_changed.emit()
        return applied

    # ------------------------------------------------------------------
    # Геттер / сеттер TitleData
    # ------------------------------------------------------------------

    def get_title_data(self) -> TitleData:
        return TitleData(
            department=self.department_edit.text().strip() or "41",
            teacher_position=self.teacher_position_combo.currentText().strip(),
            teacher_name=self.teacher_name_edit.text().strip(),
            work_type=self.work_type_combo.currentText().strip() or "ЛАБОРАТОРНОЙ",
            work_number=self.work_number_edit.text().strip() or "1",
            work_title=self.work_title_edit.text().strip(),
            course_label=self.course_label_combo.currentText().strip() or "по дисциплине:",
            course_name=self.course_name_edit.text().strip(),
            student_group=self.student_group_edit.text().strip(),
            student_name=self.student_name_edit.text().strip(),
            year=self.year_edit.text().strip() or "2026",
        )

    def set_title_data(self, data: TitleData) -> None:
        self._updating = True
        try:
            self.department_edit.setText(data.department)
            self.teacher_position_combo.setCurrentText(data.teacher_position)
            self.teacher_name_edit.setText(data.teacher_name)
            wt_idx = self.work_type_combo.findText(data.work_type)
            if wt_idx >= 0:
                self.work_type_combo.setCurrentIndex(wt_idx)
            self.work_number_edit.setText(data.work_number)
            self.work_title_edit.setText(data.work_title)
            cl_idx = self.course_label_combo.findText(data.course_label)
            if cl_idx >= 0:
                self.course_label_combo.setCurrentIndex(cl_idx)
            self.course_name_edit.setText(data.course_name)
            self.student_group_edit.setText(data.student_group)
            self.student_name_edit.setText(data.student_name)
            self.year_edit.setText(data.year)
        finally:
            self._updating = False
        self.data_changed.emit()


class ReportOptionsWidget(QGroupBox):
    """Блок «Настройки сборки отчёта» (параметры ГОСТ ГУАП v1.0.2)."""

    options_changed = Signal()
    manage_profiles_requested = Signal()

    def __init__(
        self,
        parent: QWidget | None = None,
        *,
        profile_manager: ProfileManager | None = None,
    ) -> None:
        super().__init__("Настройки сборки отчёта", parent)
        self._updating = False
        self._profile_manager = profile_manager or ProfileManager()
        self._profile_id = DEFAULT_PROFILE_ID
        self._profile_overrides: dict[str, object] = {}
        self._code_wrap_width = 86
        self._font_name = "Times New Roman"
        self._line_spacing = 1.5
        self._first_line_indent_cm = 1.25
        self._margin_top_cm = 2.0
        self._margin_bottom_cm = 2.0
        self._margin_left_cm = 3.0
        self._margin_right_cm = 1.5
        self._caption_dash = "–"
        self._references_title = "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
        self._suppress_heading_hyphens = True
        self._use_guap_styles = True
        self._code_font_name = "Courier New"
        self._code_font_size = 10
        self._style_names: dict[str, str] = dict(DEFAULT_STYLE_NAMES)
        self._build_ui()
        self.reload_profiles(select_id=self._profile_id)

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setSpacing(10)

        profile_row = QHBoxLayout()
        profile_row.setSpacing(8)
        profile_row.addWidget(QLabel("Профиль оформления:"))
        self.profile_combo = QComboBox()
        self.profile_combo.setMinimumWidth(260)
        self.profile_combo.currentIndexChanged.connect(self._on_profile_combo_changed)
        profile_row.addWidget(self.profile_combo, 1)

        self.overrides_badge = QLabel("")
        self.overrides_badge.setObjectName("SectionHint")
        self.overrides_badge.setVisible(False)
        profile_row.addWidget(self.overrides_badge)

        self.reset_overrides_btn = QPushButton("Сбросить к профилю")
        self.reset_overrides_btn.setToolTip("Сбросить локальные переопределения проекта к значениям выбранного профиля")
        self.reset_overrides_btn.clicked.connect(self.reset_to_active_profile)
        self.reset_overrides_btn.setVisible(False)
        profile_row.addWidget(self.reset_overrides_btn)

        self.edit_profiles_btn = QPushButton("Редактор профилей...")
        self.edit_profiles_btn.clicked.connect(self.manage_profiles_requested.emit)
        profile_row.addWidget(self.edit_profiles_btn)
        root.addLayout(profile_row)

        form = QFormLayout()
        form.setSpacing(8)

        self.title_header_mode_combo = QComboBox()
        for value, label in TITLE_HEADER_MODES:
            self.title_header_mode_combo.addItem(label, value)
        form.addRow("Шапка титульного листа:", self.title_header_mode_combo)

        self.numbering_mode_combo = QComboBox()
        for value, label in NUMBERING_MODES:
            self.numbering_mode_combo.addItem(label, value)
        form.addRow("Нумерация таблиц, листингов и формул:", self.numbering_mode_combo)

        self.bullet_style_combo = QComboBox()
        for value, label in BULLET_STYLES:
            self.bullet_style_combo.addItem(label, value)
        form.addRow("Маркер маркированных списков:", self.bullet_style_combo)

        self.em_dash_mode_combo = QComboBox()
        for value, label in EM_DASH_MODES:
            self.em_dash_mode_combo.addItem(label, value)
        form.addRow("Длинное тире «—» в тексте:", self.em_dash_mode_combo)

        self.conclusion_title_combo = QComboBox()
        for title in CONCLUSION_TITLES:
            self.conclusion_title_combo.addItem(title, title)
        form.addRow("Название итогового раздела:", self.conclusion_title_combo)

        self.flowchart_arrow_style_combo = QComboBox()
        for value, label in FLOWCHART_ARROW_STYLES:
            self.flowchart_arrow_style_combo.addItem(label, value)
        form.addRow("Стрелки на блок-схемах ГОСТ:", self.flowchart_arrow_style_combo)

        self.table_caption_align_combo = QComboBox()
        for value, label in TABLE_CAPTION_ALIGNS:
            self.table_caption_align_combo.addItem(label, value)
        form.addRow("Подпись таблицы:", self.table_caption_align_combo)

        self.body_font_size_combo = QComboBox()
        for size in BODY_FONT_SIZES:
            self.body_font_size_combo.addItem(f"{size} пт", size)
        form.addRow("Кегль текста:", self.body_font_size_combo)

        root.addLayout(form)

        self.include_toc_check = QCheckBox(
            "Собрать Содержание (автооглавление Word на 2-й странице)"
        )
        self.include_references_check = QCheckBox(
            "Включить «Список использованных источников»"
        )
        self.syntax_highlight_check = QCheckBox("Подсветка синтаксиса в листингах кода")
        self.syntax_highlight_check.setChecked(True)
        self.code_soft_wrap_check = QCheckBox(
            "Мягкий перенос длинных строк в листингах кода (86 симв.)"
        )
        self.code_soft_wrap_check.setChecked(True)
        self.section_page_breaks_check = QCheckBox(
            "Начинать каждый раздел и структурный элемент с новой страницы (строгий ГОСТ)"
        )
        self.table_continuation_check = QCheckBox(
            "Повтор шапки и нумерация столбцов при переносе длинных таблиц (п. 6.5 ГОСТ)"
        )
        self.auto_move_code_check = QCheckBox(
            "Выносить длинные листинги кода в приложение"
        )
        self.render_mermaid_online_check = QCheckBox(
            "Онлайн-рендер диаграмм Mermaid (kroki.io / mermaid.ink, для UML и ER-схем)"
        )
        self.render_mermaid_online_check.setChecked(False)

        for chk in (
            self.include_toc_check,
            self.include_references_check,
            self.syntax_highlight_check,
            self.code_soft_wrap_check,
            self.section_page_breaks_check,
            self.table_continuation_check,
        ):
            root.addWidget(chk)
            chk.toggled.connect(self._emit_changed)

        align_row = QHBoxLayout()
        align_row.setContentsMargins(24, 0, 0, 0)
        align_row.setSpacing(8)
        self.table_continuation_align_label = QLabel("Выравнивание «Продолжение таблицы N»:")
        self.table_continuation_align_label.setObjectName("SectionHint")
        self.table_continuation_align_combo = QComboBox()
        for value, label in TABLE_CONTINUATION_ALIGNS:
            self.table_continuation_align_combo.addItem(label, value)
        self.table_continuation_align_combo.setEnabled(False)
        self.table_continuation_align_label.setEnabled(False)
        align_row.addWidget(self.table_continuation_align_label)
        align_row.addWidget(self.table_continuation_align_combo)
        align_row.addStretch(1)
        root.addLayout(align_row)

        root.addWidget(self.auto_move_code_check)
        self.auto_move_code_check.toggled.connect(self._emit_changed)

        code_app_row = QHBoxLayout()
        code_app_row.setContentsMargins(24, 0, 0, 0)
        code_app_row.setSpacing(8)
        self.code_appendix_threshold_label = QLabel("Порог строк для выноса в приложение:")
        self.code_appendix_threshold_label.setObjectName("SectionHint")
        self.code_appendix_threshold_spin = QSpinBox()
        self.code_appendix_threshold_spin.setRange(10, 1000)
        self.code_appendix_threshold_spin.setSingleStep(5)
        self.code_appendix_threshold_spin.setValue(60)
        self.code_appendix_threshold_spin.setSuffix(" строк")
        self.code_appendix_threshold_spin.setEnabled(False)
        self.code_appendix_threshold_label.setEnabled(False)
        self.code_appendix_threshold_spin.valueChanged.connect(self._emit_changed)
        code_app_row.addWidget(self.code_appendix_threshold_label)
        code_app_row.addWidget(self.code_appendix_threshold_spin)
        code_app_row.addStretch(1)
        root.addLayout(code_app_row)

        root.addWidget(self.render_mermaid_online_check)
        self.render_mermaid_online_check.toggled.connect(self._emit_changed)

        self.table_continuation_check.toggled.connect(self._sync_table_continuation_controls)
        self.auto_move_code_check.toggled.connect(self._sync_code_appendix_controls)

        for combo in (
            self.title_header_mode_combo,
            self.numbering_mode_combo,
            self.bullet_style_combo,
            self.em_dash_mode_combo,
            self.conclusion_title_combo,
            self.flowchart_arrow_style_combo,
            self.table_caption_align_combo,
            self.body_font_size_combo,
            self.table_continuation_align_combo,
        ):
            combo.currentIndexChanged.connect(self._emit_changed)

    def _sync_table_continuation_controls(self, enabled: bool) -> None:
        self.table_continuation_align_label.setEnabled(enabled)
        self.table_continuation_align_combo.setEnabled(enabled)

    def _sync_code_appendix_controls(self, enabled: bool) -> None:
        self.code_appendix_threshold_label.setEnabled(enabled)
        self.code_appendix_threshold_spin.setEnabled(enabled)

    def _update_overrides_indicator(self) -> None:
        count = len(self._profile_overrides)
        if count > 0:
            self.overrides_badge.setText(f"Переопределено: {count}")
            self.overrides_badge.setVisible(True)
            self.reset_overrides_btn.setVisible(True)
        else:
            self.overrides_badge.setText("")
            self.overrides_badge.setVisible(False)
            self.reset_overrides_btn.setVisible(False)

    def _recompute_overrides(self) -> None:
        profile = self._profile_manager.get(self._profile_id)
        if profile is None:
            return
        self._profile_overrides = profile.compute_overrides(self._build_options_raw())
        self._update_overrides_indicator()

    def _emit_changed(self) -> None:
        if not self._updating:
            self._recompute_overrides()
            self.options_changed.emit()

    def reload_profiles(self, select_id: str | None = None) -> None:
        target_id = select_id or self._profile_id or DEFAULT_PROFILE_ID
        prev = self._updating
        self._updating = True
        try:
            self.profile_combo.clear()
            for profile in self._profile_manager.list_profiles():
                suffix = "" if profile.builtin else " [польз.]"
                self.profile_combo.addItem(f"{profile.name}{suffix}", profile.id)
            idx = self.profile_combo.findData(target_id)
            if idx < 0:
                idx = self.profile_combo.findData(self._profile_manager.get_default().id)
            if idx >= 0:
                self.profile_combo.setCurrentIndex(idx)
                self._profile_id = str(self.profile_combo.currentData())
        finally:
            self._updating = prev

    def _on_profile_combo_changed(self, index: int) -> None:
        if self._updating or index < 0:
            return
        new_id = str(self.profile_combo.itemData(index) or DEFAULT_PROFILE_ID)
        self.apply_profile(new_id, clear_overrides=True)

    def apply_profile(self, profile_id: str, *, clear_overrides: bool = True) -> None:
        profile = self._profile_manager.get_or_default(profile_id)
        cur = self._build_options_raw()
        overrides = {} if clear_overrides else self._profile_overrides
        resolved = profile.apply_to_options(base_options=cur, overrides=overrides)
        self.set_options(resolved)

    def reset_to_active_profile(self) -> None:
        self.apply_profile(self._profile_id, clear_overrides=True)

    def active_profile_id(self) -> str:
        return self._profile_id

    def active_profile_overrides(self) -> dict[str, object]:
        return dict(self._profile_overrides)

    @staticmethod
    def _set_combo_by_data(combo: QComboBox, value: str) -> None:
        idx = combo.findData(value)
        if idx >= 0:
            combo.setCurrentIndex(idx)

    def _build_options_raw(self) -> ReportOptions:
        return ReportOptions(
            include_toc=self.include_toc_check.isChecked(),
            include_references=self.include_references_check.isChecked(),
            include_title_page=True,
            syntax_highlight=self.syntax_highlight_check.isChecked(),
            title_header_mode=str(self.title_header_mode_combo.currentData() or "short"),
            numbering_mode=str(self.numbering_mode_combo.currentData() or "continuous"),
            bullet_style=str(self.bullet_style_combo.currentData() or "hyphen"),
            em_dash_mode=str(self.em_dash_mode_combo.currentData() or "en_dash"),
            caption_dash=self._caption_dash,
            conclusion_title=str(self.conclusion_title_combo.currentData() or "Выводы"),
            references_title=self._references_title,
            section_page_breaks=self.section_page_breaks_check.isChecked(),
            suppress_heading_hyphens=self._suppress_heading_hyphens,
            use_guap_styles=self._use_guap_styles,
            table_continuation=self.table_continuation_check.isChecked(),
            table_continuation_align=str(
                self.table_continuation_align_combo.currentData() or "left"
            ),
            table_caption_align=str(
                self.table_caption_align_combo.currentData() or "right"
            ),
            font_name=self._font_name,
            body_font_size=int(self.body_font_size_combo.currentData() or 12),
            line_spacing=self._line_spacing,
            first_line_indent_cm=self._first_line_indent_cm,
            margin_top_cm=self._margin_top_cm,
            margin_bottom_cm=self._margin_bottom_cm,
            margin_left_cm=self._margin_left_cm,
            margin_right_cm=self._margin_right_cm,
            code_font_name=self._code_font_name,
            code_font_size=self._code_font_size,
            code_soft_wrap=self.code_soft_wrap_check.isChecked(),
            code_wrap_width=self._code_wrap_width,
            auto_move_long_code_to_appendix=self.auto_move_code_check.isChecked(),
            code_appendix_line_threshold=int(self.code_appendix_threshold_spin.value()),
            flowchart_arrow_style=str(
                self.flowchart_arrow_style_combo.currentData() or "gost"
            ),
            render_mermaid_online=self.render_mermaid_online_check.isChecked(),
            style_names=dict(self._style_names),
            profile_id=self._profile_id,
            profile_overrides=dict(self._profile_overrides),
        )

    def get_options(self) -> ReportOptions:
        return self._build_options_raw()

    def set_options(self, options: ReportOptions) -> None:
        self._updating = True
        try:
            self._profile_id = options.profile_id or DEFAULT_PROFILE_ID
            self._profile_overrides = dict(options.profile_overrides or {})
            self._font_name = options.font_name
            self._line_spacing = options.line_spacing
            self._first_line_indent_cm = options.first_line_indent_cm
            self._margin_top_cm = options.margin_top_cm
            self._margin_bottom_cm = options.margin_bottom_cm
            self._margin_left_cm = options.margin_left_cm
            self._margin_right_cm = options.margin_right_cm
            self._caption_dash = options.caption_dash
            self._references_title = options.references_title
            self._suppress_heading_hyphens = options.suppress_heading_hyphens
            self._use_guap_styles = options.use_guap_styles
            self._code_font_name = options.code_font_name
            self._code_font_size = options.code_font_size
            self._style_names = dict(DEFAULT_STYLE_NAMES)
            self._style_names.update(options.style_names or {})

            idx_prof = self.profile_combo.findData(self._profile_id)
            if idx_prof >= 0:
                self.profile_combo.setCurrentIndex(idx_prof)

            self.include_toc_check.setChecked(options.include_toc)
            self.include_references_check.setChecked(options.include_references)
            self.syntax_highlight_check.setChecked(options.syntax_highlight)
            self.code_soft_wrap_check.setChecked(options.code_soft_wrap)
            self._code_wrap_width = options.code_wrap_width
            self._set_combo_by_data(self.title_header_mode_combo, options.title_header_mode)
            self._set_combo_by_data(self.numbering_mode_combo, options.numbering_mode)
            self._set_combo_by_data(self.bullet_style_combo, options.bullet_style)
            self._set_combo_by_data(self.em_dash_mode_combo, options.em_dash_mode)
            self._set_combo_by_data(self.conclusion_title_combo, options.conclusion_title)
            self._set_combo_by_data(
                self.flowchart_arrow_style_combo,
                options.flowchart_arrow_style,
            )
            self.render_mermaid_online_check.setChecked(options.render_mermaid_online)
            self.section_page_breaks_check.setChecked(options.section_page_breaks)
            self.table_continuation_check.setChecked(options.table_continuation)
            self._set_combo_by_data(
                self.table_continuation_align_combo,
                options.table_continuation_align,
            )
            self._set_combo_by_data(
                self.table_caption_align_combo,
                options.table_caption_align,
            )
            idx_fs = self.body_font_size_combo.findData(options.body_font_size)
            if idx_fs >= 0:
                self.body_font_size_combo.setCurrentIndex(idx_fs)
            self._sync_table_continuation_controls(options.table_continuation)
            self.auto_move_code_check.setChecked(options.auto_move_long_code_to_appendix)
            self.code_appendix_threshold_spin.setValue(
                max(10, min(1000, int(options.code_appendix_line_threshold or 60)))
            )
            self._sync_code_appendix_controls(options.auto_move_long_code_to_appendix)
            self._update_overrides_indicator()
        finally:
            self._updating = False
        self.options_changed.emit()
