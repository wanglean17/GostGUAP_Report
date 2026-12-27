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
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSizePolicy,
    QSpinBox,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.doc_types import (
    ASSIGNMENT_BLANK_MODES,
    COURSEWORK_KINDS,
    PRACTICE_KINDS,
    PRACTICE_TYPES,
    CalendarPlanRow,
    DocExtraMeta,
    TeamStudent,
    VkrConsultant,
    default_calendar_plan_rows,
    get_doc_type_spec,
    parse_extra_meta,
    resolve_vkr_reviewer_enabled,
    suggest_student_cases,
    suggest_student_cases_dict,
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


def _mark_transparent(widget: QWidget) -> QWidget:
    """Точечно пометить вложенный контейнер внутри QGroupBox как прозрачный (без чёрной подложки)."""
    widget.setProperty("transparentContainer", True)
    widget.setAutoFillBackground(False)
    return widget


class TitleFormWidget(QWidget):
    """Форма редактирования всех полей титульного листа (AGENTS.md §3.10)."""

    data_changed = Signal()
    presets_updated = Signal(object)
    work_type_changed = Signal(str)  # обратная синхронизация ЛАБОРАТОРНОЙ / ПРАКТИЧЕСКОЙ

    def __init__(
        self,
        presets: PresetsStore | None = None,
        presets_path: Path | str = DEFAULT_PRESETS_PATH,
        title_only_mode: bool = False,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._presets_path = Path(presets_path)
        self._presets = presets if presets is not None else load_presets(self._presets_path)
        self._title_hints: dict[str, str] = {}
        self._doc_type: str = "lab"
        self._title_only_mode: bool = bool(title_only_mode)
        self._vkr_reviewer_override: bool | None = None
        self._updating = False

        self._build_ui()
        self._reload_preset_combos()
        self.apply_student_defaults()
        self.set_doc_type("lab")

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
        self._work_form = QFormLayout(work_group)
        work_form = self._work_form
        work_form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.ExpandingFieldsGrow)
        work_form.setHorizontalSpacing(12)
        work_form.setVerticalSpacing(8)

        type_num_row = QHBoxLayout()
        type_num_row.setSpacing(6)
        type_num_row.setContentsMargins(0, 0, 0, 0)
        self.work_type_num_label = QLabel("Номер работы:")
        self.work_type_combo = QComboBox(self)
        self.work_type_combo.addItems(list(WORK_TYPES))
        self.work_type_combo.setVisible(False)
        self.work_number_label = QLabel("№", self)
        self.work_number_label.setVisible(False)
        self.work_number_edit = QLineEdit("1")
        self.work_number_edit.setPlaceholderText("1")
        self.work_number_edit.setFixedWidth(80)
        type_num_row.addWidget(self.work_number_edit)
        type_num_row.addStretch(1)
        self.work_type_row_widget = _mark_transparent(QWidget())
        self.work_type_row_widget.setLayout(type_num_row)
        work_form.addRow(self.work_type_num_label, self.work_type_row_widget)

        self.coursework_kind_label = QLabel("Вид курсовой:")
        self.coursework_kind_combo = QComboBox()
        for value, label in COURSEWORK_KINDS:
            self.coursework_kind_combo.addItem(label, value)
        self.coursework_kind_combo.currentIndexChanged.connect(self._emit_changed)
        work_form.addRow(self.coursework_kind_label, self.coursework_kind_combo)

        self.work_title_label = QLabel("Название работы:")
        self.work_title_edit = QLineEdit()
        self.work_title_edit.setPlaceholderText("Например: Исследование алгоритмов сортировки")
        work_form.addRow(self.work_title_label, self.work_title_edit)

        course_preset_row = QHBoxLayout()
        course_preset_row.setSpacing(6)
        course_preset_row.setContentsMargins(0, 0, 0, 0)
        self.course_preset_combo = QComboBox()
        self.course_preset_combo.currentIndexChanged.connect(self._on_course_preset_selected)
        self.save_course_btn = QPushButton("Сохранить в пресеты")
        self.save_course_btn.clicked.connect(self._save_course_preset)
        course_preset_row.addWidget(self.course_preset_combo, 1)
        course_preset_row.addWidget(self.save_course_btn)
        self.course_preset_row_widget = _mark_transparent(QWidget())
        self.course_preset_row_widget.setLayout(course_preset_row)
        self.course_preset_label = QLabel("Пресет дисциплины:")
        work_form.addRow(self.course_preset_label, self.course_preset_row_widget)

        course_row = QHBoxLayout()
        course_row.setSpacing(8)
        course_row.setContentsMargins(0, 0, 0, 0)
        self.course_label_combo = QComboBox()
        self.course_label_combo.addItems(list(COURSE_LABELS))
        self.course_label_combo.setMaximumWidth(155)
        self.course_name_edit = QLineEdit()
        self.course_name_edit.setPlaceholderText("Название дисциплины (без кавычек «»)")
        course_row.addWidget(self.course_label_combo)
        course_row.addWidget(self.course_name_edit, 1)
        self.course_row_widget = _mark_transparent(QWidget())
        self.course_row_widget.setLayout(course_row)
        self.course_row_label = QLabel("Дисциплина / курс:")
        work_form.addRow(self.course_row_label, self.course_row_widget)

        root.addWidget(work_group)

        # 2. Блок «Преподаватель и кафедра»
        teacher_group = QGroupBox("Преподаватель и кафедра")
        teacher_form = QFormLayout(teacher_group)
        teacher_form.setSpacing(8)

        dept_row = QHBoxLayout()
        dept_row.setSpacing(8)
        dept_row.setContentsMargins(0, 0, 0, 0)
        self.department_mode_combo = QComboBox()
        self.department_mode_combo.setFixedWidth(165)
        self.department_mode_combo.addItem("Номер кафедры", "number")
        self.department_mode_combo.addItem("Полное название", "name")
        self.department_mode_combo.currentIndexChanged.connect(self._on_department_mode_changed)
        self.department_edit = QLineEdit("41")
        self.department_edit.setPlaceholderText("41")
        self.department_edit.setFixedWidth(80)
        self._dept_spacer = _mark_transparent(QWidget())
        self._dept_spacer.setSizePolicy(
            QSizePolicy.Policy.Expanding,
            QSizePolicy.Policy.Preferred,
        )
        self.department_name_edit = QLineEdit()
        self.department_name_edit.setPlaceholderText("Например: ВЫЧИСЛИТЕЛЬНЫХ СИСТЕМ И СЕТЕЙ")
        dept_row.addWidget(self.department_mode_combo)
        dept_row.addWidget(self.department_edit)
        dept_row.addWidget(self._dept_spacer, 1)
        dept_row.addWidget(self.department_name_edit, 1)
        self.department_label = QLabel("Кафедра:")
        teacher_form.addRow(self.department_label, dept_row)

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

        self.teacher_role_label = QLabel("ФИО преподавателя:")
        self.teacher_name_edit = QLineEdit()
        self.teacher_name_edit.setPlaceholderText("И. О. Фамилия")
        teacher_form.addRow(self.teacher_role_label, self.teacher_name_edit)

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

        # 3b. Компактная карточка настроек презентации ГУАП (.pptx) — только для doc_type="presentation"
        from core.pptx_builder import list_institutes

        self.presentation_group = QGroupBox("Настройки презентации ГУАП (.pptx)")
        pres_form = QFormLayout(self.presentation_group)
        pres_form.setSpacing(8)
        self.pres_institute_combo = QComboBox()
        self.pres_institute_combo.addItem("Общеуниверситетский (ГУАП)", "")
        for info in list_institutes():
            self.pres_institute_combo.addItem(f"{info.code.upper()} — {info.name_ru}", info.code)
        pres_form.addRow("Подразделение:", self.pres_institute_combo)

        pres_row = QHBoxLayout()
        pres_row.setSpacing(8)
        self.pres_lang_combo = QComboBox()
        self.pres_lang_combo.addItem("RU (ГУАП)", "ru")
        self.pres_lang_combo.addItem("EN (SUAI)", "en")
        self.pres_font_combo = QComboBox()
        self.pres_font_combo.addItem("Arial", "Arial")
        self.pres_font_combo.addItem("Roboto", "Roboto")
        self.pres_cover_combo = QComboBox()
        self.pres_cover_combo.addItem("Фирменная с дугами (белая)", "white")
        self.pres_cover_combo.addItem("Синяя обложка", "blue")
        pres_row.addWidget(QLabel("Язык:"))
        pres_row.addWidget(self.pres_lang_combo)
        pres_row.addWidget(QLabel("Шрифт:"))
        pres_row.addWidget(self.pres_font_combo)
        pres_row.addWidget(QLabel("Обложка:"))
        pres_row.addWidget(self.pres_cover_combo, 1)
        pres_form.addRow("Оформление:", pres_row)

        self.pres_round_corner_check = QCheckBox("Фирменное скругление верхнего левого угла рисунков")
        self.pres_round_corner_check.setChecked(True)
        pres_form.addRow("", self.pres_round_corner_check)

        for w_sig in (
            self.pres_institute_combo.currentIndexChanged,
            self.pres_lang_combo.currentIndexChanged,
            self.pres_font_combo.currentIndexChanged,
            self.pres_cover_combo.currentIndexChanged,
            self.pres_round_corner_check.stateChanged,
        ):
            w_sig.connect(lambda *_: self._emit_changed())

        self.presentation_group.setVisible(False)
        root.addWidget(self.presentation_group)

        # 4. Командный состав студентов (только для coursework)
        self.team_group = QGroupBox("Командный состав (необязательно — если 2+ студента)")
        team_layout = QVBoxLayout(self.team_group)
        team_layout.setSpacing(6)
        team_hint = QLabel(
            "Если таблица пуста или в ней 1 строка, используется одиночный студент выше. "
            "При 2+ строках на титульнике формируется «РАБОТУ ВЫПОЛНИЛИ / СТУДЕНТЫ»."
        )
        team_hint.setObjectName("MutedLabel")
        team_hint.setWordWrap(True)
        team_layout.addWidget(team_hint)

        self.team_table = QTableWidget(0, 2)
        self.team_table.setHorizontalHeaderLabels(["Группа", "Инициалы, фамилия"])
        self.team_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.team_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.team_table.setMaximumHeight(120)
        self.team_table.itemChanged.connect(self._emit_changed)
        team_layout.addWidget(self.team_table)

        team_btns = QHBoxLayout()
        self.add_team_btn = QPushButton("+ Добавить студента")
        self.add_team_btn.clicked.connect(self._add_team_student_row)
        self.remove_team_btn = QPushButton("− Удалить выбранного")
        self.remove_team_btn.clicked.connect(self._remove_team_student_row)
        team_btns.addWidget(self.add_team_btn)
        team_btns.addWidget(self.remove_team_btn)
        team_btns.addStretch(1)
        team_layout.addLayout(team_btns)
        root.addWidget(self.team_group)

        # 5. Реквизиты отчёта по практике / направления и падежей ФИО (internship + VKR)
        self.practice_group = QGroupBox("Параметры практики и направления подготовки")
        prac_form = QFormLayout(self.practice_group)
        self._prac_form = prac_form
        prac_form.setSpacing(8)

        prac_kind_row = QHBoxLayout()
        prac_kind_row.setSpacing(8)
        prac_kind_row.setContentsMargins(0, 0, 0, 0)
        self.practice_kind_combo = QComboBox()
        self.practice_kind_combo.setEditable(True)
        self.practice_kind_combo.setSizeAdjustPolicy(
            QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon
        )
        self.practice_kind_combo.setMinimumContentsLength(8)
        self.practice_kind_combo.setMinimumWidth(0)
        self.practice_kind_combo.addItems(list(PRACTICE_KINDS))
        self.practice_type_combo = QComboBox()
        self.practice_type_combo.setEditable(True)
        self.practice_type_combo.setSizeAdjustPolicy(
            QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon
        )
        self.practice_type_combo.setMinimumContentsLength(8)
        self.practice_type_combo.setMinimumWidth(0)
        self.practice_type_combo.addItems(list(PRACTICE_TYPES))
        prac_kind_row.addWidget(self.practice_kind_combo, 1)
        prac_kind_row.addWidget(QLabel("Тип:"))
        prac_kind_row.addWidget(self.practice_type_combo, 1)
        self.practice_kind_row_widget = _mark_transparent(QWidget())
        self.practice_kind_row_widget.setLayout(prac_kind_row)
        self.practice_kind_label = QLabel("Вид практики:")
        prac_form.addRow(self.practice_kind_label, self.practice_kind_row_widget)

        dir_row = QHBoxLayout()
        dir_row.setSpacing(6)
        self.direction_code_edit = QLineEdit()
        self.direction_code_edit.setPlaceholderText("09.03.03")
        self.direction_code_edit.setMaximumWidth(100)
        self.direction_name_edit = QLineEdit()
        self.direction_name_edit.setPlaceholderText("Прикладная информатика")
        dir_row.addWidget(self.direction_code_edit)
        dir_row.addWidget(self.direction_name_edit, 1)
        self.direction_row_label = QLabel("Направление подготовки:")
        prac_form.addRow(self.direction_row_label, dir_row)

        prof_row = QHBoxLayout()
        prof_row.setSpacing(6)
        self.profile_code_edit = QLineEdit()
        self.profile_code_edit.setPlaceholderText("01")
        self.profile_code_edit.setMaximumWidth(100)
        self.profile_name_edit = QLineEdit()
        self.profile_name_edit.setPlaceholderText("Прикладная информатика")
        prof_row.addWidget(self.profile_code_edit)
        prof_row.addWidget(self.profile_name_edit, 1)
        prac_form.addRow("Направленность:", prof_row)

        self.student_name_gen_label = QLabel("ФИО (род. падеж):")
        self.student_name_gen_edit = QLineEdit()
        self.student_name_gen_edit.setPlaceholderText("Иванова Ивана Ивановича (для индивидуального задания)")
        prac_form.addRow(self.student_name_gen_label, self.student_name_gen_edit)

        self.student_fio_dative_label = QLabel("ФИО (дат. падеж):")
        self.student_fio_dative_edit = QLineEdit()
        self.student_fio_dative_edit.setPlaceholderText("Иванову Ивану Ивановичу (для задания на ВКР)")
        prac_form.addRow(self.student_fio_dative_label, self.student_fio_dative_edit)

        ins_row = QHBoxLayout()
        ins_row.setSpacing(6)
        self.student_name_ins_edit = QLineEdit()
        self.student_name_ins_edit.setPlaceholderText("Ивановым Иваном Ивановичем (для титульника отчёта)")
        self.suggest_cases_btn = QPushButton("Автоподсказка падежей")
        self.suggest_cases_btn.clicked.connect(self._on_suggest_cases)
        ins_row.addWidget(self.student_name_ins_edit, 1)
        ins_row.addWidget(self.suggest_cases_btn)
        prac_form.addRow("ФИО (твор. падеж):", ins_row)
        root.addWidget(self.practice_group)

        # 5B. Зав. кафедрой и приказ ГУАП (только для ВКР)
        self.vkr_header_group = QGroupBox("Зав. кафедрой и приказ ГУАП (ВКР)")
        vh_form = QFormLayout(self.vkr_header_group)
        self._vkr_header_form = vh_form
        vh_form.setSpacing(8)
        self.head_of_dept_pos_edit = QLineEdit()
        self.head_of_dept_pos_edit.setPlaceholderText("проф., д-р техн. наук")
        vh_form.addRow("Должность зав. кафедрой:", self.head_of_dept_pos_edit)
        self.head_of_dept_name_edit = QLineEdit()
        self.head_of_dept_name_edit.setPlaceholderText("И. О. Фамилия")
        vh_form.addRow("ФИО зав. кафедрой:", self.head_of_dept_name_edit)

        order_row = QHBoxLayout()
        order_row.setSpacing(8)
        order_row.setContentsMargins(0, 0, 0, 0)
        self.order_date_edit = QLineEdit()
        self.order_date_edit.setPlaceholderText("15 мая 2026 г.")
        self.order_number_edit = QLineEdit()
        self.order_number_edit.setPlaceholderText("05-123/26")
        self.order_number_edit.setMaximumWidth(150)
        order_row.addWidget(self.order_date_edit, 1)
        order_row.addWidget(QLabel("№"))
        order_row.addWidget(self.order_number_edit)
        self.vkr_order_row_widget = _mark_transparent(QWidget())
        self.vkr_order_row_widget.setLayout(order_row)
        self.vkr_order_row_label = QLabel("Приказ ГУАП от:")
        vh_form.addRow(self.vkr_order_row_label, self.vkr_order_row_widget)
        root.addWidget(self.vkr_header_group)

        # 5C. Консультанты (только для ДР/ДП специалиста)
        self.vkr_consultants_group = QGroupBox("Консультанты ВКР (специалитет)")
        cons_layout = QVBoxLayout(self.vkr_consultants_group)
        cons_layout.setSpacing(6)
        self.vkr_consultants_table = QTableWidget(0, 3)
        self.vkr_consultants_table.setHorizontalHeaderLabels(["Раздел / роль", "Должность, ст., звание", "И. О. Фамилия"])
        chdr = self.vkr_consultants_table.horizontalHeader()
        chdr.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        chdr.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        chdr.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.vkr_consultants_table.verticalHeader().setVisible(False)
        self.vkr_consultants_table.setMinimumHeight(105)
        self.vkr_consultants_table.setMaximumHeight(150)
        self.vkr_consultants_table.itemChanged.connect(self._emit_changed)
        cons_layout.addWidget(self.vkr_consultants_table)

        cons_btns = QHBoxLayout()
        self.add_cons_btn = QPushButton("+ Добавить консультанта")
        self.add_cons_btn.clicked.connect(self._add_consultant_row)
        self.remove_cons_btn = QPushButton("− Удалить выбранного")
        self.remove_cons_btn.clicked.connect(self._remove_consultant_row)
        cons_btns.addWidget(self.add_cons_btn)
        cons_btns.addWidget(self.remove_cons_btn)
        cons_btns.addStretch(1)
        cons_layout.addLayout(cons_btns)
        root.addWidget(self.vkr_consultants_group)

        # 6. Бланк задания (для coursework и internship)
        self.assignment_group = QGroupBox("Бланк задания")
        asg_layout = QVBoxLayout(self.assignment_group)
        asg_layout.setSpacing(8)

        asg_top_row = QHBoxLayout()
        self.include_assignment_check = QCheckBox("Формировать бланк задания")
        self.include_assignment_check.setChecked(True)
        self.assignment_mode_combo = QComboBox()
        for val, lbl in ASSIGNMENT_BLANK_MODES:
            self.assignment_mode_combo.addItem(lbl, val)
        asg_top_row.addWidget(self.include_assignment_check)
        asg_top_row.addWidget(self.assignment_mode_combo, 1)
        asg_layout.addLayout(asg_top_row)

        asg_form = QFormLayout()
        asg_form.setSpacing(6)
        self.issued_date_label = QLabel("Дата выдачи задания:")
        self.issued_date_edit = QLineEdit()
        self.issued_date_edit.setPlaceholderText("Например: 15.02.2026")
        asg_form.addRow(self.issued_date_label, self.issued_date_edit)

        self.due_date_edit = QLineEdit()
        self.due_date_edit.setPlaceholderText("Например: «01» июня 2026 г.")
        asg_form.addRow("Срок сдачи:", self.due_date_edit)

        self.initial_data_label = QLabel("Исходные данные:")
        self.initial_data_edit = QPlainTextEdit()
        self.initial_data_edit.setPlaceholderText("Исходные данные к заданию...")
        self.initial_data_edit.setMaximumHeight(64)
        asg_form.addRow(self.initial_data_label, self.initial_data_edit)

        self.task_sections_label = QLabel("Перечень разделов:")
        self.task_sections_edit = QPlainTextEdit()
        self.task_sections_edit.setPlaceholderText("1) Введение;\n2) Анализ предметной области;\n...")
        self.task_sections_edit.setMaximumHeight(68)
        asg_form.addRow(self.task_sections_label, self.task_sections_edit)
        self._asg_form = asg_form
        asg_layout.addLayout(asg_form)

        # Поля задания ВКР (bak / mag)
        self.vkr_simple_asg_widget = _mark_transparent(QWidget())
        vsa_form = QFormLayout(self.vkr_simple_asg_widget)
        vsa_form.setContentsMargins(0, 4, 0, 0)
        vsa_form.setSpacing(6)
        self.vkr_goal_edit = QPlainTextEdit()
        self.vkr_goal_edit.setPlaceholderText("Цель работы / исследования...")
        self.vkr_goal_edit.setMaximumHeight(56)
        vsa_form.addRow("Цель:", self.vkr_goal_edit)
        self.vkr_tasks_edit = QPlainTextEdit()
        self.vkr_tasks_edit.setPlaceholderText("Задачи, подлежащие решению...")
        self.vkr_tasks_edit.setMaximumHeight(64)
        vsa_form.addRow("Задачи:", self.vkr_tasks_edit)
        self.vkr_contents_edit = QPlainTextEdit()
        self.vkr_contents_edit.setPlaceholderText("Основные разделы пояснительной записки...")
        self.vkr_contents_edit.setMaximumHeight(68)
        vsa_form.addRow("Содержание:", self.vkr_contents_edit)
        asg_layout.addWidget(self.vkr_simple_asg_widget)

        # Поля задания ВКР (spec_dr / spec_dp)
        self.vkr_spec_asg_widget = _mark_transparent(QWidget())
        vsp_form = QFormLayout(self.vkr_spec_asg_widget)
        self._vkr_spec_form = vsp_form
        vsp_form.setContentsMargins(0, 4, 0, 0)
        vsp_form.setSpacing(6)
        self.vkr_spec_initial_data_edit = QPlainTextEdit()
        self.vkr_spec_initial_data_edit.setPlaceholderText("1. Основные исходные данные...")
        self.vkr_spec_initial_data_edit.setMaximumHeight(52)
        vsp_form.addRow("1. Исходные данные:", self.vkr_spec_initial_data_edit)
        self.vkr_spec_sections_edit = QPlainTextEdit()
        self.vkr_spec_sections_edit.setPlaceholderText("2. Перечень и содержание обязательных разделов...")
        self.vkr_spec_sections_edit.setMaximumHeight(52)
        vsp_form.addRow("2. Разделы:", self.vkr_spec_sections_edit)
        self.vkr_spec_bib_search_edit = QPlainTextEdit()
        self.vkr_spec_bib_search_edit.setPlaceholderText("3. Задание на научно-библиографический поиск...")
        self.vkr_spec_bib_search_edit.setMaximumHeight(48)
        vsp_form.addRow("3. Библ. поиск:", self.vkr_spec_bib_search_edit)
        self.vkr_spec_design_tech_label = QLabel("4. Конструир. и техн.:")
        self.vkr_spec_design_tech_edit = QPlainTextEdit()
        self.vkr_spec_design_tech_edit.setPlaceholderText("4. Задачи конструирования и технологии (для ДП)...")
        self.vkr_spec_design_tech_edit.setMaximumHeight(48)
        vsp_form.addRow(self.vkr_spec_design_tech_label, self.vkr_spec_design_tech_edit)
        self.vkr_spec_economics_label = QLabel("Экономика:")
        self.vkr_spec_economics_edit = QPlainTextEdit()
        self.vkr_spec_economics_edit.setPlaceholderText("Задачи по разделу экономики и организации производства...")
        self.vkr_spec_economics_edit.setMaximumHeight(48)
        vsp_form.addRow(self.vkr_spec_economics_label, self.vkr_spec_economics_edit)
        self.vkr_spec_safety_label = QLabel("Охрана труда:")
        self.vkr_spec_safety_edit = QPlainTextEdit()
        self.vkr_spec_safety_edit.setPlaceholderText("Задачи по разделу охраны труда и окружающей среды...")
        self.vkr_spec_safety_edit.setMaximumHeight(48)
        vsp_form.addRow(self.vkr_spec_safety_label, self.vkr_spec_safety_edit)
        self.vkr_spec_drawings_label = QLabel("Чертежи и плакаты:")
        self.vkr_spec_drawings_edit = QPlainTextEdit()
        self.vkr_spec_drawings_edit.setPlaceholderText("Перечень обязательных чертежей и плакатов...")
        self.vkr_spec_drawings_edit.setMaximumHeight(48)
        vsp_form.addRow(self.vkr_spec_drawings_label, self.vkr_spec_drawings_edit)
        asg_layout.addWidget(self.vkr_spec_asg_widget)

        # Календарный план (только для internship)
        self.calendar_section = _mark_transparent(QWidget())
        cal_layout = QVBoxLayout(self.calendar_section)
        cal_layout.setContentsMargins(0, 4, 0, 0)
        cal_layout.setSpacing(6)
        self.use_calendar_plan_check = QCheckBox("Таблица календарного плана внутри индивидуального задания")
        cal_layout.addWidget(self.use_calendar_plan_check)

        self.calendar_table = QTableWidget(0, 4)
        self.calendar_table.setHorizontalHeaderLabels(["Этап", "Краткое содержание", "По плану", "Фактически"])
        self.calendar_table.verticalHeader().setVisible(False)
        cal_hdr = self.calendar_table.horizontalHeader()
        cal_hdr.setSectionResizeMode(0, QHeaderView.ResizeMode.Fixed)
        cal_hdr.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        cal_hdr.setSectionResizeMode(2, QHeaderView.ResizeMode.Fixed)
        cal_hdr.setSectionResizeMode(3, QHeaderView.ResizeMode.Fixed)
        self.calendar_table.setColumnWidth(0, 55)
        self.calendar_table.setColumnWidth(2, 105)
        self.calendar_table.setColumnWidth(3, 105)
        self.calendar_table.setMinimumHeight(185)
        self.calendar_table.itemChanged.connect(self._emit_changed)
        cal_layout.addWidget(self.calendar_table)

        cal_btns = QHBoxLayout()
        self.add_cal_btn = QPushButton("+ Добавить этап")
        self.add_cal_btn.clicked.connect(self._add_calendar_row)
        self.remove_cal_btn = QPushButton("− Удалить этап")
        self.remove_cal_btn.clicked.connect(self._remove_calendar_row)
        self.fill_cal_example_btn = QPushButton("Заполнить пример")
        self.fill_cal_example_btn.clicked.connect(self._fill_calendar_example)
        cal_btns.addWidget(self.add_cal_btn)
        cal_btns.addWidget(self.remove_cal_btn)
        cal_btns.addWidget(self.fill_cal_example_btn)
        cal_btns.addStretch(1)
        cal_layout.addLayout(cal_btns)
        asg_layout.addWidget(self.calendar_section)
        root.addWidget(self.assignment_group)

        # 7. Внешняя профильная организация (только для internship)
        self.external_org_group = QGroupBox("Профильная организация и отзыв")
        ext_layout = QVBoxLayout(self.external_org_group)
        ext_layout.setContentsMargins(12, 12, 12, 12)
        ext_layout.setSpacing(10)
        self.has_external_org_check = QCheckBox(
            "Внешняя профильная организация (СОГЛАСОВАНО + отдельный бланк отзыва)"
        )
        ext_layout.addWidget(self.has_external_org_check)

        self.external_org_fields = _mark_transparent(QWidget())
        ext_form = QFormLayout(self.external_org_fields)
        ext_form.setContentsMargins(4, 8, 4, 4)
        ext_form.setHorizontalSpacing(12)
        ext_form.setVerticalSpacing(8)
        ext_form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.ExpandingFieldsGrow)
        self.org_name_edit = QLineEdit()
        self.org_name_edit.setPlaceholderText("ООО «Название организации»")
        ext_form.addRow("Организация:", self.org_name_edit)

        self.org_sup_pos_edit = QLineEdit()
        self.org_sup_pos_edit.setPlaceholderText("Ведущий инженер")
        ext_form.addRow("Должность руководителя:", self.org_sup_pos_edit)

        self.org_sup_name_edit = QLineEdit()
        self.org_sup_name_edit.setPlaceholderText("И. О. Фамилия")
        ext_form.addRow("ФИО руководителя:", self.org_sup_name_edit)

        dates_row = QHBoxLayout()
        dates_row.setSpacing(8)
        self.practice_start_edit = QLineEdit()
        self.practice_start_edit.setPlaceholderText("01.02.2026")
        self.practice_end_edit = QLineEdit()
        self.practice_end_edit.setPlaceholderText("01.06.2026")
        dates_row.addWidget(self.practice_start_edit, 1)
        dates_row.addWidget(QLabel("по"))
        dates_row.addWidget(self.practice_end_edit, 1)
        ext_form.addRow("Сроки практики (с):", dates_row)

        self.review_grade_combo = QComboBox()
        self.review_grade_combo.setEditable(True)
        self.review_grade_combo.addItems(["", "отлично", "хорошо", "удовлетворительно", "неудовлетворительно"])
        if self.review_grade_combo.lineEdit() is not None:
            self.review_grade_combo.lineEdit().setPlaceholderText(
                "отлично / хорошо / удовлетворительно"
            )
        ext_form.addRow("Оценка в отзыве:", self.review_grade_combo)

        self.review_characteristic_edit = QPlainTextEdit()
        self.review_characteristic_edit.setPlaceholderText("Краткая характеристика работы обучающегося (необязательно)...")
        self.review_characteristic_edit.setMaximumHeight(54)
        ext_form.addRow("Характеристика:", self.review_characteristic_edit)

        self.external_org_work_quality_edit = QLineEdit()
        self.external_org_work_quality_edit.setPlaceholderText(
            "добросовестно, аккуратно и в установленные сроки"
        )
        ext_form.addRow("Поручаемую работу выполнял:", self.external_org_work_quality_edit)

        self.external_org_personal_qualities_edit = QLineEdit()
        self.external_org_personal_qualities_edit.setPlaceholderText(
            "дисциплинированным, ответственным и исполнительным работником"
        )
        ext_form.addRow("Показал себя:", self.external_org_personal_qualities_edit)

        self.review_remarks_edit = QLineEdit()
        self.review_remarks_edit.setPlaceholderText("Замечания (или «отсутствуют»)")
        ext_form.addRow("Замечания:", self.review_remarks_edit)

        ext_layout.addWidget(self.external_org_fields)
        root.addWidget(self.external_org_group)

        # 8. Сопроводительные документы ВКР (Отзыв руководителя + Рецензия) — компактные мини-вкладки
        self.vkr_companions_group = QGroupBox("Сопроводительные документы ВКР (Отзыв и Рецензия)")
        vc_layout = QVBoxLayout(self.vkr_companions_group)
        vc_layout.setContentsMargins(10, 12, 10, 10)
        self.vkr_companions_tabs = QTabWidget()

        # Вкладка 1: Отзыв руководителя (otz_2.docx)
        sup_tab = _mark_transparent(QWidget())
        sup_layout = QVBoxLayout(sup_tab)
        sup_layout.setContentsMargins(8, 8, 8, 8)
        sup_layout.setSpacing(6)
        self.include_vkr_sup_review_check = QCheckBox("Формировать Отзыв руководителя (_Отзыв_руководителя.docx)")
        self.include_vkr_sup_review_check.setChecked(True)
        sup_layout.addWidget(self.include_vkr_sup_review_check)

        sup_form = QFormLayout()
        sup_form.setSpacing(6)
        anti_row = QHBoxLayout()
        anti_row.setSpacing(6)
        anti_row.setContentsMargins(0, 0, 0, 0)
        self.antiplagiat_system_edit = QLineEdit("Антиплагиат.ВУЗ")
        self.antiplagiat_system_edit.setPlaceholderText("Антиплагиат.ВУЗ")
        self.antiplagiat_date_edit = QLineEdit()
        self.antiplagiat_date_edit.setPlaceholderText("«10» июня 2026 г.")
        self.antiplagiat_date_edit.setMaximumWidth(155)
        self.antiplagiat_percent_edit = QLineEdit()
        self.antiplagiat_percent_edit.setPlaceholderText("84")
        self.antiplagiat_percent_edit.setMaximumWidth(64)
        anti_row.addWidget(self.antiplagiat_system_edit, 1)
        anti_row.addWidget(QLabel("Дата:"))
        anti_row.addWidget(self.antiplagiat_date_edit)
        anti_row.addWidget(QLabel("Ориг. %:"))
        anti_row.addWidget(self.antiplagiat_percent_edit)
        anti_wrap = _mark_transparent(QWidget())
        anti_wrap.setLayout(anti_row)
        sup_form.addRow("Антиплагиат:", anti_wrap)

        def _pte(ph: str, h: int = 46) -> QPlainTextEdit:
            w = QPlainTextEdit()
            w.setPlaceholderText(ph)
            w.setMaximumHeight(h)
            return w

        self.vkr_sup_actuality_edit = _pte("Оставьте пустым для чистого бланка под заполнение...")
        sup_form.addRow("1. Актуальность и новизна:", self.vkr_sup_actuality_edit)
        self.vkr_sup_goal_tasks_edit = _pte("Оценка формулировки цели и задач работы...")
        sup_form.addRow("2. Цель и задачи:", self.vkr_sup_goal_tasks_edit)
        self.vkr_sup_overall_eval_edit = _pte("Общая оценка, основные достоинства и недостатки...")
        sup_form.addRow("3. Общая оценка:", self.vkr_sup_overall_eval_edit)
        self.vkr_sup_independence_edit = _pte("Степень самостоятельности и способности к исследованию...")
        sup_form.addRow("4. Самостоятельность:", self.vkr_sup_independence_edit)
        self.vkr_sup_literacy_edit = _pte("Грамотность изложения и соответствие ГОСТ...")
        sup_form.addRow("5. Грамотность / ГОСТ:", self.vkr_sup_literacy_edit)
        self.vkr_sup_activity_edit = _pte("Добросовестность, ответственность, аккуратность...")
        sup_form.addRow("6. Деятельность студента:", self.vkr_sup_activity_edit)
        self.vkr_sup_conclusion_edit = _pte("Рекомендуемая оценка и допуск к защите...")
        sup_form.addRow("7. Общий вывод:", self.vkr_sup_conclusion_edit)
        sup_layout.addLayout(sup_form)
        self.vkr_companions_tabs.addTab(sup_tab, "Отзыв руководителя")

        # Вкладка 2: Рецензия (rec.docx)
        rec_tab = _mark_transparent(QWidget())
        rec_layout = QVBoxLayout(rec_tab)
        rec_layout.setContentsMargins(8, 8, 8, 8)
        rec_layout.setSpacing(6)
        self.include_vkr_reviewer_check = QCheckBox("Формировать Рецензию (_Рецензия.docx)")
        self.include_vkr_reviewer_check.setChecked(False)
        rec_layout.addWidget(self.include_vkr_reviewer_check)

        rec_form = QFormLayout()
        rec_form.setSpacing(6)
        rev_row = QHBoxLayout()
        rev_row.setSpacing(6)
        rev_row.setContentsMargins(0, 0, 0, 0)
        self.reviewer_pos_edit = QLineEdit()
        self.reviewer_pos_edit.setPlaceholderText("Должность, уч. степень, звание, место работы")
        self.reviewer_name_edit = QLineEdit()
        self.reviewer_name_edit.setPlaceholderText("И. О. Фамилия")
        self.reviewer_name_edit.setMaximumWidth(180)
        rev_row.addWidget(self.reviewer_pos_edit, 1)
        rev_row.addWidget(self.reviewer_name_edit)
        rev_wrap = _mark_transparent(QWidget())
        rev_wrap.setLayout(rev_row)
        rec_form.addRow("Рецензент:", rev_wrap)

        self.vkr_rec_actuality_edit = _pte("Актуальность темы исследования (пусто — под ручное заполнение)...")
        rec_form.addRow("1. Актуальность:", self.vkr_rec_actuality_edit)
        self.vkr_rec_structure_edit = _pte("Краткая характеристика структуры работы и разделов...")
        rec_form.addRow("2. Структура работы:", self.vkr_rec_structure_edit)
        self.vkr_rec_strengths_edit = _pte("Достоинства работы...")
        rec_form.addRow("3. Достоинства:", self.vkr_rec_strengths_edit)
        self.vkr_rec_weaknesses_edit = _pte("Недостатки по содержанию и оформлению...")
        rec_form.addRow("4. Недостатки:", self.vkr_rec_weaknesses_edit)
        self.vkr_rec_conclusion_edit = _pte("Общий вывод о соответствии требованиям...")
        rec_form.addRow("5. Общий вывод:", self.vkr_rec_conclusion_edit)
        self.vkr_rec_grade_edit = _pte("Мнение рецензента об оценке работы...", h=40)
        rec_form.addRow("6. Мнение об оценке:", self.vkr_rec_grade_edit)
        rec_layout.addLayout(rec_form)
        self.vkr_companions_tabs.addTab(rec_tab, "Рецензия")

        vc_layout.addWidget(self.vkr_companions_tabs)
        root.addWidget(self.vkr_companions_group)

        # Подключение сигналов изменения
        for edit in (
            self.work_number_edit,
            self.work_title_edit,
            self.course_name_edit,
            self.department_edit,
            self.department_name_edit,
            self.teacher_name_edit,
            self.student_group_edit,
            self.student_name_edit,
            self.year_edit,
            self.direction_code_edit,
            self.direction_name_edit,
            self.profile_code_edit,
            self.profile_name_edit,
            self.student_name_gen_edit,
            self.student_name_ins_edit,
            self.issued_date_edit,
            self.due_date_edit,
            self.org_name_edit,
            self.org_sup_pos_edit,
            self.org_sup_name_edit,
            self.practice_start_edit,
            self.practice_end_edit,
            self.external_org_work_quality_edit,
            self.external_org_personal_qualities_edit,
            self.review_remarks_edit,
            self.student_fio_dative_edit,
            self.head_of_dept_pos_edit,
            self.head_of_dept_name_edit,
            self.order_date_edit,
            self.order_number_edit,
            self.antiplagiat_system_edit,
            self.antiplagiat_date_edit,
            self.antiplagiat_percent_edit,
            self.reviewer_pos_edit,
            self.reviewer_name_edit,
        ):
            edit.textChanged.connect(self._emit_changed)

        for pte in (
            self.initial_data_edit,
            self.task_sections_edit,
            self.review_characteristic_edit,
            self.vkr_goal_edit,
            self.vkr_tasks_edit,
            self.vkr_contents_edit,
            self.vkr_spec_initial_data_edit,
            self.vkr_spec_sections_edit,
            self.vkr_spec_bib_search_edit,
            self.vkr_spec_design_tech_edit,
            self.vkr_spec_economics_edit,
            self.vkr_spec_safety_edit,
            self.vkr_spec_drawings_edit,
            self.vkr_sup_actuality_edit,
            self.vkr_sup_goal_tasks_edit,
            self.vkr_sup_overall_eval_edit,
            self.vkr_sup_independence_edit,
            self.vkr_sup_literacy_edit,
            self.vkr_sup_activity_edit,
            self.vkr_sup_conclusion_edit,
            self.vkr_rec_actuality_edit,
            self.vkr_rec_structure_edit,
            self.vkr_rec_strengths_edit,
            self.vkr_rec_weaknesses_edit,
            self.vkr_rec_conclusion_edit,
            self.vkr_rec_grade_edit,
        ):
            pte.textChanged.connect(self._emit_changed)

        self.work_type_combo.currentTextChanged.connect(self._on_work_type_combo_changed)
        for combo in (
            self.course_label_combo,
            self.teacher_position_combo,
            self.practice_kind_combo,
            self.practice_type_combo,
            self.review_grade_combo,
        ):
            combo.currentTextChanged.connect(self._emit_changed)

        self.assignment_mode_combo.currentIndexChanged.connect(self._emit_changed)
        self.include_assignment_check.toggled.connect(self._sync_assignment_controls)
        self.use_calendar_plan_check.toggled.connect(self._sync_calendar_controls)
        self.has_external_org_check.toggled.connect(self._sync_external_org_controls)
        self.include_vkr_sup_review_check.toggled.connect(self._sync_vkr_sup_controls)
        self.include_vkr_reviewer_check.toggled.connect(self._on_vkr_reviewer_toggled)
        self._sync_assignment_controls(True)
        self._sync_calendar_controls(False)
        self._sync_external_org_controls(False)
        self._sync_vkr_sup_controls(True)
        self._sync_vkr_rev_controls(False)

    def _emit_changed(self) -> None:
        if not self._updating:
            self.data_changed.emit()

    def _on_work_type_combo_changed(self, text: str) -> None:
        if not self._updating:
            self.work_type_changed.emit(text)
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

    # ------------------------------------------------------------------
    # Динамические секции типов работ (doc_type) и extra_meta
    # ------------------------------------------------------------------

    def doc_type(self) -> str:
        return self._doc_type

    def get_presentation_settings(self) -> dict[str, Any]:
        if not hasattr(self, "pres_institute_combo"):
            return {}
        return {
            "institute_code": str(self.pres_institute_combo.currentData() or ""),
            "language": str(self.pres_lang_combo.currentData() or "ru"),
            "font_family": str(self.pres_font_combo.currentData() or "Arial"),
            "title_theme": str(self.pres_cover_combo.currentData() or "white"),
            "round_image_corner": bool(self.pres_round_corner_check.isChecked()),
        }

    def set_presentation_settings(self, cfg: Mapping[str, Any] | None) -> None:
        if not hasattr(self, "pres_institute_combo") or not cfg:
            return
        prev = self._updating
        self._updating = True
        try:
            idx = self.pres_institute_combo.findData(str(cfg.get("institute_code", "") or ""))
            self.pres_institute_combo.setCurrentIndex(idx if idx >= 0 else 0)
            idx = self.pres_lang_combo.findData(str(cfg.get("language", "ru") or "ru"))
            self.pres_lang_combo.setCurrentIndex(idx if idx >= 0 else 0)
            idx = self.pres_font_combo.findData(str(cfg.get("font_family", "Arial") or "Arial"))
            self.pres_font_combo.setCurrentIndex(idx if idx >= 0 else 0)
            theme_val = "blue" if str(cfg.get("title_theme", "white")) == "blue" else "white"
            idx = self.pres_cover_combo.findData(theme_val)
            self.pres_cover_combo.setCurrentIndex(idx if idx >= 0 else 0)
            if "round_image_corner" in cfg:
                self.pres_round_corner_check.setChecked(bool(cfg.get("round_image_corner", True)))
        finally:
            self._updating = prev

    def set_doc_type(self, doc_type: str) -> None:
        spec = get_doc_type_spec(doc_type)
        self._doc_type = spec.id

        # Синхронизируем скрытый work_type_combo с верхним doc_type
        prev_upd = self._updating
        self._updating = True
        try:
            if spec.id == "lab":
                idx = self.work_type_combo.findText("ЛАБОРАТОРНОЙ")
                if idx >= 0:
                    self.work_type_combo.setCurrentIndex(idx)
            elif spec.id == "practice_work":
                idx = self.work_type_combo.findText("ПРАКТИЧЕСКОЙ")
                if idx >= 0:
                    self.work_type_combo.setCurrentIndex(idx)
        finally:
            self._updating = prev_upd

        self._work_form.setRowVisible(self.work_type_row_widget, spec.show_work_number)
        self.work_type_num_label.setVisible(spec.show_work_number)
        self.work_type_row_widget.setVisible(spec.show_work_number)
        self.work_type_combo.setVisible(False)
        self.work_number_label.setVisible(False)
        self.work_number_edit.setVisible(spec.show_work_number)
        self.work_type_num_label.setText("Номер работы:")

        self._work_form.setRowVisible(self.coursework_kind_combo, spec.show_coursework_kind)
        self.coursework_kind_label.setVisible(spec.show_coursework_kind)
        self.coursework_kind_combo.setVisible(spec.show_coursework_kind)

        self._work_form.setRowVisible(self.course_preset_row_widget, spec.show_discipline)
        self._work_form.setRowVisible(self.course_row_widget, spec.show_discipline)
        self.course_preset_label.setVisible(spec.show_discipline)
        self.course_preset_row_widget.setVisible(spec.show_discipline)
        self.course_row_label.setVisible(spec.show_discipline)
        self.course_row_widget.setVisible(spec.show_discipline)

        if spec.id == "internship":
            self.work_title_label.setText("Тема индивидуального задания:")
        elif spec.id == "essay":
            self.work_title_label.setText("Тема реферата:")
        elif spec.is_vkr:
            self.work_title_label.setText("Тема ВКР:")
        else:
            self.work_title_label.setText("Название работы:")

        self.teacher_role_label.setText(spec.default_teacher_role_label)

        self.department_mode_combo.setVisible(spec.show_flexible_department)
        self._sync_department_mode_widgets()

        # Командный состав скрыт для всех 4 типов ВКР
        self.team_group.setVisible(spec.supports_team_authors and not spec.is_vkr)
        if hasattr(self, "presentation_group"):
            self.presentation_group.setVisible(spec.output_format == "pptx")

        # Общий блок направления / специальности и падежей ФИО (internship + VKR)
        show_dir_block = spec.show_practice_fields or spec.is_vkr
        self.practice_group.setVisible(show_dir_block)
        if spec.is_vkr:
            self.practice_group.setTitle(
                "Специальность, направленность и падежи ФИО (ВКР)"
                if spec.vkr_degree_level == "specialist"
                else "Направление подготовки, направленность и падежи ФИО (ВКР)"
            )
            self.direction_row_label.setText(
                "Специальность:" if spec.vkr_degree_level == "specialist" else "Направление подготовки:"
            )
        else:
            self.practice_group.setTitle("Параметры практики и направления подготовки")
            self.direction_row_label.setText("Направление подготовки:")

        self._prac_form.setRowVisible(self.practice_kind_row_widget, spec.show_practice_fields)
        self.practice_kind_label.setVisible(spec.show_practice_fields)
        self.practice_kind_row_widget.setVisible(spec.show_practice_fields)
        self._prac_form.setRowVisible(self.student_name_gen_edit, spec.show_practice_fields)
        self.student_name_gen_label.setVisible(spec.show_practice_fields)
        self.student_name_gen_edit.setVisible(spec.show_practice_fields)
        show_dat = spec.is_vkr and not self._title_only_mode
        self._prac_form.setRowVisible(self.student_fio_dative_edit, show_dat)
        self.student_fio_dative_label.setVisible(show_dat)
        self.student_fio_dative_edit.setVisible(show_dat)

        # Зав. кафедрой и приказ ГУАП (только ВКР; строка приказа скрыта в окне отдельного титульника)
        self.vkr_header_group.setVisible(spec.is_vkr)
        show_order = spec.is_vkr and not self._title_only_mode
        self._vkr_header_form.setRowVisible(self.vkr_order_row_widget, show_order)
        self.vkr_order_row_label.setVisible(show_order)
        self.vkr_order_row_widget.setVisible(show_order)

        # Консультанты (только ДР / ДП специалиста)
        self.vkr_consultants_group.setVisible(spec.has_consultants)
        if spec.has_consultants and self.vkr_consultants_table.rowCount() < spec.vkr_consultants_default_count:
            all_blank_people = all(
                not (
                    (self.vkr_consultants_table.item(r, 1).text().strip() if self.vkr_consultants_table.item(r, 1) else "")
                    or (self.vkr_consultants_table.item(r, 2).text().strip() if self.vkr_consultants_table.item(r, 2) else "")
                )
                for r in range(self.vkr_consultants_table.rowCount())
            )
            if self.vkr_consultants_table.rowCount() == 0 or all_blank_people:
                self._ensure_default_consultant_rows(spec.vkr_consultants_default_count)

        # В режиме «Отдельный титульный лист» скрываем все бланки задания, отзыва и рецензии
        hide_non_title = self._title_only_mode
        self.assignment_group.setVisible(spec.has_assignment_blank and not hide_non_title)
        self.assignment_group.setTitle("Бланк задания на ВКР" if spec.is_vkr else "Бланк задания")
        self._asg_form.setRowVisible(self.issued_date_edit, spec.has_assignment_blank and not spec.is_vkr)
        self.issued_date_label.setVisible(spec.has_assignment_blank and not spec.is_vkr)
        self.issued_date_edit.setVisible(spec.has_assignment_blank and not spec.is_vkr)
        self._asg_form.setRowVisible(self.initial_data_edit, not spec.is_vkr)
        self.initial_data_label.setVisible(not spec.is_vkr)
        self.initial_data_edit.setVisible(not spec.is_vkr)
        self._asg_form.setRowVisible(self.task_sections_edit, spec.id == "coursework")
        self.task_sections_label.setVisible(spec.id == "coursework")
        self.task_sections_edit.setVisible(spec.id == "coursework")
        self.calendar_section.setVisible(spec.id == "internship")

        is_vkr_simple = spec.is_vkr and spec.id in ("vkr_bachelor", "vkr_master")
        is_vkr_spec = spec.is_vkr and spec.id in ("vkr_spec_work", "vkr_spec_project")
        self.vkr_simple_asg_widget.setVisible(is_vkr_simple and not hide_non_title)
        self.vkr_spec_asg_widget.setVisible(is_vkr_spec and not hide_non_title)
        if is_vkr_spec:
            is_dp = spec.id == "vkr_spec_project"
            self._vkr_spec_form.setRowVisible(self.vkr_spec_design_tech_edit, is_dp)
            self.vkr_spec_design_tech_label.setVisible(is_dp)
            self.vkr_spec_design_tech_edit.setVisible(is_dp)
            self.vkr_spec_economics_label.setText("5. Экономика:" if is_dp else "4. Экономика:")
            self.vkr_spec_safety_label.setText("6. Охрана труда:" if is_dp else "5. Охрана труда:")
            self.vkr_spec_drawings_label.setText("7. Чертежи и плакаты:" if is_dp else "6. Чертежи и плакаты:")

        self.external_org_group.setVisible(spec.has_external_review and not hide_non_title)
        self.vkr_companions_group.setVisible(spec.is_vkr and not hide_non_title)

        # Обновляем дефолт чекбокса «Рецензия» при переключении типа ВКР, если не было явного override
        if spec.is_vkr and self._vkr_reviewer_override is None:
            prev_u = self._updating
            self._updating = True
            try:
                self.include_vkr_reviewer_check.setChecked(spec.vkr_default_reviewer_report)
                self._sync_vkr_rev_controls(spec.vkr_default_reviewer_report)
            finally:
                self._updating = prev_u

    def _on_department_mode_changed(self) -> None:
        self._sync_department_mode_widgets()
        self._emit_changed()

    def _sync_department_mode_widgets(self) -> None:
        spec = get_doc_type_spec(self._doc_type)
        mode = str(self.department_mode_combo.currentData() or "number")
        use_name = spec.show_flexible_department and mode == "name"
        self.department_edit.setVisible(not use_name)
        self._dept_spacer.setVisible(not use_name)
        self.department_name_edit.setVisible(use_name)

    def _sync_assignment_controls(self, checked: bool) -> None:
        self.assignment_mode_combo.setEnabled(checked)
        self.issued_date_edit.setEnabled(checked)
        self.due_date_edit.setEnabled(checked)
        self.initial_data_edit.setEnabled(checked)
        self.task_sections_edit.setEnabled(checked)
        self.vkr_simple_asg_widget.setEnabled(checked)
        self.vkr_spec_asg_widget.setEnabled(checked)
        self.use_calendar_plan_check.setEnabled(checked)
        self._sync_calendar_controls(checked and self.use_calendar_plan_check.isChecked())
        self._emit_changed()

    def _sync_vkr_sup_controls(self, checked: bool) -> None:
        for w in (
            self.antiplagiat_system_edit,
            self.antiplagiat_date_edit,
            self.antiplagiat_percent_edit,
            self.vkr_sup_actuality_edit,
            self.vkr_sup_goal_tasks_edit,
            self.vkr_sup_overall_eval_edit,
            self.vkr_sup_independence_edit,
            self.vkr_sup_literacy_edit,
            self.vkr_sup_activity_edit,
            self.vkr_sup_conclusion_edit,
        ):
            w.setEnabled(checked)
        self._emit_changed()

    def _sync_vkr_rev_controls(self, checked: bool) -> None:
        for w in (
            self.reviewer_pos_edit,
            self.reviewer_name_edit,
            self.vkr_rec_actuality_edit,
            self.vkr_rec_structure_edit,
            self.vkr_rec_strengths_edit,
            self.vkr_rec_weaknesses_edit,
            self.vkr_rec_conclusion_edit,
            self.vkr_rec_grade_edit,
        ):
            w.setEnabled(checked)

    def _on_vkr_reviewer_toggled(self, checked: bool) -> None:
        if not self._updating:
            self._vkr_reviewer_override = bool(checked)
        self._sync_vkr_rev_controls(checked)
        self._emit_changed()

    def _ensure_default_consultant_rows(self, count: int) -> None:
        prev = self._updating
        self._updating = True
        try:
            defaults = ["Экономика", "Охрана труда", "Конструкторско-технологическая часть"]
            while self.vkr_consultants_table.rowCount() < count:
                r = self.vkr_consultants_table.rowCount()
                self.vkr_consultants_table.insertRow(r)
                role = defaults[r] if r < len(defaults) else ""
                self.vkr_consultants_table.setItem(r, 0, QTableWidgetItem(role))
                self.vkr_consultants_table.setItem(r, 1, QTableWidgetItem(""))
                self.vkr_consultants_table.setItem(r, 2, QTableWidgetItem(""))
        finally:
            self._updating = prev

    def _add_consultant_row(self) -> None:
        prev = self._updating
        self._updating = True
        try:
            r = self.vkr_consultants_table.rowCount()
            self.vkr_consultants_table.insertRow(r)
            for c in range(3):
                self.vkr_consultants_table.setItem(r, c, QTableWidgetItem(""))
        finally:
            self._updating = prev
        self._emit_changed()

    def _remove_consultant_row(self) -> None:
        row = self.vkr_consultants_table.currentRow()
        if row >= 0:
            self.vkr_consultants_table.removeRow(row)
            self._emit_changed()

    def _sync_calendar_controls(self, checked: bool) -> None:
        self.calendar_table.setEnabled(checked)
        self.add_cal_btn.setEnabled(checked)
        self.remove_cal_btn.setEnabled(checked)
        self.fill_cal_example_btn.setEnabled(checked)
        self._emit_changed()

    def _sync_external_org_controls(self, checked: bool) -> None:
        self.external_org_fields.setVisible(checked)
        self._emit_changed()

    def _add_team_student_row(self, group: str = "", name: str = "") -> None:
        prev = self._updating
        self._updating = True
        try:
            row = self.team_table.rowCount()
            self.team_table.insertRow(row)
            self.team_table.setItem(row, 0, QTableWidgetItem(group or self.student_group_edit.text().strip()))
            self.team_table.setItem(row, 1, QTableWidgetItem(name))
        finally:
            self._updating = prev
        self._emit_changed()

    def _remove_team_student_row(self) -> None:
        row = self.team_table.currentRow()
        if row >= 0:
            self.team_table.removeRow(row)
            self._emit_changed()

    def _add_calendar_row(self, row_data: CalendarPlanRow | None = None) -> None:
        prev = self._updating
        self._updating = True
        try:
            r = self.calendar_table.rowCount()
            self.calendar_table.insertRow(r)
            vals = (
                (row_data.stage, row_data.content, row_data.planned_date, row_data.actual_date)
                if isinstance(row_data, CalendarPlanRow)
                else (str(r + 1), "", "", "")
            )
            for ci, val in enumerate(vals):
                self.calendar_table.setItem(r, ci, QTableWidgetItem(val))
        finally:
            self._updating = prev
        self._emit_changed()

    def _remove_calendar_row(self) -> None:
        row = self.calendar_table.currentRow()
        if row >= 0:
            self.calendar_table.removeRow(row)
            self._emit_changed()

    def _fill_calendar_example(self) -> None:
        prev = self._updating
        self._updating = True
        try:
            self.calendar_table.setRowCount(0)
        finally:
            self._updating = prev
        for item in default_calendar_plan_rows():
            self._add_calendar_row(item)

    def _on_suggest_cases(self) -> None:
        cases = suggest_student_cases_dict(self.student_name_edit.text().strip())
        if cases["genitive"]:
            self.student_name_gen_edit.setText(cases["genitive"])
        if cases["dative"]:
            self.student_fio_dative_edit.setText(cases["dative"])
        if cases["instrumental"]:
            self.student_name_ins_edit.setText(cases["instrumental"])

    def get_extra_meta(self) -> dict[str, object]:
        team: list[TeamStudent] = []
        for r in range(self.team_table.rowCount()):
            grp_item = self.team_table.item(r, 0)
            name_item = self.team_table.item(r, 1)
            grp = grp_item.text().strip() if grp_item else ""
            nm = name_item.text().strip() if name_item else ""
            if grp or nm:
                team.append(TeamStudent(group=grp, name=nm))

        cal_rows: list[CalendarPlanRow] = []
        for r in range(self.calendar_table.rowCount()):
            vals = [
                self.calendar_table.item(r, c).text().strip() if self.calendar_table.item(r, c) else ""
                for c in range(4)
            ]
            if any(vals):
                cal_rows.append(CalendarPlanRow(*vals))

        consultants: list[VkrConsultant] = []
        for r in range(self.vkr_consultants_table.rowCount()):
            vals = [
                self.vkr_consultants_table.item(r, c).text().strip()
                if self.vkr_consultants_table.item(r, c)
                else ""
                for c in range(3)
            ]
            if any(vals):
                consultants.append(VkrConsultant(role_or_section=vals[0], position=vals[1], name=vals[2]))

        meta = DocExtraMeta(
            department_mode=str(self.department_mode_combo.currentData() or "number"),
            department_name=self.department_name_edit.text().strip(),
            coursework_kind=str(self.coursework_kind_combo.currentData() or "work"),
            team_students=team,
            include_assignment_blank=self.include_assignment_check.isChecked(),
            assignment_blank_mode=str(self.assignment_mode_combo.currentData() or "embed"),
            issued_date=self.issued_date_edit.text().strip(),
            due_date=self.due_date_edit.text().strip(),
            initial_data=self.initial_data_edit.toPlainText().strip(),
            task_sections=self.task_sections_edit.toPlainText().strip(),
            practice_kind=self.practice_kind_combo.currentText().strip() or "учебная",
            practice_type=self.practice_type_combo.currentText().strip() or "ознакомительная",
            student_name_gen=self.student_name_gen_edit.text().strip(),
            student_name_ins=self.student_name_ins_edit.text().strip(),
            student_fio_dative=self.student_fio_dative_edit.text().strip(),
            student_fio_instrumental=self.student_name_ins_edit.text().strip(),
            direction_code=self.direction_code_edit.text().strip(),
            direction_name=self.direction_name_edit.text().strip(),
            profile_code=self.profile_code_edit.text().strip(),
            profile_name=self.profile_name_edit.text().strip(),
            use_calendar_plan=self.use_calendar_plan_check.isChecked(),
            calendar_plan=cal_rows,
            has_external_org=self.has_external_org_check.isChecked(),
            org_name=self.org_name_edit.text().strip(),
            org_supervisor_position=self.org_sup_pos_edit.text().strip(),
            org_supervisor_name=self.org_sup_name_edit.text().strip(),
            practice_start_date=self.practice_start_edit.text().strip(),
            practice_end_date=self.practice_end_edit.text().strip(),
            review_characteristic=self.review_characteristic_edit.toPlainText().strip(),
            external_org_work_quality=self.external_org_work_quality_edit.text().strip(),
            external_org_personal_qualities=self.external_org_personal_qualities_edit.text().strip(),
            review_remarks=self.review_remarks_edit.text().strip(),
            review_grade=self.review_grade_combo.currentText().strip(),
            head_of_dept_position=self.head_of_dept_pos_edit.text().strip(),
            head_of_dept_name=self.head_of_dept_name_edit.text().strip(),
            order_date=self.order_date_edit.text().strip(),
            order_number=self.order_number_edit.text().strip(),
            vkr_goal=self.vkr_goal_edit.toPlainText().strip(),
            vkr_tasks=self.vkr_tasks_edit.toPlainText().strip(),
            vkr_contents=self.vkr_contents_edit.toPlainText().strip(),
            vkr_consultants=consultants,
            vkr_spec_initial_data=self.vkr_spec_initial_data_edit.toPlainText().strip(),
            vkr_spec_sections=self.vkr_spec_sections_edit.toPlainText().strip(),
            vkr_spec_bib_search=self.vkr_spec_bib_search_edit.toPlainText().strip(),
            vkr_spec_design_tech=self.vkr_spec_design_tech_edit.toPlainText().strip(),
            vkr_spec_economics=self.vkr_spec_economics_edit.toPlainText().strip(),
            vkr_spec_safety=self.vkr_spec_safety_edit.toPlainText().strip(),
            vkr_spec_drawings=self.vkr_spec_drawings_edit.toPlainText().strip(),
            include_vkr_supervisor_review=self.include_vkr_sup_review_check.isChecked(),
            vkr_sup_actuality=self.vkr_sup_actuality_edit.toPlainText().strip(),
            vkr_sup_goal_tasks=self.vkr_sup_goal_tasks_edit.toPlainText().strip(),
            vkr_sup_overall_eval=self.vkr_sup_overall_eval_edit.toPlainText().strip(),
            vkr_sup_independence=self.vkr_sup_independence_edit.toPlainText().strip(),
            vkr_sup_literacy=self.vkr_sup_literacy_edit.toPlainText().strip(),
            vkr_sup_activity=self.vkr_sup_activity_edit.toPlainText().strip(),
            vkr_sup_conclusion=self.vkr_sup_conclusion_edit.toPlainText().strip(),
            antiplagiat_system=self.antiplagiat_system_edit.text().strip(),
            antiplagiat_date=self.antiplagiat_date_edit.text().strip(),
            antiplagiat_percent=self.antiplagiat_percent_edit.text().strip(),
            include_vkr_reviewer_report=self._vkr_reviewer_override,
            reviewer_position=self.reviewer_pos_edit.text().strip(),
            reviewer_name=self.reviewer_name_edit.text().strip(),
            vkr_rec_actuality=self.vkr_rec_actuality_edit.toPlainText().strip(),
            vkr_rec_structure=self.vkr_rec_structure_edit.toPlainText().strip(),
            vkr_rec_strengths=self.vkr_rec_strengths_edit.toPlainText().strip(),
            vkr_rec_weaknesses=self.vkr_rec_weaknesses_edit.toPlainText().strip(),
            vkr_rec_conclusion=self.vkr_rec_conclusion_edit.toPlainText().strip(),
            vkr_rec_grade=self.vkr_rec_grade_edit.toPlainText().strip(),
        )
        return meta.to_dict()

    def set_extra_meta(self, raw_meta: dict | None) -> None:
        meta = parse_extra_meta(raw_meta)
        self._updating = True
        try:
            d_idx = self.department_mode_combo.findData(meta.department_mode)
            if d_idx >= 0:
                self.department_mode_combo.setCurrentIndex(d_idx)
            self.department_name_edit.setText(meta.department_name)

            cw_idx = self.coursework_kind_combo.findData(meta.coursework_kind)
            if cw_idx >= 0:
                self.coursework_kind_combo.setCurrentIndex(cw_idx)

            self.team_table.setRowCount(0)
            for st in meta.team_students:
                r = self.team_table.rowCount()
                self.team_table.insertRow(r)
                self.team_table.setItem(r, 0, QTableWidgetItem(st.group))
                self.team_table.setItem(r, 1, QTableWidgetItem(st.name))

            self.include_assignment_check.setChecked(meta.include_assignment_blank)
            am_idx = self.assignment_mode_combo.findData(meta.assignment_blank_mode)
            if am_idx >= 0:
                self.assignment_mode_combo.setCurrentIndex(am_idx)
            self.issued_date_edit.setText(meta.issued_date)
            self.due_date_edit.setText(meta.due_date)
            self.initial_data_edit.setPlainText(meta.initial_data)
            self.task_sections_edit.setPlainText(meta.task_sections)

            self.practice_kind_combo.setCurrentText(meta.practice_kind)
            self.practice_type_combo.setCurrentText(meta.practice_type)
            self.student_name_gen_edit.setText(meta.student_name_gen)
            self.student_name_ins_edit.setText(meta.student_name_ins)
            self.student_fio_dative_edit.setText(meta.student_fio_dative)
            self.direction_code_edit.setText(meta.direction_code)
            self.direction_name_edit.setText(meta.direction_name)
            self.profile_code_edit.setText(meta.profile_code)
            self.profile_name_edit.setText(meta.profile_name)

            self.use_calendar_plan_check.setChecked(meta.use_calendar_plan)
            self.calendar_table.setRowCount(0)
            for cr in meta.calendar_plan:
                r = self.calendar_table.rowCount()
                self.calendar_table.insertRow(r)
                self.calendar_table.setItem(r, 0, QTableWidgetItem(cr.stage))
                self.calendar_table.setItem(r, 1, QTableWidgetItem(cr.content))
                self.calendar_table.setItem(r, 2, QTableWidgetItem(cr.planned_date))
                self.calendar_table.setItem(r, 3, QTableWidgetItem(cr.actual_date))

            self.has_external_org_check.setChecked(meta.has_external_org)
            self.org_name_edit.setText(meta.org_name)
            self.org_sup_pos_edit.setText(meta.org_supervisor_position)
            self.org_sup_name_edit.setText(meta.org_supervisor_name)
            self.practice_start_edit.setText(meta.practice_start_date)
            self.practice_end_edit.setText(meta.practice_end_date)
            self.review_characteristic_edit.setPlainText(meta.review_characteristic)
            self.external_org_work_quality_edit.setText(
                meta.external_org_work_quality or meta.review_performance
            )
            self.external_org_personal_qualities_edit.setText(
                meta.external_org_personal_qualities or meta.review_qualities
            )
            self.review_remarks_edit.setText(meta.review_remarks)
            self.review_grade_combo.setCurrentText(meta.review_grade)

            self.head_of_dept_pos_edit.setText(meta.head_of_dept_position)
            self.head_of_dept_name_edit.setText(meta.head_of_dept_name)
            self.order_date_edit.setText(meta.order_date)
            self.order_number_edit.setText(meta.order_number)
            self.vkr_goal_edit.setPlainText(meta.vkr_goal)
            self.vkr_tasks_edit.setPlainText(meta.vkr_tasks)
            self.vkr_contents_edit.setPlainText(meta.vkr_contents)
            self.vkr_consultants_table.setRowCount(0)
            for c in meta.vkr_consultants:
                r = self.vkr_consultants_table.rowCount()
                self.vkr_consultants_table.insertRow(r)
                self.vkr_consultants_table.setItem(r, 0, QTableWidgetItem(c.role_or_section))
                self.vkr_consultants_table.setItem(r, 1, QTableWidgetItem(c.position))
                self.vkr_consultants_table.setItem(r, 2, QTableWidgetItem(c.name))
            self.vkr_spec_initial_data_edit.setPlainText(meta.vkr_spec_initial_data)
            self.vkr_spec_sections_edit.setPlainText(meta.vkr_spec_sections)
            self.vkr_spec_bib_search_edit.setPlainText(meta.vkr_spec_bib_search)
            self.vkr_spec_design_tech_edit.setPlainText(meta.vkr_spec_design_tech)
            self.vkr_spec_economics_edit.setPlainText(meta.vkr_spec_economics)
            self.vkr_spec_safety_edit.setPlainText(meta.vkr_spec_safety)
            self.vkr_spec_drawings_edit.setPlainText(meta.vkr_spec_drawings)

            self.include_vkr_sup_review_check.setChecked(meta.include_vkr_supervisor_review)
            self.antiplagiat_system_edit.setText(meta.antiplagiat_system)
            self.antiplagiat_date_edit.setText(meta.antiplagiat_date)
            self.antiplagiat_percent_edit.setText(meta.antiplagiat_percent)
            self.vkr_sup_actuality_edit.setPlainText(meta.vkr_sup_actuality)
            self.vkr_sup_goal_tasks_edit.setPlainText(meta.vkr_sup_goal_tasks)
            self.vkr_sup_overall_eval_edit.setPlainText(meta.vkr_sup_overall_eval)
            self.vkr_sup_independence_edit.setPlainText(meta.vkr_sup_independence)
            self.vkr_sup_literacy_edit.setPlainText(meta.vkr_sup_literacy)
            self.vkr_sup_activity_edit.setPlainText(meta.vkr_sup_activity)
            self.vkr_sup_conclusion_edit.setPlainText(meta.vkr_sup_conclusion)

            self._vkr_reviewer_override = meta.include_vkr_reviewer_report
            rev_checked = resolve_vkr_reviewer_enabled(self._doc_type, meta)
            self.include_vkr_reviewer_check.setChecked(rev_checked)
            self.reviewer_pos_edit.setText(meta.reviewer_position)
            self.reviewer_name_edit.setText(meta.reviewer_name)
            self.vkr_rec_actuality_edit.setPlainText(meta.vkr_rec_actuality)
            self.vkr_rec_structure_edit.setPlainText(meta.vkr_rec_structure)
            self.vkr_rec_strengths_edit.setPlainText(meta.vkr_rec_strengths)
            self.vkr_rec_weaknesses_edit.setPlainText(meta.vkr_rec_weaknesses)
            self.vkr_rec_conclusion_edit.setPlainText(meta.vkr_rec_conclusion)
            self.vkr_rec_grade_edit.setPlainText(meta.vkr_rec_grade)

            self._sync_department_mode_widgets()
            self._sync_assignment_controls(meta.include_assignment_blank)
            self._sync_calendar_controls(meta.include_assignment_blank and meta.use_calendar_plan)
            self._sync_external_org_controls(meta.has_external_org)
            self._sync_vkr_sup_controls(meta.include_vkr_supervisor_review)
            self._sync_vkr_rev_controls(rev_checked)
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
