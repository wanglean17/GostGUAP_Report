"""Декларативный реестр типов документов ГУАП и типизированные метаданные (без PySide6)."""

from __future__ import annotations

from dataclasses import dataclass, field
import re
from typing import Any, Mapping, Sequence


DEFAULT_DOC_TYPE = "lab"

COURSEWORK_KINDS: tuple[tuple[str, str], ...] = (
    ("work", "Курсовая работа"),
    ("project", "Курсовой проект"),
)

ASSIGNMENT_BLANK_MODES: tuple[tuple[str, str], ...] = (
    ("embed", "Встроить в основной .docx (после титульника)"),
    ("separate", "Сохранить отдельным файлом (_Задание.docx)"),
)

PRACTICE_KINDS: tuple[str, ...] = (
    "учебная",
    "производственная",
    "преддипломная",
)

PRACTICE_TYPES: tuple[str, ...] = (
    "ознакомительная",
    "технологическая",
    "научно-исследовательская работа",
    "эксплуатационная",
    "преддипломная",
)

COURSEWORK_PROMPT_SECTIONS: tuple[str, ...] = (
    "Реферат",
    "Термины и определения / Перечень сокращений",
    "Введение",
    "Глава 1: Анализ предметной области",
    "Глава 2: Проектирование и реализация",
    "Глава 3: Эксперименты и результаты",
    "Заключение",
    "Приложения",
)

INTERNSHIP_PROMPT_SECTIONS: tuple[str, ...] = (
    "Введение",
    "Этап 1: Изучение задания и предметной области",
    "Этап 2: Выполнение индивидуального задания",
    "Этап 3: Анализ результатов и апробация",
    "Заключение",
    "Приложения",
)


# ---------------------------------------------------------------------------
# Стартовые каркасы Markdown (синтаксис GostGUAP Report v2.0.0)
# ---------------------------------------------------------------------------

_LAB_SKELETON = """## 1 Цель работы

Кратко сформулируйте цель выполнения лабораторной работы.

## 2 Постановка задачи

Опишите исходные данные, условия задачи и требования варианта.

## 3 Ход работы

### 3.1 Реализация алгоритма

Опишите основные этапы реализации. В листинге 1 приведён фрагмент программы.

Листинг 1 – Основной фрагмент реализации
```python
def solve(data):
    return sorted(data)
```

### 3.2 Результаты тестирования

В таблице 1 представлены результаты проверки на контрольных наборах данных.

Таблица 1 – Результаты тестирования
| № | Входные данные | Ожидаемый результат | Фактический результат |
|---|---|---|---|
| 1 | [3, 1, 2] | [1, 2, 3] | [1, 2, 3] |

На рисунке 1 приведён результат работы программы.

[ВСТАВИТЬ СКРИНШОТ — Рисунок 1]
*Что должно быть на скриншоте:* окно терминала или приложения с результатом выполнения
Рисунок 1 – Результат работы программы

## Выводы

Кратко подведите итоги выполнения работы и подтвердите достижение поставленной цели.
"""

_PRACTICE_WORK_SKELETON = """## 1 Цель работы

Сформулируйте цель выполнения практической работы.

## 2 Теоретические сведения

Кратко опишите применяемые методы, определения и формулы.

## 3 Выполнение заданий

### 3.1 Задание 1

Опишите ход решения и полученные результаты. В таблице 1 приведены исходные и расчётные значения.

Таблица 1 – Расчётные данные
| Параметр | Значение |
|---|---|
| Параметр A | 0 |

## Выводы

Сформулируйте основные выводы по результатам практической работы.
"""

_COURSEWORK_SKELETON = """## РЕФЕРАТ

Отчёт XX с., X рис., X табл., X прил., X источников.

КЛЮЧЕВЫЕ СЛОВА: АЛГОРИТМ, ПРОЕКТИРОВАНИЕ, АРХИТЕКТУРА, ТЕСТИРОВАНИЕ, РЕЗУЛЬТАТЫ.

Объектом исследования является ...

Цель работы — ...

В результате выполнения работы ...

## ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ

- API — программный интерфейс приложения.
- БД — база данных.

## ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ

- ГОСТ — государственный стандарт.
- ПО — программное обеспечение.

## ВВЕДЕНИЕ

Обоснуйте актуальность темы, сформулируйте цель и задачи курсовой работы (проекта), объект и предмет исследования, а также практическую значимость результатов.

## 1 Анализ предметной области

### 1.1 Обзор существующих решений

Проанализируйте аналоги и подходы к решению задачи [1]. В таблице 1.1 приведено сравнение существующих решений.

Таблица 1.1 – Сравнительная характеристика аналогов
| Решение | Преимущества | Недостатки |
|---|---|---|
| Аналог 1 | Простота внедрения | Ограниченная масштабируемость |
| Предлагаемое решение | Гибкая архитектура | Требуется начальная настройка |

### 1.2 Постановка задачи

#### 1.2.1 Функциональные требования

Перечислите основные функциональные требования к разрабатываемой системе.

#### 1.2.2 Нефункциональные требования

Укажите требования к производительности, надёжности и удобству сопровождения.

## 2 Проектирование и реализация

### 2.1 Архитектура решения

Опишите структуру модулей, потоки данных и выбранный стек технологий [2].

### 2.2 Реализация ключевых модулей

#### 2.2.1 Описание алгоритма

Приведите описание основного алгоритма и фрагмент кода в листинге 2.1.

Листинг 2.1 – Пример реализации ключевой функции
```python
def process(items):
    return [x for x in items if x is not None]
```

## 3 Эксперименты и результаты

### 3.1 Методика тестирования

Опишите тестовое окружение, входные наборы данных и измеряемые метрики.

### 3.2 Анализ полученных результатов

Представьте результаты измерений в виде таблиц и графиков. Приведите ссылку на приложение А.

## ЗАКЛЮЧЕНИЕ

Подведите итоги по каждой поставленной во введении задаче и сформулируйте перспективы дальнейшего развития проекта.

## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ

1. ГОСТ 7.32-2017. Система стандартов по информации, библиотечному и издательскому делу. Отчёт о научно-исследовательской работе. Структура и правила оформления. – Введ. 2018-07-01. – М. : Стандартинформ, 2017. – 28 с.
2. Фамилия, И. О. Название учебного пособия / И. О. Фамилия. – СПб. : ГУАП, 2024. – 120 с.
3. Фамилия, И. О. Название книги / И. О. Фамилия. – М. : Издательство, 2023. – 200 с.
4. Фамилия, И. О. Название статьи / И. О. Фамилия // Название журнала. – 2024. – № 2. – С. 10–18.
5. Официальная документация [Электронный ресурс]. – URL: https://docs.python.org/3/ (дата обращения: 01.05.2026).

## ПРИЛОЖЕНИЕ А
*Листинг вспомогательного модуля*

Разместите здесь объёмные листинги, дополнительные таблицы или графики.
"""

_INTERNSHIP_SKELETON = """## ВВЕДЕНИЕ

Укажите вид и тип практики, сроки прохождения, место проведения практики, а также цель и перечень задач в соответствии с индивидуальным заданием.

## 1 Изучение индивидуального задания и предметной области

### 1.1 Характеристика задачи и исходных данных

Опишите объект изучения, полученные исходные данные и применяемые инструменты.

### 1.2 Планирование этапов работы

Кратко перечислите этапы выполнения индивидуального задания.

## 2 Выполнение индивидуального задания

### 2.1 Основные этапы реализации

Опишите выполненные работы, принятые технические решения и проведённые проверки.

### 2.2 Результаты выполнения заданий

В таблице 1 сведены основные результаты по этапам практики.

Таблица 1 – Результаты выполнения этапов практики
| Этап | Содержание работы | Полученный результат |
|---|---|---|
| 1 | Изучение задания | Подготовлен план выполнения |
| 2 | Выполнение основной части | Реализованы и проверены решения |

## 3 Анализ результатов практики

Проанализируйте приобретённые профессиональные навыки и соответствие результатов требованиям индивидуального задания [1].

## ЗАКЛЮЧЕНИЕ

Сформулируйте итоговые выводы по результатам прохождения практики и выполнению индивидуального задания.

## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ

1. ГОСТ 7.32-2017. Отчёт о научно-исследовательской работе. Структура и правила оформления. – М. : Стандартинформ, 2017. – 28 с.
2. Фамилия, И. О. Название методических указаний / И. О. Фамилия. – СПб. : ГУАП, 2025. – 64 с.
3. Официальная документация [Электронный ресурс]. – URL: https://docs.python.org/3/ (дата обращения: 01.06.2026).
"""

_CONTROL_WORK_SKELETON = """## ВВЕДЕНИЕ

Кратко сформулируйте цель контрольной работы, актуальность рассматриваемых вопросов и состав варианта.

## 1 Теоретическая часть

### 1.1 Основные положения

Раскройте теоретические основы темы с опорой на учебную литературу [1].

### 1.2 Классификация и сравнение

При необходимости оформите сравнительную таблицу с комментариями и ссылками на источники [2].

## 2 Практическая часть

### 2.1 Решение задачи варианта

Приведите постановку задачи, ход решения, промежуточные выкладки и проверку результата [3].

## ЗАКЛЮЧЕНИЕ

Сформулируйте краткие итоги выполнения контрольной работы.

## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ

1. Фамилия, И. О. Название учебника / И. О. Фамилия. – СПб. : ГУАП, 2024. – 180 с.
2. Фамилия, И. О. Название учебного пособия / И. О. Фамилия. – М. : Издательство, 2023. – 150 с.
3. Фамилия, И. О. Название статьи / И. О. Фамилия // Научный журнал. – 2024. – № 1. – С. 15–22.
"""

_ESSAY_SKELETON = """## ВВЕДЕНИЕ

Обоснуйте актуальность темы реферата, определите цель, задачи и краткую структуру работы.

## 1 Теоретические основы темы

### 1.1 Понятийный аппарат и история вопроса

Раскройте ключевые понятия, предпосылки возникновения и основные этапы развития направления [1].

### 1.2 Современное состояние исследований

Опишите актуальные подходы, стандарты и научные результаты по теме [2].

## 2 Анализ проблем и перспектив развития

### 2.1 Сравнительный анализ подходов

#### 2.1.1 Критерии сравнения

Определите критерии оценки рассматриваемых подходов.

#### 2.1.2 Обсуждение результатов

Проведите сопоставление преимуществ и ограничений с опорой на источники [3].

### 2.2 Тенденции дальнейшего развития

Сформулируйте ключевые направления совершенствования и практического применения.

## ЗАКЛЮЧЕНИЕ

Подведите итоги реферата и сформулируйте основные выводы по теме.

## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ

1. Фамилия, И. О. Название монографии / И. О. Фамилия. – М. : Наука, 2023. – 240 с.
2. Фамилия, И. О. Название учебного пособия / И. О. Фамилия. – СПб. : ГУАП, 2024. – 160 с.
3. Фамилия, И. О. Название статьи / И. О. Фамилия // Вестник науки. – 2025. – № 3. – С. 42–51.
"""


# ---------------------------------------------------------------------------
# Декларативная спецификация типов документов
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class DocTypeSpec:
    """Описание типа студенческого документа ГУАП (задел под ВКР на Этапе 4)."""

    id: str
    name: str
    short_name: str
    prompt_mode: str = "express"  # "express" | "project"
    default_profile_id: str = "guap_lab_12"
    template_rel_path: str = "title_template.docx"
    category: str = "student_work"  # "student_work" | "vkr"
    show_work_number: bool = True
    show_discipline: bool = True
    show_coursework_kind: bool = False
    supports_team_authors: bool = False
    show_flexible_department: bool = False
    has_assignment_blank: bool = False
    has_external_review: bool = False
    show_practice_fields: bool = False
    recommend_toc: bool = False
    min_references: int = 0
    require_intro_and_conclusion: bool = False
    require_references_section: bool = False
    default_include_code_and_screenshots: bool = True
    default_teacher_role_label: str = "Преподаватель:"
    markdown_skeleton: str = ""
    prompt_sections: tuple[str, ...] = ()
    enabled: bool = True


DOC_TYPES: dict[str, DocTypeSpec] = {
    "lab": DocTypeSpec(
        id="lab",
        name="Лабораторная работа",
        short_name="ЛР",
        prompt_mode="express",
        default_profile_id="guap_lab_12",
        template_rel_path="title_template.docx",
        category="student_work",
        show_work_number=True,
        show_discipline=True,
        default_include_code_and_screenshots=True,
        markdown_skeleton=_LAB_SKELETON,
    ),
    "practice_work": DocTypeSpec(
        id="practice_work",
        name="Практическая работа",
        short_name="ПР",
        prompt_mode="express",
        default_profile_id="guap_lab_12",
        template_rel_path="title_template.docx",
        category="student_work",
        show_work_number=True,
        show_discipline=True,
        default_include_code_and_screenshots=True,
        markdown_skeleton=_PRACTICE_WORK_SKELETON,
    ),
    "coursework": DocTypeSpec(
        id="coursework",
        name="Курсовая работа / проект",
        short_name="КР/КП",
        prompt_mode="project",
        default_profile_id="guap_gost_14",
        template_rel_path="templates/kurs_title.docx",
        category="student_work",
        show_work_number=False,
        show_discipline=True,
        show_coursework_kind=True,
        supports_team_authors=True,
        show_flexible_department=True,
        has_assignment_blank=True,
        recommend_toc=True,
        min_references=5,
        require_intro_and_conclusion=True,
        require_references_section=True,
        default_include_code_and_screenshots=True,
        default_teacher_role_label="Руководитель:",
        markdown_skeleton=_COURSEWORK_SKELETON,
        prompt_sections=COURSEWORK_PROMPT_SECTIONS,
    ),
    "internship": DocTypeSpec(
        id="internship",
        name="Отчёт по практике",
        short_name="Практика",
        prompt_mode="project",
        default_profile_id="guap_gost_14",
        template_rel_path="templates/practice_title.docx",
        category="student_work",
        show_work_number=False,
        show_discipline=False,
        supports_team_authors=False,
        show_flexible_department=True,
        has_assignment_blank=True,
        has_external_review=True,
        show_practice_fields=True,
        recommend_toc=False,
        min_references=0,
        require_intro_and_conclusion=True,
        require_references_section=False,
        default_include_code_and_screenshots=True,
        default_teacher_role_label="Руководитель практики:",
        markdown_skeleton=_INTERNSHIP_SKELETON,
        prompt_sections=INTERNSHIP_PROMPT_SECTIONS,
    ),
    "control_work": DocTypeSpec(
        id="control_work",
        name="Контрольная работа",
        short_name="Контр.",
        prompt_mode="express",
        default_profile_id="guap_gost_14",
        template_rel_path="templates/kontr_title.docx",
        category="student_work",
        show_work_number=True,
        show_discipline=True,
        show_flexible_department=True,
        min_references=3,
        require_intro_and_conclusion=True,
        require_references_section=True,
        default_include_code_and_screenshots=False,
        default_teacher_role_label="Преподаватель:",
        markdown_skeleton=_CONTROL_WORK_SKELETON,
    ),
    "essay": DocTypeSpec(
        id="essay",
        name="Реферат",
        short_name="Реферат",
        prompt_mode="express",
        default_profile_id="guap_gost_14",
        template_rel_path="templates/ref_title.docx",
        category="student_work",
        show_work_number=False,
        show_discipline=True,
        show_flexible_department=True,
        min_references=3,
        require_intro_and_conclusion=True,
        require_references_section=True,
        default_include_code_and_screenshots=False,
        default_teacher_role_label="Руководитель:",
        markdown_skeleton=_ESSAY_SKELETON,
    ),
}


def get_doc_type_spec(doc_type_id: str | None) -> DocTypeSpec:
    """Вернуть спецификацию типа документа (с мягким fallback на ``lab``)."""
    key = (doc_type_id or DEFAULT_DOC_TYPE).strip()
    return DOC_TYPES.get(key, DOC_TYPES[DEFAULT_DOC_TYPE])


def list_doc_types(*, category: str | None = None, include_disabled: bool = False) -> list[DocTypeSpec]:
    """Вернуть список зарегистрированных типов документов."""
    items = list(DOC_TYPES.values())
    if not include_disabled:
        items = [s for s in items if s.enabled]
    if category is not None:
        items = [s for s in items if s.category == category]
    return items


# ---------------------------------------------------------------------------
# Типизированные структуры для ProjectDraft.extra_meta / ReportDocument.extra_meta
# ---------------------------------------------------------------------------

@dataclass
class TeamStudent:
    """Один исполнитель курсовой работы / проекта."""

    group: str = ""
    name: str = ""

    def to_dict(self) -> dict[str, str]:
        return {"group": self.group.strip(), "name": self.name.strip()}

    @classmethod
    def from_dict(cls, data: Mapping[str, Any] | None) -> TeamStudent:
        if not isinstance(data, Mapping):
            return cls()
        return cls(
            group=str(data.get("group", "")).strip(),
            name=str(data.get("name", "")).strip(),
        )


@dataclass
class CalendarPlanRow:
    """Строка календарного плана в индивидуальном задании на практику."""

    stage: str = ""
    content: str = ""
    planned_date: str = ""
    actual_date: str = ""

    def to_dict(self) -> dict[str, str]:
        return {
            "stage": self.stage.strip(),
            "content": self.content.strip(),
            "planned_date": self.planned_date.strip(),
            "actual_date": self.actual_date.strip(),
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any] | None) -> CalendarPlanRow:
        if not isinstance(data, Mapping):
            return cls()
        return cls(
            stage=str(data.get("stage", "")).strip(),
            content=str(data.get("content", "")).strip(),
            planned_date=str(data.get("planned_date", "")).strip(),
            actual_date=str(data.get("actual_date", "")).strip(),
        )


@dataclass
class DocExtraMeta:
    """Расширенные реквизиты типов работ, хранимые в ``extra_meta``."""

    # Гибкая кафедра
    department_mode: str = "number"  # "number" | "name"
    department_name: str = ""

    # Курсовая работа / проект
    coursework_kind: str = "work"  # "work" | "project"
    team_students: list[TeamStudent] = field(default_factory=list)

    # Бланк задания (курсовая и практика)
    include_assignment_blank: bool = True
    assignment_blank_mode: str = "embed"  # "embed" | "separate"
    issued_date: str = ""
    due_date: str = ""
    initial_data: str = ""
    task_sections: str = ""

    # Практика
    practice_kind: str = "учебная"
    practice_type: str = "ознакомительная"
    student_name_gen: str = ""  # родительный падеж (для индивидуального задания)
    student_name_ins: str = ""  # творительный падеж (для титульника отчёта)
    direction_code: str = ""
    direction_name: str = ""
    profile_code: str = ""
    profile_name: str = ""
    use_calendar_plan: bool = False
    calendar_plan: list[CalendarPlanRow] = field(default_factory=list)

    # Внешняя профильная организация и отзыв (otz.docx + СОГЛАСОВАНО в ind_z.docx)
    has_external_org: bool = False
    org_name: str = ""
    org_supervisor_position: str = ""
    org_supervisor_name: str = ""
    practice_start_date: str = ""
    practice_end_date: str = ""
    review_characteristic: str = ""
    review_performance: str = ""
    review_qualities: str = ""
    review_remarks: str = ""
    review_grade: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "department_mode": self.department_mode if self.department_mode in ("number", "name") else "number",
            "department_name": self.department_name,
            "coursework_kind": self.coursework_kind if self.coursework_kind in ("work", "project") else "work",
            "team_students": [s.to_dict() for s in self.team_students],
            "include_assignment_blank": bool(self.include_assignment_blank),
            "assignment_blank_mode": (
                self.assignment_blank_mode if self.assignment_blank_mode in ("embed", "separate") else "embed"
            ),
            "issued_date": self.issued_date,
            "due_date": self.due_date,
            "initial_data": self.initial_data,
            "task_sections": self.task_sections,
            "practice_kind": self.practice_kind,
            "practice_type": self.practice_type,
            "student_name_gen": self.student_name_gen,
            "student_name_ins": self.student_name_ins,
            "direction_code": self.direction_code,
            "direction_name": self.direction_name,
            "profile_code": self.profile_code,
            "profile_name": self.profile_name,
            "use_calendar_plan": bool(self.use_calendar_plan),
            "calendar_plan": [r.to_dict() for r in self.calendar_plan],
            "has_external_org": bool(self.has_external_org),
            "org_name": self.org_name,
            "org_supervisor_position": self.org_supervisor_position,
            "org_supervisor_name": self.org_supervisor_name,
            "practice_start_date": self.practice_start_date,
            "practice_end_date": self.practice_end_date,
            "review_characteristic": self.review_characteristic,
            "review_performance": self.review_performance,
            "review_qualities": self.review_qualities,
            "review_remarks": self.review_remarks,
            "review_grade": self.review_grade,
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any] | None) -> DocExtraMeta:
        if not isinstance(data, Mapping):
            return cls()
        raw_dept_mode = str(data.get("department_mode", "number")).strip().lower()
        dept_mode = raw_dept_mode if raw_dept_mode in ("number", "name") else "number"
        raw_cw_kind = str(data.get("coursework_kind", "work")).strip().lower()
        cw_kind = raw_cw_kind if raw_cw_kind in ("work", "project") else "work"
        raw_blank_mode = str(data.get("assignment_blank_mode", "embed")).strip().lower()
        blank_mode = raw_blank_mode if raw_blank_mode in ("embed", "separate") else "embed"

        team_raw = data.get("team_students")
        team: list[TeamStudent] = []
        if isinstance(team_raw, list):
            for item in team_raw:
                if isinstance(item, Mapping):
                    st = TeamStudent.from_dict(item)
                    if st.name or st.group:
                        team.append(st)

        plan_raw = data.get("calendar_plan")
        plan: list[CalendarPlanRow] = []
        if isinstance(plan_raw, list):
            for item in plan_raw:
                if isinstance(item, Mapping):
                    plan.append(CalendarPlanRow.from_dict(item))

        return cls(
            department_mode=dept_mode,
            department_name=str(data.get("department_name", "")),
            coursework_kind=cw_kind,
            team_students=team,
            include_assignment_blank=bool(data.get("include_assignment_blank", True)),
            assignment_blank_mode=blank_mode,
            issued_date=str(data.get("issued_date", "")),
            due_date=str(data.get("due_date", "")),
            initial_data=str(data.get("initial_data", "")),
            task_sections=str(data.get("task_sections", "")),
            practice_kind=str(data.get("practice_kind", "учебная") or "учебная"),
            practice_type=str(data.get("practice_type", "ознакомительная") or "ознакомительная"),
            student_name_gen=str(data.get("student_name_gen", "")),
            student_name_ins=str(data.get("student_name_ins", "")),
            direction_code=str(data.get("direction_code", "")),
            direction_name=str(data.get("direction_name", "")),
            profile_code=str(data.get("profile_code", "")),
            profile_name=str(data.get("profile_name", "")),
            use_calendar_plan=bool(data.get("use_calendar_plan", False)),
            calendar_plan=plan,
            has_external_org=bool(data.get("has_external_org", False)),
            org_name=str(data.get("org_name", "")),
            org_supervisor_position=str(data.get("org_supervisor_position", "")),
            org_supervisor_name=str(data.get("org_supervisor_name", "")),
            practice_start_date=str(data.get("practice_start_date", "")),
            practice_end_date=str(data.get("practice_end_date", "")),
            review_characteristic=str(data.get("review_characteristic", "")),
            review_performance=str(data.get("review_performance", "")),
            review_qualities=str(data.get("review_qualities", "")),
            review_remarks=str(data.get("review_remarks", "")),
            review_grade=str(data.get("review_grade", "")),
        )


def parse_extra_meta(raw: Mapping[str, Any] | DocExtraMeta | None) -> DocExtraMeta:
    """Преобразовать словарь ``extra_meta`` в типизированный ``DocExtraMeta``."""
    if isinstance(raw, DocExtraMeta):
        return raw
    return DocExtraMeta.from_dict(raw)


def format_department_heading(department_num: str, extra: DocExtraMeta | None = None) -> str:
    """Сформировать строку кафедры для титульников курсовой/контрольной/реферата/практики."""
    if extra is not None and extra.department_mode == "name" and extra.department_name.strip():
        name = extra.department_name.strip()
        if name.upper().startswith("КАФЕДРА"):
            return name.upper()
        return f"КАФЕДРА {name.upper()}"
    if extra is not None and extra.department_name.strip() and not department_num.strip():
        name = extra.department_name.strip()
        return name.upper() if name.upper().startswith("КАФЕДРА") else f"КАФЕДРА {name.upper()}"
    num = department_num.strip() or "41"
    return f"КАФЕДРА № {num}"


def resolve_team_students(
    default_group: str,
    default_name: str,
    extra: DocExtraMeta | None = None,
) -> list[TeamStudent]:
    """Вернуть непустой список студентов (команда из ``extra_meta`` или одиночный студент)."""
    if extra is not None:
        valid = [
            TeamStudent(group=s.group.strip() or default_group.strip(), name=s.name.strip())
            for s in extra.team_students
            if s.name.strip()
        ]
        if valid:
            return valid
    return [TeamStudent(group=default_group.strip(), name=default_name.strip())]


def suggest_student_cases(name: str) -> tuple[str, str]:
    """Простая офлайн-подсказка (родительный, творительный падеж) для редактируемых полей.

    Обрабатывает распространённые окончания русских ФИО без внешних библиотек;
    результат пользователь всегда может скорректировать вручную.
    """
    clean = " ".join((name or "").strip().split())
    if not clean:
        return ("", "")

    # Если переданы инициалы вида «Е. В. Авдошин» — склоняем только фамилию
    tokens = clean.split()
    gen_tokens: list[str] = []
    ins_tokens: list[str] = []
    for tok in tokens:
        if re.fullmatch(r"[А-ЯЁA-Z]\.?", tok):
            gen_tokens.append(tok)
            ins_tokens.append(tok)
            continue
        low = tok.lower()
        if low.endswith(("ов", "ев", "ёв", "ин", "ын")):
            gen_tokens.append(tok + "а")
            ins_tokens.append(tok + "ым")
        elif low.endswith(("ова", "ева", "ёва", "ина", "ына")):
            gen_tokens.append(tok[:-1] + "ой")
            ins_tokens.append(tok[:-1] + "ой")
        elif low.endswith("ич"):
            gen_tokens.append(tok + "а")
            ins_tokens.append(tok + "ем")
        elif low.endswith("на"):
            gen_tokens.append(tok[:-1] + "ы")
            ins_tokens.append(tok[:-1] + "ой")
        elif low.endswith("ий"):
            gen_tokens.append(tok[:-2] + "ого")
            ins_tokens.append(tok[:-2] + "им")
        elif low.endswith("ой"):
            gen_tokens.append(tok[:-2] + "ого")
            ins_tokens.append(tok[:-2] + "ым")
        elif low.endswith("ая"):
            gen_tokens.append(tok[:-2] + "ой")
            ins_tokens.append(tok[:-2] + "ой")
        elif low.endswith("р") or low.endswith("н") or low.endswith("м") or low.endswith("л") or low.endswith("д") or low.endswith("т") or low.endswith("в") or low.endswith("с") or low.endswith("к"):
            gen_tokens.append(tok + "а")
            ins_tokens.append(tok + "ом")
        else:
            gen_tokens.append(tok)
            ins_tokens.append(tok)

    return (" ".join(gen_tokens), " ".join(ins_tokens))


def default_calendar_plan_rows() -> list[CalendarPlanRow]:
    """Базовый пример строк календарного плана для удобства пользователя."""
    return [
        CalendarPlanRow("1", "Уточнение индивидуального задания", "", ""),
        CalendarPlanRow("2", "Выполнение основных разделов задания", "", ""),
        CalendarPlanRow("3", "Подготовка и защита отчёта по практике", "", ""),
    ]
