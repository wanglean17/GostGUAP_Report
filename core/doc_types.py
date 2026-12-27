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

VKR_PROMPT_SECTIONS_COMMON: tuple[str, ...] = (
    "Реферат (черновик по ГОСТ 7.32)",
    "Термины и сокращения",
    "Введение (актуальность, цель, задачи, объект, предмет, практическая значимость)",
    "Глава 1: Аналитическая часть",
    "Глава 2: Проектная / исследовательская часть",
    "Глава 3: Реализация и экспериментальная проверка",
    "Заключение",
    "Приложения",
)

VKR_PROMPT_SECTIONS_SPEC: tuple[str, ...] = (
    "Реферат (черновик по ГОСТ 7.32)",
    "Термины и сокращения",
    "Введение (актуальность, цель, задачи, объект, предмет, практическая значимость)",
    "Глава 1: Аналитическая часть",
    "Глава 2: Проектная / исследовательская часть",
    "Глава 3: Реализация и экспериментальная проверка",
    "Экономика и охрана труда",
    "Заключение",
    "Приложения",
)


# ---------------------------------------------------------------------------
# Стартовые каркасы Markdown (синтаксис GostGUAP Report v2.0.0)
# ---------------------------------------------------------------------------

_PRESENTATION_SKELETON = """# Название презентации
Макет: title
Подзаголовок: Защита работы · Дисциплина
Заметки: Представить тему работы, автора и научного руководителя.

---

# Цель и задачи работы
Макет: goal_tasks
Цель: Кратко сформулируйте главную цель работы (1–2 предложения без сырого LaTeX).
Задачи:
- Проанализировать предметную область и существующие решения
- Разработать и реализовать предложенный подход
- Провести экспериментальную проверку и оценить результаты
Заметки: Озвучить цель и ключевые задачи исследования.

---

# Основные решения и архитектура
Макет: text_2col
Колонка 1: Подход и алгоритмы
- Ключевой тезис 1 (до 12–15 слов)
- Ключевой тезис 2 с оценкой сложности O(n log n)
Колонка 2: Реализация
- Стек технологий и структура модулей
- Ключевые особенности реализации
Заметки: Коротко пояснить принятые проектные решения.

---

# Результаты экспериментов
Макет: table
| Метод | Время, мс | Память, МБ | Примечание |
|---|---|---|---|
| Базовый | 120 | 45 | Эталонная реализация |
| Предложенный | 38 | 28 | Ускорение в 3,2 раза |
Заметки: Подчеркнуть выигрыш по времени и памяти.

---

# График сравнения производительности
Макет: figure
[ВСТАВИТЬ СКРИНШОТ: График сравнения производительности]
Заметки: Обратить внимание комиссии на ключевой тренд графика.

---

# Заключение и выводы
Макет: text_1col
- Поставленная цель достигнута в полном объёме
- Подтверждена эффективность предложенного решения
- Подготовлены материалы для дальнейшего развития работы
Заметки: Подвести итоги выступления.

---

# Спасибо за внимание!
Макет: closing
Подзаголовок: Готов ответить на ваши вопросы
Контакты:
- ФИО студента, группа
- Институт, кафедра
- Санкт-Петербург, 2026
Заметки: Поблагодарить комиссию и пригласить к вопросам.
"""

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


def _make_vkr_skeleton(
    *,
    work_label: str,
    research_focus: str,
    extra_spec_chapter: bool = False,
    min_refs: int = 15,
) -> str:
    spec_block = ""
    if extra_spec_chapter:
        spec_block = """
## 4 Экономика и охрана труда

### 4.1 Технико-экономическое обоснование

Приведите оценку трудоёмкости, затрат и экономической эффективности предлагаемых решений.

### 4.2 Охрана труда и безопасность жизнедеятельности

Опишите требования безопасности, эргономики и охраны окружающей среды при разработке и эксплуатации.
"""
    refs_lines = [
        "1. ГОСТ 7.32-2017. Система стандартов по информации, библиотечному и издательскому делу. Отчёт о научно-исследовательской работе. Структура и правила оформления. – Введ. 2018-07-01. – М. : Стандартинформ, 2017. – 28 с.",
        "2. ГОСТ Р 7.0.100-2018. Библиографическая запись. Библиографическое описание. Общие требования и правила составления. – М. : Стандартинформ, 2018. – 124 с.",
        "3. Фамилия, И. О. Название монографии / И. О. Фамилия. – М. : Наука, 2023. – 280 с.",
        "4. Фамилия, И. О. Название учебного пособия / И. О. Фамилия. – СПб. : ГУАП, 2024. – 164 с.",
        "5. Фамилия, И. О. Название статьи / И. О. Фамилия // Вестник науки. – 2025. – № 2. – С. 15–26.",
    ]
    return f"""## РЕФЕРАТ

[АВТОСТАТИСТИКА РЕФЕРАТА]

КЛЮЧЕВЫЕ СЛОВА: АЛГОРИТМ, АРХИТЕКТУРА, ПРОЕКТИРОВАНИЕ, ЭКСПЕРИМЕНТ, ОЦЕНКА ЭФФЕКТИВНОСТИ.

Объектом исследования является ...

Цель {work_label} — ...

{research_focus}

## ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ

- API — программный интерфейс приложения.
- БД — база данных.

## ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ

- ВКР — выпускная квалификационная работа.
- ГОСТ — государственный стандарт.
- ПО — программное обеспечение.

## ВВЕДЕНИЕ

Обоснуйте актуальность темы, сформулируйте цель и задачи, определите объект и предмет исследования, применяемые методы, практическую значимость и структуру пояснительной записки.

## 1 Аналитическая часть

### 1.1 Обзор предметной области и существующих решений

Проанализируйте современные подходы и аналоги по профилю темы [1], [2]. В таблице 1.1 приведено сравнительное сопоставление аналогов.

Таблица 1.1 – Сравнительная характеристика аналогов
| Решение | Преимущества | Недостатки |
|---|---|---|
| Аналог 1 | Простота внедрения | Ограниченная масштабируемость |
| Предлагаемое решение | Комплексная автоматизация | Требует этапа настройки |

### 1.2 Постановка задачи

#### 1.2.1 Требования к разрабатываемому решению

Сформулируйте функциональные и нефункциональные требования, ограничения и критерии успешности [3].

#### 1.2.2 Обоснование выбора методов и технологий

Обоснуйте выбор математического аппарата, архитектуры и стека разработки [4].

## 2 Проектная и исследовательская часть

### 2.1 Архитектура и модель решения

Опишите структуру подсистем, потоки данных, интерфейсы и принятые проектные решения.

### 2.2 Алгоритмическое и методическое обеспечение

#### 2.2.1 Описание ключевых алгоритмов

Представьте математическое и алгоритмическое описание основных модулей [5].

## 3 Реализация и экспериментальная проверка

### 3.1 Программная реализация

Опишите структуру исходного кода и приведите ключевой фрагмент в листинге 3.1.

Листинг 3.1 – Пример реализации ключевого алгоритма
```python
def evaluate(values):
    return sum(values) / len(values) if values else 0.0
```

### 3.2 Методика и результаты экспериментов

#### 3.2.1 Конфигурация стенда и входные данные

Укажите аппаратно-программную среду тестирования и параметры наборов данных.

#### 3.2.2 Анализ результатов

Обобщите результаты проведённых испытаний, сформулируйте количественные выводы и дайте ссылку на приложение А.
{spec_block}
## ЗАКЛЮЧЕНИЕ

Подведите итоги по каждой задаче, поставленной во введении, отразите научную/практическую ценность и перспективы дальнейшего развития.

## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ

""" + "\n".join(refs_lines) + f"""
(Рекомендуется дополнить список минимум до {min_refs} актуальных источников по ГОСТ Р 7.0.100-2018.)

## ПРИЛОЖЕНИЕ А
*Вспомогательные материалы и листинги*

Разместите здесь объёмные листинги исходного кода, расширенные таблицы измерений или иллюстративные материалы.
"""


_VKR_BACHELOR_SKELETON = _make_vkr_skeleton(
    work_label="бакалаврской работы",
    research_focus="В процессе выполнения работы выполнен анализ предметной области, спроектировано и программно реализовано решение, проведена экспериментальная оценка.",
    min_refs=15,
)

_VKR_MASTER_SKELETON = _make_vkr_skeleton(
    work_label="магистерской диссертации",
    research_focus="В ходе исследования предложена математическая/алгоритмическая модель, разработана методика экспериментальной проверки, получены результаты с оценкой научной новизны и практической значимости.",
    min_refs=20,
)

_VKR_SPEC_WORK_SKELETON = _make_vkr_skeleton(
    work_label="дипломной работы",
    research_focus="В процессе выполнения работы проведён научно-библиографический поиск, разработаны и проверены решения, выполнены разделы экономики и охраны труда.",
    extra_spec_chapter=True,
    min_refs=15,
)

_VKR_SPEC_PROJECT_SKELETON = _make_vkr_skeleton(
    work_label="дипломного проекта",
    research_focus="В ходе проектирования разработаны конструкторско-технологические решения, выполнена программно-аппаратная реализация и проработаны разделы экономики и охраны труда.",
    extra_spec_chapter=True,
    min_refs=15,
)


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
    is_vkr: bool = False
    has_consultants: bool = False
    vkr_degree_level: str = ""  # "bachelor" | "master" | "specialist"
    vkr_is_project: bool = False
    vkr_default_reviewer_report: bool = False
    vkr_direction_label: str = "по направлению подготовки"
    vkr_consultants_default_count: int = 0
    vkr_assignment_template_rel_path: str = ""
    recommend_toc: bool = False
    recommend_abstract: bool = False
    min_references: int = 0
    require_intro_and_conclusion: bool = False
    require_references_section: bool = False
    default_include_code_and_screenshots: bool = True
    default_teacher_role_label: str = "Преподаватель:"
    markdown_skeleton: str = ""
    prompt_sections: tuple[str, ...] = ()
    output_format: str = "docx"  # "docx" | "pptx"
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
    "vkr_bachelor": DocTypeSpec(
        id="vkr_bachelor",
        name="ВКР: Бакалаврская работа",
        short_name="ВКР (бак.)",
        prompt_mode="project",
        default_profile_id="guap_gost_14",
        template_rel_path="templates/vkr/bak_title.docx",
        vkr_assignment_template_rel_path="templates/vkr/bak_assignment.docx",
        category="vkr",
        show_work_number=False,
        show_discipline=False,
        supports_team_authors=False,
        show_flexible_department=True,
        has_assignment_blank=True,
        is_vkr=True,
        has_consultants=False,
        vkr_degree_level="bachelor",
        vkr_is_project=False,
        vkr_default_reviewer_report=False,
        vkr_direction_label="по направлению подготовки",
        recommend_toc=True,
        recommend_abstract=True,
        min_references=15,
        require_intro_and_conclusion=True,
        require_references_section=True,
        default_include_code_and_screenshots=True,
        default_teacher_role_label="Руководитель:",
        markdown_skeleton=_VKR_BACHELOR_SKELETON,
        prompt_sections=VKR_PROMPT_SECTIONS_COMMON,
    ),
    "vkr_master": DocTypeSpec(
        id="vkr_master",
        name="ВКР: Магистерская диссертация",
        short_name="ВКР (маг.)",
        prompt_mode="project",
        default_profile_id="guap_gost_14",
        template_rel_path="templates/vkr/mag_title.docx",
        vkr_assignment_template_rel_path="templates/vkr/mag_assignment.docx",
        category="vkr",
        show_work_number=False,
        show_discipline=False,
        supports_team_authors=False,
        show_flexible_department=True,
        has_assignment_blank=True,
        is_vkr=True,
        has_consultants=False,
        vkr_degree_level="master",
        vkr_is_project=False,
        vkr_default_reviewer_report=True,
        vkr_direction_label="по направлению подготовки",
        recommend_toc=True,
        recommend_abstract=True,
        min_references=20,
        require_intro_and_conclusion=True,
        require_references_section=True,
        default_include_code_and_screenshots=True,
        default_teacher_role_label="Руководитель:",
        markdown_skeleton=_VKR_MASTER_SKELETON,
        prompt_sections=VKR_PROMPT_SECTIONS_COMMON,
    ),
    "vkr_spec_work": DocTypeSpec(
        id="vkr_spec_work",
        name="ВКР: Дипломная работа (специалист)",
        short_name="ДР (спец.)",
        prompt_mode="project",
        default_profile_id="guap_gost_14",
        template_rel_path="templates/vkr/spec_dr_title.docx",
        vkr_assignment_template_rel_path="templates/vkr/spec_dr_assignment.docx",
        category="vkr",
        show_work_number=False,
        show_discipline=False,
        supports_team_authors=False,
        show_flexible_department=True,
        has_assignment_blank=True,
        is_vkr=True,
        has_consultants=True,
        vkr_degree_level="specialist",
        vkr_is_project=False,
        vkr_default_reviewer_report=True,
        vkr_direction_label="по специальности",
        vkr_consultants_default_count=2,
        recommend_toc=True,
        recommend_abstract=True,
        min_references=15,
        require_intro_and_conclusion=True,
        require_references_section=True,
        default_include_code_and_screenshots=True,
        default_teacher_role_label="Руководитель:",
        markdown_skeleton=_VKR_SPEC_WORK_SKELETON,
        prompt_sections=VKR_PROMPT_SECTIONS_SPEC,
    ),
    "vkr_spec_project": DocTypeSpec(
        id="vkr_spec_project",
        name="ВКР: Дипломный проект (специалист)",
        short_name="ДП (спец.)",
        prompt_mode="project",
        default_profile_id="guap_gost_14",
        template_rel_path="templates/vkr/spec_dp_title.docx",
        vkr_assignment_template_rel_path="templates/vkr/spec_dp_assignment.docx",
        category="vkr",
        show_work_number=False,
        show_discipline=False,
        supports_team_authors=False,
        show_flexible_department=True,
        has_assignment_blank=True,
        is_vkr=True,
        has_consultants=True,
        vkr_degree_level="specialist",
        vkr_is_project=True,
        vkr_default_reviewer_report=True,
        vkr_direction_label="по специальности",
        vkr_consultants_default_count=3,
        recommend_toc=True,
        recommend_abstract=True,
        min_references=15,
        require_intro_and_conclusion=True,
        require_references_section=True,
        default_include_code_and_screenshots=True,
        default_teacher_role_label="Руководитель:",
        markdown_skeleton=_VKR_SPEC_PROJECT_SKELETON,
        prompt_sections=VKR_PROMPT_SECTIONS_SPEC,
    ),
    "presentation": DocTypeSpec(
        id="presentation",
        name="Презентация ГУАП (.pptx)",
        short_name="През.",
        prompt_mode="express",
        default_profile_id="guap_lab_12",
        template_rel_path="templates/pptx/guap_16_9.pptx",
        category="presentation",
        show_work_number=False,
        show_discipline=True,
        default_include_code_and_screenshots=True,
        default_teacher_role_label="Руководитель:",
        markdown_skeleton=_PRESENTATION_SKELETON,
        output_format="pptx",
    ),
}


def get_doc_type_spec(doc_type_id: str | None) -> DocTypeSpec:
    """Вернуть спецификацию типа документа (с мягким fallback на ``lab``)."""
    key = (doc_type_id or DEFAULT_DOC_TYPE).strip()
    return DOC_TYPES.get(key, DOC_TYPES[DEFAULT_DOC_TYPE])


def is_presentation_doc_type(doc_type_id: str | None) -> bool:
    """Вернуть True, если тип работы соответствует презентации ГУАП (.pptx)."""
    return get_doc_type_spec(doc_type_id).output_format == "pptx"


def list_doc_types(
    *,
    category: str | None = None,
    output_format: str | None = None,
    include_disabled: bool = False,
) -> list[DocTypeSpec]:
    """Вернуть список зарегистрированных типов документов."""
    items = list(DOC_TYPES.values())
    if not include_disabled:
        items = [s for s in items if s.enabled]
    if category is not None:
        items = [s for s in items if s.category == category]
    if output_format is not None:
        items = [s for s in items if s.output_format == output_format]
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
class VkrConsultant:
    """Консультант дипломной работы / дипломного проекта специалиста."""

    role_or_section: str = ""
    position: str = ""
    name: str = ""

    def to_dict(self) -> dict[str, str]:
        return {
            "role_or_section": self.role_or_section.strip(),
            "position": self.position.strip(),
            "name": self.name.strip(),
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any] | None) -> VkrConsultant:
        if not isinstance(data, Mapping):
            return cls()
        return cls(
            role_or_section=str(data.get("role_or_section", "")).strip(),
            position=str(data.get("position", "")).strip(),
            name=str(data.get("name", "")).strip(),
        )


def strip_outer_quotes(text: str | None) -> str:
    """Снять парные внешние кавычки («...», "...", '...', “…”) для защиты от ««...»»."""
    s = " ".join(str(text or "").strip().split())
    quote_pairs = (("«", "»"), ('"', '"'), ("'", "'"), ("“", "”"), ("„", "“"))
    changed = True
    while changed and len(s) >= 2:
        changed = False
        for left, right in quote_pairs:
            if s.startswith(left) and s.endswith(right):
                inner = s[len(left) : len(s) - len(right)].strip()
                # Не снимать, если внутри есть непарная закрывающая/открывающая кавычка
                if left != right and (inner.count(left) != inner.count(right)):
                    continue
                if left == right and inner.count(left) % 2 != 0:
                    continue
                s = inner
                changed = True
                break
    return s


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
    external_org_work_quality: str = ""
    external_org_personal_qualities: str = ""
    review_performance: str = ""
    review_qualities: str = ""
    review_remarks: str = ""
    review_grade: str = ""

    # ВКР (бакалавр / магистр / специалист) — реквизиты кафедры, приказа и падежей
    head_of_dept_position: str = ""
    head_of_dept_name: str = ""
    order_date: str = ""
    order_number: str = ""
    student_fio_dative: str = ""  # дательный падеж (для задания ВКР: «студенту группы № ...»)
    student_fio_instrumental: str = ""  # алиас/синхронизация с student_name_ins

    # Задание ВКР (bak / mag)
    vkr_goal: str = ""
    vkr_tasks: str = ""
    vkr_contents: str = ""

    # Задание ВКР (spec_dr / spec_dp) + консультанты
    vkr_consultants: list[VkrConsultant] = field(default_factory=list)
    vkr_spec_initial_data: str = ""
    vkr_spec_sections: str = ""
    vkr_spec_bib_search: str = ""
    vkr_spec_design_tech: str = ""
    vkr_spec_economics: str = ""
    vkr_spec_safety: str = ""
    vkr_spec_drawings: str = ""

    # Отзыв руководителя на ВКР (otz_2.docx)
    include_vkr_supervisor_review: bool = True
    vkr_sup_actuality: str = ""
    vkr_sup_goal_tasks: str = ""
    vkr_sup_overall_eval: str = ""
    vkr_sup_independence: str = ""
    vkr_sup_literacy: str = ""
    vkr_sup_activity: str = ""
    vkr_sup_conclusion: str = ""
    antiplagiat_system: str = "Антиплагиат.ВУЗ"
    antiplagiat_date: str = ""
    antiplagiat_percent: str = ""

    # Рецензия на ВКР (rec.docx)
    include_vkr_reviewer_report: bool | None = None  # None -> дефолт по doc_type
    reviewer_position: str = ""
    reviewer_name: str = ""
    vkr_rec_actuality: str = ""
    vkr_rec_structure: str = ""
    vkr_rec_strengths: str = ""
    vkr_rec_weaknesses: str = ""
    vkr_rec_conclusion: str = ""
    vkr_rec_grade: str = ""

    def __post_init__(self) -> None:
        if self.external_org_work_quality and not self.review_performance:
            self.review_performance = self.external_org_work_quality
        elif self.review_performance and not self.external_org_work_quality:
            self.external_org_work_quality = self.review_performance
        if self.external_org_personal_qualities and not self.review_qualities:
            self.review_qualities = self.external_org_personal_qualities
        elif self.review_qualities and not self.external_org_personal_qualities:
            self.external_org_personal_qualities = self.review_qualities
        if self.student_fio_instrumental and not self.student_name_ins:
            self.student_name_ins = self.student_fio_instrumental
        elif self.student_name_ins and not self.student_fio_instrumental:
            self.student_fio_instrumental = self.student_name_ins

    def to_dict(self) -> dict[str, Any]:
        work_quality = self.external_org_work_quality or self.review_performance
        personal_qualities = self.external_org_personal_qualities or self.review_qualities
        fio_ins = self.student_name_ins or self.student_fio_instrumental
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
            "student_name_ins": fio_ins,
            "student_fio_dative": self.student_fio_dative,
            "student_fio_instrumental": fio_ins,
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
            "external_org_work_quality": work_quality,
            "external_org_personal_qualities": personal_qualities,
            "review_performance": work_quality,
            "review_qualities": personal_qualities,
            "review_remarks": self.review_remarks,
            "review_grade": self.review_grade,
            "head_of_dept_position": self.head_of_dept_position,
            "head_of_dept_name": self.head_of_dept_name,
            "order_date": self.order_date,
            "order_number": self.order_number,
            "vkr_goal": self.vkr_goal,
            "vkr_tasks": self.vkr_tasks,
            "vkr_contents": self.vkr_contents,
            "vkr_consultants": [c.to_dict() for c in self.vkr_consultants],
            "vkr_spec_initial_data": self.vkr_spec_initial_data,
            "vkr_spec_sections": self.vkr_spec_sections,
            "vkr_spec_bib_search": self.vkr_spec_bib_search,
            "vkr_spec_design_tech": self.vkr_spec_design_tech,
            "vkr_spec_economics": self.vkr_spec_economics,
            "vkr_spec_safety": self.vkr_spec_safety,
            "vkr_spec_drawings": self.vkr_spec_drawings,
            "include_vkr_supervisor_review": bool(self.include_vkr_supervisor_review),
            "vkr_sup_actuality": self.vkr_sup_actuality,
            "vkr_sup_goal_tasks": self.vkr_sup_goal_tasks,
            "vkr_sup_overall_eval": self.vkr_sup_overall_eval,
            "vkr_sup_independence": self.vkr_sup_independence,
            "vkr_sup_literacy": self.vkr_sup_literacy,
            "vkr_sup_activity": self.vkr_sup_activity,
            "vkr_sup_conclusion": self.vkr_sup_conclusion,
            "antiplagiat_system": self.antiplagiat_system,
            "antiplagiat_date": self.antiplagiat_date,
            "antiplagiat_percent": self.antiplagiat_percent,
            "include_vkr_reviewer_report": self.include_vkr_reviewer_report,
            "reviewer_position": self.reviewer_position,
            "reviewer_name": self.reviewer_name,
            "vkr_rec_actuality": self.vkr_rec_actuality,
            "vkr_rec_structure": self.vkr_rec_structure,
            "vkr_rec_strengths": self.vkr_rec_strengths,
            "vkr_rec_weaknesses": self.vkr_rec_weaknesses,
            "vkr_rec_conclusion": self.vkr_rec_conclusion,
            "vkr_rec_grade": self.vkr_rec_grade,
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

        cons_raw = data.get("vkr_consultants")
        consultants: list[VkrConsultant] = []
        if isinstance(cons_raw, list):
            for item in cons_raw:
                if isinstance(item, Mapping):
                    consultants.append(VkrConsultant.from_dict(item))

        raw_rev_flag = data.get("include_vkr_reviewer_report", None)
        if raw_rev_flag is None:
            rev_flag: bool | None = None
        else:
            rev_flag = bool(raw_rev_flag)

        fio_ins = str(data.get("student_name_ins") or data.get("student_fio_instrumental") or "")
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
            student_name_ins=fio_ins,
            student_fio_dative=str(data.get("student_fio_dative", "")),
            student_fio_instrumental=fio_ins,
            direction_code=str(data.get("direction_code", "")),
            direction_name=str(data.get("direction_name", "")),
            profile_code=str(data.get("profile_code", "")),
            profile_name=str(data.get("profile_name", "")),
            use_calendar_plan=bool(data.get("use_calendar_plan", False)),
            calendar_plan=plan,
            has_external_org=bool(
                data.get("has_external_org", data.get("external_org_enabled", False))
            ),
            org_name=str(data.get("org_name") or data.get("external_org_name") or ""),
            org_supervisor_position=str(data.get("org_supervisor_position", "")),
            org_supervisor_name=str(data.get("org_supervisor_name", "")),
            practice_start_date=str(data.get("practice_start_date", "")),
            practice_end_date=str(data.get("practice_end_date", "")),
            review_characteristic=str(data.get("review_characteristic", "")),
            external_org_work_quality=str(
                data.get("external_org_work_quality") or data.get("review_performance") or ""
            ),
            external_org_personal_qualities=str(
                data.get("external_org_personal_qualities") or data.get("review_qualities") or ""
            ),
            review_performance=str(
                data.get("external_org_work_quality") or data.get("review_performance") or ""
            ),
            review_qualities=str(
                data.get("external_org_personal_qualities") or data.get("review_qualities") or ""
            ),
            review_remarks=str(data.get("review_remarks", "")),
            review_grade=str(data.get("review_grade", "")),
            head_of_dept_position=str(data.get("head_of_dept_position", "")),
            head_of_dept_name=str(data.get("head_of_dept_name", "")),
            order_date=str(data.get("order_date", "")),
            order_number=str(data.get("order_number", "")),
            vkr_goal=str(data.get("vkr_goal", "")),
            vkr_tasks=str(data.get("vkr_tasks", "")),
            vkr_contents=str(data.get("vkr_contents", "")),
            vkr_consultants=consultants,
            vkr_spec_initial_data=str(data.get("vkr_spec_initial_data", "")),
            vkr_spec_sections=str(data.get("vkr_spec_sections", "")),
            vkr_spec_bib_search=str(data.get("vkr_spec_bib_search", "")),
            vkr_spec_design_tech=str(data.get("vkr_spec_design_tech", "")),
            vkr_spec_economics=str(data.get("vkr_spec_economics", "")),
            vkr_spec_safety=str(data.get("vkr_spec_safety", "")),
            vkr_spec_drawings=str(data.get("vkr_spec_drawings", "")),
            include_vkr_supervisor_review=bool(data.get("include_vkr_supervisor_review", True)),
            vkr_sup_actuality=str(data.get("vkr_sup_actuality", "")),
            vkr_sup_goal_tasks=str(data.get("vkr_sup_goal_tasks", "")),
            vkr_sup_overall_eval=str(data.get("vkr_sup_overall_eval", "")),
            vkr_sup_independence=str(data.get("vkr_sup_independence", "")),
            vkr_sup_literacy=str(data.get("vkr_sup_literacy", "")),
            vkr_sup_activity=str(data.get("vkr_sup_activity", "")),
            vkr_sup_conclusion=str(data.get("vkr_sup_conclusion", "")),
            antiplagiat_system=str(data.get("antiplagiat_system", "Антиплагиат.ВУЗ")),
            antiplagiat_date=str(data.get("antiplagiat_date", "")),
            antiplagiat_percent=str(data.get("antiplagiat_percent", "")),
            include_vkr_reviewer_report=rev_flag,
            reviewer_position=str(data.get("reviewer_position", "")),
            reviewer_name=str(data.get("reviewer_name", "")),
            vkr_rec_actuality=str(data.get("vkr_rec_actuality", "")),
            vkr_rec_structure=str(data.get("vkr_rec_structure", "")),
            vkr_rec_strengths=str(data.get("vkr_rec_strengths", "")),
            vkr_rec_weaknesses=str(data.get("vkr_rec_weaknesses", "")),
            vkr_rec_conclusion=str(data.get("vkr_rec_conclusion", "")),
            vkr_rec_grade=str(data.get("vkr_rec_grade", "")),
        )


def resolve_vkr_reviewer_enabled(doc_type: str | None, extra: DocExtraMeta | None) -> bool:
    """Определить, включена ли Рецензия для данного типа ВКР с учётом явного флага."""
    spec = get_doc_type_spec(doc_type)
    if not spec.is_vkr:
        return False
    if extra is not None and extra.include_vkr_reviewer_report is not None:
        return bool(extra.include_vkr_reviewer_report)
    return bool(spec.vkr_default_reviewer_report)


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


_MALE_A_NAMES: frozenset[str] = frozenset(
    {
        "никита",
        "илья",
        "данила",
        "кузьма",
        "фома",
        "лука",
        "савва",
        "даниила",
        "добрыня",
        "гаврила",
        "вавила",
        "мустафа",
        "муса",
        "иса",
    }
)
_MALE_NAME_EXCEPTIONS: dict[str, tuple[str, str]] = {
    "павел": ("павла", "павлом"),
    "лев": ("льва", "львом"),
    "пётр": ("петра", "петром"),
    "петр": ("петра", "петром"),
}
_FEMALE_NAME_EXCEPTIONS: dict[str, tuple[str, str]] = {
    "любовь": ("любви", "любовью"),
}
_CONSONANTS = frozenset("бвгджзклмнпрстфхцчшщ")
_GKH_SIBILANTS = frozenset("гкхжшчщ")
_SIBILANTS = frozenset("жшчщ")
_SIBILANTS_TS = frozenset("жшчщц")
_IMMUTABLE_SURNAME_SUFFIXES = (
    "ых",
    "их",
    "аго",
    "яго",
    "ово",
    "ко",
    "енко",
    "о",
    "е",
    "и",
    "у",
    "ю",
    "э",
)
_INITIAL_RE = re.compile(r"^(?:[А-ЯЁA-Z]\.){1,2}$|^[А-ЯЁA-Z]$")


def _match_case(original: str, transformed: str) -> str:
    if not original:
        return transformed
    if original.isupper():
        return transformed.upper()
    if original[0].isupper():
        return transformed[0].upper() + transformed[1:]
    return transformed


def _is_patronymic(tok: str) -> str | None:
    low = tok.lower()
    if len(low) >= 5 and low.endswith(("ович", "евич", "ьич", "ич")):
        return "male"
    if len(low) >= 5 and low.endswith(("овна", "евна", "ична")):
        return "female"
    return None


def _looks_like_surname(tok: str) -> bool:
    low = tok.lower()
    return low.endswith(
        (
            "ов",
            "ев",
            "ёв",
            "ин",
            "ын",
            "ова",
            "ева",
            "ёва",
            "ина",
            "ына",
            "ский",
            "цкий",
            "ская",
            "цкая",
            "енко",
            "ых",
            "их",
        )
    )


def _decline_patronymic(tok: str) -> tuple[str, str]:
    low = tok.lower()
    if low.endswith(("овна", "евна", "ична")):
        return (tok[:-1] + "ы", tok[:-1] + "ой")
    if low.endswith("ьич") or low in ("ильич", "кузьмич", "фомич", "лукич", "саввич"):
        return (tok + "а", tok + "ом")
    if low.endswith("ич"):
        return (tok + "а", tok + "ем")
    return (tok, tok)


def _decline_surname(tok: str, gender: str) -> tuple[str, str]:
    low = tok.lower()
    if len(low) <= 2 or low.endswith(_IMMUTABLE_SURNAME_SUFFIXES):
        return (tok, tok)

    if gender == "female":
        if low.endswith(("ова", "ева", "ёва", "ина", "ына")):
            return (tok[:-1] + "ой", tok[:-1] + "ой")
        if low.endswith(("ская", "цкая")):
            return (tok[:-2] + "ой", tok[:-2] + "ой")
        if low.endswith("яя"):
            return (tok[:-2] + "ей", tok[:-2] + "ей")
        if low.endswith("ая"):
            stem = tok[:-2]
            end = "ей" if stem and stem[-1].lower() in _SIBILANTS else "ой"
            return (stem + end, stem + end)
        if low.endswith("а"):
            prev = low[-2]
            gen_end = "и" if prev in _GKH_SIBILANTS else "ы"
            ins_end = "ей" if prev in _SIBILANTS_TS else "ой"
            return (tok[:-1] + gen_end, tok[:-1] + ins_end)
        if low.endswith("я"):
            return (tok[:-1] + "и", tok[:-1] + "ей")
        # Женские фамилии на согласную / -ь / -й не склоняются
        return (tok, tok)

    # Мужские фамилии
    if low.endswith(("ов", "ев", "ёв", "ин", "ын")):
        return (tok + "а", tok + "ым")
    if low.endswith(("ский", "цкий")):
        return (tok[:-2] + "ого", tok[:-2] + "им")
    if low.endswith(("ой", "ый")):
        return (tok[:-2] + "ого", tok[:-2] + "ым")
    if low.endswith("ий"):
        stem = tok[:-2]
        if stem and stem[-1].lower() in ("г", "к", "х"):
            return (stem + "ого", stem + "им")
        if stem and stem[-1].lower() in _SIBILANTS:
            return (stem + "его", stem + "им")
        return (stem + "его", stem + "им")
    if low.endswith(("ей", "ай", "уй", "яй")):
        return (tok[:-1] + "я", tok[:-1] + "ем")
    if low.endswith("ь"):
        return (tok[:-1] + "я", tok[:-1] + "ем")
    if low.endswith("а"):
        prev = low[-2]
        gen_end = "и" if prev in _GKH_SIBILANTS else "ы"
        ins_end = "ей" if prev in _SIBILANTS_TS else "ой"
        return (tok[:-1] + gen_end, tok[:-1] + ins_end)
    if low.endswith("я"):
        return (tok[:-1] + "и", tok[:-1] + "ей")
    if low[-1] in _CONSONANTS:
        ins_end = "ем" if low[-1] in _SIBILANTS else "ом"
        return (tok + "а", tok + ins_end)
    return (tok, tok)


def _decline_first_name(tok: str, gender: str) -> tuple[str, str]:
    low = tok.lower()
    if gender == "male":
        if low in _MALE_NAME_EXCEPTIONS:
            g, i = _MALE_NAME_EXCEPTIONS[low]
            return (_match_case(tok, g), _match_case(tok, i))
        if low.endswith("ья"):
            return (tok[:-1] + "и", tok[:-1] + "ёй")
        if low.endswith("ий"):
            return (tok[:-1] + "я", tok[:-1] + "ем")
        if low.endswith("й"):
            return (tok[:-1] + "я", tok[:-1] + "ем")
        if low.endswith("ь"):
            return (tok[:-1] + "я", tok[:-1] + "ем")
        if low.endswith("а"):
            prev = low[-2] if len(low) >= 2 else ""
            gen_end = "и" if prev in _GKH_SIBILANTS else "ы"
            ins_end = "ей" if prev in _SIBILANTS_TS else "ой"
            return (tok[:-1] + gen_end, tok[:-1] + ins_end)
        if low.endswith("я"):
            return (tok[:-1] + "и", tok[:-1] + "ей")
        if low[-1] in _CONSONANTS:
            ins_end = "ем" if low[-1] in _SIBILANTS else "ом"
            return (tok + "а", tok + ins_end)
        return (tok, tok)

    # Женские имена
    if low in _FEMALE_NAME_EXCEPTIONS:
        g, i = _FEMALE_NAME_EXCEPTIONS[low]
        return (_match_case(tok, g), _match_case(tok, i))
    if low.endswith(("ия", "ья")):
        return (tok[:-1] + "и", tok[:-1] + "ей")
    if low.endswith("я"):
        return (tok[:-1] + "и", tok[:-1] + "ей")
    if low.endswith("а"):
        prev = low[-2] if len(low) >= 2 else ""
        gen_end = "и" if prev in _GKH_SIBILANTS else "ы"
        ins_end = "ей" if prev in _SIBILANTS_TS else "ой"
        return (tok[:-1] + gen_end, tok[:-1] + ins_end)
    if low.endswith("ь"):
        return (tok[:-1] + "и", tok + "ю")
    return (tok, tok)


def decline_fem_adj_gen(phrase: str) -> str:
    """Просклонять прилагательное (или словосочетание) жен. рода в родительный падеж.

    Примеры: ``учебная`` -> ``учебной``, ``ознакомительная`` -> ``ознакомительной``,
    ``технологическая`` -> ``технологической``,
    ``научно-исследовательская работа`` -> ``научно-исследовательской работы``.
    """
    clean = " ".join((phrase or "").strip().split())
    if not clean:
        return ""

    def _decline_word(word: str) -> str:
        if "-" in word:
            parts = word.split("-")
            parts[-1] = _decline_word(parts[-1])
            return "-".join(parts)
        low = word.lower()
        if low == "работа":
            return _match_case(word, "работы")
        if low.endswith("яя") and len(low) >= 4:
            return word[:-2] + "ей"
        if low.endswith("ая") and len(low) >= 4:
            stem = word[:-2]
            end = "ей" if stem and stem[-1].lower() in _SIBILANTS else "ой"
            return stem + end
        return word

    return " ".join(_decline_word(w) for w in clean.split())


def suggest_student_cases(name: str) -> tuple[str, str]:
    """Офлайн-склонение ФИО (родительный, творительный падеж) без внешних библиотек.

    Корректно различает фамилию, имя, отчество и род; поддерживает полные ФИО
    (``Авдошин Егор Владимирович``), инициалы (``Е. В. Авдошин``), мужские и
    женские имена/фамилии, а также неизменяемые фамилии (``-о/-е/-и/-у/-ых/-их``).
    """
    clean = " ".join((name or "").strip().split())
    if not clean:
        return ("", "")

    tokens = clean.split()
    word_indices = [i for i, t in enumerate(tokens) if not _INITIAL_RE.fullmatch(t)]
    if not word_indices:
        return (clean, clean)

    # 1. Определяем роли слов: surname / first / patronymic
    roles: dict[int, str] = {}
    pat_pos: int | None = None
    gender: str | None = None

    for pos, idx in enumerate(word_indices):
        pg = _is_patronymic(tokens[idx])
        if pg is not None:
            roles[idx] = "patronymic"
            pat_pos = pos
            gender = pg
            break

    n_words = len(word_indices)
    if n_words == 1:
        idx0 = word_indices[0]
        if idx0 not in roles:
            roles[idx0] = "surname"
    elif n_words == 2:
        i0, i1 = word_indices[0], word_indices[1]
        if pat_pos == 1:
            roles[i0] = "first"
        elif pat_pos == 0:
            roles[i1] = "surname"
        elif _looks_like_surname(tokens[i0]) and not _looks_like_surname(tokens[i1]):
            roles[i0] = "surname"
            roles[i1] = "first"
        elif _looks_like_surname(tokens[i1]) and not _looks_like_surname(tokens[i0]):
            roles[i0] = "first"
            roles[i1] = "surname"
        else:
            roles[i0] = "surname"
            roles[i1] = "first"
    else:
        i0, i1, i2 = word_indices[0], word_indices[1], word_indices[2]
        if pat_pos == 2:
            roles[i0] = "surname"
            roles[i1] = "first"
        elif pat_pos == 1:
            roles[i0] = "first"
            roles[i2] = "surname"
        else:
            roles[i0] = "surname"
            roles[i1] = "first"
            roles[i2] = "patronymic"

    # 2. Определяем род, если нет отчества
    if gender is None:
        surname_idx = next((i for i, r in roles.items() if r == "surname"), None)
        first_idx = next((i for i, r in roles.items() if r == "first"), None)
        if surname_idx is not None:
            sl = tokens[surname_idx].lower()
            if sl.endswith(("ова", "ева", "ёва", "ина", "ына", "ская", "цкая", "ая")):
                gender = "female"
            elif sl.endswith(("ов", "ев", "ёв", "ин", "ын", "ский", "цкий")):
                gender = "male"
        if gender is None and first_idx is not None:
            fl = tokens[first_idx].lower()
            if fl in _MALE_A_NAMES:
                gender = "male"
            elif fl.endswith(("а", "я")):
                gender = "female"
            else:
                gender = "male"
        if gender is None:
            gender = "male"

    # 3. Склоняем каждый токен в соответствии с его ролью
    gen_tokens: list[str] = []
    ins_tokens: list[str] = []
    for i, tok in enumerate(tokens):
        role = roles.get(i)
        if role is None:
            gen_tokens.append(tok)
            ins_tokens.append(tok)
        elif role == "patronymic":
            g, ins = _decline_patronymic(tok)
            gen_tokens.append(g)
            ins_tokens.append(ins)
        elif role == "first":
            g, ins = _decline_first_name(tok, gender)
            gen_tokens.append(g)
            ins_tokens.append(ins)
        else:
            g, ins = _decline_surname(tok, gender)
            gen_tokens.append(g)
            ins_tokens.append(ins)

    return (" ".join(gen_tokens), " ".join(ins_tokens))


_MALE_NAME_DAT_EXCEPTIONS: dict[str, str] = {
    "павел": "павлу",
    "лев": "льву",
    "пётр": "петру",
    "петр": "петру",
}
_FEMALE_NAME_DAT_EXCEPTIONS: dict[str, str] = {
    "любовь": "любви",
}


def _decline_patronymic_dative(tok: str) -> str:
    low = tok.lower()
    if low.endswith(("овна", "евна", "ична")):
        return tok[:-1] + "е"
    if low.endswith("ич"):
        return tok + "у"
    return tok


def _decline_surname_dative(tok: str, gender: str) -> str:
    low = tok.lower()
    if len(low) <= 2 or low.endswith(_IMMUTABLE_SURNAME_SUFFIXES):
        return tok
    if gender == "female":
        if low.endswith(("ова", "ева", "ёва", "ина", "ына")):
            return tok[:-1] + "ой"
        if low.endswith(("ская", "цкая")):
            return tok[:-2] + "ой"
        if low.endswith("яя"):
            return tok[:-2] + "ей"
        if low.endswith("ая"):
            stem = tok[:-2]
            end = "ей" if stem and stem[-1].lower() in _SIBILANTS else "ой"
            return stem + end
        if low.endswith(("а", "я")):
            return tok[:-1] + "е"
        return tok
    # Мужские фамилии
    if low.endswith(("ов", "ев", "ёв", "ин", "ын")):
        return tok + "у"
    if low.endswith(("ский", "цкий")):
        return tok[:-2] + "ому"
    if low.endswith(("ой", "ый")):
        return tok[:-2] + "ому"
    if low.endswith("ий"):
        stem = tok[:-2]
        if stem and stem[-1].lower() in ("г", "к", "х"):
            return stem + "ому"
        return stem + "ему"
    if low.endswith(("ей", "ай", "уй", "яй", "ь")):
        return tok[:-1] + "ю"
    if low.endswith(("а", "я")):
        return tok[:-1] + "е"
    if low[-1] in _CONSONANTS:
        return tok + "у"
    return tok


def _decline_first_name_dative(tok: str, gender: str) -> str:
    low = tok.lower()
    if gender == "male":
        if low in _MALE_NAME_DAT_EXCEPTIONS:
            return _match_case(tok, _MALE_NAME_DAT_EXCEPTIONS[low])
        if low.endswith("ья"):
            return tok[:-1] + "е"
        if low.endswith(("ий", "й", "ь")):
            return tok[:-1] + "ю"
        if low.endswith(("а", "я")):
            return tok[:-1] + "е"
        if low[-1] in _CONSONANTS:
            return tok + "у"
        return tok
    if low in _FEMALE_NAME_DAT_EXCEPTIONS:
        return _match_case(tok, _FEMALE_NAME_DAT_EXCEPTIONS[low])
    if low.endswith("ия"):
        return tok[:-1] + "и"
    if low.endswith(("а", "я")):
        return tok[:-1] + "е"
    if low.endswith("ь"):
        return tok[:-1] + "и"
    return tok


def suggest_student_dative(name: str) -> str:
    """Офлайн-склонение ФИО в дательный падеж (для «студенту группы № ...»)."""
    clean = " ".join((name or "").strip().split())
    if not clean:
        return ""

    tokens = clean.split()
    word_indices = [i for i, t in enumerate(tokens) if not _INITIAL_RE.fullmatch(t)]
    if not word_indices:
        return clean

    roles: dict[int, str] = {}
    pat_pos: int | None = None
    gender: str | None = None
    for pos, idx in enumerate(word_indices):
        pg = _is_patronymic(tokens[idx])
        if pg is not None:
            roles[idx] = "patronymic"
            pat_pos = pos
            gender = pg
            break

    n_words = len(word_indices)
    if n_words == 1:
        idx0 = word_indices[0]
        if idx0 not in roles:
            roles[idx0] = "surname"
    elif n_words == 2:
        i0, i1 = word_indices[0], word_indices[1]
        if pat_pos == 1:
            roles[i0] = "first"
        elif pat_pos == 0:
            roles[i1] = "surname"
        elif _looks_like_surname(tokens[i0]) and not _looks_like_surname(tokens[i1]):
            roles[i0], roles[i1] = "surname", "first"
        elif _looks_like_surname(tokens[i1]) and not _looks_like_surname(tokens[i0]):
            roles[i0], roles[i1] = "first", "surname"
        else:
            roles[i0], roles[i1] = "surname", "first"
    else:
        i0, i1, i2 = word_indices[0], word_indices[1], word_indices[2]
        if pat_pos == 2:
            roles[i0], roles[i1] = "surname", "first"
        elif pat_pos == 1:
            roles[i0], roles[i2] = "first", "surname"
        else:
            roles[i0], roles[i1], roles[i2] = "surname", "first", "patronymic"

    if gender is None:
        surname_idx = next((i for i, r in roles.items() if r == "surname"), None)
        first_idx = next((i for i, r in roles.items() if r == "first"), None)
        if surname_idx is not None:
            sl = tokens[surname_idx].lower()
            if sl.endswith(("ова", "ева", "ёва", "ина", "ына", "ская", "цкая", "ая")):
                gender = "female"
            elif sl.endswith(("ов", "ев", "ёв", "ин", "ын", "ский", "цкий")):
                gender = "male"
        if gender is None and first_idx is not None:
            fl = tokens[first_idx].lower()
            if fl in _MALE_A_NAMES:
                gender = "male"
            elif fl.endswith(("а", "я")):
                gender = "female"
            else:
                gender = "male"
        if gender is None:
            gender = "male"

    out: list[str] = []
    for i, tok in enumerate(tokens):
        role = roles.get(i)
        if role is None:
            out.append(tok)
        elif role == "patronymic":
            out.append(_decline_patronymic_dative(tok))
        elif role == "first":
            out.append(_decline_first_name_dative(tok, gender))
        else:
            out.append(_decline_surname_dative(tok, gender))
    return " ".join(out)


def suggest_student_cases_dict(name: str) -> dict[str, str]:
    """Полный набор падежей ФИО: ``{"genitive", "dative", "instrumental"}``."""
    gen, ins = suggest_student_cases(name)
    dat = suggest_student_dative(name)
    return {
        "genitive": gen,
        "dative": dat,
        "instrumental": ins,
    }


def default_calendar_plan_rows() -> list[CalendarPlanRow]:
    """Базовый пример строк календарного плана для удобства пользователя."""
    return [
        CalendarPlanRow("1", "Уточнение индивидуального задания", "", ""),
        CalendarPlanRow("2", "Выполнение основных разделов задания", "", ""),
        CalendarPlanRow("3", "Подготовка и защита отчёта по практике", "", ""),
    ]


_WIN_FORBIDDEN_FILENAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')
_FILENAME_WS_RE = re.compile(r"\s+")


def _sanitize_filename_part(value: str | None) -> str:
    """Очистить фрагмент имени файла от запрещённых в Windows символов."""
    raw = str(value or "").strip()
    if not raw:
        return ""
    cleaned = _WIN_FORBIDDEN_FILENAME_RE.sub("", raw)
    cleaned = _FILENAME_WS_RE.sub("_", cleaned)
    cleaned = re.sub(r"_+", "_", cleaned).strip("._ ")
    return cleaned


def suggest_output_filename(
    doc_type: str | None,
    title_data: Any,
    extra_meta: Mapping[str, Any] | DocExtraMeta | None = None,
    standalone_title: bool = False,
) -> str:
    """Сформировать имя выходного ``.docx`` с учётом типа работы и реквизитов.

    - ``lab``: ``Отчет_ЛР{num}_{group}.docx``
    - ``practice_work``: ``Отчет_ПР{num}_{group}.docx``
    - ``coursework``: ``Курсовой_проект_{group}.docx`` / ``Курсовая_работа_{group}.docx``
    - ``internship``: ``Отчет_Практика_{group}.docx``
    - ``control_work``: ``Контрольная_{num}_{group}.docx`` (без номера — ``Контрольная_{group}.docx``)
    - ``essay``: ``Реферат_{group}.docx``
    - ``standalone_title=True``: префикс ``Титульник_``
    """
    spec = get_doc_type_spec(doc_type)
    extra = parse_extra_meta(extra_meta)

    if isinstance(title_data, Mapping):
        raw_num = str(title_data.get("work_number", "") or "")
        raw_grp = str(title_data.get("student_group", "") or "")
    elif title_data is not None:
        raw_num = str(getattr(title_data, "work_number", "") or "")
        raw_grp = str(getattr(title_data, "student_group", "") or "")
    else:
        raw_num = ""
        raw_grp = ""

    num = _sanitize_filename_part(raw_num)
    grp = _sanitize_filename_part(raw_grp)

    parts: list[str] = []
    if spec.id == "lab":
        prefix = "Титульник" if standalone_title else "Отчет"
        parts.extend([prefix, f"ЛР{num or '1'}"])
    elif spec.id == "practice_work":
        prefix = "Титульник" if standalone_title else "Отчет"
        parts.extend([prefix, f"ПР{num or '1'}"])
    elif spec.id == "coursework":
        is_project = extra.coursework_kind == "project"
        if standalone_title:
            parts.extend(["Титульник", "Курсовой_проект" if is_project else "Курсовая"])
        else:
            parts.append("Курсовой_проект" if is_project else "Курсовая_работа")
    elif spec.id == "internship":
        prefix = "Титульник" if standalone_title else "Отчет"
        parts.extend([prefix, "Практика"])
    elif spec.id == "control_work":
        if standalone_title:
            parts.append("Титульник")
        parts.append("Контрольная")
        if num:
            parts.append(num)
    elif spec.id == "essay":
        if standalone_title:
            parts.append("Титульник")
        parts.append("Реферат")
    elif spec.id == "vkr_bachelor":
        if standalone_title:
            parts.append("Титульник")
        parts.append("ВКР_Бакалавр")
    elif spec.id == "vkr_master":
        if standalone_title:
            parts.append("Титульник")
        parts.append("ВКР_Магистр")
    elif spec.id == "vkr_spec_work":
        if standalone_title:
            parts.append("Титульник")
        parts.append("Дипломная_работа")
    elif spec.id == "vkr_spec_project":
        if standalone_title:
            parts.append("Титульник")
        parts.append("Дипломный_проект")
    else:
        prefix = "Титульник" if standalone_title else "Отчет"
        parts.extend([prefix, _sanitize_filename_part(spec.short_name) or "Документ"])

    if grp:
        parts.append(grp)

    stem = "_".join(p for p in parts if p)
    stem = _sanitize_filename_part(stem) or ("Титульник" if standalone_title else "Отчет")
    return f"{stem}.docx"
