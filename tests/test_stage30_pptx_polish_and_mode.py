"""Регрессионные тесты этапа 3.0-2b: визуальный фикс .pptx, pptx_markdown, doc_type='presentation' и UI."""

from __future__ import annotations

import ast
from io import BytesIO
from pathlib import Path
import zipfile

from PIL import Image
from pptx import Presentation
import pytest

from core.doc_types import (
    DOC_TYPES,
    get_doc_type_spec,
    is_presentation_doc_type,
    list_doc_types,
)
from core.models import TitleData
from core.pptx_builder import (
    FOOTER_LINE_TOP_CM,
    FOOTER_SAFE_GAP_CM,
    GUAP_BLUE,
    GUAP_WHITE,
    PresentationConfig,
    PresentationSpec,
    SlideSpec,
    _estimate_bullets_height_cm,
    build_presentation,
    get_template_path,
)
from core.pptx_extractor import _shorten, extract_presentation_from_markdown
from core.pptx_markdown import parse_presentation_markdown, presentation_spec_to_markdown
from core.prompt_builder import build_presentation_prompt


def _make_png(path: Path, size: tuple[int, int] = (480, 300), color: tuple[int, int, int] = (0, 90, 170)) -> Path:
    im = Image.new("RGB", size, color)
    im.save(path)
    return path


def _all_slide_text(slide) -> str:
    parts: list[str] = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            parts.append(sh.text_frame.text)
        if sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    parts.append(cell.text)
    return "\n".join(parts)


def _all_text_colors(slide) -> set[str]:
    colors: set[str] = set()
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                if r.text.strip() and r.font.color is not None and r.font.color.type is not None:
                    try:
                        colors.add(f"#{str(r.font.color.rgb).upper()}")
                    except Exception:
                        pass
    return colors


# ---------------------------------------------------------------------------
# 1. Шаблон и визуальная геометрия .pptx
# ---------------------------------------------------------------------------

def test_template_has_no_phantom_sections_and_is_compact() -> None:
    tpl = get_template_path()
    assert tpl.is_file()
    assert tpl.stat().st_size < 200 * 1024
    with zipfile.ZipFile(tpl, "r") as z:
        pres_xml = z.read("ppt/presentation.xml").decode("utf-8")
    assert "sectionLst" not in pres_xml
    prs = Presentation(str(tpl))
    assert len(prs.slides) == 0


def test_white_arcs_title_and_closing_have_dark_readable_text(tmp_path: Path) -> None:
    assert PresentationConfig().title_theme == "white"
    spec = PresentationSpec(
        config=PresentationConfig(
            title="Тестирование обложки с дугами",
            subtitle="Лабораторная работа № 3",
            author="Иванов И. И., гр. 4517",
            supervisor="Руководитель: доц. Петров П. П.",
            date_text="Санкт-Петербург, 2026",
            institute_code="i04",
            title_theme="white",
            language="ru",
        ),
        slides=[
            SlideSpec(kind="title"),
            SlideSpec(
                kind="closing",
                title="Спасибо за внимание!",
                subtitle="Готов ответить на ваши вопросы",
                contacts=["Иванов И. И., гр. 4517", "Кафедра 42"],
            ),
        ],
    )
    out = build_presentation(spec, tmp_path / "white_arcs.pptx")
    prs = Presentation(str(out))

    title_colors = _all_text_colors(prs.slides[0])
    assert GUAP_WHITE not in title_colors
    assert GUAP_BLUE in title_colors

    # Проверка логотипов на обложке L01: строго в левой белой зоне до правой малиновой дуги
    title_pics = [sh for sh in prs.slides[0].shapes if sh.shape_type == 13]
    assert len(title_pics) == 2
    assert all(p.left.cm < 18.0 for p in title_pics)

    closing_colors = _all_text_colors(prs.slides[1])
    assert GUAP_WHITE not in closing_colors
    assert GUAP_BLUE in closing_colors
    closing_pics = [sh for sh in prs.slides[1].shapes if sh.shape_type == 13]
    assert len(closing_pics) == 2
    # Оба логотипа на L13 правее левой малиновой дуги и левее QR-кода
    assert all(p.left.cm >= 5.5 and p.left.cm < 25.0 for p in closing_pics)


def test_blue_title_cover_uses_solid_blue_bg_and_white_logos(tmp_path: Path) -> None:
    spec = PresentationSpec(
        config=PresentationConfig(
            title="Blue Theme Deck",
            author="Ivanov I. I.",
            date_text="Saint Petersburg, 2026",
            institute_code="i01",
            title_theme="blue",
            language="en",
        ),
        slides=[SlideSpec(kind="title")],
    )
    out = build_presentation(spec, tmp_path / "blue_en.pptx")
    prs = Presentation(str(out))
    s0 = prs.slides[0]
    assert f"#{str(s0.background.fill.fore_color.rgb).upper()}" == GUAP_BLUE
    assert GUAP_WHITE in _all_text_colors(s0)

    # Логотип института на синей обложке перекрашен в чистый белый в памяти
    pics = sorted([sh for sh in s0.shapes if sh.shape_type == 13], key=lambda s: s.left)
    assert len(pics) == 2
    with Image.open(BytesIO(pics[1].image.blob)) as im:
        rgba = im.convert("RGBA")
        # Все непрозрачные пиксели должны быть белыми
        pixels = rgba.get_flattened_data() if hasattr(rgba, "get_flattened_data") else rgba.getdata()
        opaque = [px[:3] for px in pixels if px[3] > 200]
        assert opaque and all(r > 240 and g > 240 and b > 240 for r, g, b in opaque)


def test_content_geometry_latex_unicode_and_dedup_captions(tmp_path: Path) -> None:
    img = _make_png(tmp_path / "plot.png")
    spec = PresentationSpec(
        config=PresentationConfig(title="Алгоритмы", title_theme="white"),
        slides=[
            SlideSpec(
                kind="text_1col",
                title="Оценка сложности $O(n \\log n)$",
                bullets=["Для $0 \\le k < n$ время работы равно $O(n)$.", "Шаг Фибоначчи: $O(\\log_\\varphi n)$."],
            ),
            SlideSpec(
                kind="text_2col",
                title="Сравнение методов",
                left_heading="Quickselect",
                right_heading="Mergesort",
                bullets=["Средняя сложность $O(n)$."],
                right_bullets=["Гарантированная сложность $O(n \\log n)$."],
            ),
            SlideSpec(
                kind="table",
                title="Сравнение реализованных методов",
                table_headers=["Метод", "Время", "Индекс"],
                table_rows=[
                    ["quickselect_by_price(k)", "$O(n)$", "$0 \\le k < n$"],
                    ["mergesort_stable_list(a)", "$O(n \\log n)$", "$k$"],
                ],
                table_caption="Таблица 1 – Сравнение реализованных методов",
            ),
            SlideSpec(
                kind="figure",
                title="График времени выполнения",
                image_path=str(img),
                image_caption="Рисунок 1 – График времени выполнения",
            ),
        ],
    )
    out = build_presentation(spec, tmp_path / "geom.pptx")
    prs = Presentation(str(out))

    # Ни на одном слайде не осталось сырого '$' или '\le' / '\log'
    for sl in prs.slides:
        txt = _all_slide_text(sl)
        assert "$" not in txt
        assert "\\le" not in txt
        assert "\\log" not in txt
        assert "\\varphi" not in txt

    # text_1col: ниже шапки, ширина <= 23.5 см
    s1 = prs.slides[0]
    box1 = next(sh for sh in s1.shapes if sh.has_text_frame and sh.height.cm >= 10.0)
    assert box1.top.cm >= 3.4
    assert box1.width.cm <= 23.5
    assert "O(n log n)" in _all_slide_text(s1)
    assert "0 ≤ k < n" in _all_slide_text(s1)
    assert "O(log_φ n)" in _all_slide_text(s1)

    # text_2col: две широкие колонки (>= 14 см) с word_wrap=True
    s2 = prs.slides[1]
    cols = [sh for sh in s2.shapes if sh.has_text_frame and sh.height.cm >= 10.0 and sh.width.cm >= 5.0]
    assert len(cols) == 2
    assert all(c.width.cm >= 14.0 and c.top.cm >= 3.4 and c.text_frame.word_wrap for c in cols)

    # table: умная ширина для длинного имени метода + подавление дублирующей подписи
    s3 = prs.slides[2]
    tbl = next(sh.table for sh in s3.shapes if sh.has_table)
    assert tbl.columns[0].width.cm > tbl.columns[1].width.cm
    assert "Таблица 1 – Сравнение реализованных методов" not in _all_slide_text(s3)

    # figure: дублирующая подпись подавлена
    s4 = prs.slides[3]
    assert "Рисунок 1 – График времени выполнения" not in _all_slide_text(s4)


# ---------------------------------------------------------------------------
# 2. Extractor: без дублирования цели и служебных связок
# ---------------------------------------------------------------------------

def test_extractor_no_duplicate_goal_and_filters_connectors() -> None:
    md = r"""## 1 Цель работы

Целью данной работы является разработка алгоритма поиска $k$-го элемента за время $O(n)$.

## 2 Реализация алгоритма

На рисунке 1 показаны результаты замеров. В таблице 1 приведены данные. Модуль обрабатывает массивы размером до миллиона записей и проверяет диапазон $0 \le k < n$.

## 3 Экспериментальная проверка

Среднее время работы соответствует линейной оценке $O(n)$.

## Заключение

Цель работы достигнута, результаты подтверждены экспериментально.
"""
    td = TitleData(work_title="Поиск k-го элемента", student_name="Иванов И. И.", student_group="4517", year="2026")
    spec = extract_presentation_from_markdown(md, title_data=td)

    assert spec.config.title_theme == "white"
    titles = [s.title.lower() for s in spec.slides]
    # Отдельный дублирующий слайд «Цель работы» не создаётся
    assert not any(s.kind == "text_1col" and "цель работы" in s.title.lower() for s in spec.slides)
    goal_slide = next(s for s in spec.slides if s.kind == "goal_tasks")
    assert all("целью данной работы" not in t.lower() for t in goal_slide.tasks)
    assert any("реализация" in t.lower() for t in goal_slide.tasks)

    all_bullets = " ".join(b for s in spec.slides for b in s.bullets + s.right_bullets)
    assert "На рисунке 1 показаны" not in all_bullets
    assert "В таблице 1 приведены" not in all_bullets
    assert "$" not in all_bullets
    assert titles[0] == "поиск k-го элемента"


def test_text_2col_multiline_heading_pushes_accent_line_and_bullets_down(tmp_path: Path) -> None:
    long_left_heading = "Архитектура подсистемы хранения и индексации записей о транспортных средствах"
    spec = PresentationSpec(
        config=PresentationConfig(title="Структура данных", title_theme="white"),
        slides=[
            SlideSpec(
                kind="text_2col",
                title="Проектирование модулей",
                left_heading=long_left_heading,
                right_heading="Алгоритм",
                bullets=["Хранение записей в бинарном файле.", "Быстрая проверка целостности."],
                right_bullets=["Линейный поиск по индексу.", "Сортировка без выделения лишней памяти."],
            ),
        ],
    )
    out = build_presentation(spec, tmp_path / "two_col_heading.pptx")
    prs = Presentation(str(out))
    s = prs.slides[0]

    # Находим блоки подзаголовков колонок, акцентные полоски (width ≈ 3.6 см) и блоки буллитов
    left_heading_sh = next(
        sh for sh in s.shapes if sh.has_text_frame and long_left_heading in sh.text_frame.text
    )
    right_heading_sh = next(
        sh for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip() == "Алгоритм"
    )
    accent_lines = sorted(
        [
            sh for sh in s.shapes
            if 3.4 <= sh.width.cm <= 3.8 and sh.height.cm < 0.2 and (not sh.has_text_frame or not sh.text_frame.text.strip())
        ],
        key=lambda sh: sh.left,
    )
    bullet_boxes = sorted(
        [sh for sh in s.shapes if sh.has_text_frame and sh.height.cm >= 8.0 and sh.width.cm >= 14.0],
        key=lambda sh: sh.left,
    )

    assert len(accent_lines) == 2
    assert len(bullet_boxes) == 2
    # Обе колонки выровнены по одной горизонтали (равная высота подзаголовка, полоски и начало буллитов)
    assert left_heading_sh.height == right_heading_sh.height
    assert left_heading_sh.height.cm >= 1.4
    assert accent_lines[0].top == accent_lines[1].top
    assert bullet_boxes[0].top == bullet_boxes[1].top

    # Акцентная полоска строго ниже подзаголовка, а буллиты строго ниже полоски
    assert accent_lines[0].top >= left_heading_sh.top + left_heading_sh.height
    assert bullet_boxes[0].top > accent_lines[0].top + accent_lines[0].height


def test_long_bullets_reduce_font_and_never_overflow_footer(tmp_path: Path) -> None:
    long_bullets_4 = [
        "Модуль валидации входных параметров проверяет корректность всех обязательных полей записи, включая идентификатор, марку, год выпуска и стоимость транспортного средства.",
        "Алгоритм быстрого выбора k-го элемента выполняет разбиение массива относительно опорного элемента со средней линейной временной сложностью O(n) на случайных данных.",
        "Система журналирования сохраняет метрики производительности, количество сравнений и обменов элементов, а также время выполнения для каждого запуска эксперимента.",
        "Механизм автоматической сериализации обеспечивает полную обратную совместимость форматов данных и контроль целостности при чтении и записи больших наборов записей.",
    ]
    long_bullets_6 = long_bullets_4 + [
        "Визуализация результатов эксперимента строится автоматически в разрешении 300 DPI с нанесением теоретических и эмпирических кривых зависимости времени от объёма данных.",
        "Комплексный набор модульных и интеграционных тестов проверяет граничные случаи, пустые выборки, дубликаты ключей и устойчивость работы программы при максимальной нагрузке.",
    ]
    spec = PresentationSpec(
        config=PresentationConfig(title="Исследование производительности", title_theme="white"),
        slides=[
            SlideSpec(
                kind="text_2col",
                title="Детали реализации",
                left_heading="Подсистема обработки и валидации входных данных",
                right_heading="Экспериментальная проверка",
                bullets=long_bullets_4,
                right_bullets=long_bullets_4,
            ),
            SlideSpec(
                kind="text_1col",
                title="Сводка ключевых результатов",
                bullets=long_bullets_6,
            ),
        ],
    )
    out = build_presentation(spec, tmp_path / "overflow_guard.pptx")
    prs = Presentation(str(out))

    # Проверка text_2col
    s2 = prs.slides[0]
    cols = [sh for sh in s2.shapes if sh.has_text_frame and sh.height.cm >= 8.0 and sh.width.cm >= 14.0]
    assert len(cols) == 2
    for col in cols:
        p0 = col.text_frame.paragraphs[0]
        font_pt = p0.runs[-1].font.size.pt
        sa_pt = p0.space_after.pt if p0.space_after else 0.0
        ls = float(p0.line_spacing) if p0.line_spacing else 1.24
        assert font_pt <= 14.0
        est_h = _estimate_bullets_height_cm(
            long_bullets_4, col.width.cm, font_pt, line_spacing=ls, space_after_pt=sa_pt, prefix_chars=3
        )
        assert col.top.cm + est_h <= FOOTER_LINE_TOP_CM - FOOTER_SAFE_GAP_CM + 0.05

    # Проверка text_1col
    s1 = prs.slides[1]
    box1 = next(sh for sh in s1.shapes if sh.has_text_frame and sh.height.cm >= 10.0 and sh.width.cm >= 20.0)
    p0 = box1.text_frame.paragraphs[0]
    font_pt_1 = p0.runs[-1].font.size.pt
    sa_pt_1 = p0.space_after.pt if p0.space_after else 0.0
    ls_1 = float(p0.line_spacing) if p0.line_spacing else 1.28
    assert font_pt_1 <= 14.0
    est_h_1 = _estimate_bullets_height_cm(
        long_bullets_6, box1.width.cm, font_pt_1, line_spacing=ls_1, space_after_pt=sa_pt_1, prefix_chars=3
    )
    assert box1.top.cm + est_h_1 <= FOOTER_LINE_TOP_CM - FOOTER_SAFE_GAP_CM + 0.05


def test_extractor_filters_listing_refs_and_trims_unclosed_parens() -> None:
    md = """## 1 Программная реализация

### 1.1 Структура данных

Запись транспортного средства хранит ключевые атрибуты и поддерживает быструю фильтрацию по цене и году выпуска.

### 1.2 Исходный код программы

Полный исходный код модуля приведен в листинге 1. Дополнительный вспомогательный скрипт представлен в приложении А.
"""
    td = TitleData(work_title="Учёт автомобилей", student_name="Иванов И. И.", student_group="4517", year="2026")
    spec = extract_presentation_from_markdown(md, title_data=td)

    impl_slides = [s for s in spec.slides if "программная реализация" in s.title.lower()]
    assert len(impl_slides) == 1
    # 2-й подраздел содержал только ссылки на листинг и приложение -> не создаётся мусорный 2-й столбец
    assert impl_slides[0].kind == "text_1col"
    joined = " ".join(impl_slides[0].bullets).lower()
    assert "приведен в листинге" not in joined
    assert "представлен в приложении" not in joined

    # Проверка обрезки незакрытой круглой скобки в _shorten()
    long_with_parens = (
        "Модель данных описывает карточку транспортного средства и включает следующие обязательные поля "
        "(марка автомобиля, идентификационный номер VIN, год выпуска, пробег в километрах, рыночная цена и статус)"
    )
    shortened = _shorten(long_with_parens, max_len=130)
    assert shortened.count("(") == shortened.count(")")
    assert "(" not in shortened
    assert "следующие обязательные поля." in shortened


# ---------------------------------------------------------------------------
# 3. core/pptx_markdown.py, doc_type='presentation' и prompt_builder 2 режима
# ---------------------------------------------------------------------------

def test_pptx_markdown_has_no_pyside_and_roundtrips(tmp_path: Path) -> None:
    src = Path("core/pptx_markdown.py").read_text(encoding="utf-8")
    tree = ast.parse(src)
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            assert all("PySide6" not in a.name for a in node.names)
        if isinstance(node, ast.ImportFrom) and node.module:
            assert "PySide6" not in node.module

    img = _make_png(tmp_path / "bench.png")
    md_slides = """# Защита лабораторной работы
Подзаголовок: Алгоритмы и структуры данных
Заметки: Приветствие комиссии.

---

# Цель и задачи
Цель: Исследовать алгоритм быстрого выбора.
Задачи:
- Реализовать метод
- Провести замеры
Заметки: Кратко озвучить цель и задачи.

---

# Архитектура и тестирование
Колонка 1: Модули
- Парсер
- Движок
Колонка 2: Проверка
- Автотесты
- Рендер PNG

---

# Сравнение скорости
| Метод | Время, мс |
|---|---|
| Quickselect | 12 |
| Timsort | 45 |

---

# График результатов
[ВСТАВИТЬ СКРИНШОТ: Рисунок 1]

---

# Спасибо за внимание!
Контакты:
- Иванов И. И., гр. 4517
- Санкт-Петербург, 2026
"""
    spec = parse_presentation_markdown(md_slides, assets={"Рисунок 1": [str(img)]})
    kinds = [s.kind for s in spec.slides]
    assert kinds == ["title", "goal_tasks", "text_2col", "table", "figure", "closing"]
    assert spec.slides[4].image_path == str(img.resolve())
    assert "Приветствие комиссии" in spec.slides[0].speaker_notes

    serialized = presentation_spec_to_markdown(spec)
    reparsed = parse_presentation_markdown(serialized, config=spec.config)
    assert [s.kind for s in reparsed.slides] == kinds
    assert reparsed.slides[3].table_headers == ["Метод", "Время, мс"]
    assert reparsed.slides[2].right_bullets == ["Автотесты", "Рендер PNG"]


def test_doc_type_presentation_and_two_mode_prompts() -> None:
    assert "presentation" in DOC_TYPES
    assert is_presentation_doc_type("presentation") is True
    assert is_presentation_doc_type("lab") is False
    assert get_doc_type_spec("presentation").output_format == "pptx"
    assert len(list_doc_types(output_format="docx")) == 10

    p_report = build_presentation_prompt(
        mode="from_report",
        topic="Поиск k-го элемента",
        report_markdown="## 1 Цель работы\nИсследовать алгоритм.",
        assets={"figure_1": ["chart.png"]},
        target_slides=10,
    )
    assert "ПО ГОТОВОМУ ОТЧЁТУ" in p_report
    assert "НЕ копируй абзацы" in p_report
    assert "figure_1" in p_report
    assert "---" in p_report
    assert "Заметки:" in p_report

    p_scratch = build_presentation_prompt(
        mode="from_scratch",
        topic="Архитектура микросервисов",
        discipline="Проектирование ПО",
        audience="Защита курсового проекта",
        target_slides=12,
        requirements="Добавить ER-схему и таблицу сравнения.",
    )
    assert "С НУЛЯ" in p_scratch
    assert "Защита курсового проекта" in p_scratch
    assert "ER-схему" in p_scratch
    assert "---" in p_scratch


# ---------------------------------------------------------------------------
# 4. UI: PresentationWizardDialog, PromptTab, MainWindow
# ---------------------------------------------------------------------------

def test_presentation_wizard_open_buttons_and_toolbar(tmp_path: Path) -> None:
    from PySide6.QtWidgets import QApplication
    from ui.presentation_dialog import PresentationWizardDialog

    qapp = QApplication.instance() or QApplication([])

    dlg = PresentationWizardDialog(
        markdown="## 1 Цель работы\nРазработка системы.\n\n## Выводы\nГотово.",
        title_data=TitleData(work_title="Тест UI", student_name="Иванов И. И.", student_group="4517", year="2026"),
        default_dir=tmp_path,
    )
    dlg.resize(1024, 700)
    dlg.show()
    qapp.processEvents()

    try:
        assert not dlg.open_pptx_btn.isEnabled()
        assert not dlg.open_folder_btn.isEnabled()
        assert dlg.extract_btn.isVisible()
        assert dlg.load_md_slides_btn.isVisible()
        # Проверяем, что обе кнопки размещены на 2-й строке без наложений и имеют достаточную ширину
        assert dlg.extract_btn.geometry().y() == dlg.load_md_slides_btn.geometry().y()
        assert dlg.extract_btn.geometry().right() < dlg.load_md_slides_btn.geometry().left()
        assert dlg.extract_btn.width() >= 180
        assert dlg.load_md_slides_btn.width() >= 180

        out = dlg.export_pptx_to(tmp_path / "ui_test.pptx")
        assert out.is_file()
        assert dlg.open_pptx_btn.isEnabled()
        assert dlg.open_folder_btn.isEnabled()
    finally:
        dlg.close()


def test_prompt_tab_presentation_mode_and_main_window_integration() -> None:
    from PySide6.QtWidgets import QApplication
    from ui.main_window import MainWindow

    qapp = QApplication.instance() or QApplication([])

    win = MainWindow()
    win.resize(1024, 700)
    win.show()
    qapp.processEvents()
    try:
        win.set_doc_type("presentation", auto_apply_profile=False)
        qapp.processEvents()

        assert win.title_form.presentation_group.isVisible()
        assert win.build_docx_btn.text() == "Собрать презентацию (.pptx)"
        assert win.open_docx_btn.text() == "Открыть .pptx"
        assert win.prompt_tab.workspace_mode() == "presentation"

        # Переключаем 2 режима на вкладке 5
        idx_scratch = win.prompt_tab.pres_prompt_mode_combo.findData("from_scratch")
        win.prompt_tab.pres_prompt_mode_combo.setCurrentIndex(idx_scratch)
        qapp.processEvents()
        assert "С НУЛЯ" in win.prompt_tab.current_prompt()

        idx_rep = win.prompt_tab.pres_prompt_mode_combo.findData("from_report")
        win.prompt_tab.pres_prompt_mode_combo.setCurrentIndex(idx_rep)
        qapp.processEvents()
        assert "ПО ГОТОВОМУ ОТЧЁТУ" in win.prompt_tab.current_prompt()

        # Загружаем ответ ИИ в слайды
        sample_ai = "# Тема\nМакет: title\n\n---\n\n# Итоги\n- Готово\nЗаметки: Конец."
        win.prompt_tab.pres_response_edit.setPlainText(sample_ai)
        assert win.prompt_tab.apply_presentation_response_to_slides() is True
        assert "Тема" in win.markdown_edit.toPlainText()
        assert win._presentation_spec is not None
        assert len(win._presentation_spec["slides"]) == 2

        # Возврат на обычный .docx тип восстанавливает кнопки
        win.set_doc_type("lab", auto_apply_profile=False)
        qapp.processEvents()
        assert win.build_docx_btn.text() == "Сформировать отчёт .docx"
        assert win.open_docx_btn.text() == "Открыть готовый файл"
        assert not win.title_form.presentation_group.isVisible()
    finally:
        win.close()


def test_cli_build_pptx_recognizes_slide_markdown(tmp_path: Path) -> None:
    """Регрессия: cli.py build-pptx <slides.md> должен парсить Markdown-слайды, а не схлопывать их в 2 слайда."""
    from core.cli_runner import main as cli_main
    from core.pptx_markdown import is_presentation_markdown

    slides_md = tmp_path / "deck.md"
    slides_md.write_text(
        "# Защита проекта\n"
        "Макет: title\n"
        "Подзаголовок: Курсовая работа\n"
        "Заметки: Приветствие.\n\n"
        "---\n\n"
        "# Цель и задачи\n"
        "Макет: goal_tasks\n"
        "Цель: Разработать модуль.\n"
        "Задачи:\n"
        "- Анализ\n"
        "- Реализация\n\n"
        "---\n\n"
        "# Результаты\n"
        "- Ускорение в 2 раза\n"
        "Заметки: Главный вывод.\n\n"
        "---\n\n"
        "# Спасибо за внимание!\n"
        "Макет: closing\n"
        "Контакты: Иванов И.И., гр. 4231\n",
        encoding="utf-8",
    )
    assert is_presentation_markdown(slides_md.read_text(encoding="utf-8")) is True

    out_pptx = tmp_path / "cli_deck.pptx"
    rc = cli_main(["build-pptx", str(slides_md), "-o", str(out_pptx)])
    assert rc == 0
    assert out_pptx.is_file()
    prs = Presentation(str(out_pptx))
    assert len(prs.slides) == 4
    assert "Приветствие." in prs.slides[0].notes_slide.notes_text_frame.text
    assert "Главный вывод." in prs.slides[2].notes_slide.notes_text_frame.text
