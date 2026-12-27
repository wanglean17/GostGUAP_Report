"""Тесты Этапа 3/6 v2.0.0: doc_types, шаблоны титульников, бланки заданий, prompt_builder и validator."""

from __future__ import annotations

import ast
import json
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
import pytest

from core.blank_generator import (
    build_assignment_document,
    build_coursework_assignment_document,
    build_practice_assignment_document,
    build_practice_review_document,
    export_companion_blanks,
)
from core.doc_types import (
    DOC_TYPES,
    CalendarPlanRow,
    DocExtraMeta,
    TeamStudent,
    decline_fem_adj_gen,
    get_doc_type_spec,
    list_doc_types,
    parse_extra_meta,
    suggest_output_filename,
    suggest_student_cases,
)
from core.docx_builder import build_report_document
from core.models import ProjectDraft, ReportDocument, ReportOptions, TitleData
from core.parser import parse_markdown
from core.paths import get_asset_path
from core.project_io import load_project_bundle, save_project_bundle
from core.prompt_builder import PromptParams, build_prompt
from core.title_generator import build_title_document
from core.validator import IssueLevel, validate_report


def _collect_all_text(doc: Document) -> str:
    """Собрать текст документа в реальном порядке элементов XML-тела (абзацы + таблицы)."""
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    parts: list[str] = []
    for child in doc.element.body:
        if child.tag == qn("w:p"):
            parts.append(Paragraph(child, doc).text)
        elif child.tag == qn("w:tbl"):
            tbl = Table(child, doc)
            for row in tbl.rows:
                for cell in row.cells:
                    parts.append(cell.text)
    return "\n".join(parts)


def test_no_pyside6_in_core_and_cli() -> None:
    root = Path(__file__).resolve().parent.parent
    files = list((root / "core").glob("*.py")) + [root / "cli.py"]
    for path in files:
        tree = ast.parse(path.read_text(encoding="utf-8-sig"), filename=str(path))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    assert not alias.name.startswith("PySide6"), f"PySide6 imported in {path}"
            elif isinstance(node, ast.ImportFrom):
                if node.module:
                    assert not node.module.startswith("PySide6"), f"PySide6 imported in {path}"


def test_doc_types_registry_and_skeletons() -> None:
    expected_student = {
        "lab",
        "practice_work",
        "coursework",
        "internship",
        "control_work",
        "essay",
    }
    expected_vkr = {
        "vkr_bachelor",
        "vkr_master",
        "vkr_spec_work",
        "vkr_spec_project",
    }
    expected_pres = {"presentation"}
    assert set(DOC_TYPES.keys()) == expected_student | expected_vkr | expected_pres
    assert len(list_doc_types(category="student_work")) == 6
    assert len(list_doc_types(category="vkr")) == 4
    assert len(list_doc_types(category="presentation")) == 1
    assert len(list_doc_types(output_format="docx")) == 10
    assert len(list_doc_types()) == 11
    assert get_doc_type_spec("unknown_type").id == "lab"

    for spec in list_doc_types():
        tpl = get_asset_path(*spec.template_rel_path.split("/"))
        assert tpl.is_file(), f"Missing template for {spec.id}: {tpl}"
        assert spec.markdown_skeleton.strip(), f"Empty skeleton for {spec.id}"
        parsed = parse_markdown(spec.markdown_skeleton)
        assert parsed.document.blocks, f"Skeleton failed to parse for {spec.id}"

    assert DOC_TYPES["coursework"].prompt_mode == "project"
    assert DOC_TYPES["coursework"].has_assignment_blank is True
    assert DOC_TYPES["coursework"].supports_team_authors is True
    assert DOC_TYPES["internship"].has_external_review is True
    assert DOC_TYPES["control_work"].prompt_mode == "express"
    assert DOC_TYPES["essay"].prompt_mode == "express"


def test_suggest_student_cases_and_practice_declensions() -> None:
    # Полные мужские ФИО
    assert suggest_student_cases("Авдошин Егор Владимирович") == (
        "Авдошина Егора Владимировича",
        "Авдошиным Егором Владимировичем",
    )
    assert suggest_student_cases("Кузнецов Дмитрий Андреевич") == (
        "Кузнецова Дмитрия Андреевича",
        "Кузнецовым Дмитрием Андреевичем",
    )
    assert suggest_student_cases("Петров Сергей Алексеевич") == (
        "Петрова Сергея Алексеевича",
        "Петровым Сергеем Алексеевичем",
    )
    assert suggest_student_cases("Лебедев Игорь Васильевич") == (
        "Лебедева Игоря Васильевича",
        "Лебедевым Игорем Васильевичем",
    )
    assert suggest_student_cases("Соколов Илья Дмитриевич") == (
        "Соколова Ильи Дмитриевича",
        "Соколовым Ильёй Дмитриевичем",
    )
    assert suggest_student_cases("Смирнов Никита Олегович") == (
        "Смирнова Никиты Олеговича",
        "Смирновым Никитой Олеговичем",
    )
    assert suggest_student_cases("Козловский Олег Павлович") == (
        "Козловского Олега Павловича",
        "Козловским Олегом Павловичем",
    )
    # Инициалы
    assert suggest_student_cases("Е. В. Авдошин") == ("Е. В. Авдошина", "Е. В. Авдошиным")
    # Женские ФИО
    assert suggest_student_cases("Иванова Анна Сергеевна") == (
        "Ивановой Анны Сергеевны",
        "Ивановой Анной Сергеевной",
    )
    assert suggest_student_cases("Волкова Мария Игоревна") == (
        "Волковой Марии Игоревны",
        "Волковой Марией Игоревной",
    )
    assert suggest_student_cases("Сидорова Ольга Дмитриевна") == (
        "Сидоровой Ольги Дмитриевны",
        "Сидоровой Ольгой Дмитриевной",
    )
    assert suggest_student_cases("Соколова Дарья Ильинична") == (
        "Соколовой Дарьи Ильиничны",
        "Соколовой Дарьей Ильиничной",
    )
    # Неизменяемые фамилии
    assert suggest_student_cases("Шевченко Тарас Григорьевич") == (
        "Шевченко Тараса Григорьевича",
        "Шевченко Тарасом Григорьевичем",
    )
    assert suggest_student_cases("Черных Максим Викторович") == (
        "Черных Максима Викторовича",
        "Черных Максимом Викторовичем",
    )

    # Склонение вида/типа практики (жен. род, род. падеж)
    assert decline_fem_adj_gen("учебная") == "учебной"
    assert decline_fem_adj_gen("ознакомительная") == "ознакомительной"
    assert decline_fem_adj_gen("производственная") == "производственной"
    assert decline_fem_adj_gen("технологическая") == "технологической"
    assert decline_fem_adj_gen("преддипломная") == "преддипломной"
    assert decline_fem_adj_gen("научно-исследовательская работа") == "научно-исследовательской работы"


@pytest.mark.parametrize(
    "doc_type",
    ["lab", "practice_work", "coursework", "internship", "control_work", "essay"],
)
def test_title_generation_all_six_types(doc_type: str) -> None:
    title = TitleData(
        department="41",
        teacher_position="Доцент, канд. техн. наук",
        teacher_name="И. И. Иванов",
        work_type="ЛАБОРАТОРНОЙ" if doc_type == "lab" else "ПРАКТИЧЕСКОЙ",
        work_number="3",
        work_title="Исследование методов обработки данных",
        course_name="Информационные технологии",
        student_group="4517",
        student_name="Е. В. Авдошин",
        year="2026",
    )
    extra = DocExtraMeta(
        department_mode="name",
        department_name="ВЫЧИСЛИТЕЛЬНЫХ СИСТЕМ И СЕТЕЙ",
        coursework_kind="project",
        practice_kind="учебная",
        practice_type="ознакомительная",
        student_name_ins="Авдошиным Егором Владимировичем",
        direction_code="09.03.03",
        direction_name="Прикладная информатика",
        profile_code="01",
        profile_name="Прикладная информатика",
    )
    doc = build_title_document(
        title,
        include_page_break=False,
        doc_type=doc_type,
        extra_meta=extra,
    )
    text = _collect_all_text(doc)
    assert "ЗАПИСКАК" not in text
    assert "УНИВЕРСИТЕТАЭРОКОСМИЧЕСКОГО" not in text
    assert "ПРИБОРОСТРОЕНИЯ»КАФЕДРА" not in text
    assert "2026" in text
    assert "4517" in text
    assert "И. И. Иванов" in text
    assert "Е. В. Авдошин" in text

    # Проверяем w:framePr на абзаце Санкт-Петербург
    framed = [
        p
        for p in doc.paragraphs
        if "санкт-петербург" in p.text.lower()
        and p._p.find(qn("w:pPr")) is not None
        and p._p.find(qn("w:pPr")).find(qn("w:framePr")) is not None
    ]
    assert len(framed) == 1

    if doc_type in ("coursework", "control_work", "essay"):
        assert "КАФЕДРА ВЫЧИСЛИТЕЛЬНЫХ СИСТЕМ И СЕТЕЙ" in text
        # Все 3 строки шапки строго по центру, без JUSTIFY
        for hi in range(3):
            p_hdr = doc.paragraphs[hi]
            assert p_hdr.alignment == WD_ALIGN_PARAGRAPH.CENTER
            assert p_hdr.alignment != WD_ALIGN_PARAGRAPH.JUSTIFY
        # Заголовок, тема и строка «по дисциплине» строго по центру
        work_tbl = doc.tables[1]
        for ri in range(3):
            assert work_tbl.rows[ri].cells[0].paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.CENTER
    if doc_type == "coursework":
        assert "К КУРСОВОМУ ПРОЕКТУ" in text
        assert "ПОЯСНИТЕЛЬНАЯ ЗАПИСКА" in text
    elif doc_type == "control_work":
        assert "КОНТРОЛЬНАЯ РАБОТА № 3" in text
    elif doc_type == "essay":
        assert "РЕФЕРАТ" in text
        assert "ОЦЕНКА РЕФЕРАТА" in text
    elif doc_type == "internship":
        assert "ОТЧЁТ ПО ПРАКТИКЕ" in text
        assert "09.03.03" in text
        assert "Авдошиным Егором Владимировичем" in text
        # Код направленности (Table 4, Row 4, Col 1) строго по центру и по нижнему краю
        prof_code_cell = doc.tables[4].rows[4].cells[1]
        assert prof_code_cell.paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.CENTER
        assert prof_code_cell.vertical_alignment == WD_ALIGN_VERTICAL.BOTTOM


def test_coursework_team_title_three_students() -> None:
    title = TitleData(
        department="41",
        teacher_position="Старший преподаватель",
        teacher_name="К. Ю. Рыжов",
        work_title="Интерактивный симулятор алгоритмов сортировки",
        course_name="Основы программирования",
        student_group="4517",
        student_name="Е. В. Авдошин",
        year="2026",
    )
    extra = DocExtraMeta(
        department_mode="name",
        department_name="ВЫЧИСЛИТЕЛЬНЫХ СИСТЕМ И СЕТЕЙ",
        coursework_kind="project",
        team_students=[
            TeamStudent(group="4517", name="Е. В. Авдошин"),
            TeamStudent(group="4517", name="М. Р. Рзаев"),
            TeamStudent(group="4518", name="К. А. Балакин"),
        ],
    )
    doc = build_title_document(title, doc_type="coursework", extra_meta=extra, include_page_break=False)
    text = _collect_all_text(doc)
    assert "РАБОТУ ВЫПОЛНИЛИ" in text
    assert "СТУДЕНТЫ гр. №" in text
    assert "Е. В. Авдошин" in text
    assert "М. Р. Рзаев" in text
    assert "К. А. Балакин" in text
    assert "4518" in text
    # 3 студента -> 6 строк (значение + подпись на каждого)
    assert len(doc.tables[2].rows) == 6

    # Компактный бланк задания для команды из 3 студентов: 1 общий заголовок + 1 таблица студентов
    blank = build_coursework_assignment_document(title, extra)
    blank_text = _collect_all_text(blank)
    assert "УНИВЕРСИТЕТАЭРОКОСМИЧЕСКОГО" not in blank_text
    assert "Задание приняли к исполнению:" in blank_text
    assert "Исполнитель:" not in blank_text
    # Таблица руководителя + 1 общая таблица студентов (6 строк на 3 студентов)
    assert len(blank.tables) == 2
    assert len(blank.tables[1].rows) == 6
    # Санкт-Петербург прижат к низу через w:framePr
    blank_framed = [
        p
        for p in blank.paragraphs
        if "санкт-петербург" in p.text.lower()
        and p._p.find(qn("w:pPr")) is not None
        and p._p.find(qn("w:pPr")).find(qn("w:framePr")) is not None
    ]
    assert len(blank_framed) == 1


def test_practice_assignment_calendar_and_agreed_variants() -> None:
    title = TitleData(
        teacher_position="Доцент",
        teacher_name="О. О. Жаринов",
        work_title="Методы обработки данных на Python",
        student_group="4517",
        student_name="Е. В. Авдошин",
        year="2026",
    )
    # 1. Без календарного плана и без внешней организации (issued_date пуста -> дата в подписи пустая, НЕ due_date)
    extra_basic = DocExtraMeta(
        practice_kind="учебная",
        practice_type="ознакомительная",
        student_name_gen="Авдошина Егора Владимировича",
        direction_code="09.03.03",
        direction_name="Прикладная информатика",
        issued_date="",
        due_date="01.06.2026",
        use_calendar_plan=False,
        has_external_org=False,
    )
    doc_basic = build_practice_assignment_document(title, extra_basic)
    text_basic = _collect_all_text(doc_basic)
    assert "учебной (ознакомительной) практики" in text_basic
    assert "Авдошина Егора Владимировича" in text_basic
    assert "СОГЛАСОВАНО" not in text_basic
    # 2 табличных блока подписей (руководитель + обучающийся), никаких сырых табуляций
    assert len(doc_basic.tables) == 2
    student_sig_tbl = doc_basic.tables[1]
    assert student_sig_tbl.rows[0].cells[0].text.strip() == ""  # due_date не подставляется!
    assert student_sig_tbl.rows[0].cells[4].text.strip() == "Е. В. Авдошин"
    assert not any("\t\t" in p.text for p in doc_basic.paragraphs)

    # 2. С календарным планом, внешней организацией и заполненной issued_date
    extra_full = DocExtraMeta(
        practice_kind="производственная",
        practice_type="технологическая",
        student_name_gen="Авдошина Егора Владимировича",
        direction_code="09.03.03",
        direction_name="Прикладная информатика",
        issued_date="02.06.2026",
        due_date="01.07.2026",
        use_calendar_plan=True,
        calendar_plan=[
            CalendarPlanRow("1", "Постановка задачи", "10.06.2026", "09.06.2026"),
            CalendarPlanRow("2", "Реализация модуля", "25.06.2026", "24.06.2026"),
        ],
        has_external_org=True,
        org_name="ООО «ТехСофт»",
        org_supervisor_position="Тимлид",
        org_supervisor_name="П. П. Петров",
    )
    doc_full = build_practice_assignment_document(title, extra_full)
    text_full = _collect_all_text(doc_full)
    assert "производственной (технологической) практики" in text_full
    assert "СОГЛАСОВАНО" in text_full
    assert "П. П. Петров" in text_full
    # 1 таблица календарного плана + 3 табличных блока подписей
    assert len(doc_full.tables) == 4
    cal_tbl = doc_full.tables[0]
    assert len(cal_tbl.rows) == 4  # 2 строки шапки + 2 этапа
    assert "Срок выполнения" in cal_tbl.cell(0, 2).text
    assert "по плану" in cal_tbl.cell(1, 2).text
    assert "фактически" in cal_tbl.cell(1, 3).text
    assert "Реализация модуля" in text_full
    # В подписи обучающегося стоит issued_date, а не due_date
    student_sig_full = doc_full.tables[-1]
    assert student_sig_full.rows[0].cells[0].text.strip() == "02.06.2026"
    assert "01.07.2026" not in student_sig_full.rows[0].cells[0].text


def test_coursework_embed_order_and_separate_export(tmp_path: Path) -> None:
    md = (
        "## РЕФЕРАТ\n\n"
        "Краткий реферат.\n\n"
        "## ВВЕДЕНИЕ\n\n"
        "Введение к проекту.\n\n"
        "## 1 Основная часть\n\n"
        "Текст главы.\n\n"
        "## ЗАКЛЮЧЕНИЕ\n\n"
        "Итоги.\n"
    )
    parsed = parse_markdown(md)
    title = TitleData(
        work_title="Система учёта заявок",
        course_name="Программная инженерия",
        teacher_name="И. И. Иванов",
        student_name="Е. В. Авдошин",
        student_group="4517",
        year="2026",
    )
    opts = ReportOptions(include_toc=True, include_title_page=True, body_font_size=14)

    # Режим embed: Титульник -> Задание -> РЕФЕРАТ -> СОДЕРЖАНИЕ -> Текст
    report_embed = ReportDocument(
        title=title,
        options=opts,
        blocks=parsed.document.blocks,
        slots=parsed.document.slots,
        references=parsed.document.references,
        doc_type="coursework",
        extra_meta=DocExtraMeta(
            include_assignment_blank=True,
            assignment_blank_mode="embed",
            coursework_kind="work",
            due_date="15.05.2026",
        ).to_dict(),
    )
    doc = build_report_document(report_embed)
    all_text = _collect_all_text(doc)
    pos_title = all_text.find("ПОЯСНИТЕЛЬНАЯ ЗАПИСКА")
    pos_task = all_text.find("ЗАДАНИЕ НА КУРСОВУЮ РАБОТУ")
    pos_abstract = all_text.find("РЕФЕРАТ")
    pos_toc = all_text.find("СОДЕРЖАНИЕ")
    pos_intro = all_text.find("ВВЕДЕНИЕ")
    assert 0 <= pos_title < pos_task < pos_abstract < pos_toc < pos_intro

    # Проверяем, что оба Санкт-Петербург (титульник и встроенное задание) прижаты через w:framePr
    # и нет отдельного абзаца с явным <w:br w:type="page"/> между титульником и заданием
    frame_count = len(doc.element.body.findall(".//" + qn("w:framePr")))
    assert frame_count == 2
    explicit_page_breaks = [
        br
        for br in doc.element.body.findall(".//" + qn("w:br"))
        if br.get(qn("w:type")) == "page"
    ]
    assert len(explicit_page_breaks) == 0
    # Первый абзац встроенного задания начинается через page_break_before
    first_blank_p = next(
        p for p in doc.paragraphs if "МИНИСТЕРСТВО НАУКИ" in p.text and p._p.find(qn("w:pPr")) is not None and p._p.find(qn("w:pPr")).find(qn("w:pageBreakBefore")) is not None
    )
    assert first_blank_p is not None

    # Режим separate + внешний отзыв для практики (все поля заполнены -> нет висящих _____)
    report_out = tmp_path / "Отчёт_Практика.docx"
    extra_sep = DocExtraMeta(
        include_assignment_blank=True,
        assignment_blank_mode="separate",
        has_external_org=True,
        org_name="АО «АэроПрибор»",
        org_supervisor_position="Начальник отдела",
        org_supervisor_name="С. С. Сидоров",
        practice_start_date="01.02.2026",
        practice_end_date="01.06.2026",
        review_characteristic="успешно освоил стек и разработал сервис аналитики",
        external_org_work_quality="добросовестно, аккуратно и в установленные сроки",
        external_org_personal_qualities="дисциплинированным, ответственным и исполнительным работником",
        review_remarks="отсутствуют",
        review_grade="отлично",
    )
    created = export_companion_blanks("internship", title, extra_sep, report_out)
    names = {p.name for p in created}
    assert "Отчёт_Практика_Задание.docx" in names
    assert "Отчёт_Практика_Отзыв_организации.docx" in names

    rev_doc = Document(str(tmp_path / "Отчёт_Практика_Отзыв_организации.docx"))
    rev_text = _collect_all_text(rev_doc)
    assert "АО «АэроПрибор»" in rev_text
    assert "С. С. Сидоров" in rev_text
    assert "добросовестно, аккуратно и в установленные сроки" in rev_text
    assert "дисциплинированным, ответственным и исполнительным работником" in rev_text
    assert "В целом работу обучающегося Е. В. Авдошина можно оценить на отлично." in rev_text
    assert "М.П." in rev_text
    # Никаких висящих линий подчёркивания при заполненных полях и никаких сырых табуляций
    assert "_____" not in rev_text
    assert not any("\t\t" in p.text for p in rev_doc.paragraphs)
    assert len(rev_doc.tables) == 1
    assert rev_doc.tables[0].rows[0].cells[0].text.strip() == "Начальник отдела"
    assert rev_doc.tables[0].rows[0].cells[4].text.strip() == "С. С. Сидоров"

    # Обратная совместимость ключей review_performance / review_qualities
    compat_meta = parse_extra_meta(
        {"review_performance": "в срок", "review_qualities": "инициативным"}
    )
    assert compat_meta.external_org_work_quality == "в срок"
    assert compat_meta.external_org_personal_qualities == "инициативным"


def test_gostrep_roundtrip_and_legacy_compatibility(tmp_path: Path) -> None:
    # Новый проект с doc_type и extra_meta
    draft = ProjectDraft(
        title=TitleData(work_title="Курсовой проект", student_group="4517", student_name="Е. В. Авдошин"),
        options=ReportOptions(include_toc=True, body_font_size=14),
        markdown="## ВВЕДЕНИЕ\n\nТекст.\n",
        doc_type="coursework",
        extra_meta=DocExtraMeta(
            department_mode="name",
            department_name="ВЫЧИСЛИТЕЛЬНЫХ СИСТЕМ И СЕТЕЙ",
            coursework_kind="project",
            team_students=[TeamStudent("4517", "Е. В. Авдошин"), TeamStudent("4517", "М. Р. Рзаев")],
        ).to_dict(),
    )
    p = tmp_path / "cw.gostrep"
    save_project_bundle(draft, p)
    bundle = load_project_bundle(p)
    try:
        assert bundle.draft.doc_type == "coursework"
        meta = parse_extra_meta(bundle.draft.extra_meta)
        assert meta.coursework_kind == "project"
        assert len(meta.team_students) == 2
        assert meta.department_name == "ВЫЧИСЛИТЕЛЬНЫХ СИСТЕМ И СЕТЕЙ"
    finally:
        if bundle.temp_dir:
            import shutil

            shutil.rmtree(bundle.temp_dir, ignore_errors=True)

    # Legacy JSON v1 без doc_type и extra_meta
    legacy_path = tmp_path / "legacy.gostrep"
    legacy_payload = {
        "version": 1,
        "title": {"work_title": "Старая ЛР", "student_group": "4517"},
        "options": {"include_toc": False, "body_font_size": 12},
        "markdown": "## 1 Цель\n\nТекст.\n",
        "assets": {},
    }
    legacy_path.write_text(json.dumps(legacy_payload, ensure_ascii=False), encoding="utf-8")
    legacy_bundle = load_project_bundle(legacy_path)
    assert legacy_bundle.draft.doc_type == "lab"
    assert legacy_bundle.draft.extra_meta == {}


def test_prompt_builder_express_and_project_modes() -> None:
    # Lab express (обратная совместимость)
    p_lab = build_prompt(PromptParams(doc_type="lab", work_number="2", topic="Сортировки"))
    assert "лабораторной работе № 2" in p_lab
    assert "[ВСТАВИТЬ СКРИНШОТ" in p_lab

    # Essay express без навязчивых скриншотов
    p_essay = build_prompt(
        PromptParams(
            doc_type="essay",
            topic="Эволюция нейросетей",
            include_code_and_screenshots=False,
        )
    )
    assert "академический реферат" in p_essay
    assert "НЕ добавляй искусственные слоты скриншотов" in p_essay

    # Control work с включённым чекбоксом кода/скриншотов
    p_cw_ctrl = build_prompt(
        PromptParams(
            doc_type="control_work",
            work_number="1",
            topic="Базы данных",
            include_code_and_screenshots=True,
        )
    )
    assert "контрольную работу № 1" in p_cw_ctrl
    assert "Листинг" in p_cw_ctrl

    # Coursework project -> по главам
    p_chap = build_prompt(
        PromptParams(
            doc_type="coursework",
            prompt_mode="project",
            project_submode="chapter",
            coursework_kind="project",
            topic="Компилятор",
            target_section="Глава 2: Проектирование и реализация",
            project_context="Стек: C++20, CMake",
        )
    )
    assert "Глава 2: Проектирование и реализация" in p_chap
    assert "Стек: C++20, CMake" in p_chap
    assert "курсового проекта" in p_chap

    # Coursework project -> IDE-агент
    p_ide = build_prompt(
        PromptParams(
            doc_type="coursework",
            prompt_mode="project",
            project_submode="ide_agent",
            topic="Компилятор",
        )
    )
    assert "IDE-агент" in p_ide
    assert "[ВСТАВИТЬ ТЕКСТ ФАЙЛА относительный/путь.py:start-end]" in p_ide
    assert "РЕФЕРАТ" in p_ide
    assert "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ" in p_ide


def test_validator_contextual_rules_by_doc_type() -> None:
    short_md = "## 1 Основная часть\n\nКороткий текст без введения и заключения.\n"
    parsed = parse_markdown(short_md)

    # Для lab — без лишнего шума про ВВЕДЕНИЕ / СОДЕРЖАНИЕ / источники
    lab_issues = validate_report(parsed.document, options=ReportOptions(include_toc=False), doc_type="lab")
    assert not any("ВВЕДЕНИЕ" in i.message for i in lab_issues)
    assert not any("автосодержание" in i.message for i in lab_issues)

    # Для coursework — WARNING на ВВЕДЕНИЕ, ЗАКЛЮЧЕНИЕ, СОДЕРЖАНИЕ и источники
    cw_issues = validate_report(
        parsed.document,
        options=ReportOptions(include_toc=False),
        doc_type="coursework",
    )
    assert all(i.level == IssueLevel.WARNING for i in cw_issues)
    msgs = "\n".join(i.message for i in cw_issues)
    assert "ВВЕДЕНИЕ" in msgs
    assert "ЗАКЛЮЧЕНИЕ" in msgs
    assert "СОДЕРЖАНИЕ" in msgs
    assert "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ" in msgs

    # Для essay с 2 источниками — предупреждение про минимум 3
    essay_md = (
        "## ВВЕДЕНИЕ\n\nТекст [1].\n\n"
        "## ЗАКЛЮЧЕНИЕ\n\nВывод [2].\n\n"
        "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n\n"
        "1. Книга 1. – М. : Наука, 2023. – 100 с.\n"
        "2. Книга 2. – СПб. : ГУАП, 2024. – 120 с.\n"
    )
    parsed_essay = parse_markdown(essay_md)
    essay_issues = validate_report(
        parsed_essay.document,
        options=ReportOptions(include_toc=False, include_references=True),
        doc_type="essay",
    )
    assert any("не менее 3" in i.message for i in essay_issues)

    # Для internship с ВВЕДЕНИЕ и ЗАКЛЮЧЕНИЕ (или Выводы) — нет ложных предупреждений
    for ending in ("## ЗАКЛЮЧЕНИЕ", "## Выводы"):
        intern_md = f"## ВВЕДЕНИЕ\n\nЦель практики.\n\n## 1 Этап 1\n\nХод работы.\n\n{ending}\n\nИтоги.\n"
        parsed_intern = parse_markdown(intern_md)
        intern_issues = validate_report(
            parsed_intern.document,
            options=ReportOptions(include_toc=False, include_references=False),
            doc_type="internship",
        )
        assert not any("ВВЕДЕНИЕ" in i.message or "ЗАКЛЮЧЕНИЕ" in i.message for i in intern_issues)


# ---------------------------------------------------------------------------
# 11. Полиш Этапа 3/6: имена файлов, ссылки на приложения, шаблоны практики
# ---------------------------------------------------------------------------


def test_suggest_output_filename_all_doc_types() -> None:
    base_title = TitleData(work_number="3", student_group="4517")

    # Основные файлы отчётов (standalone_title=False)
    assert suggest_output_filename("lab", base_title, None) == "Отчет_ЛР3_4517.docx"
    assert suggest_output_filename("practice_work", base_title, None) == "Отчет_ПР3_4517.docx"
    assert (
        suggest_output_filename("coursework", base_title, {"coursework_kind": "work"})
        == "Курсовая_работа_4517.docx"
    )
    assert (
        suggest_output_filename("coursework", base_title, {"coursework_kind": "project"})
        == "Курсовой_проект_4517.docx"
    )
    assert suggest_output_filename("internship", base_title, None) == "Отчет_Практика_4517.docx"
    assert suggest_output_filename("control_work", base_title, None) == "Контрольная_3_4517.docx"
    assert (
        suggest_output_filename("control_work", TitleData(work_number="", student_group="4517"), None)
        == "Контрольная_4517.docx"
    )
    assert suggest_output_filename("essay", base_title, None) == "Реферат_4517.docx"

    # Автономные титульные листы (standalone_title=True)
    assert suggest_output_filename("lab", base_title, None, standalone_title=True) == "Титульник_ЛР3_4517.docx"
    assert (
        suggest_output_filename("practice_work", base_title, None, standalone_title=True)
        == "Титульник_ПР3_4517.docx"
    )
    assert (
        suggest_output_filename("coursework", base_title, {"coursework_kind": "work"}, standalone_title=True)
        == "Титульник_Курсовая_4517.docx"
    )
    assert (
        suggest_output_filename("coursework", base_title, {"coursework_kind": "project"}, standalone_title=True)
        == "Титульник_Курсовой_проект_4517.docx"
    )
    assert (
        suggest_output_filename("internship", base_title, None, standalone_title=True)
        == "Титульник_Практика_4517.docx"
    )
    assert (
        suggest_output_filename("control_work", base_title, None, standalone_title=True)
        == "Титульник_Контрольная_3_4517.docx"
    )
    assert (
        suggest_output_filename(
            "control_work",
            TitleData(work_number="", student_group="4517"),
            None,
            standalone_title=True,
        )
        == "Титульник_Контрольная_4517.docx"
    )
    assert (
        suggest_output_filename("essay", base_title, None, standalone_title=True)
        == "Титульник_Реферат_4517.docx"
    )

    # Очистка запрещённых для Windows символов и пропуск пустой группы
    dirty = TitleData(work_number="2/a:*?", student_group='45:17<>|"')
    assert suggest_output_filename("lab", dirty, None) == "Отчет_ЛР2a_4517.docx"
    no_group = TitleData(work_number="", student_group="   ")
    assert suggest_output_filename("lab", no_group, None) == "Отчет_ЛР1.docx"
    assert suggest_output_filename("essay", no_group, None) == "Реферат.docx"
    assert suggest_output_filename("control_work", no_group, None) == "Контрольная.docx"
    assert suggest_output_filename("internship", no_group, None, standalone_title=True) == "Титульник_Практика.docx"


def test_validator_appendix_listing_table_figure_mention_no_false_warning() -> None:
    md = (
        "## 1 Цель работы\n\n"
        "Описание цели.\n\n"
        "## 2 Ход работы\n\n"
        "Исходный код приведён в приложении А (листинг А.1), таблица данных — в таблице А.1.\n\n"
        "## Приложение А\n\n"
        "Листинг А.1 – Основной модуль\n"
        "```python\n"
        "def run():\n"
        "    return 42\n"
        "```\n\n"
        "Таблица А.1 – Сводные показатели\n"
        "| Параметр | Значение |\n"
        "| --- | --- |\n"
        "| Время | 12 мс |\n"
    )
    parsed = parse_markdown(md)
    issues = validate_report(
        parsed.document,
        options=ReportOptions(include_toc=False, include_references=False),
        doc_type="lab",
    )
    assert not any("Листинг А.1" in i.message for i in issues), [str(i) for i in issues]
    assert not any("Таблица А.1" in i.message for i in issues), [str(i) for i in issues]

    # Неупомянутый листинг в приложении по-прежнему должен выдавать WARNING
    md_missing = (
        "## 1 Цель работы\n\n"
        "См. приложение А.\n\n"
        "## Приложение А\n\n"
        "Листинг А.1 – Код без упоминания номера\n"
        "```python\n"
        "x = 1\n"
        "```\n"
    )
    parsed_missing = parse_markdown(md_missing)
    issues_missing = validate_report(
        parsed_missing.document,
        options=ReportOptions(include_toc=False, include_references=False),
        doc_type="lab",
    )
    assert any("Перед «Листинг А.1» нет упоминания в тексте" in i.message for i in issues_missing)


def test_practice_review_mid_sentence_lowercase_and_acronym_preservation() -> None:
    title = TitleData(
        student_name="Е. В. Авдошин",
        student_group="4517",
        year="2026",
    )
    extra = DocExtraMeta(
        org_name="ООО «ТехноСофт»",
        practice_kind="учебная",
        practice_start_date="01.02.2026",
        practice_end_date="01.06.2026",
        review_characteristic="Выполнял работу чётко и самостоятельно",
        external_org_work_quality="Добросовестно и в установленные сроки",
        external_org_personal_qualities="SQL-ориентированным и дисциплинированным специалистом",
        review_remarks="Отсутствуют",
        review_grade="отлично",
    )
    doc = build_practice_review_document(title, extra)
    full_text = _collect_all_text(doc)
    assert "Е. В. Авдошин выполнял работу чётко и самостоятельно." in full_text
    assert "выполнял добросовестно и в установленные сроки." in full_text
    assert "Показал себя SQL-ориентированным и дисциплинированным специалистом." in full_text
    assert "Замечания о прохождении практики: отсутствуют." in full_text


def test_practice_title_department_underline_and_profile_name_centered() -> None:
    # 1. Проверка самого шаблона practice_title.docx
    tpl_doc = Document(str(get_asset_path("templates", "practice_title.docx")))
    tpl_dept_p = next(p for p in tpl_doc.paragraphs if "Кафедра" in p.text)
    tpl_p_bdr = tpl_dept_p._p.find(qn("w:pPr")).find(qn("w:pBdr"))
    assert tpl_p_bdr is not None and tpl_p_bdr.find(qn("w:bottom")) is not None
    assert tpl_doc.tables[4].rows[4].cells[3].paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.CENTER

    # 2. Проверка сгенерированного титульного листа отчёта по практике
    title = TitleData(
        department="62",
        work_title="Разработка веб-приложения",
        teacher_position="доцент",
        teacher_name="И. И. Иванов",
        student_group="4517",
        student_name="Е. В. Авдошин",
        year="2026",
    )
    extra = DocExtraMeta(
        direction_code="09.03.03",
        direction_name="Прикладная информатика",
        profile_code="01",
        profile_name="Прикладная информатика в экономике",
    )
    out_doc = build_title_document(title, doc_type="internship", extra_meta=extra)
    dept_p = next(p for p in out_doc.paragraphs if "Кафедра" in p.text)
    p_bdr = dept_p._p.find(qn("w:pPr")).find(qn("w:pBdr"))
    assert p_bdr is not None and p_bdr.find(qn("w:bottom")) is not None
    prof_name_cell = out_doc.tables[4].rows[4].cells[3]
    assert prof_name_cell.text.strip() == "Прикладная информатика в экономике"
    assert prof_name_cell.paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.CENTER
