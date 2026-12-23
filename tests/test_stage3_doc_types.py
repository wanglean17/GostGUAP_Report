"""Тесты Этапа 3/6 v2.0.0: doc_types, шаблоны титульников, бланки заданий, prompt_builder и validator."""

from __future__ import annotations

import ast
import json
from pathlib import Path

from docx import Document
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
    get_doc_type_spec,
    list_doc_types,
    parse_extra_meta,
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
    assert set(DOC_TYPES.keys()) == {
        "lab",
        "practice_work",
        "coursework",
        "internship",
        "control_work",
        "essay",
    }
    assert len(list_doc_types()) == 6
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


def test_suggest_student_cases_basic() -> None:
    gen, ins = suggest_student_cases("Е. В. Авдошин")
    assert "Авдошина" in gen
    assert "Авдошиным" in ins
    gen2, ins2 = suggest_student_cases("Иванова Анна Сергеевна")
    assert "Ивановой" in gen2
    assert "Ивановой" in ins2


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


def test_practice_assignment_calendar_and_agreed_variants() -> None:
    title = TitleData(
        teacher_position="Доцент",
        teacher_name="О. О. Жаринов",
        work_title="Методы обработки данных на Python",
        student_group="4517",
        student_name="Е. В. Авдошин",
        year="2026",
    )
    # 1. Без календарного плана и без внешней организации
    extra_basic = DocExtraMeta(
        practice_kind="учебная",
        practice_type="ознакомительная",
        student_name_gen="Авдошина Егора Владимировича",
        direction_code="09.03.03",
        direction_name="Прикладная информатика",
        due_date="01.06.2026",
        use_calendar_plan=False,
        has_external_org=False,
    )
    doc_basic = build_practice_assignment_document(title, extra_basic)
    text_basic = _collect_all_text(doc_basic)
    assert "Авдошина Егора Владимировича" in text_basic
    assert "СОГЛАСОВАНО" not in text_basic
    assert len(doc_basic.tables) == 0

    # 2. С календарным планом и внешней организацией
    extra_full = DocExtraMeta(
        practice_kind="производственная",
        practice_type="технологическая",
        student_name_gen="Авдошина Егора Владимировича",
        direction_code="09.03.03",
        direction_name="Прикладная информатика",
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
    assert "СОГЛАСОВАНО" in text_full
    assert "П. П. Петров" in text_full
    assert len(doc_full.tables) == 1
    cal_tbl = doc_full.tables[0]
    assert len(cal_tbl.rows) == 4  # 2 строки шапки + 2 этапа
    assert "Срок выполнения" in cal_tbl.cell(0, 2).text
    assert "по плану" in cal_tbl.cell(1, 2).text
    assert "фактически" in cal_tbl.cell(1, 3).text
    assert "Реализация модуля" in text_full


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

    # Проверяем, что только один w:framePr остался (на титульнике)
    frame_count = len(doc.element.body.findall(".//" + qn("w:framePr")))
    assert frame_count == 1

    # Режим separate + внешний отзыв для практики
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
    assert "отлично" in rev_text
    assert "М.П." in rev_text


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
