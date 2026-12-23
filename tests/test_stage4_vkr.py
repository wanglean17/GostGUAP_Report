"""Автотесты Этапа 4/6 (v2.0.0): пакет ВКР (титульники, задания, отзывы, рецензии, промты, валидатор)."""

from __future__ import annotations

import ast
from pathlib import Path
from unittest.mock import patch

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from core.blank_generator import (
    build_assignment_document,
    build_vkr_review_document,
    build_vkr_supervisor_review_document,
)
from core.doc_types import (
    DocExtraMeta,
    VkrConsultant,
    get_doc_type_spec,
    list_doc_types,
    resolve_vkr_reviewer_enabled,
    strip_outer_quotes,
    suggest_output_filename,
    suggest_student_cases,
    suggest_student_cases_dict,
    suggest_student_dative,
)
from core.docx_builder import build_report, export_vkr_bundle
from core.models import ProjectDraft, ReportDocument, ReportOptions, TitleData
from core.office_backend import OfficeBackendStatus, PostprocessResult
from core.parser import parse_markdown
from core.project_io import load_project, save_project
from core.prompt_builder import (
    PromptParams,
    build_prompt,
    extract_report_context_for_abstract,
)
from core.title_generator import build_title_document
from core.validator import IssueLevel, validate_report


VKR_TYPES = ("vkr_bachelor", "vkr_master", "vkr_spec_work", "vkr_spec_project")


def _sample_title(work_title: str = "Разработка системы автоматизации отчётов по ГОСТ") -> TitleData:
    return TitleData(
        department="41",
        work_title=work_title,
        teacher_position="доцент, канд. техн. наук",
        teacher_name="И. И. Петров",
        student_group="4517",
        student_name="Е. В. Авдошин",
        year="2026",
    )


def _sample_extra(**overrides) -> DocExtraMeta:
    base = DocExtraMeta(
        head_of_dept_position="проф., д-р техн. наук",
        head_of_dept_name="А. А. Сидоров",
        order_date="15 мая 2026 г.",
        order_number="05-123/26",
        direction_code="09.03.03",
        direction_name="Прикладная информатика",
        profile_code="01",
        profile_name="Прикладная информатика",
        student_fio_dative="Авдошину Егору Владимировичу",
        student_name_ins="Авдошиным Егором Владимировичем",
        due_date="«10» июня 2026 г.",
        vkr_goal="Разработать программный комплекс автоматизированного оформления отчётов.",
        vkr_tasks="1) Проанализировать требования ГОСТ; 2) Спроектировать архитектуру; 3) Реализовать и протестировать ПО.",
        vkr_contents="Введение, Глава 1, Глава 2, Глава 3, Заключение, Приложения.",
        vkr_consultants=[
            VkrConsultant("Экономика", "доц., канд. экон. наук", "Е. Е. Козлова"),
            VkrConsultant("Охрана труда", "ст. преп.", "М. М. Орлов"),
            VkrConsultant("Конструирование", "доц., канд. техн. наук", "П. П. Волков"),
        ],
        vkr_spec_initial_data="Техническое задание и стандарты ГОСТ 7.32-2017.",
        vkr_spec_sections="Анализ, проектирование, реализация, испытания.",
        vkr_spec_bib_search="Обзор публикаций за последние 5 лет.",
        vkr_spec_design_tech="Разработка конструкторской документации и схемы.",
        vkr_spec_economics="Расчёт себестоимости и срока окупаемости.",
        vkr_spec_safety="Анализ опасных факторов и норм эргономики.",
        vkr_spec_drawings="Структурная схема (А1), алгоритм работы (А1).",
        antiplagiat_system="Антиплагиат.ВУЗ",
        antiplagiat_date="«08» июня 2026 г.",
        antiplagiat_percent="86%",
        vkr_sup_actuality="Тема работы является актуальной для автоматизации документооборота.",
        vkr_sup_goal_tasks="Цель и задачи сформулированы чётко и достигнуты в полном объёме.",
        vkr_sup_overall_eval="Работа выполнена на высоком инженерном уровне.",
        vkr_sup_independence="Студент проявил высокую самостоятельность при разработке архитектуры.",
        vkr_sup_literacy="Оформление соответствует ГОСТ 7.32-2017.",
        vkr_sup_activity="Все этапы выполнены своевременно и ответственно.",
        vkr_sup_conclusion="Рекомендуется оценка «отлично» и допуск к защите.",
        reviewer_position="гл. инженер ООО «ТехноСофт», канд. техн. наук",
        reviewer_name="В. В. Смирнов",
        vkr_rec_actuality="Актуальность обусловлена ростом требований к качеству технической документации.",
        vkr_rec_structure="Структура работы логична и последовательна.",
        vkr_rec_strengths="Высокая степень автоматизации и наличие тестов.",
        vkr_rec_weaknesses="Незначительные стилистические шероховатости во второй главе.",
        vkr_rec_conclusion="ВКР полностью соответствует требованиям ФГОС.",
        vkr_rec_grade="Заслуживает оценки «отлично».",
    )
    for k, v in overrides.items():
        setattr(base, k, v)
    return base


def _doc_all_text(doc: Document) -> str:
    parts = [p.text for p in doc.paragraphs]
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                parts.append(cell.text)
    return "\n".join(parts)


def test_vkr_registry_defaults_and_filenames() -> None:
    ids = {s.id for s in list_doc_types(category="vkr")}
    assert ids == set(VKR_TYPES)

    for dt in VKR_TYPES:
        spec = get_doc_type_spec(dt)
        assert spec.is_vkr is True
        assert spec.supports_team_authors is False
        assert spec.has_assignment_blank is True
        assert spec.default_profile_id == "guap_gost_14"
        assert spec.prompt_mode == "project"
        assert spec.recommend_toc is True
        assert spec.recommend_abstract is True

    assert get_doc_type_spec("vkr_bachelor").min_references == 15
    assert get_doc_type_spec("vkr_master").min_references == 20
    assert get_doc_type_spec("vkr_spec_work").min_references == 15
    assert get_doc_type_spec("vkr_spec_project").min_references == 15

    # Дефолты рецензии
    assert resolve_vkr_reviewer_enabled("vkr_bachelor", DocExtraMeta()) is False
    assert resolve_vkr_reviewer_enabled("vkr_master", DocExtraMeta()) is True
    assert resolve_vkr_reviewer_enabled("vkr_spec_work", DocExtraMeta()) is True
    assert resolve_vkr_reviewer_enabled("vkr_spec_project", DocExtraMeta()) is True
    # Явное переопределение
    assert resolve_vkr_reviewer_enabled("vkr_bachelor", DocExtraMeta(include_vkr_reviewer_report=True)) is True
    assert resolve_vkr_reviewer_enabled("vkr_master", DocExtraMeta(include_vkr_reviewer_report=False)) is False

    t = _sample_title()
    assert suggest_output_filename("vkr_bachelor", t) == "ВКР_Бакалавр_4517.docx"
    assert suggest_output_filename("vkr_master", t) == "ВКР_Магистр_4517.docx"
    assert suggest_output_filename("vkr_spec_work", t) == "Дипломная_работа_4517.docx"
    assert suggest_output_filename("vkr_spec_project", t) == "Дипломный_проект_4517.docx"
    assert suggest_output_filename("vkr_bachelor", t, standalone_title=True) == "Титульник_ВКР_Бакалавр_4517.docx"
    assert suggest_output_filename("vkr_spec_project", t, standalone_title=True) == "Титульник_Дипломный_проект_4517.docx"


def test_student_dative_and_backward_compatible_cases() -> None:
    # Совместимость со старым 2-кортежем
    assert suggest_student_cases("Авдошин Егор Владимирович") == (
        "Авдошина Егора Владимировича",
        "Авдошиным Егором Владимировичем",
    )
    assert suggest_student_dative("Авдошин Егор Владимирович") == "Авдошину Егору Владимировичу"
    assert suggest_student_dative("Иванова Анна Сергеевна") == "Ивановой Анне Сергеевне"
    assert suggest_student_dative("Волкова Мария Игоревна") == "Волковой Марии Игоревне"
    assert suggest_student_dative("Козловский Олег Павлович") == "Козловскому Олегу Павловичу"
    assert suggest_student_dative("Шевченко Тарас Григорьевич") == "Шевченко Тарасу Григорьевичу"

    d = suggest_student_cases_dict("Авдошин Егор Владимирович")
    assert set(d.keys()) == {"genitive", "dative", "instrumental"}
    assert d["dative"] == "Авдошину Егору Владимировичу"
    assert strip_outer_quotes("«Разработка системы»") == "Разработка системы"
    assert strip_outer_quotes('"Анализ данных"') == "Анализ данных"


@pytest.mark.parametrize(
    "doc_type, expected_heading, expected_verb, expected_dir_label, expected_consultants",
    [
        ("vkr_bachelor", "БАКАЛАВРСКАЯ РАБОТА", "выполнена", "по направлению подготовки", 0),
        ("vkr_master", "МАГИСТЕРСКАЯ ДИССЕРТАЦИЯ", "выполнена", "по направлению подготовки", 0),
        ("vkr_spec_work", "ДИПЛОМНАЯ РАБОТА", "выполнена", "по специальности", 2),
        ("vkr_spec_project", "ДИПЛОМНЫЙ ПРОЕКТ", "выполнен", "по специальности", 3),
    ],
)
def test_vkr_titles_and_assignments(
    doc_type: str,
    expected_heading: str,
    expected_verb: str,
    expected_dir_label: str,
    expected_consultants: int,
) -> None:
    title = _sample_title("«Разработка системы автоматизации отчётов по ГОСТ»")
    extra = _sample_extra()
    t_doc = build_title_document(title, include_page_break=False, doc_type=doc_type, extra_meta=extra)
    txt = _doc_all_text(t_doc)

    # Шапка строго CENTER (без JUSTIFY)
    for p in t_doc.paragraphs[:3]:
        assert p.alignment == WD_ALIGN_PARAGRAPH.CENTER

    assert expected_heading in txt
    assert expected_verb in txt
    if expected_verb == "выполнен":
        assert "выполнена" not in txt
    assert expected_dir_label in txt
    assert "««" not in txt and "»»" not in txt
    assert "Авдошиным Егором Владимировичем" in txt
    assert "А. А. Сидоров" in txt
    assert "Санкт-Петербург 2026" in txt

    # Город прижат к нижнему полю через framePr
    last_frame = any(
        p._p.find(qn("w:pPr")) is not None and p._p.find(qn("w:pPr")).find(qn("w:framePr")) is not None
        for p in t_doc.paragraphs
        if "Санкт-Петербург" in p.text
    )
    assert last_frame is True

    if expected_consultants >= 2:
        assert "Консультанты" in txt
        assert "Е. Е. Козлова" in txt
        assert "М. М. Орлов" in txt
    if expected_consultants == 3:
        assert "П. П. Волков" in txt

    # Бланк задания
    a_doc = build_assignment_document(doc_type, title, extra)
    assert a_doc is not None
    atxt = _doc_all_text(a_doc)
    for p in a_doc.paragraphs[:3]:
        assert p.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert "Авдошину Егору Владимировичу" in atxt
    assert "05-123/26" in atxt
    assert "««" not in atxt and "»»" not in atxt
    assert "«10» июня 2026 г." in atxt
    if doc_type in ("vkr_bachelor", "vkr_master"):
        assert "программный комплекс" in atxt
    else:
        assert "Техническое задание" in atxt
    if doc_type == "vkr_spec_project":
        assert "4 Задачи конструирования и технологии" in atxt
        assert "Разработка конструкторской документации" in atxt


def test_vkr_embed_order_and_separate_bundle(tmp_path: Path) -> None:
    md = (
        "## РЕФЕРАТ\n\n[АВТОСТАТИСТИКА РЕФЕРАТА]\n\n"
        "КЛЮЧЕВЫЕ СЛОВА: АЛГОРИТМ, ГОСТ.\n\n"
        "## ВВЕДЕНИЕ\n\nАктуальность темы.\n\n"
        "## 1 Основная часть\n\nТекст раздела [1].\n\n"
        "## ЗАКЛЮЧЕНИЕ\n\nИтоги.\n\n"
        "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n\n"
        "1. ГОСТ 7.32-2017. – М. : Стандартинформ, 2017. – 28 с.\n"
    )
    parsed = parse_markdown(md)
    title = _sample_title()
    extra_embed = _sample_extra(assignment_blank_mode="embed")
    opts = ReportOptions(include_title_page=True, include_toc=True, include_references=True, body_font_size=14)
    report_embed = ReportDocument(
        title=title,
        options=opts,
        blocks=parsed.document.blocks,
        references=parsed.document.references,
        doc_type="vkr_bachelor",
        extra_meta=extra_embed.to_dict(),
    )
    out_embed = build_report(report_embed, tmp_path / "embed.docx")
    emb_doc = Document(str(out_embed))
    all_txt = _doc_all_text(emb_doc)
    pos_title = all_txt.find("БАКАЛАВРСКАЯ РАБОТА")
    pos_task = all_txt.find("ЗАДАНИЕ НА ВЫПОЛНЕНИЕ БАКАЛАВРСКОЙ РАБОТЫ")
    pos_abs = all_txt.find("РЕФЕРАТ")
    pos_toc = all_txt.find("СОДЕРЖАНИЕ")
    pos_intro = all_txt.find("ВВЕДЕНИЕ")
    assert 0 <= pos_title < pos_task < pos_abs < pos_toc < pos_intro

    # Пакетный экспорт в separate-режиме (c моком MS Word)
    extra_sep = _sample_extra(assignment_blank_mode="separate", include_vkr_reviewer_report=True)
    report_sep = ReportDocument(
        title=title,
        options=opts,
        blocks=parsed.document.blocks,
        references=parsed.document.references,
        doc_type="vkr_bachelor",
        extra_meta=extra_sep.to_dict(),
    )
    fake_status = OfficeBackendStatus(word_available=True, mode="word")
    with patch("core.office_backend.postprocess_docx") as mock_pp:
        mock_pp.return_value = PostprocessResult(
            docx_path=tmp_path / "bundle" / "ВКР_Бакалавр_4517.docx",
            backend_used="word",
            toc_updated=True,
        )
        res = export_vkr_bundle(
            report_sep,
            tmp_path / "bundle",
            update_fields=True,
            backend_status=fake_status,
        )
    assert res.fields_updated is True
    assert res.backend_used == "word"
    mock_pp.assert_called_once()
    names = {p.name for p, _ in res.created_files}
    assert names == {
        "ВКР_Бакалавр_4517.docx",
        "ВКР_Бакалавр_4517_Задание.docx",
        "ВКР_Бакалавр_4517_Отзыв_руководителя.docx",
        "ВКР_Бакалавр_4517_Рецензия.docx",
    }
    for p, _ in res.created_files:
        assert p.is_file()


def test_vkr_supervisor_review_and_reviewer_report() -> None:
    title = _sample_title("«Нейросетевой классификатор»")
    extra_filled = _sample_extra()
    sup_doc = build_vkr_supervisor_review_document("vkr_master", title, extra_filled)
    stxt = _doc_all_text(sup_doc)
    assert "РУКОВОДИТЕЛЯ\nНА ВЫПУСКНУЮ" in stxt or "РУКОВОДИТЕЛЯ" in stxt and "НА ВЫПУСКНУЮ" in stxt
    assert "РУКОВОДИТЕЛЯНА" not in stxt
    assert "по направлению подготовки" in stxt
    assert "Антиплагиат.ВУЗ" in stxt
    assert "86%" in stxt and "86%%" not in stxt
    assert "ограниченным доступом" in stxt
    assert "««" not in stxt and "»»" not in stxt
    # При всех заполненных 7 пунктах не должно остаться пустых таблиц разлиновки
    # (только 3 таблицы шапки + 1 таблица подписи = 4 таблицы!)
    assert len(sup_doc.tables) == 4

    rev_doc = build_vkr_review_document("vkr_spec_project", title, extra_filled)
    rtxt = _doc_all_text(rev_doc)
    assert "РЕЦЕНЗИЯ НА ВЫПУСКНУЮ КВАЛИФИКАЦИОННУЮ РАБОТУ" in rtxt
    assert "по специальности" in rtxt
    assert "В. В. Смирнов" in rtxt
    assert len(rev_doc.tables) == 4

    # При пустых полях — чистые бланки с линиями для заполнения
    sup_empty = build_vkr_supervisor_review_document("vkr_bachelor", title, DocExtraMeta())
    assert len(sup_empty.tables) > 4
    rev_empty = build_vkr_review_document("vkr_bachelor", title, DocExtraMeta())
    assert len(rev_empty.tables) > 4


def test_vkr_project_roundtrip(tmp_path: Path) -> None:
    extra = _sample_extra(include_vkr_reviewer_report=False)
    draft = ProjectDraft(
        title=_sample_title(),
        options=ReportOptions(include_toc=True, body_font_size=14),
        markdown="## РЕФЕРАТ\n\n[АВТОСТАТИСТИКА РЕФЕРАТА]\n",
        doc_type="vkr_spec_project",
        extra_meta=extra.to_dict(),
    )
    proj = tmp_path / "diploma.gostrep"
    save_project(draft, proj)
    loaded = load_project(proj)
    assert loaded.doc_type == "vkr_spec_project"
    lm = DocExtraMeta.from_dict(loaded.extra_meta)
    assert lm.order_number == "05-123/26"
    assert lm.student_fio_dative == "Авдошину Егору Владимировичу"
    assert len(lm.vkr_consultants) == 3
    assert lm.vkr_consultants[2].name == "П. П. Волков"
    assert lm.include_vkr_reviewer_report is False
    assert lm.antiplagiat_percent == "86%"


def test_vkr_prompt_builder_abstract_context_and_validator() -> None:
    md = (
        "## ВВЕДЕНИЕ\n\nАктуальность разработки инструмента оформления отчётов.\n\n"
        "## 1 Анализ\n\nТаблица 1 – Сравнение\n| A | B |\n|---|---|\n| 1 | 2 |\n\n"
        "## ЗАКЛЮЧЕНИЕ\n\nРазработана система и проведены испытания.\n\n"
        "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n\n"
        "1. ГОСТ 7.32-2017. – М. : Стандартинформ, 2017. – 28 с.\n"
    )
    ctx = extract_report_context_for_abstract(md)
    assert "1 табл." in ctx
    assert "1 источников" in ctx
    assert "ВВЕДЕНИЕ" in ctx
    assert "Актуальность разработки" in ctx
    assert "Разработана система" in ctx

    p_abs = build_prompt(
        PromptParams(
            doc_type="vkr_master",
            project_submode="chapter",
            target_section="Реферат (черновик по ГОСТ 7.32)",
            project_context=ctx,
        )
    )
    assert "[АВТОСТАТИСТИКА РЕФЕРАТА]" in p_abs
    assert "магистерской диссертации" in p_abs

    p_ide = build_prompt(
        PromptParams(
            doc_type="vkr_spec_project",
            project_submode="ide_agent",
            topic="Система управления",
        )
    )
    assert "[АВТОСТАТИСТИКА РЕФЕРАТА]" in p_ide
    assert "охраны труда" in p_ide

    # Валидатор: предупреждения про РЕФЕРАТ, СОДЕРЖАНИЕ и мин. число источников (15 / 20)
    parsed = parse_markdown(md)
    rep = ReportDocument(
        title=_sample_title(),
        options=ReportOptions(include_toc=False, include_references=True),
        blocks=parsed.document.blocks,
        references=parsed.document.references,
        doc_type="vkr_master",
    )
    issues = validate_report(rep, raw_markdown=md)
    msgs = [i.message for i in issues if i.level == IssueLevel.WARNING]
    assert any("РЕФЕРАТ" in m for m in msgs)
    assert any("СОДЕРЖАНИЕ" in m for m in msgs)
    assert any("20" in m for m in msgs)


def test_core_has_no_pyside6_imports() -> None:
    core_dir = Path("core")
    for py_file in core_dir.glob("*.py"):
        tree = ast.parse(py_file.read_text(encoding="utf-8-sig"), filename=str(py_file))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    assert not alias.name.startswith("PySide6"), f"PySide6 import in {py_file}"
            elif isinstance(node, ast.ImportFrom) and node.module:
                assert not node.module.startswith("PySide6"), f"PySide6 import in {py_file}"
