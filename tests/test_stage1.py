"""Stage 1 tests: models, presets, .gostrep IO, and title page generator."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from core.models import (
    AssetSlot,
    BlockType,
    DocBlock,
    ProjectDraft,
    ReportDocument,
    ReportOptions,
    TitleData,
)
from core.presets import default_presets, load_presets, save_presets
from core.project_io import load_project, save_project
from core.title_generator import (
    DEFAULT_TEMPLATE_PATH,
    build_title_document,
    export_title_only,
)


def _count_page_breaks(doc: Document) -> int:
    count = 0
    for br in doc.element.body.findall(".//" + qn("w:br")):
        if br.get(qn("w:type")) == "page":
            count += 1
    return count


def test_models_roundtrip_all_block_types() -> None:
    blocks = [
        DocBlock(block_type=BlockType.SECTION, number="1", text="Цель работы"),
        DocBlock(block_type=BlockType.SUBSECTION, number="1.1", text="Задачи"),
        DocBlock(block_type=BlockType.ITEM_HEADING, number="1.1.1", level=3, text="Детализация"),
        DocBlock(block_type=BlockType.PARAGRAPH, text="Основной абзац."),
        DocBlock(block_type=BlockType.NOTE, text="Пояснение к тексту.", meta={"mode": "single"}),
        DocBlock(
            block_type=BlockType.TERM_TABLE,
            rows=[["АЦП", "аналого-цифровой преобразователь"]],
            meta={"kind": "abbreviations"},
        ),
        DocBlock(
            block_type=BlockType.LIST_ITEM,
            text="Пункт списка",
            level=2,
            ordered=True,
            list_index=1,
        ),
        DocBlock(
            block_type=BlockType.TABLE,
            number="1.1",
            caption="Результаты замеров",
            rows=[["N", "Время"], ["100", "0.5"]],
        ),
        DocBlock(
            block_type=BlockType.LISTING,
            number="1.1",
            caption="Реализация стека",
            language="python",
            text="class Stack:\n    pass",
        ),
        DocBlock(
            block_type=BlockType.FIGURE_GROUP,
            slot_id="fig_1",
            caption="Результат работы программы",
            items=[{"path": "img1.png", "caption": "Запуск"}],
        ),
        DocBlock(
            block_type=BlockType.FORMULA_BLOCK,
            number="1.1",
            text=r"T(n) = \frac{n(n-1)}{2}",
        ),
        DocBlock(block_type=BlockType.FIGURE, slot_id="figure_1", number="1"),
        DocBlock(
            block_type=BlockType.DIAGRAM,
            number="2",
            caption="Схема алгоритма",
            language="gost-flow",
            text="start: начало\nend: конец",
            meta={"engine": "gost-flow"},
        ),
        DocBlock(block_type=BlockType.EXTERNAL_LISTING, slot_id="listing_1"),
        DocBlock(block_type=BlockType.EXTERNAL_TABLE, slot_id="table_1"),
        DocBlock(
            block_type=BlockType.PAGE_BREAK_SECTION,
            text="Выводы",
            meta={"centered": False},
        ),
        DocBlock(
            block_type=BlockType.APPENDIX,
            number="А",
            text="Исходный код",
            level=1,
        ),
    ]
    report = ReportDocument(
        title=TitleData(work_number="3", work_title="Графы"),
        options=ReportOptions(include_toc=True, include_references=True),
        blocks=blocks,
        slots=[
            AssetSlot(
                slot_id="fig_1",
                kind="figure",
                label="Скриншот вывода",
                raw_marker="[ВСТАВИТЬ СКРИНШОТ: Скриншот вывода]",
                files=["C:/tmp/screen1.png"],
            )
        ],
        references=["Кормен Т. Алгоритмы: построение и анализ."],
    )

    restored = ReportDocument.from_dict(report.to_dict())
    assert restored == report
    assert {b.block_type for b in restored.blocks} == set(BlockType)


def test_presets_defaults_and_crud(tmp_path: Path) -> None:
    presets_file = tmp_path / "presets.json"

    loaded_missing = load_presets(presets_file)
    assert loaded_missing == default_presets()
    assert loaded_missing.student.student_name == "Е. В. Авдошин"
    assert loaded_missing.student.student_group == "4517"
    assert loaded_missing.student.department == "41"
    assert loaded_missing.student.year == "2026"

    loaded_missing.add_teacher("Н. А. Соловьева", "Старший преподаватель")
    loaded_missing.add_teacher("И. И. Иванов", "Доцент")
    loaded_missing.add_teacher("и. и. иванов", "Профессор")  # updates existing
    assert len(loaded_missing.teachers) == 2
    assert loaded_missing.teachers[1].position == "Профессор"

    loaded_missing.add_course("Алгоритмы и структуры данных", "по дисциплине:")
    loaded_missing.add_course("Операционные системы", "по курсу:")
    assert loaded_missing.remove_teacher("Н. А. Соловьева") is True
    assert loaded_missing.remove_teacher("Несуществующий") is False
    assert loaded_missing.remove_course("Операционные системы") is True

    save_presets(loaded_missing, presets_file)
    reloaded = load_presets(presets_file)
    assert reloaded == loaded_missing
    assert len(reloaded.teachers) == 1
    assert reloaded.teachers[0].name == "И. И. Иванов"
    assert len(reloaded.courses) == 1
    assert reloaded.courses[0].name == "Алгоритмы и структуры данных"


def test_project_io_gostrep_roundtrip(tmp_path: Path) -> None:
    draft = ProjectDraft(
        title=TitleData(
            department="42",
            teacher_position="Доцент",
            teacher_name="А. Б. Петров",
            work_type="ПРАКТИЧЕСКОЙ",
            work_number="4",
            work_title="Проектирование базы данных",
            course_label="по курсу:",
            course_name="Базы данных",
            student_group="4517",
            student_name="Е. В. Авдошин",
            year="2026",
        ),
        options=ReportOptions(
            include_toc=True,
            include_references=True,
            include_title_page=True,
            syntax_highlight=True,
        ),
        markdown="# 1 Цель работы\n\nИзучить SQL.\n\n[ВСТАВИТЬ СКРИНШОТ: Схема БД]",
        assets={"fig_1": ["C:/images/schema_1.png", "C:/images/schema_2.png"]},
    )

    saved_path = save_project(draft, tmp_path / "lab4_draft")
    assert saved_path.suffix == ".gostrep"
    assert saved_path.exists()

    loaded = load_project(saved_path)
    assert loaded == draft


def test_title_generator_lab_and_practical_and_single_page(tmp_path: Path) -> None:
    assert DEFAULT_TEMPLATE_PATH.exists()

    # 1. Practical work + "по курсу:" + standalone single-page export
    practical_title = TitleData(
        department="43",
        teacher_position="Доцент",
        teacher_name="П. С. Сидоров",
        work_type="ПРАКТИЧЕСКОЙ",
        work_number="5",
        work_title="Анализ сетевых протоколов",
        course_label="по курсу:",
        course_name="Компьютерные сети",
        student_group="4517",
        student_name="Е. В. Авдошин",
        year="2026",
    )

    out_file = tmp_path / "title_only.docx"
    export_title_only(practical_title, out_file)
    assert out_file.exists()

    doc = Document(str(out_file))
    # Must stay strictly on 1 page: no page breaks and no report body from page 2
    assert _count_page_breaks(doc) == 0
    assert len(doc.tables) == 3

    # Verify all substituted fields
    assert doc.paragraphs[1].text == "КАФЕДРА № 43"
    assert doc.tables[0].rows[0].cells[0].paragraphs[0].text == "Доцент"
    assert doc.tables[0].rows[0].cells[4].paragraphs[0].text == "П. С. Сидоров"
    assert (
        doc.tables[1].rows[0].cells[0].paragraphs[0].text
        == "ОТЧЕТ О ПРАКТИЧЕСКОЙ РАБОТЕ № 5"
    )
    assert (
        doc.tables[1].rows[1].cells[0].paragraphs[0].text
        == "Анализ сетевых протоколов"
    )
    assert (
        doc.tables[1].rows[2].cells[0].paragraphs[0].text
        == "по курсу: Компьютерные сети"
    )
    assert doc.tables[2].rows[0].cells[1].paragraphs[0].text == "4517"
    assert doc.tables[2].rows[0].cells[5].paragraphs[0].text == "Е. В. Авдошин"
    assert doc.paragraphs[8].text == "Санкт-Петербург 2026"

    # Verify preserved template formatting (sizes, alignment, signature lines)
    assert doc.paragraphs[1].alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert doc.paragraphs[1].runs[0].font.size.pt == 12.0
    assert doc.tables[1].rows[0].cells[0].paragraphs[0].runs[0].font.size.pt == 14.0
    assert doc.tables[1].rows[1].cells[0].paragraphs[0].runs[0].font.size.pt == 14.0
    assert doc.tables[1].rows[2].cells[0].paragraphs[0].runs[0].font.size.pt == 12.0
    assert doc.sections[0].different_first_page_header_footer is True

    # 2. Lab work + "по дисциплине:" + include_page_break=True for full reports
    lab_title = TitleData(
        department="41",
        teacher_position="Старший преподаватель",
        teacher_name="Н. А. Соловьева",
        work_type="ЛАБОРАТОРНОЙ",
        work_number="2",
        work_title="Структуры данных",
        course_label="по дисциплине:",
        course_name="«Алгоритмы и структуры данных»",
        student_group="4517",
        student_name="Е. В. Авдошин",
        year="2026",
    )
    full_doc = build_title_document(lab_title, include_page_break=True)
    assert _count_page_breaks(full_doc) == 1
    assert (
        full_doc.tables[1].rows[0].cells[0].paragraphs[0].text
        == "ОТЧЕТ О ЛАБОРАТОРНОЙ РАБОТЕ № 2"
    )
    assert (
        full_doc.tables[1].rows[2].cells[0].paragraphs[0].text
        == "по дисциплине: «Алгоритмы и структуры данных»"
    )
