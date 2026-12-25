"""Автотесты Этапа 5/6 (v2.0.0): CLI-флаги, пакетный экспорт и round-trip docx_importer."""

from __future__ import annotations

import ast
import json
from pathlib import Path

from docx import Document
from PIL import Image
import pytest

from core.cli_runner import (
    EXIT_OK,
    EXIT_USAGE_OR_IO_ERROR,
    main as cli_main,
)
from core.doc_types import DOC_TYPES
from core.docx_builder import build_report
from core.docx_importer import import_docx_for_gost
from core.models import BlockType, ProjectDraft, ReportOptions, TitleData
from core.parser import parse_markdown
from core.profiles import ProfileManager
from core.project_io import save_project_bundle
from core.version import APP_VERSION


# ---------------------------------------------------------------------------
# 1. Изоляция PySide6 и версия 2.0.0
# ---------------------------------------------------------------------------


def _assert_no_pyside6_import(file_path: Path) -> None:
    tree = ast.parse(file_path.read_text(encoding="utf-8-sig"))
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                assert alias.name != "PySide6" and not alias.name.startswith("PySide6."), (
                    f"{file_path}: import {alias.name}"
                )
        elif isinstance(node, ast.ImportFrom):
            mod = node.module or ""
            assert mod != "PySide6" and not mod.startswith("PySide6."), (
                f"{file_path}: from {mod} import ..."
            )


def test_stage5_version_and_cli_no_pyside6() -> None:
    assert APP_VERSION == "2.1.0"
    for rel in ("cli.py", "core/cli_runner.py", "core/docx_importer.py"):
        _assert_no_pyside6_import(Path(rel))


# ---------------------------------------------------------------------------
# 2. Новые флаги CLI (--list-profiles, --list-doc-types, --profile, --doc-type, --export-bundle)
# ---------------------------------------------------------------------------


def test_cli_list_profiles_and_doc_types(capsys: pytest.CaptureFixture[str]) -> None:
    rc_prof = cli_main(["--list-profiles"])
    assert rc_prof == EXIT_OK
    out_prof = capsys.readouterr().out
    assert "guap_lab_12" in out_prof
    assert "guap_gost_14" in out_prof
    assert "guap_humanities_14" in out_prof

    rc_dt = cli_main(["--list-doc-types"])
    assert rc_dt == EXIT_OK
    out_dt = capsys.readouterr().out
    for dt_id in DOC_TYPES:
        assert dt_id in out_dt


def test_cli_profile_builtin_external_and_invalid(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    md_file = tmp_path / "sample.md"
    md_file.write_text(
        "# ВВЕДЕНИЕ\n\nТекст введения.\n\n## 1 Раздел\n\nОсновной абзац.\n\n# ЗАКЛЮЧЕНИЕ\n\nИтог.\n",
        encoding="utf-8",
    )

    # 1) Встроенный профиль guap_gost_14 (кегль 14 пт)
    out_builtin = tmp_path / "out_gost14.docx"
    rc = cli_main(["build", str(md_file), "-o", str(out_builtin), "--profile", "guap_gost_14"])
    assert rc == EXIT_OK
    assert out_builtin.is_file()
    doc14 = Document(str(out_builtin))
    body_p = next(p for p in doc14.paragraphs if "Основной абзац." in p.text)
    assert body_p.runs and round(body_p.runs[0].font.size.pt) == 14

    # 2) Внешний .json файл профиля (переопределим кегль и правое поле)
    base_prof = ProfileManager().get("guap_humanities_14")
    assert base_prof is not None
    ext_data = base_prof.to_dict()
    ext_data["id"] = "custom_cli_test"
    ext_data["name"] = "Кастомный CLI-профиль"
    ext_data["builtin"] = False
    ext_data["body_font_size"] = 14
    ext_data["margin_right_cm"] = 1.8
    ext_json = tmp_path / "my_profile.json"
    ext_json.write_text(json.dumps(ext_data, ensure_ascii=False, indent=2), encoding="utf-8")

    out_ext = tmp_path / "out_ext.docx"
    rc_ext = cli_main(["build", str(md_file), "-o", str(out_ext), "--profile", str(ext_json)])
    assert rc_ext == EXIT_OK
    doc_ext = Document(str(out_ext))
    assert abs(doc_ext.sections[0].right_margin.cm - 1.8) < 0.05

    # 3) Переопределение профиля поверх .gostrep (в проекте 12 пт -> переопределяем на guap_gost_14)
    gostrep_path = tmp_path / "proj12.gostrep"
    draft = ProjectDraft(
        title=TitleData(work_number="1", work_title="Тест переопределения", student_group="4517"),
        options=ReportOptions(body_font_size=12, profile_id="guap_lab_12"),
        markdown=md_file.read_text(encoding="utf-8"),
        assets={},
        profile_id="guap_lab_12",
    )
    save_project_bundle(draft, gostrep_path)
    out_override = tmp_path / "out_override.docx"
    rc_ov = cli_main(["build", str(gostrep_path), "-o", str(out_override), "--profile", "guap_gost_14"])
    assert rc_ov == EXIT_OK
    doc_ov = Document(str(out_override))
    body_ov = next(p for p in doc_ov.paragraphs if "Основной абзац." in p.text)
    assert body_ov.runs and round(body_ov.runs[0].font.size.pt) == 14

    # 4) Несуществующий ID профиля -> код 2 и понятная ошибка
    capsys.readouterr()
    rc_bad_id = cli_main(["build", str(md_file), "--profile", "no_such_profile_xyz"])
    assert rc_bad_id == EXIT_USAGE_OR_IO_ERROR
    err_id = capsys.readouterr().err
    assert "Неизвестный профиль" in err_id

    # 5) Битый JSON-файл профиля -> код 2
    broken_json = tmp_path / "broken_profile.json"
    broken_json.write_text("{broken json", encoding="utf-8")
    rc_bad_json = cli_main(["build", str(md_file), "--profile", str(broken_json)])
    assert rc_bad_json == EXIT_USAGE_OR_IO_ERROR
    err_json = capsys.readouterr().err
    assert "Некорректный JSON" in err_json


def test_cli_doc_type_validation_and_valid_values(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    md_file = tmp_path / "doc.md"
    md_file.write_text(
        "# ВВЕДЕНИЕ\n\nЦель.\n\n## 1 Основная часть\n\nТекст.\n\n# ЗАКЛЮЧЕНИЕ\n\nВывод.\n",
        encoding="utf-8",
    )

    # Неизвестный тип -> код 2 со списком допустимых типов
    rc_bad = cli_main(["build", str(md_file), "--doc-type", "invalid_type"])
    assert rc_bad == EXIT_USAGE_OR_IO_ERROR
    err = capsys.readouterr().err
    assert "Неизвестный тип работы" in err
    assert "vkr_master" in err
    assert "coursework" in err

    # Проверяем несколько валидных типов
    for dt in ("practice_work", "coursework", "essay", "vkr_bachelor"):
        out_p = tmp_path / f"out_{dt}.docx"
        rc = cli_main(["build", str(md_file), "-o", str(out_p), "--doc-type", dt])
        assert rc == EXIT_OK
        assert out_p.is_file() and out_p.stat().st_size > 1000
    capsys.readouterr()


def test_cli_export_bundle_vkr_internship_and_lab(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    md_vkr = (
        "# РЕФЕРАТ\n\n[АВТОСТАТИСТИКА РЕФЕРАТА]\n\n"
        "АВТОМАТИЗАЦИЯ, ГОСТ 7.32, PYTHON\n\nКраткое описание.\n\n"
        "# ВВЕДЕНИЕ\n\nАктуальность.\n\n"
        "## 1 Архитектура\n\nОписание решения.\n\n"
        "# ЗАКЛЮЧЕНИЕ\n\nИтоги работы.\n"
    )

    # 1) Комплект vkr_master (из .md + --title-json): ПЗ + Задание + Отзыв руководителя + Рецензия
    md_path = tmp_path / "vkr.md"
    md_path.write_text(md_vkr, encoding="utf-8")
    title_path = tmp_path / "vkr_title.json"
    title_path.write_text(
        json.dumps(
            {
                "work_title": "Автоматизация отчётности",
                "student_group": "4517М",
                "student_name": "И. И. Иванов",
                "teacher_name": "П. П. Петров",
                "department": "43",
                "year": "2026",
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    vkr_bundle_dir = tmp_path / "bundle_vkr"
    rc_vkr = cli_main(
        [
            "build",
            str(md_path),
            "--title-json",
            str(title_path),
            "--profile",
            "guap_gost_14",
            "--doc-type",
            "vkr_master",
            "--export-bundle",
            str(vkr_bundle_dir),
        ]
    )
    assert rc_vkr == EXIT_OK
    out_vkr = capsys.readouterr().out
    assert vkr_bundle_dir.is_dir()
    vkr_files = sorted(p.name for p in vkr_bundle_dir.glob("*.docx"))
    assert len(vkr_files) >= 3  # ПЗ + Отзыв руководителя + Рецензия (для магистратуры рецензия по умолч. вкл.)
    assert any("Отзыв_руководителя" in n for n in vkr_files)
    assert any("Рецензия" in n for n in vkr_files)
    assert "Комплект собран" in out_vkr

    # 2) Комплект internship из .gostrep с отдельным заданием и отзывом профильной организации
    intern_gostrep = tmp_path / "intern.gostrep"
    intern_draft = ProjectDraft(
        title=TitleData(
            work_title="Учебная практика",
            student_group="4517",
            student_name="И. И. Иванов",
            teacher_name="П. П. Петров",
            department="43",
        ),
        options=ProfileManager().get("guap_gost_14").apply_to_options(ReportOptions()),
        markdown="# ВВЕДЕНИЕ\n\nЦель практики.\n\n## 1 Выполнение\n\nХод практики.\n\n# ЗАКЛЮЧЕНИЕ\n\nИтоги.\n",
        assets={},
        doc_type="internship",
        profile_id="guap_gost_14",
        extra_meta={
            "include_assignment_blank": True,
            "assignment_blank_mode": "separate",
            "has_external_org": True,
            "external_org_name": "ООО «ТестТех»",
        },
    )
    save_project_bundle(intern_draft, intern_gostrep)
    intern_bundle_dir = tmp_path / "bundle_intern"
    rc_int = cli_main(
        ["build", str(intern_gostrep), "--export-bundle", str(intern_bundle_dir)]
    )
    assert rc_int == EXIT_OK
    out_int = capsys.readouterr().out
    intern_files = sorted(p.name for p in intern_bundle_dir.glob("*.docx"))
    assert len(intern_files) == 3  # Отчёт + _Задание + _Отзыв_организации
    assert any(n.endswith("_Задание.docx") for n in intern_files)
    assert any(n.endswith("_Отзыв_организации.docx") for n in intern_files)
    assert "Отзыв_организации" in out_int

    # 3) Простой тип lab -> ровно 1 основной .docx с именем из suggest_output_filename
    lab_bundle_dir = tmp_path / "bundle_lab"
    rc_lab = cli_main(
        [
            "build",
            str(md_path),
            "--doc-type",
            "lab",
            "--profile",
            "guap_lab_12",
            "--export-bundle",
            str(lab_bundle_dir),
        ]
    )
    assert rc_lab == EXIT_OK
    lab_files = list(lab_bundle_dir.glob("*.docx"))
    assert len(lab_files) == 1
    assert lab_files[0].name.startswith("Отчет_ЛР")
    capsys.readouterr()


# ---------------------------------------------------------------------------
# 3. Полный round-trip тест core/docx_importer.py для всех конструкций v2.0.0
# ---------------------------------------------------------------------------


def test_docx_importer_v2_full_roundtrip(tmp_path: Path) -> None:
    img1 = tmp_path / "arch.png"
    img2 = tmp_path / "appendix_schema.png"
    Image.new("RGB", (240, 120), "white").save(img1)
    Image.new("RGB", (240, 120), "lightgray").save(img2)

    source_md = (
        "# РЕФЕРАТ\n\n"
        "[АВТОСТАТИСТИКА РЕФЕРАТА]\n\n"
        "АВТОМАТИЗАЦИЯ, ГОСТ 7.32, PYTHON, DOCX\n\n"
        "Объектом исследования является система генерации учебных отчётов.\n\n"
        "# ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ\n\n"
        "АСТ — абстрактное синтаксическое дерево документа.\n"
        "Линтер — инструмент статического анализа текста.\n\n"
        "# ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ\n\n"
        "ГУАП — Государственный университет аэрокосмического приборостроения.\n"
        "ЭВМ — электронная вычислительная машина.\n\n"
        "# ВВЕДЕНИЕ\n\n"
        "Актуальность работы подтверждается требованиями стандарта [1].\n\n"
        "## 1 Основная часть\n\n"
        "Вводный абзац первого раздела.\n\n"
        "### 1.1 Подраздел анализа\n\n"
        "Описание подраздела.\n\n"
        "#### 1.1.1 Пункт детализации\n\n"
        "Подробное описание пункта третьего уровня.\n\n"
        "Примечание — Одиночное важное замечание.\n\n"
        "Примечания\n"
        "1 Первое нумерованное примечание.\n"
        "2 Второе нумерованное примечание.\n\n"
        "Таблица 1 – Сравнение параметров\n\n"
        "| Параметр | Значение |\n"
        "|---|---|\n"
        "| Скорость | 100 |\n"
        "| Память | 64 |\n"
        "Источник: Собственные измерения [1]\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок 1]\n"
        "Подрисуночный текст: 1 — входной модуль; 2 — генератор DOCX\n"
        "Рисунок 1 – Архитектура решения\n\n"
        "Листинг 1 – Пример функции main.py\n\n"
        "```python\n"
        "def run(x):\n"
        "    return x * 2\n"
        "```\n\n"
        "# ЗАКЛЮЧЕНИЕ\n\n"
        "Все поставленные задачи успешно выполнены.\n\n"
        "# СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n\n"
        "1. ГОСТ 7.32-2017. Отчёт о научно-исследовательской работе. – М. : Стандартинформ, 2017. – 28 с.\n\n"
        "# ПРИЛОЖЕНИЕ: Дополнительные материалы\n\n"
        "Таблица А.1 – Расширенные метрики\n\n"
        "| Метрика | Итог |\n"
        "|---|---|\n"
        "| Точность | 99% |\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок А.1]\n"
        "Рисунок А.1 – Схема модуля\n\n"
        "Листинг А.1 – Вспомогательный код helper.py\n\n"
        "```python\n"
        "def helper():\n"
        "    return True\n"
        "```\n"
    )

    # Шаг 1: Сборка DOCX v2.0.0 с официальными стилями ГУАП и оглавлением
    parsed_src = parse_markdown(source_md, work_num="1")
    prof = ProfileManager().get("guap_gost_14")
    assert prof is not None
    opts = prof.apply_to_options(
        ReportOptions(include_toc=True, include_title_page=True, include_references=True)
    )
    doc_ast = parsed_src.document
    doc_ast.title = TitleData(work_title="Тест round-trip v2", student_group="4517")
    doc_ast.options = opts

    built_docx = tmp_path / "built_v2.docx"
    build_report(
        doc_ast,
        built_docx,
        assets={"figure_1": [str(img1)], "figure_2": [str(img2)]},
    )

    # Шаг 2: Импорт DOCX -> Markdown
    imp = import_docx_for_gost(built_docx, output_images_dir=tmp_path / "imported_imgs")
    md_out = imp.markdown

    # Оглавление (СОДЕРЖАНИЕ) не должно попасть в Markdown
    assert "# СОДЕРЖАНИЕ" not in md_out
    assert "Обновите поле" not in md_out

    # Ключевые синтаксические маркеры v2.0.0 сохранены без дублирования номеров
    assert "# РЕФЕРАТ" in md_out
    assert "[АВТОСТАТИСТИКА РЕФЕРАТА]" in md_out
    assert "АВТОМАТИЗАЦИЯ, ГОСТ 7.32, PYTHON, DOCX" in md_out
    assert "# ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ" in md_out
    assert "# ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ" in md_out
    assert "# ВВЕДЕНИЕ" in md_out
    assert "## 1 Основная часть" in md_out
    assert "### 1.1 Подраздел анализа" in md_out
    assert "#### 1.1.1 Пункт детализации" in md_out
    assert "Примечание — Одиночное важное замечание." in md_out
    assert "Примечания\n1 Первое нумерованное примечание.\n2 Второе нумерованное примечание." in md_out
    assert "Источник: Собственные измерения [1]" in md_out
    assert "Подрисуночный текст: 1 — входной модуль; 2 — генератор DOCX" in md_out
    assert "# ЗАКЛЮЧЕНИЕ" in md_out
    assert "# СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ" in md_out
    assert "# ПРИЛОЖЕНИЕ А: Дополнительные материалы" in md_out
    assert "Таблица А.1 – Расширенные метрики" in md_out
    assert "Рисунок А.1 – Схема модуля" in md_out
    assert "Листинг А.1 – Вспомогательный код helper.py" in md_out

    # Проверка отсутствия дублирования префиксов в подписях приложений
    assert "Рисунок А.1 – Рисунок А.1" not in md_out
    assert "Таблица А.1 – Таблица А.1" not in md_out
    assert "Листинг А.1 – Листинг А.1" not in md_out

    # Шаг 3: Повторный разбор parse_markdown -> проверка всех BlockType
    parsed_rt = parse_markdown(md_out, work_num="1")
    blocks = parsed_rt.document.blocks
    btypes = [b.block_type for b in blocks]

    assert BlockType.SECTION in btypes
    assert BlockType.SUBSECTION in btypes
    assert BlockType.ITEM_HEADING in btypes
    assert BlockType.APPENDIX in btypes

    # Спецразделы
    special_kinds = [
        b.meta.get("kind") for b in blocks if b.block_type == BlockType.PAGE_BREAK_SECTION
    ]
    for expected_kind in ("abstract", "terms", "abbreviations", "introduction", "conclusions", "references"):
        assert expected_kind in special_kinds

    # Автостатистика и ключевые слова РЕФЕРАТА
    assert any(b.meta.get("kind") == "abstract_stats" for b in blocks)
    assert any(b.meta.get("kind") == "abstract_keywords" for b in blocks)

    # Обе безрамочные таблицы терминов/сокращений восстановились как TERM_TABLE
    term_tables = [b for b in blocks if b.block_type == BlockType.TERM_TABLE]
    assert len(term_tables) == 2
    assert {tt.meta.get("kind") for tt in term_tables} == {"terms", "abbreviations"}

    # Одиночное и групповое примечание
    notes = [b for b in blocks if b.block_type == BlockType.NOTE]
    assert len(notes) == 2
    assert {n.meta.get("mode") for n in notes} == {"single", "group"}

    # Таблицы (основная с Источником + таблица в Приложении А)
    tables = [b for b in blocks if b.block_type == BlockType.TABLE]
    assert len(tables) == 2
    assert tables[0].meta.get("notes") and tables[0].meta["notes"][0]["kind"] == "source"
    assert tables[1].number == "А.1"
    assert tables[1].caption == "Расширенные метрики"

    # Рисунки (основной с Подрисуночным текстом + рисунок в Приложении А)
    figures = [b for b in blocks if b.block_type == BlockType.FIGURE]
    assert len(figures) == 2
    assert "входной модуль" in str(figures[0].meta.get("figure_note") or "")
    assert figures[1].number == "А.1"
    assert figures[1].caption == "Схема модуля"

    # Листинги (основной + листинг в Приложении А)
    listings = [b for b in blocks if b.block_type == BlockType.LISTING]
    assert len(listings) == 2
    assert listings[0].language == "python"
    assert listings[1].number == "А.1"
    assert listings[1].caption == "Вспомогательный код helper.py"

    # Источники
    assert len(parsed_rt.document.references) == 1

    # Шаг 4: Повторная сборка из импортированного Markdown проходит без ошибок
    rebuilt_docx = tmp_path / "rebuilt_v2.docx"
    parsed_rt.document.title = doc_ast.title
    parsed_rt.document.options = opts
    build_report(parsed_rt.document, rebuilt_docx, assets=imp.image_attachments)
    assert rebuilt_docx.is_file() and rebuilt_docx.stat().st_size > 5000


# ---------------------------------------------------------------------------
# 4. Калибровочный тест на реальных отчётах (read-only, пропускается в CI без refs/)
# ---------------------------------------------------------------------------


_CAL_SORTLAB = Path("refs/calibration/SortLab_Coursework_Report.docx")
_CAL_PRACTICE = Path("refs/calibration/fin Итоговый отчёт УП.docx")


@pytest.mark.skipif(not _CAL_SORTLAB.is_file(), reason="refs/calibration not present in CI")
def test_calibration_import_sortlab_coursework(tmp_path: Path) -> None:
    res = import_docx_for_gost(_CAL_SORTLAB, output_images_dir=tmp_path / "sortlab_imgs")
    assert res.markdown.strip()
    assert res.stats["headings"] >= 10
    assert res.stats["tables"] >= 1
    assert res.stats["images"] >= 1
    parsed = parse_markdown(res.markdown)
    assert len(parsed.document.blocks) > 30


@pytest.mark.skipif(not _CAL_PRACTICE.is_file(), reason="refs/calibration not present in CI")
def test_calibration_import_practice_report(tmp_path: Path) -> None:
    res = import_docx_for_gost(_CAL_PRACTICE, output_images_dir=tmp_path / "practice_imgs")
    assert res.markdown.strip()
    assert res.stats["headings"] >= 10
    assert res.stats["code_blocks"] >= 1
    parsed = parse_markdown(res.markdown)
    assert len(parsed.document.blocks) > 50


# ---------------------------------------------------------------------------
# 5. Регрессионные тесты багфикс-релиза v2.0.1
# ---------------------------------------------------------------------------


def test_v201_cli_list_profiles_no_duplicate_font_size(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    rc = cli_main(["--list-profiles"])
    assert rc == EXIT_OK
    out = capsys.readouterr().out
    assert "(12 пт) (12 пт)" not in out
    assert "(14 пт) (14 пт)" not in out
    assert "ГУАП — Лабораторная (12 пт)" in out
    assert "ГУАП — Официальный ГОСТ (14 пт)" in out
    assert "ГУАП — Гуманитарные / Экономика (14 пт)" in out

    # Пользовательский профиль без кегля в названии всё равно печатает кегль один раз
    base_prof = ProfileManager().get("guap_gost_14")
    assert base_prof is not None
    custom_data = base_prof.to_dict()
    custom_data["id"] = "custom_dept43"
    custom_data["name"] = "Кафедра 43"
    custom_data["builtin"] = False
    custom_data["body_font_size"] = 14
    custom_prof = ProfileManager().get("guap_gost_14")
    assert custom_prof is not None
    from core.profiles import StyleProfile

    fake_custom = StyleProfile.from_dict(custom_data)
    orig_list = ProfileManager.list_profiles
    monkeypatch.setattr(
        ProfileManager,
        "list_profiles",
        lambda self: [*orig_list(self), fake_custom],
    )
    rc2 = cli_main(["--list-profiles"])
    assert rc2 == EXIT_OK
    out2 = capsys.readouterr().out
    assert "custom_dept43" in out2
    assert "Кафедра 43 (14 пт)" in out2
    assert "(14 пт) (14 пт)" not in out2


def test_v201_cli_export_bundle_internship_and_coursework_bare_md_vs_gostrep(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    md_path = tmp_path / "practice.md"
    md_path.write_text(
        "# ВВЕДЕНИЕ\n\nЦель работы.\n\n## 1 Выполнение\n\nОсновной текст.\n\n# ЗАКЛЮЧЕНИЕ\n\nИтоги.\n",
        encoding="utf-8",
    )

    # 1) Голый .md + --doc-type internship --export-bundle -> основной .docx + _Задание.docx
    intern_dir = tmp_path / "bundle_intern_md"
    rc_int = cli_main(
        ["build", str(md_path), "--doc-type", "internship", "--export-bundle", str(intern_dir)]
    )
    assert rc_int == EXIT_OK
    out_int = capsys.readouterr().out
    intern_files = sorted(p.name for p in intern_dir.glob("*.docx"))
    assert len(intern_files) == 2
    assert any(n.endswith("_Задание.docx") for n in intern_files)
    assert "_Задание.docx" in out_int
    # Основной отчёт не дублирует встроенное задание внутри себя
    main_intern = next(p for p in intern_dir.glob("*.docx") if not p.name.endswith("_Задание.docx"))
    main_text = "\n".join(p.text for p in Document(str(main_intern)).paragraphs)
    assert "ИНДИВИДУАЛЬНОЕ ЗАДАНИЕ" not in main_text

    # 2) Голый .md + --title-json с реквизитами профильной организации -> + _Отзыв_организации.docx
    title_org = tmp_path / "intern_org.json"
    title_org.write_text(
        json.dumps(
            {
                "work_title": "Производственная практика",
                "student_group": "4517",
                "student_name": "И. И. Иванов",
                "extra_meta": {"org_name": "ООО «ТестТех»"},
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    intern_org_dir = tmp_path / "bundle_intern_org"
    rc_org = cli_main(
        [
            "build",
            str(md_path),
            "--doc-type",
            "internship",
            "--title-json",
            str(title_org),
            "--export-bundle",
            str(intern_org_dir),
        ]
    )
    assert rc_org == EXIT_OK
    out_org = capsys.readouterr().out
    org_files = sorted(p.name for p in intern_org_dir.glob("*.docx"))
    assert len(org_files) == 3
    assert any(n.endswith("_Задание.docx") for n in org_files)
    assert any(n.endswith("_Отзыв_организации.docx") for n in org_files)
    assert "Отзыв_организации" in out_org

    # 3) Голый .md + --doc-type coursework --export-bundle -> основной .docx + _Задание.docx
    cw_dir = tmp_path / "bundle_cw_md"
    rc_cw = cli_main(
        ["build", str(md_path), "--doc-type", "coursework", "--export-bundle", str(cw_dir)]
    )
    assert rc_cw == EXIT_OK
    capsys.readouterr()
    cw_files = sorted(p.name for p in cw_dir.glob("*.docx"))
    assert len(cw_files) == 2
    assert any(n.endswith("_Задание.docx") for n in cw_files)

    # 4) .gostrep с include_assignment_blank=False -> уважаем настройку (только 1 файл)
    gostrep_disabled = tmp_path / "intern_no_blank.gostrep"
    save_project_bundle(
        ProjectDraft(
            title=TitleData(work_title="Практика без бланка", student_group="4517"),
            options=ReportOptions(),
            markdown=md_path.read_text(encoding="utf-8"),
            assets={},
            doc_type="internship",
            extra_meta={"include_assignment_blank": False, "has_external_org": False},
        ),
        gostrep_disabled,
    )
    dir_disabled = tmp_path / "bundle_gostrep_disabled"
    rc_dis = cli_main(["build", str(gostrep_disabled), "--export-bundle", str(dir_disabled)])
    assert rc_dis == EXIT_OK
    capsys.readouterr()
    assert len(list(dir_disabled.glob("*.docx"))) == 1

    # 5) .gostrep с assignment_blank_mode="embed" -> уважаем embed (без отдельного _Задание.docx)
    gostrep_embed = tmp_path / "intern_embed.gostrep"
    save_project_bundle(
        ProjectDraft(
            title=TitleData(work_title="Практика embed", student_group="4517"),
            options=ReportOptions(),
            markdown=md_path.read_text(encoding="utf-8"),
            assets={},
            doc_type="internship",
            extra_meta={
                "include_assignment_blank": True,
                "assignment_blank_mode": "embed",
                "has_external_org": False,
            },
        ),
        gostrep_embed,
    )
    dir_embed = tmp_path / "bundle_gostrep_embed"
    rc_emb = cli_main(["build", str(gostrep_embed), "--export-bundle", str(dir_embed)])
    assert rc_emb == EXIT_OK
    capsys.readouterr()
    embed_files = list(dir_embed.glob("*.docx"))
    assert len(embed_files) == 1
    assert not any(p.name.endswith("_Задание.docx") for p in embed_files)


def test_v201_docx_importer_skips_embedded_assignment_blank(tmp_path: Path) -> None:
    body_md = (
        "# ВВЕДЕНИЕ\n\n"
        "В данном разделе описывается задание на курсовую работу и цели исследования.\n\n"
        "## 1 Основная часть\n\n"
        "Результаты проектирования и реализации.\n\n"
        "# ЗАКЛЮЧЕНИЕ\n\n"
        "Работа выполнена полностью.\n"
    )
    prof = ProfileManager().get("guap_gost_14")
    assert prof is not None
    opts = prof.apply_to_options(ReportOptions(include_title_page=True, include_toc=False))

    for dt, forbidden_marker in (
        ("coursework", "ЗАДАНИЕ НА КУРСОВУЮ РАБОТУ"),
        ("internship", "ИНДИВИДУАЛЬНОЕ ЗАДАНИЕ"),
        ("vkr_bachelor", "ЗАДАНИЕ НА ВЫПОЛНЕНИЕ БАКАЛАВРСКОЙ РАБОТЫ"),
        ("vkr_master", "ЗАДАНИЕ НА ВЫПОЛНЕНИЕ МАГИСТЕРСКОЙ ДИССЕРТАЦИИ"),
        ("vkr_spec_work", "ЗАДАНИЕ НА ДИПЛОМНУЮ РАБОТУ"),
        ("vkr_spec_project", "ЗАДАНИЕ НА ДИПЛОМНЫЙ ПРОЕКТ"),
    ):
        parsed = parse_markdown(body_md)
        report = parsed.document
        report.title = TitleData(
            work_title="Тестовая работа",
            student_group="4517",
            student_name="И. И. Иванов",
            teacher_name="П. П. Петров",
            department="43",
        )
        report.options = opts
        report.doc_type = dt
        report.extra_meta = {"include_assignment_blank": True, "assignment_blank_mode": "embed"}
        out_docx = tmp_path / f"embedded_{dt}.docx"
        build_report(report, out_docx)

        imp = import_docx_for_gost(out_docx, output_images_dir=tmp_path / f"imgs_{dt}")
        md_out = imp.markdown.strip()
        assert md_out.startswith("# ВВЕДЕНИЕ"), f"{dt}: неожиданный старт:\n{md_out[:200]}"
        assert forbidden_marker not in md_out
        assert "Задание принял к исполнению" not in md_out
        # Обычный текст в теле работы с фразой «задание на курсовую работу» не затронут
        assert "задание на курсовую работу и цели исследования" in md_out


def test_v201_docx_importer_terms_and_abbreviations_intro_paragraph_order(tmp_path: Path) -> None:
    intro_terms = "В настоящем отчёте применяют следующие термины с соответствующими определениями:"
    intro_abbr = "В настоящем отчёте применяют следующие сокращения и обозначения:"
    source_md = (
        "# ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ\n\n"
        f"{intro_terms}\n\n"
        "АСТ — абстрактное синтаксическое дерево документа.\n"
        "Линтер — инструмент статического анализа.\n\n"
        "# ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ\n\n"
        f"{intro_abbr}\n\n"
        "ГУАП — Государственный университет аэрокосмического приборостроения.\n"
        "ЭВМ — электронная вычислительная машина.\n\n"
        "# ВВЕДЕНИЕ\n\n"
        "Краткое введение.\n"
    )
    parsed = parse_markdown(source_md)
    prof = ProfileManager().get("guap_gost_14")
    assert prof is not None
    report = parsed.document
    report.title = TitleData(work_title="Тест порядка терминов", student_group="4517")
    report.options = prof.apply_to_options(ReportOptions(include_title_page=False, include_toc=False))

    built = tmp_path / "terms_order.docx"
    build_report(report, built)

    imp = import_docx_for_gost(built, output_images_dir=tmp_path / "terms_imgs")
    md_out = imp.markdown

    # Вводный абзац должен находиться строго НАД списком терминов / сокращений
    assert md_out.index("# ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ") < md_out.index(intro_terms) < md_out.index("АСТ — ")
    assert (
        md_out.index("# ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ")
        < md_out.index(intro_abbr)
        < md_out.index("ГУАП — ")
    )


def test_v201_docx_importer_references_no_double_numbering_and_preserves_years(tmp_path: Path) -> None:
    doc = Document()
    p_h = doc.add_paragraph("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    p_h.runs[0].bold = True
    doc.add_paragraph("1 ГОСТ 7.32-2017. Отчёт о научно-исследовательской работе. – М., 2017.")
    doc.add_paragraph("2\tГОСТ Р 7.0.100-2018. Библиографическая запись. – М., 2018.")
    doc.add_paragraph("3) Кнут, Д. Э. Искусство программирования. – М., 2020.")
    doc.add_paragraph("4. Кормен, Т. Алгоритмы: построение и анализ. – М., 2019.")
    doc.add_paragraph("2024 Обзор технологий искусственного интеллекта : отчёт. – СПб., 2024.")

    src_docx = tmp_path / "refs_plain_nums.docx"
    doc.save(str(src_docx))

    imp = import_docx_for_gost(src_docx, output_images_dir=tmp_path / "refs_imgs")
    md_out = imp.markdown

    assert "1. ГОСТ 7.32-2017." in md_out
    assert "1. 1 ГОСТ" not in md_out
    assert "2. ГОСТ Р 7.0.100-2018." in md_out
    assert "2. 2\tГОСТ" not in md_out
    assert "3. Кнут, Д. Э." in md_out
    assert "4. Кормен, Т." in md_out
    # Четырёхзначный год в начале строки не должен удаляться как номер источника
    assert "5. 2024 Обзор технологий искусственного интеллекта" in md_out


def test_v201_docx_importer_appendix_label_roundtrip_no_duplication(tmp_path: Path) -> None:
    source_md = (
        "# ВВЕДЕНИЕ\n\n"
        "См. приложение А и приложение Б.\n\n"
        "## 1 Раздел\n\n"
        "Основной текст.\n\n"
        "# ЗАКЛЮЧЕНИЕ\n\n"
        "Итог.\n\n"
        "# ПРИЛОЖЕНИЕ А: Исходный код модуля\n\n"
        "Описание первого приложения.\n\n"
        "# ПРИЛОЖЕНИЕ Б: Протокол испытаний\n\n"
        "Описание второго приложения.\n"
    )
    prof = ProfileManager().get("guap_gost_14")
    assert prof is not None
    opts = prof.apply_to_options(ReportOptions(include_title_page=False, include_toc=False))

    # Прогон 1: build -> import
    r1 = parse_markdown(source_md).document
    r1.title = TitleData(work_title="Тест приложений", student_group="4517")
    r1.options = opts
    docx1 = tmp_path / "app_rt1.docx"
    build_report(r1, docx1)

    imp1 = import_docx_for_gost(docx1, output_images_dir=tmp_path / "app_imgs1")
    assert "# ПРИЛОЖЕНИЕ А: Исходный код модуля" in imp1.markdown
    assert "# ПРИЛОЖЕНИЕ Б: Протокол испытаний" in imp1.markdown

    # Прогон 2: parse -> build -> verify DOCX -> import
    p2 = parse_markdown(imp1.markdown)
    app_blocks = [b for b in p2.document.blocks if b.block_type == BlockType.APPENDIX]
    assert [(b.number, b.text) for b in app_blocks] == [
        ("А", "Исходный код модуля"),
        ("Б", "Протокол испытаний"),
    ]

    r2 = p2.document
    r2.title = r1.title
    r2.options = opts
    docx2 = tmp_path / "app_rt2.docx"
    build_report(r2, docx2)

    paras2 = [p.text.strip() for p in Document(str(docx2)).paragraphs if p.text.strip()]
    assert "ПРИЛОЖЕНИЕ А" in paras2
    assert "Исходный код модуля" in paras2
    assert "ПРИЛОЖЕНИЕ Б" in paras2
    assert "Протокол испытаний" in paras2
    assert not any("ПРИЛОЖЕНИЕ А А" in t or "А: Исходный код" in t for t in paras2)

    imp2 = import_docx_for_gost(docx2, output_images_dir=tmp_path / "app_imgs2")
    assert "# ПРИЛОЖЕНИЕ А: Исходный код модуля" in imp2.markdown
    assert "# ПРИЛОЖЕНИЕ Б: Протокол испытаний" in imp2.markdown
