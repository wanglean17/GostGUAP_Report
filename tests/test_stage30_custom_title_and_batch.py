"""Автотесты этапа 3.0-3: кастомные титульники вузов (N10), серия на семестр (N14) и релиз v3.0.0."""

from __future__ import annotations

import ast
import json
from pathlib import Path
import zipfile

from docx import Document
from docx.shared import Pt
import pytest

from core.cli_runner import EXIT_OK, main as run_cli
from core.docx_builder import build_report
from core.models import ReportOptions, TitleData
from core.parser import parse_markdown
from core.profiles import (
    ProfileError,
    ProfileManager,
    StyleProfile,
    import_custom_title_template,
)
from core.project_io import load_project
from core.security import ZipSecurityError
from core.semester_batch import (
    SemesterBatchConfig,
    build_batch_filename,
    generate_semester_batch,
    sanitize_topic_slug,
)
from core.title_generator import (
    create_sample_custom_title_template,
    generate_title_page,
    inspect_custom_title_template,
)
from core.version import APP_VERSION


# ---------------------------------------------------------------------------
# 1. AST-инвариант: отсутствие импортов PySide6 в core-модулях этапа 3.0-3
# ---------------------------------------------------------------------------

def test_stage30_core_modules_have_no_pyside6_imports() -> None:
    root = Path(__file__).resolve().parent.parent
    for rel in (
        "core/semester_batch.py",
        "core/profiles.py",
        "core/title_generator.py",
    ):
        path = root / rel
        tree = ast.parse(path.read_text(encoding="utf-8-sig"), filename=str(path))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    assert not alias.name.startswith("PySide6"), f"{rel}: import {alias.name}"
            elif isinstance(node, ast.ImportFrom):
                if node.module:
                    assert not node.module.startswith("PySide6"), f"{rel}: from {node.module}"


# ---------------------------------------------------------------------------
# 2. N10 — Кастомный титульник внутри JSON-профиля (другие вузы)
# ---------------------------------------------------------------------------

def test_profile_custom_title_serialization_and_legacy_compat(tmp_path: Path) -> None:
    # Встроенные профили ГУАП не затронуты и имеют custom_title_template == ""
    mgr = ProfileManager(user_dir=tmp_path / "profiles")
    for builtin_id in ("guap_lab_12", "guap_gost_14", "guap_humanities_14"):
        prof = mgr.get(builtin_id)
        assert prof is not None
        assert prof.custom_title_template == ""

    # Старый JSON-профиль без поля custom_title_template открывается без ошибок
    legacy_json = tmp_path / "legacy_prof.json"
    legacy_payload = mgr.get("guap_lab_12").to_dict()
    legacy_payload["id"] = "legacy_user_prof"
    legacy_payload["name"] = "Старый профиль"
    legacy_payload["builtin"] = False
    legacy_payload.pop("custom_title_template", None)
    legacy_json.write_text(json.dumps(legacy_payload, ensure_ascii=False), encoding="utf-8")

    imported = mgr.import_profile(legacy_json)
    assert imported.custom_title_template == ""

    # Сериализация/десериализация с custom_title_template
    imported.custom_title_template = "profiles/templates/spbu_title.docx"
    mgr.save_profile(imported)
    mgr2 = ProfileManager(user_dir=tmp_path / "profiles")
    reloaded = mgr2.get(imported.id)
    assert reloaded is not None
    assert reloaded.custom_title_template == "profiles/templates/spbu_title.docx"

    opts = reloaded.apply_to_options()
    assert opts.custom_title_template == "profiles/templates/spbu_title.docx"


def _make_split_run_custom_template(path: Path) -> Path:
    """Создать .docx-титульник со специально разбитыми XML-runs и таблицей."""
    doc = Document()

    # Заголовок вуза в верхнем колонтитуле
    hdr_p = doc.sections[0].header.paragraphs[0]
    hdr_p.add_run("Вуз: {{university}}")

    # Абзац с плейсхолдером {{title}}, намеренно разбитым на 3 XML-run!
    p_title = doc.add_paragraph()
    r1 = p_title.add_run("Тема: {{")
    r1.bold = True
    r1.font.size = Pt(16)
    r2 = p_title.add_run("title")
    r2.italic = True
    r3 = p_title.add_run("}} ({{work_number}})")
    r3.bold = False

    # Таблица с разбитым плейсхолдером внутри ячейки
    tbl = doc.add_table(rows=2, cols=2)
    cell_student = tbl.rows[0].cells[0]
    ps = cell_student.paragraphs[0]
    ps.add_run("Студент: {{stu")
    ps.add_run("dent}} (гр. {{group}})")

    cell_teacher = tbl.rows[0].cells[1]
    pt = cell_teacher.paragraphs[0]
    pt.add_run("{{teacher_position}} {{teacher}}")

    cell_course = tbl.rows[1].cells[0]
    cell_course.paragraphs[0].add_run("Дисциплина: {{course}}, каф. {{department}}")

    cell_extra = tbl.rows[1].cells[1]
    cell_extra.paragraphs[0].add_run("{{city}}, {{year}} | {{unknown_tag}}")

    doc.save(str(path))
    return path


def test_custom_title_split_runs_table_build_and_cli(tmp_path: Path) -> None:
    tpl_path = _make_split_run_custom_template(tmp_path / "uni_title.docx")

    # 1. Инспекция шаблона
    info = inspect_custom_title_template(tpl_path)
    assert info.valid is True
    assert "{{title}}" in info.recognized
    assert "{{student}}" in info.recognized
    assert "{{group}}" in info.recognized
    assert "{{teacher}}" in info.recognized
    assert "{{year}}" in info.recognized
    assert "{{university}}" in info.recognized
    assert info.unknown == ["{{unknown_tag}}"]

    # 2. Прямой вызов generate_title_page
    title = TitleData(
        department="ИВТ",
        teacher_position="Профессор",
        teacher_name="П. П. Петров",
        work_number="4",
        work_title="Исследование графовых алгоритмов",
        course_name="Дискретная математика",
        student_group="Б21-505",
        student_name="И. И. Иванов",
        year="2026",
    )
    extra = {"university": "СПбГУ", "city": "Санкт-Петербург", "institute": "ПМ-ПУ"}
    doc = generate_title_page(
        title,
        custom_title_template=tpl_path,
        extra_meta=extra,
        include_page_break=False,
    )
    assert doc.sections[0].header.paragraphs[0].text == "Вуз: СПбГУ"
    p_title = doc.paragraphs[0]
    assert p_title.text == "Тема: Исследование графовых алгоритмов (4)"
    # Форматирование первого run плейсхолдера сохранено (bold=True, 16 pt)
    assert p_title.runs[0].bold is True
    assert p_title.runs[0].font.size == Pt(16)

    tbl = doc.tables[0]
    assert "Студент: И. И. Иванов (гр. Б21-505)" in tbl.rows[0].cells[0].text
    assert "Профессор П. П. Петров" in tbl.rows[0].cells[1].text
    assert "Дисциплина: Дискретная математика, каф. ИВТ" in tbl.rows[1].cells[0].text
    assert "Санкт-Петербург, 2026 | {{unknown_tag}}" in tbl.rows[1].cells[1].text

    # 3. Полная сборка build_report с custom_title_template в ReportOptions
    parsed = parse_markdown("## 1 Цель работы\n\nТекст отчёта.\n", work_num="4")
    report = parsed.document
    report.title = title
    report.extra_meta = extra
    report.options = ReportOptions(
        profile_id="spbu_custom",
        custom_title_template=str(tpl_path),
    )
    out_docx = tmp_path / "full_report.docx"
    build_report(report, out_docx)
    built = Document(str(out_docx))
    all_text = "\n".join(p.text for p in built.paragraphs)
    assert "Исследование графовых алгоритмов" in all_text
    assert "Цель работы" in all_text
    assert "ГУАП" not in built.paragraphs[0].text

    # 4. Headless CLI build --profile <custom.json>
    prof_json = tmp_path / "spbu_profile.json"
    prof = StyleProfile(
        id="spbu_custom",
        name="СПбГУ — Тестовый",
        builtin=False,
        custom_title_template="uni_title.docx",  # относительный путь рядом с JSON!
    )
    prof_json.write_text(json.dumps(prof.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8")
    md_path = tmp_path / "report.md"
    md_path.write_text("## 1 Введение\n\nПроверка CLI с кастомным титульником.\n", encoding="utf-8")
    title_json = tmp_path / "title.json"
    title_payload = title.to_dict()
    title_payload["extra_meta"] = extra
    title_json.write_text(json.dumps(title_payload, ensure_ascii=False), encoding="utf-8")
    cli_out = tmp_path / "cli_report.docx"

    rc = run_cli(
        [
            "build",
            str(md_path),
            "-o",
            str(cli_out),
            "--profile",
            str(prof_json),
            "--title-json",
            str(title_json),
        ]
    )
    assert rc == EXIT_OK
    assert cli_out.is_file()
    cli_doc = Document(str(cli_out))
    assert "Исследование графовых алгоритмов" in cli_doc.paragraphs[0].text
    assert "И. И. Иванов" in cli_doc.tables[0].rows[0].cells[0].text


def test_sample_custom_template_and_zip_slip_blocked(tmp_path: Path) -> None:
    sample_path = create_sample_custom_title_template(tmp_path / "sample_uni.docx")
    assert sample_path.is_file()
    info = inspect_custom_title_template(sample_path)
    assert info.valid is True
    for req_tag in ("{{title}}", "{{student}}", "{{group}}", "{{teacher}}", "{{year}}"):
        assert req_tag in info.recognized

    # Копирование в templates_dir работает и возвращает относительный путь
    stored = import_custom_title_template(
        sample_path,
        templates_dir=tmp_path / "data" / "profiles" / "templates",
        data_dir=tmp_path / "data",
    )
    assert stored == "profiles/templates/sample_uni.docx"
    assert (tmp_path / "data" / stored).is_file()

    # Zip-Slip в поддельном .docx блокируется validate_zip_archive
    evil_docx = tmp_path / "evil.docx"
    with zipfile.ZipFile(evil_docx, "w") as zf:
        zf.writestr("../escape.txt", "boom")

    evil_info = inspect_custom_title_template(evil_docx)
    assert evil_info.valid is False
    assert "Zip Slip" in evil_info.error or "Небезопасный" in evil_info.error

    with pytest.raises(ZipSecurityError):
        generate_title_page(TitleData(), custom_title_template=evil_docx)

    with pytest.raises(ProfileError):
        import_custom_title_template(
            evil_docx,
            templates_dir=tmp_path / "data" / "profiles" / "templates",
            data_dir=tmp_path / "data",
        )


def test_builtin_guap_title_unchanged_without_custom_template(tmp_path: Path) -> None:
    doc = generate_title_page(
        TitleData(work_number="2", work_title="Сортировки"),
        custom_title_template="",
        include_page_break=False,
    )
    assert doc.paragraphs[0].text.strip() == "ГУАП"


def test_custom_title_multi_row_table_no_gc_id_collision(tmp_path: Path) -> None:
    """Регрессия: в таблице на 3+ строк все ячейки должны инспектироваться и подставляться без пропусков."""
    from docx import Document

    tpl = tmp_path / "multi_row_tpl.docx"
    d = Document()
    tbl = d.add_table(rows=4, cols=2)
    tbl.cell(0, 0).text = "{{university}}"
    tbl.cell(0, 1).text = "{{city}}"
    tbl.cell(1, 0).text = "{{student}}"
    tbl.cell(1, 1).text = "{{group}}"
    tbl.cell(2, 0).text = "{{teacher}}"
    tbl.cell(2, 1).text = "{{department}}"
    tbl.cell(3, 0).text = "{{year}}"
    tbl.cell(3, 1).text = "{{title}}"
    d.save(str(tpl))

    insp = inspect_custom_title_template(tpl)
    assert insp.valid is True
    for tag in ("{{university}}", "{{city}}", "{{student}}", "{{group}}", "{{teacher}}", "{{department}}", "{{year}}", "{{title}}"):
        assert tag in insp.found_placeholders, f"Пропущен плейсхолдер {tag}: {insp.found_placeholders}"

    out_doc = generate_title_page(
        TitleData(
            department="Кафедра ИБ",
            teacher_name="Смирнов А.А.",
            work_title="Тест таблицы",
            student_group="ИУ8-51",
            student_name="Петрова М.С.",
            year="2026",
        ),
        custom_title_template=tpl,
        extra_meta={"university": "МГТУ", "city": "Москва"},
        include_page_break=False,
    )
    all_cells_text = "\n".join(c.text for t in out_doc.tables for r in t.rows for c in r.cells)
    assert "{{" not in all_cells_text and "}}" not in all_cells_text
    for expected in ("МГТУ", "Москва", "Петрова М.С.", "ИУ8-51", "Смирнов А.А.", "Кафедра ИБ", "2026", "Тест таблицы"):
        assert expected in all_cells_text


# ---------------------------------------------------------------------------
# 3. N14 — Пакетная заготовка семестра («Создать серию лабораторных»)
# ---------------------------------------------------------------------------

def test_semester_batch_generates_five_valid_projects_and_builds_docx(tmp_path: Path) -> None:
    out_dir = tmp_path / "semester_labs"
    topics = [
        "Линейные структуры данных",
        "   ",  # пустая строка должна быть пропущена
        "Алгоритмы сортировки",
        "Бинарные деревья поиска",
        "Хеш-таблицы и коллизии",
        "Кратчайшие пути в графах",
    ]
    cfg = SemesterBatchConfig(
        title=TitleData(
            department="41",
            teacher_position="Доцент",
            teacher_name="С. С. Сидоров",
            student_group="4517",
            student_name="Е. В. Авдошин",
            year="2026",
        ),
        doc_type="lab",
        profile_id="guap_lab_12",
        course_name="Алгоритмы и структуры данных",
        start_number=1,
        topics=topics,
        include_skeleton=True,
        output_dir=out_dir,
        overwrite=False,
    )

    res = generate_semester_batch(cfg)
    assert res.errors == []
    assert res.skipped == []
    assert len(res.created) == 5

    expected_topics = [t for t in topics if t.strip()]
    for idx, (gostrep_path, topic) in enumerate(zip(res.created, expected_topics), start=1):
        assert gostrep_path.is_file()
        assert gostrep_path.name.startswith(f"ЛР0{idx}_")
        assert gostrep_path.suffix == ".gostrep"

        draft = load_project(gostrep_path)
        assert draft.doc_type == "lab"
        assert draft.profile_id == "guap_lab_12"
        assert draft.title.work_number == str(idx)
        assert draft.title.work_title == topic
        assert draft.title.course_name == "Алгоритмы и структуры данных"
        assert draft.title.student_group == "4517"
        assert "# ВВЕДЕНИЕ" in draft.markdown
        assert "## 1 Постановка задачи" in draft.markdown
        assert "## 2 Ход выполнения работы" in draft.markdown
        assert "# ЗАКЛЮЧЕНИЕ" in draft.markdown
        assert "# СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ" in draft.markdown
        assert topic in draft.markdown

        # Каждый .gostrep полноценно собирается в .docx
        parsed = parse_markdown(draft.markdown, work_num=draft.title.work_number)
        report = parsed.document
        report.title = draft.title
        report.options = draft.options
        report.doc_type = draft.doc_type
        docx_path = tmp_path / "built" / f"lab_{idx}.docx"
        build_report(report, docx_path)
        assert docx_path.is_file()
        assert docx_path.stat().st_size > 5000


def test_semester_batch_overwrite_and_filename_sanitization(tmp_path: Path) -> None:
    # Проверка санитизации опасных Windows-символов и зарезервированных имён
    assert ".." not in sanitize_topic_slug("../../etc/passwd")
    assert all(ch not in sanitize_topic_slug('A:B*C?D"E<F>G|H/I\\J') for ch in '<>:"/\\|?*')
    assert sanitize_topic_slug("CON") != "CON"

    used: set[str] = set()
    f1 = build_batch_filename("lab", 1, "Одинаковая тема", used_names=used)
    f2 = build_batch_filename("lab", 1, "Одинаковая тема", used_names=used)
    assert f1 != f2
    assert f2.endswith("_2.gostrep")

    out_dir = tmp_path / "batch_ow"
    cfg = SemesterBatchConfig(
        title=TitleData(student_group="4517"),
        doc_type="practice_work",
        course_name="Сети ЭВМ",
        start_number=3,
        topics=['Маршрутизация: IPv4/IPv6 <тест>*?'],
        output_dir=out_dir,
        overwrite=False,
    )
    first = generate_semester_batch(cfg)
    assert len(first.created) == 1
    created_file = first.created[0]
    assert created_file.parent.resolve() == out_dir.resolve()
    assert created_file.name.startswith("ПР03_")

    # Повторный запуск с overwrite=False должен пропустить файл
    second = generate_semester_batch(cfg)
    assert second.created == []
    assert second.skipped == [created_file]

    # С overwrite=True файл перезаписывается
    cfg.overwrite = True
    third = generate_semester_batch(cfg)
    assert third.created == [created_file]
    assert third.skipped == []


# ---------------------------------------------------------------------------
# 4. UI-тесты (offscreen, dark & light) и синхронность версии 3.0.0
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("theme_name", ["dark", "light"])
def test_ui_profile_editor_custom_title_and_semester_batch(
    tmp_path: Path, theme_name: str
) -> None:
    from PySide6.QtWidgets import QApplication
    from ui.profile_editor_dialog import ProfileEditorDialog
    from ui.semester_batch_dialog import SemesterBatchDialog
    from ui.theme import apply_theme
    from ui.title_dialog import TitleStandaloneWindow

    qapp = QApplication.instance() or QApplication([])
    apply_theme(qapp, theme_name)

    # 1. ProfileEditorDialog: вкладка кастомного титульника
    mgr = ProfileManager(user_dir=tmp_path / "data" / "profiles")
    dlg = ProfileEditorDialog(mgr, initial_profile_id="guap_lab_12")
    assert dlg.tabs.count() == 5
    # На встроенном профиле подсказка видна, выбор шаблона выключен
    assert dlg.custom_title_builtin_hint.isHidden() is False
    assert dlg.browse_title_btn.isEnabled() is False

    # Клонируем и подключаем образец титульника
    cloned = dlg.clone_current_profile()
    assert cloned is not None
    assert dlg.browse_title_btn.isEnabled() is True

    sample = create_sample_custom_title_template(tmp_path / "my_uni.docx")
    stored = dlg.attach_custom_title_template(sample)
    assert stored is not None
    assert dlg.custom_title_badge.property("badge") == "ok"
    assert dlg.save_current_profile() is True

    reloaded = mgr.get(cloned.id)
    assert reloaded is not None
    assert reloaded.custom_title_template == stored

    # Сброс на стандартный ГУАП
    dlg.reset_custom_title_template()
    assert dlg.custom_title_edit.text() == ""
    assert dlg.custom_title_badge.property("badge") == "neutral"
    dlg.close()

    # 2. TitleStandaloneWindow с кастомным титульником
    title_win = TitleStandaloneWindow(
        initial_title=TitleData(work_title="Тест вуза", student_group="101"),
        custom_title_template=sample,
    )
    assert title_win.use_custom_tpl_check.isChecked() is True
    out_t = title_win.export_to(tmp_path / f"standalone_{theme_name}.docx")
    assert out_t.is_file()
    tdoc = Document(str(out_t))
    assert any("Тест вуза" in p.text for p in tdoc.paragraphs)
    title_win.close()

    # 3. SemesterBatchDialog: предпросмотр и генерация серии
    batch_dir = tmp_path / f"ui_batch_{theme_name}"
    bdlg = SemesterBatchDialog(
        initial_title=TitleData(student_group="4517", course_name="ООП"),
        initial_doc_type="lab",
        initial_profile_id="guap_lab_12",
        profile_manager=mgr,
        initial_output_dir=batch_dir,
    )
    bdlg.topics_edit.setPlainText("Классы и объекты\nНаследование и полиморфизм\nШаблоны")
    assert bdlg.preview_list.count() == 3
    assert "3" in bdlg.count_label.text()

    res = bdlg.run_generation()
    assert res is not None
    assert len(res.created) == 3
    assert bdlg.status_badge.property("badge") == "ok"
    assert bdlg.open_first_btn.isEnabled() is True

    emitted: list[str] = []
    bdlg.open_project_requested.connect(emitted.append)
    bdlg._on_open_first()
    assert len(emitted) == 1
    assert Path(emitted[0]) == res.created[0]
    bdlg.close()


def test_version_3_0_0_synced_across_docs_iss_and_build_script() -> None:
    root = Path(__file__).resolve().parent.parent
    assert APP_VERSION == "3.0.0"

    readme = (root / "README.md").read_text(encoding="utf-8")
    assert "# GostGUAP Report v3.0.0" in readme
    assert "GostGUAP_Report-v3.0.0-win64.zip" in readme
    assert "GostGUAP_Report-v3.0.0-win64-Setup.exe" in readme
    assert 'APP_VERSION = "3.0.0"' in readme
    assert "cli.py build-pptx" in readme
    assert "--list-institutes" in readme

    changelog = (root / "CHANGELOG.md").read_text(encoding="utf-8")
    assert "## [3.0.0] - 2026-12-27" in changelog

    iss_bytes = (root / "installer" / "GostGUAP_Report.iss").read_bytes()
    assert iss_bytes.startswith(b"\xef\xbb\xbf"), "GostGUAP_Report.iss должен сохранять UTF-8 BOM!"
    iss_text = iss_bytes.decode("utf-8-sig")
    assert '#define MyAppVersion "3.0.0"' in iss_text

    build_ps1 = (root / "build_exe.ps1").read_text(encoding="utf-8")
    for expected_mod in (
        "pptx",
        "xlsxwriter",
        "core.pptx_builder",
        "core.pptx_extractor",
        "core.pptx_markdown",
        "core.defense_prep",
        "core.semester_batch",
        "ui.presentation_dialog",
        "ui.semester_batch_dialog",
    ):
        assert expected_mod in build_ps1
