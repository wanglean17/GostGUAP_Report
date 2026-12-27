"""Автотесты этапа 2.2-3: нормоконтроль (C3), UML/ER-диаграммы (N7),
снимки версий (N9), сборка ZIP для сдачи (N11) и синхронность v2.2.0."""

from __future__ import annotations

import ast
import io
import json
from pathlib import Path
import subprocess
import sys
import zipfile

from docx import Document
from docx.shared import Cm, Pt
from PIL import Image
import pymupdf
import pytest

from core.cli_runner import EXIT_OK, EXIT_STRICT_FAIL, main as cli_main
from core.diagram_builder import (
    DiagramParseError,
    parse_python_uml,
    parse_python_uml_path,
    parse_sql_er,
    render_er_png,
    render_uml_png,
)
from core.docx_builder import build_report
from core.models import ProjectDraft, ReportOptions, TitleData
from core.normcontrol import (
    NormControlError,
    export_normcontrol_html,
    export_normcontrol_pdf,
    run_normcontrol,
)
from core.parser import parse_markdown
from core.project_io import load_project_bundle, save_project_bundle
from core.snapshots import (
    MAX_SNAPSHOTS,
    SNAPSHOTS_INDEX_NAME,
    compute_side_by_side_diff,
    compute_unified_diff,
    create_snapshot,
    delete_snapshot,
    diff_stats,
    restore_snapshot,
)
from core.submission_packer import (
    collect_submission_plan,
    is_secret_or_unsafe_file,
    pack_submission_zip,
    suggest_submission_zip_name,
)
from core.version import APP_VERSION


def _build_valid_gost_docx(out_path: Path, *, font_size: int = 14) -> Path:
    md = """## ВВЕДЕНИЕ
В данной работе рассматривается разработка модуля анализа данных [1].

## 1 Анализ предметной области
В таблице 1 приведены основные параметры алгоритма обработки данных.

Таблица 1 – Параметры алгоритма
| Параметр | Значение |
|---|---|
| Точность | 0.99 |

## ЗАКЛЮЧЕНИЕ
В ходе работы были выполнены все поставленные задачи и подтверждена корректность модели.

## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ
1. Иванов И. И. Алгоритмы анализа данных. – М.: Наука, 2024. – 200 с.
"""
    parsed = parse_markdown(md)
    doc = parsed.document
    doc.title = TitleData(
        work_title="Исследование алгоритмов анализа данных",
        student_name="Иванов И. И.",
        student_group="4311",
        work_number="2",
    )
    doc.options = ReportOptions(
        body_font_size=font_size,
        include_toc=True,
        include_references=True,
    )
    build_report(doc, out_path)
    return out_path


def _build_broken_docx(out_path: Path) -> Path:
    d = Document()
    sec = d.sections[0]
    sec.left_margin = Cm(1.0)
    sec.right_margin = Cm(0.8)
    d.add_heading("1. Неправильный заголовок с точкой.", level=1)
    p = d.add_paragraph(
        "Обычный абзац без красной строки и неверным шрифтом в университете ГУАП, ссылка [99]."
    )
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.size = Pt(11)
    d.save(out_path)
    return out_path


# ---------------------------------------------------------------------------
# 1. C3 — Нормоконтроль чужого .docx + CLI audit
# ---------------------------------------------------------------------------


def test_c3_normcontrol_good_and_broken_docx(tmp_path: Path) -> None:
    good_docx = _build_valid_gost_docx(tmp_path / "good_gost.docx", font_size=14)
    rep_ok = run_normcontrol(good_docx, profile="guap_gost_14")
    assert rep_ok.summary.errors == 0
    assert rep_ok.summary.score_percent >= 95.0

    bad_docx = _build_broken_docx(tmp_path / "bad_gost.docx")
    rep_bad = run_normcontrol(bad_docx, profile="guap_gost_14")
    codes = {i.code for i in rep_bad.issues}
    assert rep_bad.summary.errors >= 5
    assert rep_bad.summary.score_percent < 50.0
    for expected in (
        "page_margin",
        "body_font",
        "body_font_size",
        "first_line_indent",
        "heading_trailing_dot",
        "missing_section",
        "bib_broken_ref",
        "guap_brand",
    ):
        assert expected in codes, f"Не выявлено нарушение {expected}, найдены: {sorted(codes)}"

    # Экспорт HTML и офлайн PDF с проверкой кириллицы
    html_out = export_normcontrol_html(rep_bad, tmp_path / "checklist.html")
    pdf_out = export_normcontrol_pdf(rep_bad, tmp_path / "checklist.pdf")

    html_text = html_out.read_text(encoding="utf-8")
    assert "Чеклист нормоконтроля ГОСТ" in html_text
    assert "Calibri" in html_text

    assert pdf_out.is_file() and pdf_out.stat().st_size > 1000
    with pymupdf.open(str(pdf_out)) as pdf_doc:
        assert len(pdf_doc) >= 1
        extracted = "\n".join(page.get_text() for page in pdf_doc)
        assert "Нормоконтроль" in extracted or "нормоконтроля" in extracted
        assert "ГОСТ" in extracted


def test_c3_normcontrol_rejects_zip_slip(tmp_path: Path) -> None:
    evil_docx = tmp_path / "evil.docx"
    with zipfile.ZipFile(evil_docx, "w") as zf:
        zf.writestr("../escape.xml", "<x/>")
        zf.writestr("word/document.xml", "<w:document/>")

    with pytest.raises(NormControlError):
        run_normcontrol(evil_docx)


def test_c3_cli_audit_strict_json_and_no_pyside6(tmp_path: Path) -> None:
    good_docx = _build_valid_gost_docx(tmp_path / "ok.docx", font_size=14)
    bad_docx = _build_broken_docx(tmp_path / "bad.docx")
    html_out = tmp_path / "audit.html"
    pdf_out = tmp_path / "audit.pdf"

    # Внутрипроцессная проверка кодов возврата
    rc_ok = cli_main(["audit", str(good_docx), "--profile", "guap_gost_14", "--strict"])
    assert rc_ok == EXIT_OK

    rc_bad = cli_main(
        [
            "audit",
            str(bad_docx),
            "--profile",
            "guap_gost_14",
            "--html",
            str(html_out),
            "--pdf",
            str(pdf_out),
            "--strict",
        ]
    )
    assert rc_bad == EXIT_STRICT_FAIL
    assert html_out.is_file()
    assert pdf_out.is_file()

    # Subprocess-проверка JSON и отсутствия импорта PySide6
    proc = subprocess.run(
        [
            sys.executable,
            "-c",
            (
                "import sys, core.cli_runner as cr; "
                f"rc = cr.main(['audit', {str(bad_docx)!r}, '--profile', 'guap_gost_14', '--json', '--strict']); "
                "assert 'PySide6' not in sys.modules, 'PySide6 imported in headless CLI!'; "
                "sys.exit(rc)"
            ),
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=False,
    )
    assert proc.returncode == EXIT_STRICT_FAIL
    payload = json.loads(proc.stdout)
    assert payload["profile_id"] == "guap_gost_14"
    assert payload["summary"]["errors"] > 0
    assert len(payload["issues"]) > 0


# ---------------------------------------------------------------------------
# 2. N7 — Офлайн-генератор UML (Python AST) и ER (SQL CREATE TABLE) 300 DPI
# ---------------------------------------------------------------------------


def test_n7_python_uml_ast_and_png_300dpi(tmp_path: Path) -> None:
    py_src = """
from dataclasses import dataclass

class Entity:
    id: int
    def save(self) -> bool:
        return True

@dataclass
class LineItem:
    title: str
    amount: float

class Invoice(Entity):
    items: list[LineItem]
    _tax: float
    __secret: str

    def __init__(self, owner: str) -> None:
        self.owner = owner

    def total(self) -> float:
        return 0.0
"""
    diag = parse_python_uml(py_src)
    names = {c.name for c in diag.classes}
    assert names == {"Entity", "LineItem", "Invoice"}

    rel_pairs = {(r.source, r.target, r.kind) for r in diag.relations}
    assert ("Invoice", "Entity", "inheritance") in rel_pairs
    assert ("Invoice", "LineItem", "composition") in rel_pairs

    invoice = next(c for c in diag.classes if c.name == "Invoice")
    attr_names = {a.name for a in invoice.attributes}
    assert {"items", "_tax", "owner"} <= attr_names
    assert "__secret" not in attr_names  # приватные скрыты по умолчанию

    out_png = tmp_path / "uml.png"
    png_bytes = render_uml_png(diag, out_png)
    assert out_png.is_file() and png_bytes[:8] == b"\x89PNG\r\n\x1a\n"
    img = Image.open(io.BytesIO(png_bytes))
    assert img.width >= 300 and img.height >= 200
    dpi_x, dpi_y = img.info.get("dpi", (0, 0))
    assert abs(dpi_x - 300) < 2 and abs(dpi_y - 300) < 2

    # Парсинг из каталога с .py файлами
    pkg_dir = tmp_path / "pkg"
    pkg_dir.mkdir()
    (pkg_dir / "models.py").write_text(py_src, encoding="utf-8")
    diag_dir = parse_python_uml_path(pkg_dir)
    assert len(diag_dir.classes) == 3

    with pytest.raises(DiagramParseError):
        parse_python_uml("x = 1 + 2")


def test_n7_sql_er_parser_and_png_300dpi(tmp_path: Path) -> None:
    sql = """
-- Схема учебного портала
CREATE TABLE departments (
    id INTEGER PRIMARY KEY,
    title VARCHAR(150) NOT NULL UNIQUE
);

CREATE TABLE students (
    id INTEGER PRIMARY KEY,
    full_name VARCHAR(200) NOT NULL,
    department_id INTEGER NOT NULL REFERENCES departments(id)
);

CREATE TABLE submissions (
    id INTEGER PRIMARY KEY,
    score DECIMAL(5, 2),
    student_id INTEGER NOT NULL,
    FOREIGN KEY (student_id) REFERENCES students(id)
);
"""
    er = parse_sql_er(sql)
    assert [t.name for t in er.tables] == ["departments", "students", "submissions"]
    rel_pairs = {(r.source_table, r.target_table) for r in er.relations}
    assert rel_pairs == {("students", "departments"), ("submissions", "students")}

    students_tbl = next(t for t in er.tables if t.name == "students")
    id_col = next(c for c in students_tbl.columns if c.name == "id")
    dep_col = next(c for c in students_tbl.columns if c.name == "department_id")
    assert id_col.is_pk is True
    assert dep_col.is_fk is True and dep_col.not_null is True

    out_png = tmp_path / "er.png"
    png_bytes = render_er_png(er, out_png)
    assert out_png.is_file() and png_bytes[:8] == b"\x89PNG\r\n\x1a\n"
    img = Image.open(io.BytesIO(png_bytes))
    assert img.width >= 300 and img.height >= 200
    dpi_x, _ = img.info.get("dpi", (0, 0))
    assert abs(dpi_x - 300) < 2


# ---------------------------------------------------------------------------
# 3. N9 — Снимки версий (Snapshots) и Diff внутри .gostrep
# ---------------------------------------------------------------------------


def test_n9_snapshots_roundtrip_diff_restore_and_legacy_compat(tmp_path: Path) -> None:
    draft = ProjectDraft(
        title=TitleData(student_name="Петров П. П.", student_group="4311", work_title="Отчёт"),
        markdown="## ВВЕДЕНИЕ\nПервая версия текста.\n",
    )
    snap1 = create_snapshot(
        draft.snapshots, "До правок научрука", draft.markdown, note="Черновик 1", title=draft.title
    )
    draft.markdown = "## ВВЕДЕНИЕ\nВторая версия текста.\nДобавлен новый абзац.\n"
    snap2 = create_snapshot(draft.snapshots, "После правок", draft.markdown)

    # Сохраняем в .gostrep ZIP и проверяем структуру snapshots/
    gostrep_path = tmp_path / "proj.gostrep"
    save_project_bundle(draft, gostrep_path)
    with zipfile.ZipFile(gostrep_path, "r") as zf:
        names = set(zf.namelist())
        assert SNAPSHOTS_INDEX_NAME in names
        assert f"snapshots/{snap1.id}.md" in names
        assert f"snapshots/{snap2.id}.md" in names

    loaded = load_project_bundle(gostrep_path)
    assert len(loaded.draft.snapshots) == 2
    assert loaded.draft.snapshots[0].name == "До правок научрука"
    assert "Первая версия" in loaded.draft.snapshots[0].markdown

    # Diff (unified и side-by-side)
    udiff = compute_unified_diff(loaded.draft.snapshots[0].markdown, loaded.draft.markdown)
    assert "-Первая версия текста." in udiff
    assert "+Вторая версия текста." in udiff
    sbs = compute_side_by_side_diff(loaded.draft.snapshots[0].markdown, loaded.draft.markdown)
    assert any(r.tag in ("replace", "insert") for r in sbs)
    st = diff_stats(loaded.draft.snapshots[0].markdown, loaded.draft.markdown)
    assert (st["added"] + st["changed"]) >= 1

    # Откат с автоматическим страховочным снимком
    target, backup = restore_snapshot(
        loaded.draft.snapshots,
        snap1.id,
        loaded.draft.markdown,
        current_title=loaded.draft.title,
        create_backup=True,
    )
    assert target.id == snap1.id
    assert backup is not None
    assert "Авто-бэкап" in backup.name
    assert len(loaded.draft.snapshots) == 3

    # Удаление и лимит MAX_SNAPSHOTS
    assert delete_snapshot(loaded.draft.snapshots, snap2.id) is True
    for i in range(MAX_SNAPSHOTS + 5):
        create_snapshot(loaded.draft.snapshots, f"S{i}", f"text {i}")
    assert len(loaded.draft.snapshots) == MAX_SNAPSHOTS

    # Обратная совместимость: старый JSON v1 без snapshots
    legacy_json = tmp_path / "legacy_v1.gostrep"
    legacy_json.write_text(
        json.dumps({"version": 1, "markdown": "# Старый отчёт", "title": {}, "assets": {}}),
        encoding="utf-8",
    )
    res_v1 = load_project_bundle(legacy_json)
    assert res_v1.draft.snapshots == []
    assert "Старый отчёт" in res_v1.draft.markdown

    # Обратная совместимость: ZIP v2 без папки snapshots/
    old_zip = tmp_path / "old_v2.gostrep"
    with zipfile.ZipFile(old_zip, "w") as zf:
        zf.writestr("manifest.json", json.dumps({"format_version": 2}))
        zf.writestr("project.json", json.dumps({"version": 1, "markdown": "ZIP v2", "title": {}, "assets": {}}))
    res_v2 = load_project_bundle(old_zip)
    assert res_v2.draft.snapshots == []
    assert res_v2.draft.markdown == "ZIP v2"


# ---------------------------------------------------------------------------
# 4. N11 — Сборка ZIP для сдачи преподавателю
# ---------------------------------------------------------------------------


def test_n11_submission_packer_naming_and_security(tmp_path: Path) -> None:
    title = TitleData(student_name="Иванов И. И.", student_group="4311", work_number="2")
    zip_name = suggest_submission_zip_name(title, doc_type="lab")
    assert zip_name == "Иванов_4311_ЛР2.zip"

    # Подготовим проект с хорошим кодом, мусором и секретами
    proj = tmp_path / "student_project"
    proj.mkdir()
    (proj / ".gitignore").write_text("*.log\nignored_dir/\n", encoding="utf-8")
    (proj / "main.py").write_text("print('hello')\n", encoding="utf-8")
    (proj / "debug.log").write_text("log", encoding="utf-8")
    (proj / ".env").write_text("API_KEY=secret123", encoding="utf-8")
    (proj / "ai_config.json").write_text('{"api_key": "dpapi"}', encoding="utf-8")
    (proj / "private.key").write_text("SECRET", encoding="utf-8")
    for junk in (".git", ".venv", "__pycache__", "ignored_dir"):
        d = proj / junk
        d.mkdir()
        (d / "file.txt").write_text("junk", encoding="utf-8")

    docx_file = tmp_path / "Отчет_ЛР2_4311.docx"
    docx_file.write_bytes(b"PK\x03\x04dummy-docx")
    pdf_file = tmp_path / "Отчет_ЛР2_4311.pdf"
    pdf_file.write_bytes(b"%PDF-1.4\ndummy")

    out_zip = proj / zip_name  # специально внутри proj, чтобы проверить защиту от рекурсии!
    plan = collect_submission_plan(
        title_data=title,
        doc_type="lab",
        docx_path=docx_file,
        source_project_dir=proj,
        output_zip_path=out_zip,
    )
    res = pack_submission_zip(plan, out_zip)
    assert res.zip_path.is_file()
    assert is_secret_or_unsafe_file(".env")
    assert is_secret_or_unsafe_file("ai_config.json")
    assert not is_secret_or_unsafe_file("main.py")

    with zipfile.ZipFile(res.zip_path, "r") as zf:
        entries = set(zf.namelist())
    assert "Отчет_ЛР2_4311.docx" in entries
    assert "Отчет_ЛР2_4311.pdf" in entries
    assert "src/main.py" in entries
    # Мусор, .gitignore и секреты строго отсутствуют
    for forbidden in (".env", "ai_config.json", "private.key", ".venv/", ".git/", "__pycache__/", "debug.log", "ignored_dir/", zip_name):
        assert not any(forbidden in e for e in entries), f"Запрещённый элемент попал в архив: {forbidden} ({entries})"


# ---------------------------------------------------------------------------
# 5. Архитектура (без PySide6 в core/), UI-тесты (dark/light) и версия 2.2.0
# ---------------------------------------------------------------------------


def test_new_core_modules_have_no_pyside6_imports() -> None:
    modules = [
        Path("core/normcontrol.py"),
        Path("core/diagram_builder.py"),
        Path("core/snapshots.py"),
        Path("core/submission_packer.py"),
        Path("core/cli_runner.py"),
    ]
    for path in modules:
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    assert not alias.name.startswith("PySide6"), f"PySide6 import in {path}"
            elif isinstance(node, ast.ImportFrom):
                mod = node.module or ""
                assert not mod.startswith("PySide6"), f"PySide6 from-import in {path}"


def test_stage22_3_dialogs_dark_and_light_themes(tmp_path: Path) -> None:
    from PySide6.QtWidgets import QApplication
    from ui.diagram_dialog import DiagramGeneratorDialog
    from ui.normcontrol_dialog import NormControlDialog
    from ui.snapshots_dialog import SnapshotsDialog
    from ui.submission_dialog import SubmissionPackDialog
    from ui.theme import apply_theme

    app = QApplication.instance() or QApplication([])

    bad_docx = _build_broken_docx(tmp_path / "ui_bad.docx")
    snaps = []
    cur_md = {"text": "## ВВЕДЕНИЕ\nВерсия 1\n"}

    nc_dlg = NormControlDialog()
    diag_dlg = DiagramGeneratorDialog(output_dir=tmp_path / "imgs")
    snap_dlg = SnapshotsDialog(
        snapshots=snaps,
        current_markdown_provider=lambda: cur_md["text"],
        on_restore=lambda txt: cur_md.__setitem__("text", txt),
    )
    sub_dlg = SubmissionPackDialog(
        title_data=TitleData(student_name="Сидоров С. С.", student_group="4311", work_number="1"),
        docx_path=bad_docx,
        default_dir=tmp_path,
    )

    try:
        # Проверяем реальные действия без модальных окон
        rep = nc_dlg.run_check(bad_docx)
        assert rep is not None and rep.summary.errors > 0

        assert diag_dlg.render_preview() is True
        diag_dlg.tabs.setCurrentIndex(1)
        assert diag_dlg.render_preview() is True
        saved_png = diag_dlg.save_to_managed_png()
        assert saved_png is not None and saved_png.is_file()

        s1 = snap_dlg.create_snapshot_now("Снимок 1")
        cur_md["text"] = "## ВВЕДЕНИЕ\nВерсия 2\n"
        snap_dlg.refresh_list(select_id=s1.id)
        restored = snap_dlg.restore_selected_snapshot()
        assert restored is not None and cur_md["text"] == "## ВВЕДЕНИЕ\nВерсия 1\n"

        pack_res = sub_dlg.build_zip_now(tmp_path / "ui_sub.zip")
        assert pack_res.zip_path.is_file() and pack_res.file_count >= 1

        # Живое переключение тем dark <-> light
        for theme_name in ("dark", "light", "dark"):
            apply_theme(app, theme_name)
            nc_dlg.apply_theme(theme_name)
            diag_dlg.apply_theme(theme_name)
            snap_dlg.apply_theme(theme_name)
            sub_dlg.apply_theme(theme_name)
    finally:
        for d in (nc_dlg, diag_dlg, snap_dlg, sub_dlg):
            d.close()


def test_mainwindow_stage22_3_hooks_and_palette() -> None:
    from PySide6.QtWidgets import QApplication
    from ui.main_window import MainWindow

    _app = QApplication.instance() or QApplication([])
    win = MainWindow(enable_autosave_recovery_prompt=False, confirm_on_close=False)
    try:
        assert hasattr(win, "action_normcontrol")
        assert hasattr(win, "action_diagram_generator")
        assert hasattr(win, "action_snapshots")
        assert hasattr(win, "action_submission_zip")
        assert hasattr(win, "pack_submission_zip_btn")
        assert hasattr(win.assets_panel, "diagram_gen_btn")

        cmd_ids = {cmd.id for cmd in win._build_palette_commands()}
        for cid in ("normcontrol", "diagram_generator", "snapshots", "submission_zip"):
            assert cid in cmd_ids
    finally:
        win.close()


def test_version_2_2_0_synced_across_docs_and_build_script() -> None:
    assert APP_VERSION == "3.0.0"

    readme = Path("README.md").read_text(encoding="utf-8")
    assert "# GostGUAP Report v3.0.0" in readme
    assert "cli.py audit" in readme
    assert 'APP_VERSION = "3.0.0"' in readme

    changelog = Path("CHANGELOG.md").read_text(encoding="utf-8")
    assert "## [2.2.0] - 2026-12-27" in changelog
    assert "## [3.0.0] - 2026-12-27" in changelog

    build_ps1 = Path("build_exe.ps1").read_text(encoding="utf-8")
    for mod in (
        "core.normcontrol",
        "core.diagram_builder",
        "core.snapshots",
        "core.submission_packer",
        "ui.normcontrol_dialog",
        "ui.diagram_dialog",
        "ui.snapshots_dialog",
        "ui.submission_dialog",
    ):
        assert mod in build_ps1


def test_submission_zip_name_extracts_surname_with_leading_initials():
    """Регрессия QA-1 v2.2.0: 'И. О. Фамилия' и 'И.О. Фамилия' должны давать фамилию, а не инициал."""
    from core.models import TitleData
    from core.submission_packer import suggest_submission_zip_name

    t1 = TitleData(student_name="Е. В. Авдошин", student_group="4517", work_number="3")
    assert suggest_submission_zip_name(t1, doc_type="lab") == "Авдошин_4517_ЛР3.zip"

    t2 = TitleData(student_name="И.И. Иванов", student_group="4211")
    assert suggest_submission_zip_name(t2, doc_type="coursework") == "Иванов_4211_Курсовая_работа.zip"

    t3 = TitleData(student_name="Смирнов А. Б.", student_group="4517")
    assert suggest_submission_zip_name(t3, doc_type="coursework") == "Смирнов_4517_Курсовая_работа.zip"

