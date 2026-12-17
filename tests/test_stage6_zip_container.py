"""Автотесты этапа 1/3 для v1.1.0: самодостаточный ZIP-контейнер .gostrep."""

from __future__ import annotations

import json
import os
from pathlib import Path
import shutil
import zipfile

from docx import Document
from PIL import Image
import pytest
from PySide6.QtGui import QColor, QImage
from PySide6.QtWidgets import QApplication

from core.docx_builder import build_report
from core.models import ProjectDraft, ReportOptions, TitleData
from core.parser import parse_markdown
from core.project_io import (
    APP_VERSION,
    FORMAT_VERSION,
    LEGACY_FORMAT_VERSION,
    MANIFEST_NAME,
    PROJECT_JSON_NAME,
    ProjectIOError,
    cleanup_all_temp_dirs,
    cleanup_temp_dir,
    is_zip_project,
    load_project,
    load_project_bundle,
    save_project,
    save_project_bundle,
)
from core.validator import has_errors, validate_report
from ui.assets_panel import FigureSlotCard
from ui.main_window import MainWindow


SAMPLE_REPORT_MD = """\
## 1 Цель работы

В ходе работы проверена схема (на рисунке 1), приведён исходный код (листинг 1) и таблица 1.

[ВСТАВИТЬ СКРИНШОТ: Главный экран приложения]

Листинг 1 – Реализация алгоритма

[ВСТАВИТЬ ТЕКСТ ФАЙЛА main.py]

Таблица 1 – Результаты замеров

[ВСТАВИТЬ ТАБЛИЦУ]

## Выводы

Автономный контейнер .gostrep работает корректно.
"""


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    app = QApplication.instance()
    if app is None:
        app = QApplication(["pytest-zip-v110"])
    return app


def _make_png(path: Path, color: tuple[int, int, int] = (40, 120, 200)) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    img = Image.new("RGB", (180, 100), color=color)
    img.save(path, format="PNG")
    return path


def _make_qimage(color: QColor) -> QImage:
    img = QImage(120, 80, QImage.Format.Format_RGBA8888)
    img.fill(color)
    return img


# ---------------------------------------------------------------------------
# 1. Формат ZIP v2, round-trip, дедупликация и защита от коллизий
# ---------------------------------------------------------------------------


def test_zip_v2_structure_roundtrip_multipart_and_dedup(tmp_path: Path) -> None:
    img1 = _make_png(tmp_path / "src" / "part 1 (ui).png", (200, 40, 40))
    img2 = _make_png(tmp_path / "src" / "part 2.png", (40, 180, 70))
    img1_dup = tmp_path / "src" / "copy_of_part1.png"
    shutil.copy2(img1, img1_dup)

    # Коллизия имён для разных файлов из разных папок
    code_a = tmp_path / "dir_a" / "main.py"
    code_b = tmp_path / "dir_b" / "main.py"
    code_a.parent.mkdir(parents=True, exist_ok=True)
    code_b.parent.mkdir(parents=True, exist_ok=True)
    code_a.write_text("print('version A')\n", encoding="utf-8")
    code_b.write_text("print('version B')\n", encoding="utf-8")

    csv_file = tmp_path / "src" / "results.csv"
    csv_file.write_text("N;Time\n100;0.12\n200;0.24\n", encoding="utf-8")

    draft = ProjectDraft(
        title=TitleData(
            department="41",
            work_type="ЛАБОРАТОРНОЙ",
            work_number="5",
            work_title="Самодостаточный контейнер",
            course_name="Программная инженерия",
        ),
        options=ReportOptions(
            include_toc=True,
            numbering_mode="by_lab",
            bullet_style="en_dash",
            em_dash_mode="hyphen",
            conclusion_title="ЗАКЛЮЧЕНИЕ",
            section_page_breaks=True,
            table_continuation=True,
        ),
        markdown=SAMPLE_REPORT_MD,
        assets={
            "figure_1": [str(img1), str(img2)],
            "figure_dup": [str(img1_dup)],
            "listing_1": [str(code_a), str(code_b)],
            "table_1": [str(csv_file)],
        },
    )

    out_path = tmp_path / "lab5.gostrep"
    save_res = save_project_bundle(draft, out_path)
    assert save_res.path == out_path
    assert save_res.format_version == FORMAT_VERSION
    assert save_res.warnings == []
    assert save_res.packed_files == 5  # img1, img2, code_a, code_b, csv_file
    assert save_res.deduplicated_files == 1  # img1_dup == img1 по SHA-256
    assert is_zip_project(out_path)
    assert zipfile.is_zipfile(out_path)

    with zipfile.ZipFile(out_path, "r") as zf:
        names = set(zf.namelist())
        assert MANIFEST_NAME in names
        assert PROJECT_JSON_NAME in names

        manifest = json.loads(zf.read(MANIFEST_NAME).decode("utf-8"))
        assert manifest["format_version"] == 2
        assert manifest["app_version"] == APP_VERSION
        assert "saved_at" in manifest and manifest["saved_at"]

        proj_json = json.loads(zf.read(PROJECT_JSON_NAME).decode("utf-8"))
        # Все пути внутри project.json — относительные POSIX-пути assets/...
        for slot_paths in proj_json["assets"].values():
            for p in slot_paths:
                assert p.startswith("assets/")
                assert "\\" not in p
                assert p in names

        # Дедупликация: figure_1[0] и figure_dup[0] указывают на один и тот же файл в архиве
        assert proj_json["assets"]["figure_1"][0] == proj_json["assets"]["figure_dup"][0]
        assert proj_json["assets"]["figure_1"][0].startswith("assets/images/")
        assert proj_json["assets"]["listing_1"][0].startswith("assets/files/")
        assert proj_json["assets"]["listing_1"][0] != proj_json["assets"]["listing_1"][1]

    load_res = load_project_bundle(out_path)
    try:
        assert load_res.format_version == FORMAT_VERSION
        assert load_res.warnings == []
        assert load_res.temp_dir is not None and load_res.temp_dir.is_dir()
        assert load_res.draft.title == draft.title
        assert load_res.draft.options == draft.options
        assert load_res.draft.markdown == draft.markdown

        # Все восстановленные файлы существуют и побайтно совпадают с исходниками
        assert Path(load_res.draft.assets["figure_1"][0]).read_bytes() == img1.read_bytes()
        assert Path(load_res.draft.assets["figure_1"][1]).read_bytes() == img2.read_bytes()
        assert Path(load_res.draft.assets["listing_1"][0]).read_text(encoding="utf-8") == "print('version A')\n"
        assert Path(load_res.draft.assets["listing_1"][1]).read_text(encoding="utf-8") == "print('version B')\n"
        assert Path(load_res.draft.assets["table_1"][0]).read_bytes() == csv_file.read_bytes()
    finally:
        cleanup_temp_dir(load_res.temp_dir)
    assert not load_res.temp_dir.exists()


# ---------------------------------------------------------------------------
# 2. Автономность после удаления исходников и переноса .gostrep
# ---------------------------------------------------------------------------


def test_autonomy_after_deleting_sources_and_moving_project(tmp_path: Path) -> None:
    src_dir = tmp_path / "original_sources"
    img1 = _make_png(src_dir / "shot1.png", (10, 80, 160))
    img2 = _make_png(src_dir / "shot2.png", (160, 80, 10))
    code_file = src_dir / "main.py"
    code_file.write_text("def solve(n: int) -> int:\n    return n * 2\n", encoding="utf-8")
    csv_file = src_dir / "metrics.csv"
    csv_file.write_text("Параметр;Значение\nN;1000\nВремя, мс;4.5\n", encoding="utf-8")

    draft = ProjectDraft(
        title=TitleData(
            department="41",
            work_number="3",
            work_title="Проверка автономности",
            course_name="Информатика",
        ),
        options=ReportOptions(),
        markdown=SAMPLE_REPORT_MD,
        assets={
            "figure_1": [str(img1), str(img2)],
            "listing_1": [str(code_file)],
            "table_1": [str(csv_file)],
        },
    )

    saved = save_project(draft, tmp_path / "portable.gostrep")

    # Удаляем ВСЕ исходные файлы и переносим .gostrep в другую папку
    shutil.rmtree(src_dir)
    assert not img1.exists()
    assert not code_file.exists()
    assert not csv_file.exists()

    moved_dir = tmp_path / "another_machine"
    moved_dir.mkdir()
    moved_project = moved_dir / "portable.gostrep"
    shutil.move(str(saved), str(moved_project))

    load_res = load_project_bundle(moved_project)
    try:
        assert load_res.warnings == []
        parsed = parse_markdown(load_res.draft.markdown, work_num=load_res.draft.title.work_number)
        parsed.document.title = load_res.draft.title
        parsed.document.options = load_res.draft.options

        issues = validate_report(parsed.document, assets=load_res.draft.assets)
        assert not has_errors(issues)

        out_docx = moved_dir / "report.docx"
        build_report(parsed.document, out_docx, assets=load_res.draft.assets)
        assert out_docx.is_file()

        doc = Document(str(out_docx))
        full_text = "\n".join(p.text for p in doc.paragraphs)
        assert "Рисунок 1 – Главный экран приложения (часть 1)" in full_text
        assert "Рисунок 1 – Главный экран приложения (часть 2)" in full_text
        assert "Листинг 1 – Реализация алгоритма" in full_text
        assert "Таблица 1 – Результаты замеров" in full_text
        assert len(doc.inline_shapes) == 2
    finally:
        cleanup_temp_dir(load_res.temp_dir)


# ---------------------------------------------------------------------------
# 3. Обратная совместимость со старым JSON .gostrep (v1) + отсутствующие файлы
# ---------------------------------------------------------------------------


def test_legacy_json_compatibility_missing_files_and_upgrade_to_zip(tmp_path: Path) -> None:
    existing_img = _make_png(tmp_path / "ok.png", (90, 90, 220))
    missing_code = tmp_path / "deleted_file.py"

    legacy_payload = {
        "version": 1,
        "title": {
            "department": "42",
            "work_type": "ПРАКТИЧЕСКОЙ",
            "work_number": "2",
            "work_title": "Старый JSON проект",
        },
        "options": {"include_toc": True},
        "markdown": "## 1 Раздел\n\nТекст.\n",
        "assets": {
            "figure_1": [str(existing_img)],
            "listing_1": [str(missing_code)],
        },
    }
    legacy_path = tmp_path / "legacy_v1.gostrep"
    legacy_path.write_text(
        json.dumps(legacy_payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    assert not is_zip_project(legacy_path)

    loaded = load_project_bundle(legacy_path)
    assert loaded.format_version == LEGACY_FORMAT_VERSION
    assert loaded.temp_dir is None
    assert loaded.draft.title.work_title == "Старый JSON проект"
    assert len(loaded.warnings) == 1
    assert "deleted_file.py" in loaded.warnings[0]

    # Пересохранение поверх того же файла атомарно переводит его в ZIP v2
    save_res = save_project_bundle(loaded.draft, legacy_path)
    assert is_zip_project(legacy_path)
    assert save_res.format_version == FORMAT_VERSION
    assert save_res.packed_files == 1
    assert len(save_res.warnings) == 1
    assert "deleted_file.py" in save_res.warnings[0]

    # Удаляем existing_img — после пересохранения в ZIP он остался внутри контейнера
    existing_img.unlink()
    reloaded = load_project_bundle(legacy_path)
    try:
        assert reloaded.format_version == FORMAT_VERSION
        assert Path(reloaded.draft.assets["figure_1"][0]).is_file()
        assert len(reloaded.warnings) == 1
        assert "deleted_file.py" in reloaded.warnings[0]
    finally:
        cleanup_temp_dir(reloaded.temp_dir)


# ---------------------------------------------------------------------------
# 4. Защита от Zip Slip (path traversal, абсолютные пути, симлинки)
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    "malicious_name",
    [
        "../evil.txt",
        "assets/../../evil.txt",
        "assets/images/../../../evil.png",
        "/etc/passwd",
        "\\Windows\\System32\\evil.dll",
        "C:/evil.txt",
        "assets/C:evil.txt",
    ],
)
def test_zip_slip_protection_rejects_malicious_paths(
    tmp_path: Path, malicious_name: str
) -> None:
    bad_zip = tmp_path / "malicious.gostrep"
    with zipfile.ZipFile(bad_zip, "w") as zf:
        zf.writestr(PROJECT_JSON_NAME, json.dumps(ProjectDraft().to_dict()))
        zf.writestr(malicious_name, "pwned")

    with pytest.raises(ProjectIOError):
        load_project_bundle(bad_zip)

    assert not (tmp_path / "evil.txt").exists()


def test_zip_slip_protection_rejects_symlinks(tmp_path: Path) -> None:
    bad_zip = tmp_path / "symlink.gostrep"
    with zipfile.ZipFile(bad_zip, "w") as zf:
        zf.writestr(PROJECT_JSON_NAME, json.dumps(ProjectDraft().to_dict()))
        info = zipfile.ZipInfo("assets/images/link.png")
        info.external_attr = (0o120777 << 16)
        zf.writestr(info, "/etc/passwd")

    with pytest.raises(ProjectIOError):
        load_project_bundle(bad_zip)


# ---------------------------------------------------------------------------
# 5. Атомарность сохранения при сбое записи
# ---------------------------------------------------------------------------


def test_atomic_save_preserves_existing_file_on_write_failure(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    img = _make_png(tmp_path / "ok.png")
    original_draft = ProjectDraft(
        title=TitleData(work_title="Оригинальная версия"),
        markdown="## 1 Раздел\n\nОригинал.\n",
        assets={"figure_1": [str(img)]},
    )
    target = save_project(original_draft, tmp_path / "report.gostrep")
    original_bytes = target.read_bytes()

    # Имитируем сбой на этапе os.replace
    def _boom(src: object, dst: object) -> None:
        raise OSError("Simulated disk full / replace error")

    monkeypatch.setattr("core.project_io.os.replace", _boom)

    updated_draft = ProjectDraft(
        title=TitleData(work_title="Повреждённая попытка"),
        markdown="## 1 Раздел\n\nНовое.\n",
        assets={"figure_1": [str(img)]},
    )
    with pytest.raises(OSError, match="Simulated disk full"):
        save_project(updated_draft, target)

    # Исходный файл не повреждён, временных .tmp файлов рядом не осталось
    assert target.read_bytes() == original_bytes
    leftover_tmps = list(tmp_path.glob("*.tmp"))
    assert leftover_tmps == []

    # Исходный файл по-прежнему штатно открывается
    restored = load_project(target)
    assert restored.title.work_title == "Оригинальная версия"
    cleanup_all_temp_dirs()


# ---------------------------------------------------------------------------
# 6. Сквозной UI-сценарий: Ctrl+V скриншот -> .gostrep -> удаление исходников
#    -> перенос -> открытие -> сборка .docx + очистка временных директорий
# ---------------------------------------------------------------------------


def test_ui_clipboard_paste_save_move_delete_open_build_and_cleanup(
    qapp: QApplication, tmp_path: Path
) -> None:
    pasted_dir = tmp_path / "pasted_images"
    code_file = tmp_path / "src_code" / "main.py"
    code_file.parent.mkdir(parents=True, exist_ok=True)
    code_file.write_text("print('hello from zip')\n", encoding="utf-8")
    csv_file = tmp_path / "src_code" / "tbl.csv"
    csv_file.write_text("A;B\n1;2\n", encoding="utf-8")

    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        pasted_images_dir=pasted_dir,
    )
    try:
        win.title_form.set_title_data(
            TitleData(
                department="41",
                teacher_position="Доцент",
                teacher_name="А. Б. Петров",
                work_type="ЛАБОРАТОРНОЙ",
                work_number="1",
                work_title="Проверка буфера и ZIP",
                course_name="Информатика",
                student_group="4517",
                student_name="Е. В. Авдошин",
                year="2026",
            )
        )
        win.markdown_edit.setPlainText(SAMPLE_REPORT_MD)
        win.parse_current_markdown()

        # Вставляем скриншот из буфера обмена (как Ctrl+V)
        fig_card = win.assets_panel.slot_cards()["figure_1"]
        assert isinstance(fig_card, FigureSlotCard)
        qapp.clipboard().setImage(_make_qimage(QColor(30, 140, 210)))
        assert win.assets_panel.paste_into_active_figure() is True
        pasted_paths = fig_card.files()
        assert len(pasted_paths) == 1
        pasted_file = Path(pasted_paths[0])
        assert pasted_file.is_file()
        assert pasted_file.parent == pasted_dir

        # Прикрепляем код и таблицу
        win.assets_panel.set_assets(
            {
                "figure_1": pasted_paths,
                "listing_1": [str(code_file)],
                "table_1": [str(csv_file)],
            }
        )
        win._refresh_validation()
        assert win.validation_badge.property("badge") == "ok"

        # Сохраняем .gostrep
        proj_path = win.save_project_to(tmp_path / "clipboard_lab.gostrep")
        assert is_zip_project(proj_path)

        # Удаляем вставленный скриншот и исходники, переносим .gostrep в другую папку
        shutil.rmtree(pasted_dir)
        shutil.rmtree(code_file.parent)
        assert not pasted_file.exists()

        relocated = tmp_path / "moved_here" / "clipboard_lab.gostrep"
        relocated.parent.mkdir()
        shutil.move(str(proj_path), str(relocated))

        # Создаём новый проект, затем открываем перенесённый .gostrep
        win.new_project()
        assert win._project_temp_dir is None

        win.open_project_from(relocated)
        temp_dir_1 = win._project_temp_dir
        assert temp_dir_1 is not None and temp_dir_1.is_dir()
        assert win.validation_badge.property("badge") == "ok"

        # Собираем .docx из открытого проекта
        doc = win.current_document()
        assert doc is not None
        out_docx = tmp_path / "moved_here" / "final_report.docx"
        build_report(doc, out_docx, assets=win.assets_panel.get_assets())
        assert out_docx.is_file()
        built = Document(str(out_docx))
        assert len(built.inline_shapes) == 1

        # При открытии нового проекта старая temp_dir должна удалиться
        win.new_project()
        assert not temp_dir_1.exists()

        # Повторно открываем и закрываем окно — closeEvent должен удалить temp_dir
        win.open_project_from(relocated)
        temp_dir_2 = win._project_temp_dir
        assert temp_dir_2 is not None and temp_dir_2.is_dir()
    finally:
        win.close()

    assert not temp_dir_2.exists()
