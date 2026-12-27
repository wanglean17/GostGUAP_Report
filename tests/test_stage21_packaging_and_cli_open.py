"""Автотесты этапа 2.1-4: иконки, CLI-открытие .gostrep, инсталлятор, сборка и версия 2.1.0."""

from __future__ import annotations

import struct
from pathlib import Path

import pytest
from PIL import Image
from PySide6.QtCore import QUrl
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import QApplication

import main as app_main
from core.models import ProjectDraft, TitleData
from core.paths import get_asset_path
from core.project_io import save_project_bundle
from core.session_store import load_recent_projects
from core.version import APP_VERSION
from ui.main_window import load_app_icon

EXPECTED_ICO_SIZES = [
    (16, 16),
    (24, 24),
    (32, 32),
    (48, 48),
    (64, 64),
    (128, 128),
    (256, 256),
]


def _read_ico_header_sizes(ico_path: Path) -> list[tuple[int, int]]:
    raw = ico_path.read_bytes()
    reserved, img_type, count = struct.unpack_from("<HHH", raw, 0)
    assert reserved == 0
    assert img_type == 1
    sizes: list[tuple[int, int]] = []
    for idx in range(count):
        w, h = struct.unpack_from("<BB", raw, 6 + idx * 16)
        sizes.append((256 if w == 0 else w, 256 if h == 0 else h))
    return sorted(sizes)


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app  # type: ignore[return-value]


# ---------------------------------------------------------------------------
# 1. Иконки приложения и файла .gostrep
# ---------------------------------------------------------------------------


def test_app_and_file_icons_exist_and_multisize(qapp: QApplication) -> None:
    app_svg = get_asset_path("icons", "app_icon.svg")
    app_ico = get_asset_path("icons", "app_icon.ico")
    file_svg = get_asset_path("icons", "gostrep_file.svg")
    file_ico = get_asset_path("icons", "gostrep_file.ico")

    for p in (app_svg, app_ico, file_svg, file_ico):
        assert p.is_file(), f"Отсутствует иконка: {p}"
        assert p.stat().st_size > 100

    # Векторные SVG валидны в QtSvg
    assert QSvgRenderer(str(app_svg)).isValid()
    assert QSvgRenderer(str(file_svg)).isValid()

    # Мультиразмерные ICO содержат все 7 размеров 16..256
    for ico in (app_ico, file_ico):
        assert _read_ico_header_sizes(ico) == EXPECTED_ICO_SIZES
        with Image.open(ico) as img:
            assert img.format == "ICO"
            assert sorted(img.info.get("sizes", set())) == EXPECTED_ICO_SIZES

    icon = load_app_icon()
    assert not icon.isNull()
    avail = {(s.width(), s.height()) for s in icon.availableSizes()}
    assert (16, 16) in avail
    assert (256, 256) in avail


# ---------------------------------------------------------------------------
# 2. Открытие .gostrep через аргумент командной строки
# ---------------------------------------------------------------------------


def test_extract_startup_project_path_variants() -> None:
    assert app_main.extract_startup_project_path(["GostGUAP_Report.exe"]) is None
    assert app_main.extract_startup_project_path(["GostGUAP_Report.exe", "--smoke-test"]) is None
    assert (
        app_main.extract_startup_project_path(
            ["GostGUAP_Report.exe", "-platform", "offscreen"]
        )
        is None
    )

    cyrillic_path = r"C:\Мои отчёты\Лаб 1\Отчёт №1.gostrep"
    assert app_main.extract_startup_project_path(
        ["GostGUAP_Report.exe", cyrillic_path]
    ) == Path(cyrillic_path)

    assert app_main.extract_startup_project_path(
        ["GostGUAP_Report.exe", "-platform", "offscreen", cyrillic_path]
    ) == Path(cyrillic_path)

    # При нескольких позиционных аргументах приоритет у .gostrep
    assert app_main.extract_startup_project_path(
        ["GostGUAP_Report.exe", "notes.txt", cyrillic_path]
    ) == Path(cyrillic_path)


def test_cli_open_valid_gostrep_with_spaces_and_cyrillic(
    qapp: QApplication, tmp_path: Path
) -> None:
    proj_dir = tmp_path / "Отчёты ГУАП 2026"
    proj_dir.mkdir(parents=True)
    proj_path = proj_dir / "Лабораторная работа №1.gostrep"
    recent_path = tmp_path / "recent.json"

    draft = ProjectDraft(
        title=TitleData(
            work_title="Проверка запуска по аргументу",
            work_number="1",
            student_name="Иванов И. И.",
        ),
        markdown="## 1 Цель работы\n\nТекст проекта, открытого из CLI.\n",
    )
    save_project_bundle(draft, proj_path)

    app, window = app_main.create_application(
        ["GostGUAP_Report.exe", str(proj_path)],
        recent_projects_path=recent_path,
        interactive_startup_errors=False,
    )
    try:
        assert not app.windowIcon().isNull()
        assert not window.windowIcon().isNull()
        assert window._project_path == proj_path
        assert "Текст проекта, открытого из CLI." in window.markdown_edit.toPlainText()
        assert "Проверка запуска по аргументу" in window.title_form.get_title_data().work_title

        recent = load_recent_projects(recent_path)
        assert any(Path(item) == proj_path.resolve() for item in recent)
    finally:
        window.close()


def test_drag_and_drop_gostrep_opens_project(
    qapp: QApplication, tmp_path: Path
) -> None:
    proj_path = tmp_path / "Перетащенный проект.gostrep"
    recent_path = tmp_path / "recent_dnd.json"
    draft = ProjectDraft(
        title=TitleData(work_title="Проект из Drag&Drop", work_number="2"),
        markdown="## 1 Введение\n\nЗагружено через Drag&Drop.\n",
    )
    save_project_bundle(draft, proj_path)

    _, window = app_main.create_application(
        ["GostGUAP_Report.exe"],
        recent_projects_path=recent_path,
        interactive_startup_errors=False,
    )
    try:
        assert window.acceptDrops()
        handled = window.handle_dropped_files([proj_path])
        assert handled == 1
        assert window._project_path == proj_path
        assert "Загружено через Drag&Drop." in window.markdown_edit.toPlainText()
        assert QUrl.fromLocalFile(str(proj_path)).isLocalFile()
        recent = load_recent_projects(recent_path)
        assert any(Path(item) == proj_path.resolve() for item in recent)
    finally:
        window.close()


def test_cli_open_missing_and_corrupt_gostrep_no_crash(
    qapp: QApplication, tmp_path: Path
) -> None:
    recent_path = tmp_path / "recent.json"
    missing_path = tmp_path / "несуществующий проект.gostrep"

    _, win_missing = app_main.create_application(
        ["GostGUAP_Report.exe", str(missing_path)],
        recent_projects_path=recent_path,
        interactive_startup_errors=False,
    )
    try:
        assert win_missing._project_path is None
        assert "не найден" in win_missing.statusBar().currentMessage().lower()
        assert load_recent_projects(recent_path) == []
    finally:
        win_missing.close()

    corrupt_path = tmp_path / "битый.gostrep"
    corrupt_path.write_bytes(b"NOT_A_ZIP_OR_JSON_PAYLOAD\x00\x01\x02")

    _, win_corrupt = app_main.create_application(
        ["GostGUAP_Report.exe", str(corrupt_path)],
        recent_projects_path=recent_path,
        interactive_startup_errors=False,
    )
    try:
        assert win_corrupt._project_path is None
        assert "не удалось открыть" in win_corrupt.statusBar().currentMessage().lower()
    finally:
        win_corrupt.close()


# ---------------------------------------------------------------------------
# 3. Инварианты инсталлятора, build_exe.ps1 и release.yml
# ---------------------------------------------------------------------------


def test_inno_setup_script_invariants() -> None:
    iss_path = Path("installer/GostGUAP_Report.iss")
    assert iss_path.is_file()
    raw = iss_path.read_bytes()
    # UTF-8 BOM обязателен для корректной кириллицы в Inno Setup 6 на англоязычном CI
    assert raw.startswith(b"\xef\xbb\xbf")
    text = raw.decode("utf-8-sig")

    for required in (
        f'#define MyAppVersion "{APP_VERSION}"',
        "PrivilegesRequired=lowest",
        "{autopf}\\{#MyAppName}",
        "ChangesAssociations=yes",
        ".gostrep",
        "Root: HKCU;",
        r"Software\Classes\{#MyAppAssocExt}",
        r"Software\Classes\{#MyAppAssocKey}\shell\open\command",
        "GostGUAP_Report.exe",
        'Name: "russian"',
        'Name: "english"',
        "SetupIconFile=..\\assets\\icons\\app_icon.ico",
    ):
        assert required in text, f"В GostGUAP_Report.iss отсутствует обязательный фрагмент: {required}"


def test_build_script_and_release_workflow_invariants() -> None:
    build_text = Path("build_exe.ps1").read_text(encoding="utf-8")
    for required in (
        "--icon",
        "app_icon.ico",
        "ISCC.exe",
        "GostGUAP_Report.iss",
        "SHA256SUMS.txt",
        "Get-FileHash",
        "PySide6.QtSvg",
        "pdf2docx",
    ):
        assert required in build_text, f"В build_exe.ps1 отсутствует: {required}"

    release_text = Path(".github/workflows/release.yml").read_text(encoding="utf-8")
    for required in (
        "-RequireInstaller",
        "GostGUAP_Report-v*-win64.zip",
        "GostGUAP_Report-v*-win64-Setup.exe",
        "dist/SHA256SUMS.txt",
    ):
        assert required in release_text, f"В release.yml отсутствует: {required}"


# ---------------------------------------------------------------------------
# 4. Синхронность версии 2.1.0 с CHANGELOG.md и README.md
# ---------------------------------------------------------------------------


def test_version_2_1_0_synced_across_docs() -> None:
    assert APP_VERSION == "3.0.0"

    changelog = Path("CHANGELOG.md").read_text(encoding="utf-8")
    assert "## [2.1.0] - 2026-12-26" in changelog
    assert "## [2.2.0] - 2026-12-27" in changelog
    assert "## [3.0.0] - 2026-12-27" in changelog

    readme = Path("README.md").read_text(encoding="utf-8")
    assert "# GostGUAP Report v3.0.0" in readme
    assert "GostGUAP_Report-v3.0.0-win64.zip" in readme
    assert "GostGUAP_Report-v3.0.0-win64-Setup.exe" in readme
    assert 'APP_VERSION = "3.0.0"' in readme
    assert "Безопасность и Windows SmartScreen" in readme
    assert "Get-FileHash" in readme
    assert "SHA256SUMS.txt" in readme
    assert "SignPath Foundation" in readme
