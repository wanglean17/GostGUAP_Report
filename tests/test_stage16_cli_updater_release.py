"""Автотесты этапа 4/4 (v1.3.0): автоопределение языка, CLI, updater, CI/CD и релиз."""

from __future__ import annotations

import ast
import io
import json
from pathlib import Path
import subprocess
import sys
from unittest.mock import MagicMock, patch
import urllib.error

from docx import Document
from docx.shared import Pt
import pytest

from core.cli_runner import main as cli_main
from core.code_highlighter import get_lexer
from core.docx_builder import build_report
from core.docx_importer import detect_code_language, import_docx_for_gost
from core.models import ProjectDraft, ReportOptions, TitleData
from core.parser import parse_markdown
from core.project_io import save_project_bundle
from core.updater import (
    GITHUB_REPO,
    UpdateCheckResult,
    check_for_updates,
    is_newer_version,
    parse_version,
)
from core.version import APP_NAME, APP_VERSION


# ---------------------------------------------------------------------------
# 1. Изоляция PySide6 и версия 1.3.0
# ---------------------------------------------------------------------------


def _assert_no_pyside6_import(file_path: Path) -> None:
    tree = ast.parse(file_path.read_text(encoding="utf-8"))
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


def test_version_is_1_3_0_and_headless_modules_have_no_pyside6() -> None:
    assert APP_VERSION == "2.0.2"
    for rel in ("core/cli_runner.py", "core/updater.py", "cli.py"):
        _assert_no_pyside6_import(Path(rel))

    # Проверка в чистом подпроцессе, что импорт не подтягивает PySide6 в sys.modules
    proc = subprocess.run(
        [
            sys.executable,
            "-c",
            "import sys, core.cli_runner, core.updater; "
            "assert 'PySide6' not in sys.modules, 'PySide6 leaked!'",
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=False,
    )
    assert proc.returncode == 0, proc.stderr


# ---------------------------------------------------------------------------
# 2. Автоопределение языка кода при импорте .docx
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("caption", "expected"),
    [
        ("Код скрипта ThrowBall.cs", "csharp"),
        ("Основной модуль main.py", "python"),
        ("Окно main_win.pyw", "python"),
        ("Сортировка sort.cpp", "cpp"),
        ("Заголовок utils.hpp", "cpp"),
        ("Реализация list.c", "c"),
        ("Заголовочный файл list.h", "c"),
        ("Скрипт app.js", "javascript"),
        ("Компонент index.tsx", "typescript"),
        ("Класс Main.java", "java"),
        ("Сервис handler.kt", "kotlin"),
        ("Сервер server.go", "go"),
        ("Библиотека lib.rs", "rust"),
        ("Запрос query.sql", "sql"),
        ("Страница index.html", "html"),
        ("Стили theme.css", "css"),
        ("Стили layout.scss", "css"),
        ("Конфигурация config.json", "json"),
        ("Разметка app.xaml", "xml"),
        ("Манифест ci.yaml", "yaml"),
        ("Сценарий build.ps1", "powershell"),
        ("Сценарий deploy.sh", "bash"),
        ("Программа sort.pas", "pascal"),
    ],
)
def test_detect_code_language_by_extension(caption: str, expected: str) -> None:
    lang = detect_code_language(caption, "")
    assert lang == expected
    # Должно однозначно пониматься лексером Pygments в code_highlighter.py
    lexer = get_lexer(language=lang)
    assert lexer.name != "Text only"


@pytest.mark.parametrize(
    ("caption", "expected"),
    [
        ("Реализация на языке C#", "csharp"),
        ("Код C++ для бинарного дерева", "cpp"),
        ("Скрипт Python для анализа данных", "python"),
        ("SQL-запрос выборки студентов", "sql"),
        ("Обработчик JavaScript", "javascript"),
        ("Модуль TypeScript", "typescript"),
        ("Программа на Java", "java"),
        ("Программа на языке Pascal", "pascal"),
        ("Разметка HTML страницы", "html"),
        ("Стили CSS", "css"),
        ("Команда PowerShell", "powershell"),
        ("Сценарий Bash", "bash"),
        ("Программа на языке C", "c"),
    ],
)
def test_detect_code_language_by_caption_name(caption: str, expected: str) -> None:
    assert detect_code_language(caption, "") == expected


@pytest.mark.parametrize(
    ("code", "expected"),
    [
        ("using UnityEngine;\npublic class ThrowBall : MonoBehaviour { void Start() {} }", "csharp"),
        ("import math\ndef calc(x):\n    return math.sqrt(x)\n", "python"),
        ("#include <iostream>\nint main() { std::cout << 1; }", "cpp"),
        ("#include <stdio.h>\nint main() { return 0; }", "c"),
        ("SELECT id, name FROM students WHERE group_id = 4517;", "sql"),
        ("<!DOCTYPE html><html><body>Hi</body></html>", "html"),
        ('{"key": "value", "count": 2}', "json"),
        ("unknown plain text line without hints", ""),
    ],
)
def test_detect_code_language_by_heuristic(code: str, expected: str) -> None:
    assert detect_code_language("Фрагмент кода", code) == expected


def test_import_docx_code_box_emits_csharp_and_highlights_on_rebuild(tmp_path: Path) -> None:
    src_docx = tmp_path / "source.docx"
    doc = Document()
    doc.add_paragraph("1 Цель работы")
    doc.add_paragraph("Листинг 1 – Код скрипта ThrowBall.cs")
    tbl = doc.add_table(rows=1, cols=1)
    cell_p = tbl.cell(0, 0).paragraphs[0]
    run = cell_p.add_run(
        "using UnityEngine;\npublic class ThrowBall {\n    public int speed = 10;\n}"
    )
    run.font.name = "Courier New"
    run.font.size = Pt(10)
    doc.save(str(src_docx))

    imp = import_docx_for_gost(src_docx, output_images_dir=tmp_path / "imgs")
    assert "```csharp" in imp.markdown

    # Пересобираем с подсветкой синтаксиса и проверяем цветные runs (не только чёрный)
    parsed = parse_markdown(imp.markdown)
    parsed.document.options = ReportOptions(syntax_highlight=True, include_title_page=False)
    rebuilt_path = tmp_path / "rebuilt.docx"
    build_report(parsed.document, rebuilt_path)

    rebuilt = Document(str(rebuilt_path))
    assert len(rebuilt.tables) >= 1
    code_runs = rebuilt.tables[0].cell(0, 0).paragraphs[0].runs
    colors = {str(r.font.color.rgb) for r in code_runs if r.font.color and r.font.color.rgb}
    assert any(c != "000000" for c in colors), f"Ожидалась цветная подсветка C#, получено: {colors}"


# ---------------------------------------------------------------------------
# 3. Headless CLI (build / lint / bib-check / import-docx / --version)
# ---------------------------------------------------------------------------


def test_cli_version(capsys: pytest.CaptureFixture[str]) -> None:
    code = cli_main(["--version"])
    assert code == 0
    captured = capsys.readouterr()
    assert f"{APP_NAME} v{APP_VERSION}" in captured.out


def test_cli_build_from_md_and_gostrep_and_strict(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    md_file = tmp_path / "report.md"
    md_file.write_text(
        "## 1 Цель работы\n\nТекст отчёта.\n\n## Выводы\n\nРабота выполнена.\n",
        encoding="utf-8",
    )
    title_json = tmp_path / "title.json"
    title_json.write_text(
        json.dumps({"work_number": "3", "work_title": "CLI тест", "student_group": "4517"}, ensure_ascii=False),
        encoding="utf-8",
    )
    out_docx = tmp_path / "out_md.docx"

    rc = cli_main(
        [
            "build",
            str(md_file),
            "-o",
            str(out_docx),
            "--title-json",
            str(title_json),
            "--font-size",
            "14",
            "--table-caption-align",
            "left",
            "--no-syntax-highlight",
            "--strict",
        ]
    )
    assert rc == 0
    assert out_docx.is_file() and out_docx.stat().st_size > 1000

    # Проверка .gostrep
    bundle_path = tmp_path / "proj.gostrep"
    draft = ProjectDraft(
        title=TitleData(work_number="2", work_title="Из gostrep"),
        options=ReportOptions(),
        markdown="## 1 Введение\n\nКраткое описание.\n",
        assets={},
    )
    save_project_bundle(draft, bundle_path)
    out_gost = tmp_path / "out_gost.docx"
    rc2 = cli_main(["build", str(bundle_path), "-o", str(out_gost), "--references", "--strict"])
    assert rc2 == 0
    assert out_gost.is_file()

    # Проверка --strict на незаполненном слоте -> код 1
    bad_md = tmp_path / "bad.md"
    bad_md.write_text("## 1 Тест\n\n[ВСТАВИТЬ СКРИНШОТ: Нет файла]\n", encoding="utf-8")
    rc_bad = cli_main(["build", str(bad_md), "-o", str(tmp_path / "bad.docx"), "--strict"])
    assert rc_bad == 1

    # Несуществующий файл -> код 2
    rc_missing = cli_main(["build", str(tmp_path / "nope.md")])
    assert rc_missing == 2
    capsys.readouterr()


def test_cli_lint_fix_and_json(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    md_file = tmp_path / "lint.md"
    md_file.write_text(
        '## 1 Тест\n\nЯ использовал "кавычки"  и 5 см .\n',
        encoding="utf-8",
    )
    fixed_file = tmp_path / "lint_fixed.md"
    rc = cli_main(["lint", str(md_file), "--fix", "-o", str(fixed_file), "--json"])
    assert rc == 0
    out = capsys.readouterr().out
    data = json.loads(out)
    assert data["fixed_file"] == str(fixed_file)
    assert data["fix_stats"]["total"] > 0
    fixed_text = fixed_file.read_text(encoding="utf-8")
    assert "«кавычки»" in fixed_text


def test_cli_bib_check_and_reorder(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    md_file = tmp_path / "bib.md"
    md_file.write_text(
        "## 1 Обзор\n\n"
        "Сначала ссылка [2], затем [1].\n\n"
        "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n\n"
        "1. Первый источник. – СПб., 2020. – 100 с.\n"
        "2. Второй источник. – М., 2021. – 200 с.\n",
        encoding="utf-8",
    )
    out_md = tmp_path / "bib_sorted.md"
    rc = cli_main(["bib-check", str(md_file), "--reorder", "-o", str(out_md), "--json"])
    assert rc == 0
    data = json.loads(capsys.readouterr().out)
    assert data["reorder_stats"]["reordered"] is True
    assert data["entries_count"] == 2
    sorted_text = out_md.read_text(encoding="utf-8")
    assert "Сначала ссылка [1], затем [2]." in sorted_text


def test_cli_import_docx_rebuild_and_audit(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    src_docx = tmp_path / "raw.docx"
    doc = Document()
    doc.add_paragraph("1 Раздел")
    doc.add_paragraph("Листинг 1 – main.py")
    tbl = doc.add_table(rows=1, cols=1)
    r = tbl.cell(0, 0).paragraphs[0].add_run("def hello():\n    return 42\n")
    r.font.name = "Courier New"
    doc.save(str(src_docx))

    out_md = tmp_path / "extracted.md"
    audit_md = tmp_path / "audit.md"
    rebuilt = tmp_path / "rebuilt.docx"
    imgs = tmp_path / "imgs"

    rc = cli_main(
        [
            "import-docx",
            str(src_docx),
            "--out-md",
            str(out_md),
            "--audit-out",
            str(audit_md),
            "--images-dir",
            str(imgs),
            "--rebuild-docx",
            str(rebuilt),
            "--font-size",
            "12",
            "--table-caption-align",
            "right",
            "--json",
        ]
    )
    assert rc == 0
    data = json.loads(capsys.readouterr().out)
    assert data["rebuild_docx"] == str(rebuilt)
    assert out_md.is_file() and "```python" in out_md.read_text(encoding="utf-8")
    assert audit_md.is_file() and audit_md.stat().st_size > 20
    assert rebuilt.is_file() and rebuilt.stat().st_size > 1000


# ---------------------------------------------------------------------------
# 4. core/updater.py (полностью на моках, без сети)
# ---------------------------------------------------------------------------


def test_updater_version_parsing_and_comparison() -> None:
    assert parse_version("v1.3.0") == (1, 3, 0)
    assert parse_version("1.3.0") == (1, 3, 0)
    assert parse_version("1.2.1-beta") == (1, 2, 1)
    assert parse_version("invalid") == ()

    assert is_newer_version("1.3.0", "1.2.0") is True
    assert is_newer_version("v1.3.1", "1.3.0") is True
    assert is_newer_version("1.3.0", "1.3.0") is False
    assert is_newer_version("1.2.9", "1.3.0") is False
    assert is_newer_version("1.3.0", "1.3.0-beta") is True
    assert is_newer_version("1.3.0-beta", "1.3.0") is False
    assert is_newer_version("1.3.1-beta", "1.3.0") is True


def _mock_http_response(payload: dict) -> MagicMock:
    raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    resp = MagicMock()
    resp.read.return_value = raw
    resp.__enter__.return_value = resp
    resp.__exit__.return_value = False
    return resp


def test_updater_check_update_available_and_up_to_date() -> None:
    release_payload = {
        "tag_name": "v1.4.0",
        "html_url": f"https://github.com/{GITHUB_REPO}/releases/tag/v1.4.0",
        "body": "Новые функции и исправления.",
        "assets": [
            {
                "name": "GostGUAP_Report-v1.4.0-win64.zip",
                "browser_download_url": "https://example.com/GostGUAP_Report-v1.4.0-win64.zip",
            }
        ],
    }
    with patch("core.updater.urllib.request.urlopen", return_value=_mock_http_response(release_payload)):
        res = check_for_updates(current_version="1.3.0")
    assert res.status == "update_available"
    assert res.latest_version == "1.4.0"
    assert res.asset_url.endswith(".zip")
    assert "Новые функции" in res.release_notes

    same_payload = {**release_payload, "tag_name": "v1.3.0"}
    with patch("core.updater.urllib.request.urlopen", return_value=_mock_http_response(same_payload)):
        res_same = check_for_updates(current_version="1.3.0")
    assert res_same.status == "up_to_date"
    assert res_same.latest_version == "1.3.0"


def test_updater_handles_network_http_and_json_errors() -> None:
    with patch(
        "core.updater.urllib.request.urlopen",
        side_effect=urllib.error.URLError("offline"),
    ):
        res_net = check_for_updates("1.3.0")
    assert res_net.status == "error" and res_net.error_message

    http_404 = urllib.error.HTTPError(
        url="https://api.github.com",
        code=404,
        msg="Not Found",
        hdrs=None,  # type: ignore[arg-type]
        fp=io.BytesIO(b""),
    )
    with patch("core.updater.urllib.request.urlopen", side_effect=http_404):
        res_404 = check_for_updates("1.3.0")
    assert res_404.status == "error" and "404" in res_404.error_message

    bad_resp = MagicMock()
    bad_resp.read.return_value = b"{not-json"
    bad_resp.__enter__.return_value = bad_resp
    bad_resp.__exit__.return_value = False
    with patch("core.updater.urllib.request.urlopen", return_value=bad_resp):
        res_json = check_for_updates("1.3.0")
    assert res_json.status == "error" and "JSON" in res_json.error_message


def _mock_redirect_response(final_url: str) -> MagicMock:
    resp = MagicMock()
    resp.headers = {}
    resp.geturl.return_value = final_url
    resp.__enter__.return_value = resp
    resp.__exit__.return_value = False
    return resp


def test_updater_http_403_fallback_finds_update_and_up_to_date() -> None:
    http_403 = urllib.error.HTTPError(
        url=f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest",
        code=403,
        msg="Forbidden",
        hdrs=None,  # type: ignore[arg-type]
        fp=io.BytesIO(b""),
    )
    redirect_new = _mock_redirect_response(
        f"https://github.com/{GITHUB_REPO}/releases/tag/v9.9.9"
    )
    with patch(
        "core.updater.urllib.request.urlopen",
        side_effect=[http_403, redirect_new],
    ) as mock_open:
        res_new = check_for_updates(current_version="2.0.2")
    assert mock_open.call_count == 2
    assert mock_open.call_args_list[1].args[0].get_method() == "HEAD"
    assert res_new.status == "update_available"
    assert res_new.latest_version == "9.9.9"
    assert res_new.release_url == f"https://github.com/{GITHUB_REPO}/releases/tag/v9.9.9"
    assert res_new.release_notes == ""
    assert res_new.asset_url == ""

    # Текущая версия совпадает -> up_to_date без ошибки (проверка через 302 Location)
    http_302 = urllib.error.HTTPError(
        url=f"https://github.com/{GITHUB_REPO}/releases/latest",
        code=302,
        msg="Found",
        hdrs={"Location": f"https://github.com/{GITHUB_REPO}/releases/tag/v2.0.2"},  # type: ignore[arg-type]
        fp=io.BytesIO(b""),
    )
    with patch(
        "core.updater.urllib.request.urlopen",
        side_effect=[http_403, http_302],
    ):
        res_same = check_for_updates(current_version="2.0.2")
    assert res_same.status == "up_to_date"
    assert res_same.latest_version == "2.0.2"
    assert res_same.release_url == f"https://github.com/{GITHUB_REPO}/releases/tag/v2.0.2"
    assert res_same.error_message == ""


def test_updater_http_429_fallback_and_double_failure() -> None:
    http_429 = urllib.error.HTTPError(
        url=f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest",
        code=429,
        msg="Too Many Requests",
        hdrs=None,  # type: ignore[arg-type]
        fp=io.BytesIO(b""),
    )
    redirect_new = _mock_redirect_response(
        f"https://github.com/{GITHUB_REPO}/releases/tag/v3.0.0"
    )
    with patch(
        "core.updater.urllib.request.urlopen",
        side_effect=[http_429, redirect_new],
    ):
        res_429 = check_for_updates(current_version="2.0.2")
    assert res_429.status == "update_available"
    assert res_429.latest_version == "3.0.0"
    assert res_429.release_url == f"https://github.com/{GITHUB_REPO}/releases/tag/v3.0.0"

    # API 403 + fallback сетевая ошибка -> понятная ошибка без исключения
    http_403 = urllib.error.HTTPError(
        url=f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest",
        code=403,
        msg="Forbidden",
        hdrs=None,  # type: ignore[arg-type]
        fp=io.BytesIO(b""),
    )
    with patch(
        "core.updater.urllib.request.urlopen",
        side_effect=[http_403, urllib.error.URLError("timeout")],
    ):
        res_err_net = check_for_updates(current_version="2.0.2")
    assert res_err_net.status == "error"
    assert "403" in res_err_net.error_message

    # API 403 + fallback редирект без /releases/tag/ -> понятная ошибка
    redirect_no_tag = _mock_redirect_response(
        f"https://github.com/{GITHUB_REPO}/releases"
    )
    with patch(
        "core.updater.urllib.request.urlopen",
        side_effect=[http_403, redirect_no_tag],
    ):
        res_err_url = check_for_updates(current_version="2.0.2")
    assert res_err_url.status == "error"
    assert "403" in res_err_url.error_message


# ---------------------------------------------------------------------------
# 5. GitHub Actions YAML структура
# ---------------------------------------------------------------------------


def test_github_workflows_exist_and_well_formed() -> None:
    ci_path = Path(".github/workflows/ci.yml")
    rel_path = Path(".github/workflows/release.yml")
    assert ci_path.is_file()
    assert rel_path.is_file()

    ci_text = ci_path.read_text(encoding="utf-8")
    assert "\t" not in ci_text
    assert "QT_QPA_PLATFORM: offscreen" in ci_text
    assert "pytest -q" in ci_text
    assert "cli.py --version" in ci_text

    rel_text = rel_path.read_text(encoding="utf-8")
    assert "\t" not in rel_text
    assert "contents: write" in rel_text
    assert 'tags:' in rel_text and '"v*.*.*"' in rel_text
    assert "build_exe.ps1" in rel_text
    assert "softprops/action-gh-release@v2" in rel_text
    assert "win64.zip" in rel_text


# ---------------------------------------------------------------------------
# 6. Smoke-тест меню «Справка» в MainWindow (без сети и зависающих модалок)
# ---------------------------------------------------------------------------


def test_mainwindow_help_menu_and_update_callback(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from PySide6.QtWidgets import QApplication, QMessageBox
    from core.office_backend import OfficeBackendStatus
    from ui.main_window import MainWindow

    app = QApplication.instance() or QApplication(["pytest", "-platform", "offscreen"])
    assert app is not None

    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        pasted_images_dir=tmp_path / "pasted",
        office_status=OfficeBackendStatus(word_available=False, libreoffice_path=None),
    )
    try:
        assert hasattr(win, "help_menu")
        assert win.help_menu.title() == "Справка"
        actions = [a.text() for a in win.help_menu.actions() if not a.isSeparator()]
        assert "Проверить обновления..." in actions
        assert "О программе" in actions

        shown_info: list[str] = []
        monkeypatch.setattr(
            QMessageBox,
            "information",
            lambda _p, title, text, *a, **kw: shown_info.append(f"{title}: {text}"),
        )
        win._on_update_check_finished(
            UpdateCheckResult(
                status="up_to_date",
                current_version="2.0.2",
                latest_version="2.0.2",
            )
        )
        assert shown_info and "2.0.2" in shown_info[0]

        # Проверка fallback-результата (без release_notes и asset_url): кнопка ведёт на release_url
        opened_urls: list[str] = []
        from PySide6.QtGui import QDesktopServices

        monkeypatch.setattr(
            QDesktopServices,
            "openUrl",
            lambda qurl: opened_urls.append(qurl.toString()) or True,
        )

        def _fake_exec(self_box: QMessageBox) -> int:
            for btn in self_box.buttons():
                if "Открыть страницу релиза" in btn.text():
                    self_box.setDefaultButton(btn)
                    # Эмулируем нажатие кнопки перехода на страницу релиза
                    monkeypatch.setattr(self_box, "clickedButton", lambda b=btn: b)
                    break
            return 0

        monkeypatch.setattr(QMessageBox, "exec", _fake_exec)
        fallback_url = f"https://github.com/{GITHUB_REPO}/releases/tag/v9.9.9"
        win._on_update_check_finished(
            UpdateCheckResult(
                status="update_available",
                current_version="2.0.2",
                latest_version="9.9.9",
                release_url=fallback_url,
                release_notes="",
                asset_url="",
            )
        )
        assert opened_urls == [fallback_url]
    finally:
        win.close()
