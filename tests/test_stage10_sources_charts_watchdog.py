"""Тесты этапа 2/4 (v1.2.0): синхронизация исходников, soft-wrap, PID-watchdog и конструктор графиков."""

from __future__ import annotations

import ast
import io
import json
import os
from pathlib import Path
import threading
import time
import zipfile

from docx import Document
from docx.oxml.ns import qn
from openpyxl import Workbook
from PIL import Image
import pytest

from core.chart_builder import (
    ChartBuildError,
    ChartConfig,
    extract_markdown_tables,
    extract_table_series,
    load_table_rows_from_file,
    parse_numeric,
    render_chart_png,
)
from core.code_highlighter import slice_code_lines, soft_wrap_code
from core.docx_builder import build_report
from core.models import BlockType, ProjectDraft, ReportOptions, TitleData
from core.office_backend import (
    OfficeBackendStatus,
    WordTimeoutError,
    postprocess_docx,
    postprocess_with_word,
)
from core.parser import parse_markdown
from core.project_io import (
    FORMAT_VERSION,
    MANIFEST_NAME,
    PROJECT_JSON_NAME,
    load_project_bundle,
    refresh_assets_from_disk,
    save_project_bundle,
)
from core.validator import IssueLevel, validate_report


# ---------------------------------------------------------------------------
# 1. Диапазоны строк в плейсхолдерах кода и общий slot_id
# ---------------------------------------------------------------------------


def test_parse_code_slices_and_shared_slot_id(tmp_path: Path) -> None:
    md = """\
## 1 Реализация

В листинге 1 показана первая часть, в листинге 2 — хвост, в листинге 3 — начало.

Листинг 1 – Основной цикл
[ВСТАВИТЬ ТЕКСТ ФАЙЛА main.py:2-4]

Листинг 2 – Завершение
[ВСТАВИТЬ ТЕКСТ ФАЙЛА main.py:5-]

Листинг 3 – Импорты
[ВСТАВИТЬ ТЕКСТ ФАЙЛА main.py:-2]
"""
    res = parse_markdown(md)
    ext_blocks = [
        b for b in res.document.blocks if b.block_type == BlockType.EXTERNAL_LISTING
    ]
    assert len(ext_blocks) == 3

    # Все 3 блока ссылаются на один и тот же slot_id (без дублирования во вкладке 3)
    slot_ids = {b.slot_id for b in ext_blocks}
    assert len(slot_ids) == 1
    assert len(res.document.slots) == 1

    assert (ext_blocks[0].meta["line_start"], ext_blocks[0].meta["line_end"]) == (2, 4)
    assert (ext_blocks[1].meta["line_start"], ext_blocks[1].meta.get("line_end")) == (5, None)
    assert (ext_blocks[2].meta.get("line_start"), ext_blocks[2].meta["line_end"]) == (None, 2)

    src_file = tmp_path / "main.py"
    src_file.write_text(
        "\n".join(f"line_{i} = {i}" for i in range(1, 7)) + "\n",
        encoding="utf-8",
    )

    slot_id = ext_blocks[0].slot_id
    issues = validate_report(res.document, assets={slot_id: [str(src_file)]})
    errors = [i for i in issues if i.level == IssueLevel.ERROR]
    assert not errors

    out_docx = tmp_path / "sliced.docx"
    res.document.options = ReportOptions(include_title_page=False)
    build_report(
        res.document,
        out_docx,
        assets={slot_id: [str(src_file)]},
    )
    built = Document(str(out_docx))
    assert len(built.tables) == 3

    def _cell_lines(tbl_idx: int) -> list[str]:
        p = built.tables[tbl_idx].cell(0, 0).paragraphs[0]
        parts: list[str] = []
        for child in p._p:
            if child.tag == qn("w:r"):
                for sub in child:
                    if sub.tag == qn("w:br"):
                        parts.append("\n")
                    elif sub.tag == qn("w:t") and sub.text:
                        parts.append(sub.text)
        return "".join(parts).split("\n")

    assert _cell_lines(0) == ["line_2 = 2", "line_3 = 3", "line_4 = 4"]
    assert _cell_lines(1) == ["line_5 = 5", "line_6 = 6"]
    assert _cell_lines(2) == ["line_1 = 1", "line_2 = 2"]


def test_validator_catches_invalid_code_line_ranges(tmp_path: Path) -> None:
    md = """\
## 1 Проверка диапазонов

В листингах 1, 2 и 3 указаны ошибочные границы.

Листинг 1 – Начало > конца
[ВСТАВИТЬ ТЕКСТ ФАЙЛА app.py:20-10]

Листинг 2 – Нулевая строка
[ВСТАВИТЬ ТЕКСТ ФАЙЛА app.py:0-3]

Листинг 3 – Выход за число строк файла
[ВСТАВИТЬ ТЕКСТ ФАЙЛА app.py:1-50]
"""
    res = parse_markdown(md)
    src = tmp_path / "app.py"
    src.write_text("a = 1\nb = 2\nc = 3\n", encoding="utf-8")
    slot_id = res.document.slots[0].slot_id

    issues = validate_report(res.document, assets={slot_id: [str(src)]})
    errors = [i for i in issues if i.level == IssueLevel.ERROR]
    assert len(errors) == 3
    joined = "\n".join(e.message for e in errors)
    assert "больше конечной" in joined
    assert "не меньше 1" in joined
    assert "превышает число строк файла" in joined


def test_slice_code_lines_full_file_backward_compat() -> None:
    code = "a = 1\nb = 2\nc = 3\n"
    assert slice_code_lines(code, None, None) == code


# ---------------------------------------------------------------------------
# 2. Soft-wrap листингов и обратная совместимость старых .gostrep
# ---------------------------------------------------------------------------


def test_soft_wrap_code_and_docx_option(tmp_path: Path) -> None:
    long_line = (
        "    result = compute_very_long_academic_metric("
        "alpha_parameter=12345, beta_parameter=67890, gamma_parameter=99999)"
    )
    wrapped = soft_wrap_code(long_line, max_width=60)
    lines = wrapped.split("\n")
    assert len(lines) >= 2
    assert all(len(ln) <= 60 for ln in lines)
    # Продолжение имеет базовый отступ (4) + 4 пробела = 8 пробелов
    assert lines[1].startswith("        ")

    md = f"## 1 Код\n\nВ листинге 1 приведена длинная строка.\n\nЛистинг 1 – Тест\n```python\n{long_line}\n```\n"
    parsed = parse_markdown(md)

    out_wrapped = tmp_path / "wrapped.docx"
    parsed.document.options = ReportOptions(
        include_title_page=False,
        code_soft_wrap=True,
        code_wrap_width=60,
    )
    build_report(parsed.document, out_wrapped)
    doc_w = Document(str(out_wrapped))
    br_count_wrapped = len(
        doc_w.tables[0].cell(0, 0).paragraphs[0]._p.findall(f".//{qn('w:br')}")
    )
    assert br_count_wrapped >= 1

    out_raw = tmp_path / "raw.docx"
    parsed.document.options = ReportOptions(
        include_title_page=False,
        code_soft_wrap=False,
        code_wrap_width=60,
    )
    build_report(parsed.document, out_raw)
    doc_r = Document(str(out_raw))
    br_count_raw = len(
        doc_r.tables[0].cell(0, 0).paragraphs[0]._p.findall(f".//{qn('w:br')}")
    )
    assert br_count_raw == 0


def test_backward_compatibility_legacy_v1_and_v2_gostrep(tmp_path: Path) -> None:
    # 1. Старый JSON v1 без code_soft_wrap, code_wrap_width и asset_sources
    v1_path = tmp_path / "legacy_v1.gostrep"
    v1_payload = {
        "version": 1,
        "title": {"work_number": "2", "work_title": "Старый проект"},
        "options": {"include_toc": True, "syntax_highlight": True},
        "markdown": "## 1 Введение\n\nТекст.\n",
        "assets": {},
    }
    v1_path.write_text(json.dumps(v1_payload, ensure_ascii=False), encoding="utf-8")
    loaded_v1 = load_project_bundle(v1_path)
    assert loaded_v1.draft.options.code_soft_wrap is True
    assert loaded_v1.draft.options.code_wrap_width == 86
    assert loaded_v1.draft.asset_sources == {}

    # 2. Старый ZIP v2 (до v1.2.0) без новых полей
    v2_path = tmp_path / "legacy_v2.gostrep"
    with zipfile.ZipFile(v2_path, "w") as zf:
        zf.writestr(MANIFEST_NAME, json.dumps({"format_version": FORMAT_VERSION}))
        zf.writestr(PROJECT_JSON_NAME, json.dumps(v1_payload, ensure_ascii=False))
    loaded_v2 = load_project_bundle(v2_path)
    assert loaded_v2.draft.options.code_soft_wrap is True
    assert loaded_v2.draft.options.code_wrap_width == 86
    assert loaded_v2.draft.asset_sources == {}


# ---------------------------------------------------------------------------
# 3. Обновление вложений с диска (source_path + защита отредактированных скриншотов)
# ---------------------------------------------------------------------------


def test_refresh_assets_from_disk_and_preserve_edited_screenshots(tmp_path: Path) -> None:
    src_code = tmp_path / "disk_main.py"
    src_code.write_text("x = 1\n", encoding="utf-8")

    src_deleted = tmp_path / "deleted.csv"
    src_deleted.write_text("a;b\n1;2\n", encoding="utf-8")

    edited_png = tmp_path / "fig_1_edited.png"
    Image.new("RGB", (40, 30), color=(20, 40, 200)).save(edited_png, format="PNG")

    draft = ProjectDraft(
        title=TitleData(work_number="1"),
        options=ReportOptions(),
        markdown="## 1 Тест\n",
        assets={
            "listing_1": [str(src_code)],
            "table_1": [str(src_deleted)],
            "figure_1": [str(edited_png)],
        },
        asset_sources={
            "listing_1": [str(src_code)],
            "table_1": [str(src_deleted)],
            # Отредактированный скриншот не имеет source_path
            "figure_1": [""],
        },
    )

    proj_path = tmp_path / "proj.gostrep"
    save_project_bundle(draft, proj_path)
    loaded = load_project_bundle(proj_path)

    # Изменяем исходный файл кода на диске и удаляем CSV
    src_code.write_text("x = 42\nprint(x)\n", encoding="utf-8")
    src_deleted.unlink()
    edited_before = Path(loaded.draft.assets["figure_1"][0]).read_bytes()

    new_assets, summary = refresh_assets_from_disk(
        loaded.draft.assets,
        loaded.draft.asset_sources,
    )
    assert summary.updated == 1
    assert summary.unchanged == 0
    assert summary.missing == 1
    assert "listing_1" in summary.updated_slots
    assert Path(new_assets["listing_1"][0]).read_text(encoding="utf-8") == "x = 42\nprint(x)\n"
    # Отредактированный скриншот остался нетронутым
    assert Path(new_assets["figure_1"][0]).read_bytes() == edited_before

    # Повторный запуск без изменений -> updated=0, unchanged=1, missing=1
    _, summary2 = refresh_assets_from_disk(new_assets, loaded.draft.asset_sources)
    assert summary2.updated == 0
    assert summary2.unchanged == 1
    assert summary2.missing == 1
    assert summary2.format_summary() == (
        "Обновлено: 0, без изменений: 1, исходник на диске не найден: 1"
    )


# ---------------------------------------------------------------------------
# 4. Целевой PID-watchdog MS Word COM на моках + fallback на LibreOffice
# ---------------------------------------------------------------------------


def test_word_pid_watchdog_timeout_kills_only_spawned_pid_and_falls_back(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    docx_path = tmp_path / "report.docx"
    original_bytes = b"ORIGINAL-DOCX-BYTES-SAFE"
    docx_path.write_bytes(original_bytes)

    user_word_pid = 1111
    spawned_word_pid = 4242
    killed_pids: list[int] = []
    unblock_hang = threading.Event()
    list_calls = {"n": 0}

    def fake_pid_lister() -> set[int]:
        list_calls["n"] += 1
        # До DispatchEx есть только существующий скрытый/чужой процесс 1111, после — появился 4242
        if list_calls["n"] == 1:
            return {user_word_pid}
        return {user_word_pid, spawned_word_pid}

    def fake_pid_terminator(pid: int) -> bool:
        killed_pids.append(pid)
        unblock_hang.set()
        return True

    class FakeDoc:
        def __init__(self, opened_path: str) -> None:
            self.opened_path = opened_path
            self.Fields = type("F", (), {"Update": lambda _self: None})()
            self.TablesOfContents = type("T", (), {"Count": 0})()
            self.Sections = type("S", (), {"Count": 0})()

        def Save(self) -> None:
            # Имитируем порчу временной копии и зависание Word до завершения Save()
            Path(self.opened_path).write_bytes(b"CORRUPTED-WORK-COPY")
            unblock_hang.wait(timeout=3.0)
            raise RuntimeError("RPC_E_DISCONNECTED")

        def SaveAs2(self, *_args, **_kwargs) -> None:
            raise AssertionError("SaveAs2 не должен вызываться после сбоя Save()")

        def Close(self, SaveChanges: bool = False) -> None:
            pass

    class FakeDocuments:
        def Open(self, path: str, **_kwargs) -> FakeDoc:
            return FakeDoc(path)

    class FakeWordApp:
        Hwnd = 999
        Visible = True
        DisplayAlerts = 1
        ScreenUpdating = True

        def __init__(self) -> None:
            self.Documents = FakeDocuments()

        def Quit(self) -> None:
            pass

    class FakePythonCom:
        def CoInitialize(self) -> None:
            pass

        def CoUninitialize(self) -> None:
            pass

    class FakeWin32Client:
        def DispatchEx(self, prog_id: str) -> FakeWordApp:
            assert prog_id == "Word.Application"
            return FakeWordApp()

    with pytest.raises(WordTimeoutError):
        postprocess_with_word(
            docx_path,
            ReportOptions(),
            pdf_output_path=tmp_path / "out.pdf",
            timeout=0.1,
            _com_provider=lambda: (FakePythonCom(), FakeWin32Client()),
            _pid_lister=fake_pid_lister,
            _pid_terminator=fake_pid_terminator,
            _hwnd_pid_resolver=lambda _hwnd: spawned_word_pid,
        )

    # Убит СТРОГО порождённый PID, пользовательский PID 1111 не тронут
    assert killed_pids == [spawned_word_pid]
    assert user_word_pid not in killed_pids
    # Исходный .docx остался полностью нетронутым
    assert docx_path.read_bytes() == original_bytes

    # Проверяем мягкий fallback на LibreOffice в postprocess_docx
    pdf_dir = tmp_path / "pdf_out"
    expected_lo_pdf = pdf_dir / "report.pdf"

    def fake_word_timeout(*_args, **_kwargs):
        raise WordTimeoutError("MS Word превысил таймаут (0.1 с)")

    def fake_lo_export(src_docx: Path, out_dir: Path, soffice: Path, **_kwargs) -> Path:
        out_dir.mkdir(parents=True, exist_ok=True)
        expected_lo_pdf.write_bytes(b"%PDF-1.4\n%fake\n")
        return expected_lo_pdf

    monkeypatch.setattr("core.office_backend.postprocess_with_word", fake_word_timeout)
    monkeypatch.setattr("core.office_backend.export_pdf_with_libreoffice", fake_lo_export)

    status = OfficeBackendStatus(
        word_available=True,
        libreoffice_path=tmp_path / "soffice.exe",
        mode="word",
    )
    res = postprocess_docx(
        docx_path,
        ReportOptions(),
        backend_status=status,
        use_word_postprocess=True,
        export_pdf=True,
        pdf_output_dir=pdf_dir,
        word_timeout=0.1,
    )
    assert res.backend_used == "libreoffice"
    assert res.pdf_path == expected_lo_pdf
    assert any("таймаут" in w.lower() for w in res.warnings)
    assert docx_path.read_bytes() == original_bytes


# ---------------------------------------------------------------------------
# 5. Конструктор академических графиков (CSV / XLSX / Markdown, 300 DPI)
# ---------------------------------------------------------------------------


def test_chart_builder_parsing_and_300dpi_png(tmp_path: Path) -> None:
    # Русская запятая, пробелы тысяч, минус, пропуск строки единиц измерения
    assert parse_numeric("1,25") == pytest.approx(1.25)
    assert parse_numeric("1 250,5") == pytest.approx(1250.5)
    assert parse_numeric("−0,75") == pytest.approx(-0.75)
    assert parse_numeric("мс") is None

    # CSV с русской десятичной запятой и подзаголовочной строкой единиц
    csv_path = tmp_path / "exp.csv"
    csv_path.write_text(
        "Размер N;Время A;Время B\n"
        "шт.;мс;мс\n"
        "100;1,25;2,50\n"
        "200;2,40;4,10\n"
        "300;3,80;6,05\n",
        encoding="utf-8",
    )
    csv_rows = load_table_rows_from_file(csv_path)
    series = extract_table_series(csv_rows, x_col=0, y_cols=[1, 2])
    assert series.skipped_rows == 1
    assert series.x_is_numeric is True
    assert series.x_numeric == [100.0, 200.0, 300.0]
    assert series.y_series[0] == pytest.approx([1.25, 2.40, 3.80])

    # XLSX
    xlsx_path = tmp_path / "exp.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append(["Этап", "Точность"])
    ws.append(["Модель 1", "0,82"])
    ws.append(["Модель 2", "0,91"])
    wb.save(xlsx_path)
    xlsx_rows = load_table_rows_from_file(xlsx_path)
    assert len(xlsx_rows) == 3

    # Markdown-таблица
    md = (
        "## 1 Результаты\n\n"
        "Таблица 1 – Замеры\n"
        "| X | Y1 | Y2 |\n"
        "|---|----|----|\n"
        "| ед. | с | с |\n"
        "| 1 | 0,5 | 1,1 |\n"
        "| 2 | 1,2 | 2,3 |\n"
    )
    parsed = parse_markdown(md)
    md_tables = extract_markdown_tables(parsed.document)
    assert len(md_tables) == 1

    # Генерация валидного PNG 300 DPI для всех трёх типов
    for chart_type in ("line", "bar", "scatter"):
        out_png = tmp_path / f"chart_{chart_type}.png"
        png_bytes = render_chart_png(
            md_tables[0].rows,
            ChartConfig(
                chart_type=chart_type,
                x_col=0,
                y_cols=[1, 2],
                x_label="Параметр X",
                y_label="Время, с",
                show_grid=True,
                show_markers=True,
                dpi=300,
            ),
            output_path=out_png,
        )
        assert out_png.is_file()
        assert png_bytes[:8] == b"\x89PNG\r\n\x1a\n"
        with Image.open(io.BytesIO(png_bytes)) as img:
            dpi = img.info.get("dpi")
            assert dpi is not None
            assert round(dpi[0]) == 300
            assert round(dpi[1]) == 300
            assert img.width >= 1000
            assert img.height >= 600

    # Ошибка при отсутствии числовых данных
    with pytest.raises(ChartBuildError):
        extract_table_series([["A", "B"], ["foo", "bar"]], 0, [1])


def test_core_has_no_pyside6_imports() -> None:
    core_dir = Path(__file__).resolve().parent.parent / "core"
    for py_file in core_dir.glob("*.py"):
        tree = ast.parse(py_file.read_text(encoding="utf-8-sig"), filename=str(py_file))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    assert not alias.name.startswith("PySide6"), f"PySide6 import in {py_file}"
            elif isinstance(node, ast.ImportFrom) and node.module:
                assert not node.module.startswith("PySide6"), f"PySide6 import in {py_file}"


# ---------------------------------------------------------------------------
# 6. Headless UI-тест ChartBuilderDialog и AssetsPanel
# ---------------------------------------------------------------------------


def test_chart_builder_dialog_headless(tmp_path: Path) -> None:
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtCore import Qt
    from PySide6.QtWidgets import QApplication

    from ui.chart_dialog import ChartBuilderDialog

    app = QApplication.instance() or QApplication([])
    assert app is not None

    rows = [
        ["N", "Алгоритм 1", "Алгоритм 2"],
        ["10", "1,2", "2,4"],
        ["20", "2,5", "4,8"],
        ["30", "3,9", "7,1"],
    ]
    dlg = ChartBuilderDialog(
        rows,
        source_name="Таблица 1",
        figure_slots=[("figure_1", "#1 Рисунок 1 – График")],
        pasted_images_dir=tmp_path / "pasted",
    )
    assert dlg.save_btn.isEnabled()
    assert dlg.preview_label.pixmap() is not None
    assert not dlg.preview_label.pixmap().isNull()

    # Включаем вторую серию Y -> легенда включается автоматически
    dlg.y_cols_list.item(2).setCheckState(Qt.CheckState.Checked)
    assert dlg.legend_check.isChecked()

    # Переключаем тип графика на столбчатый и сохраняем 300 DPI PNG
    dlg.chart_type_combo.setCurrentIndex(1)
    saved = dlg.save_chart_png()
    assert saved is not None and saved.is_file()
    with Image.open(saved) as img:
        dpi = img.info.get("dpi")
        assert dpi is not None and round(dpi[0]) == 300

    dlg.close()
