"""Тесты этапа 2/3 (v1.1.0): постобработка MS Word COM / LibreOffice и предпросмотр PDF."""

from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

try:
    import pymupdf as fitz
except ImportError:
    import fitz  # type: ignore[no-redef]
import pytest
from PySide6.QtWidgets import QApplication

from core.models import ProjectDraft, ReportOptions, TitleData
from core.office_backend import (
    MAX_SPLITS_PER_TABLE,
    WD_ACTIVE_END_PAGE_NUMBER,
    WD_ALIGN_PARAGRAPH_LEFT,
    WD_ALIGN_PARAGRAPH_RIGHT,
    WD_FORMAT_PDF,
    OfficeBackendStatus,
    detect_office_backend,
    parse_table_caption_number,
    postprocess_docx,
    postprocess_with_word,
)
from core.pdf_preview import (
    PdfPreviewRenderer,
    cleanup_preview_path,
    create_preview_temp_dir,
    is_pymupdf_available,
)
from core.project_io import cleanup_temp_dir, load_project_bundle, save_project_bundle
from ui.main_window import MainWindow
from ui.pdf_preview_widget import PdfPageViewerDialog, PdfPreviewPanel
from ui.theme import apply_dark_theme


# ---------------------------------------------------------------------------
# Вспомогательные моки MS Word COM (полностью без установленного Word)
# ---------------------------------------------------------------------------


class _FakeFont:
    def __init__(self) -> None:
        self.Name = ""
        self.Size = 0
        self.Bold = 1
        self.Italic = 1
        self.Color = 123


class _FakeParaFormat:
    def __init__(self) -> None:
        self.Alignment = -1
        self.LeftIndent = 10
        self.RightIndent = 10
        self.FirstLineIndent = 10
        self.SpaceBefore = 10
        self.SpaceAfter = 10
        self.LineSpacingRule = -1
        self.KeepWithNext = 0
        self.KeepTogether = 0


class _FakeRange:
    def __init__(self, text: str = "", page: int = 1, paragraphs: list[Any] | None = None) -> None:
        self._text = text
        self.page = page
        self.Font = _FakeFont()
        self.ParagraphFormat = _FakeParaFormat()
        self.Start = 0
        self.End = max(1, len(text) + 1)
        self._paragraphs = paragraphs if paragraphs is not None else []
        self.Fields = _FakeFields()

    @property
    def Text(self) -> str:
        return self._text

    @Text.setter
    def Text(self, value: str) -> None:
        self._text = value
        self.End = max(1, len(value) + 1)

    def Information(self, kind: int) -> int:
        assert kind == WD_ACTIVE_END_PAGE_NUMBER
        return self.page

    def Paragraphs(self, idx: int) -> Any:
        return self._paragraphs[idx - 1]


class _FakeParagraph:
    def __init__(self, text: str = "", prev: _FakeParagraph | None = None) -> None:
        self.Range = _FakeRange(text=text)
        self.Format = _FakeParaFormat()
        self._prev = prev

    def Previous(self) -> _FakeParagraph | None:
        return self._prev


class _FakeCell:
    def __init__(self, text: str = "") -> None:
        self.Range = _FakeRange(text=f"{text}\r\x07")


class _FakeCellsCollection:
    def __init__(self, cells: list[_FakeCell]) -> None:
        self._cells = cells

    @property
    def Count(self) -> int:
        return len(self._cells)

    def __call__(self, idx: int) -> _FakeCell:
        return self._cells[idx - 1]


class _FakeRow:
    def __init__(
        self,
        texts: list[str],
        page: int = 1,
        *,
        heading: int = 0,
    ) -> None:
        self._cells = [_FakeCell(t) for t in texts]
        self.Cells = _FakeCellsCollection(self._cells)
        self.Range = _FakeRange(text=" ".join(texts), page=page)
        self.HeadingFormat = heading
        self.AllowBreakAcrossPages = 1

    def texts(self) -> list[str]:
        return [c.Range.Text.replace("\r", "").replace("\x07", "").strip() for c in self._cells]


class _FakeRowsCollection:
    def __init__(self, table: _FakeTable) -> None:
        self._table = table

    @property
    def Count(self) -> int:
        return len(self._table._rows)

    def __call__(self, idx: int) -> _FakeRow:
        return self._table._rows[idx - 1]

    def Add(self, BeforeRow: _FakeRow | None = None) -> _FakeRow:
        ncols = self._table.Columns.Count
        if BeforeRow is not None:
            pos = self._table._rows.index(BeforeRow)
            page = BeforeRow.Range.page
            new_row = _FakeRow([""] * ncols, page=page)
            self._table._rows.insert(pos, new_row)
            return new_row
        page = self._table._rows[-1].Range.page if self._table._rows else 1
        new_row = _FakeRow([""] * ncols, page=page)
        self._table._rows.append(new_row)
        return new_row


class _FakeColumnsCollection:
    def __init__(self, ncols: int) -> None:
        self.Count = ncols


class _FakeTable:
    def __init__(
        self,
        doc: _FakeDocument,
        rows: list[_FakeRow],
        caption_para: _FakeParagraph | None = None,
        *,
        infinite_split_mode: bool = False,
    ) -> None:
        self._doc = doc
        self._rows = list(rows)
        self.Rows = _FakeRowsCollection(self)
        ncols = len(rows[0]._cells) if rows else 0
        self.Columns = _FakeColumnsCollection(ncols)
        self._first_para = _FakeParagraph(text="", prev=caption_para)
        self.Range = _FakeRange(paragraphs=[self._first_para])
        self._infinite_split_mode = infinite_split_mode
        self.sep_para: _FakeParagraph | None = None

    def Split(self, before_row: int) -> _FakeTable:
        # 1-based index
        idx0 = before_row - 1
        lower_rows = self._rows[idx0:]
        self._rows = self._rows[:idx0]
        if self._infinite_split_mode:
            # Искусственно оставляем последнюю строку на следующей странице, чтобы проверить предохранитель
            for i, row in enumerate(lower_rows):
                row.Range.page = (lower_rows[0].Range.page if i == 0 else lower_rows[0].Range.page + 1)
            if len(lower_rows) < 2:
                lower_rows.append(_FakeRow(["x"] * self.Columns.Count, page=lower_rows[0].Range.page + 1))

        sep_para = _FakeParagraph(text="\r")
        self._doc.created_continuation_paras.append(sep_para)
        cont = _FakeTable(
            self._doc,
            lower_rows,
            caption_para=sep_para,
            infinite_split_mode=self._infinite_split_mode,
        )
        cont.sep_para = sep_para
        pos = self._doc._tables.index(self)
        self._doc._tables.insert(pos + 1, cont)
        return cont


class _FakeCollection:
    def __init__(self, items: list[Any]) -> None:
        self._items = items

    @property
    def Count(self) -> int:
        return len(self._items)

    def __call__(self, idx: int) -> Any:
        return self._items[idx - 1]


class _FakeFields:
    def __init__(self) -> None:
        self.update_calls = 0

    def Update(self) -> None:
        self.update_calls += 1


class _FakeTOC:
    def __init__(self) -> None:
        self.update_calls = 0

    def Update(self) -> None:
        self.update_calls += 1


class _FakeHeaderFooter:
    def __init__(self) -> None:
        self.Exists = True
        self.Range = _FakeRange()


class _FakeSection:
    def __init__(self) -> None:
        self.header = _FakeHeaderFooter()
        self.footer = _FakeHeaderFooter()
        self.Headers = _FakeCollection([self.header])
        self.Footers = _FakeCollection([self.footer])


class _FakeDocument:
    def __init__(self, *, fail_on_save: bool = False) -> None:
        self._tables: list[_FakeTable] = []
        self.Tables = _FakeCollection(self._tables)
        self.Fields = _FakeFields()
        self.toc = _FakeTOC()
        self.TablesOfContents = _FakeCollection([self.toc])
        self.section = _FakeSection()
        self.Sections = _FakeCollection([self.section])
        self.created_continuation_paras: list[_FakeParagraph] = []
        self.saved = False
        self.saved_pdf_calls: list[tuple[str, int]] = []
        self.closed_args: list[bool] = []
        self.repaginate_calls = 0
        self._fail_on_save = fail_on_save

    def add_table(self, table: _FakeTable) -> None:
        self._tables.append(table)

    def Repaginate(self) -> None:
        self.repaginate_calls += 1

    def Save(self) -> None:
        if self._fail_on_save:
            raise RuntimeError("Симуляция сбоя Word Save()")
        self.saved = True

    def SaveAs2(self, path: str, FileFormat: int = 0) -> None:
        self.saved_pdf_calls.append((path, FileFormat))
        if FileFormat == WD_FORMAT_PDF:
            Path(path).write_bytes(b"%PDF-1.4 fake\n")

    def Close(self, SaveChanges: bool = False) -> None:
        self.closed_args.append(SaveChanges)


class _FakeDocumentsManager:
    def __init__(self, doc: _FakeDocument) -> None:
        self._doc = doc
        self.opened_paths: list[str] = []

    def Open(self, path: str, **kwargs: Any) -> _FakeDocument:
        self.opened_paths.append(path)
        return self._doc


class _FakeWordApp:
    def __init__(self, doc: _FakeDocument) -> None:
        self.Documents = _FakeDocumentsManager(doc)
        self.Visible = True
        self.DisplayAlerts = -1
        self.ScreenUpdating = True
        self.quit_called = False

    def Quit(self) -> None:
        self.quit_called = True


class _FakePythonCom:
    def __init__(self) -> None:
        self.init_calls = 0
        self.uninit_calls = 0

    def CoInitialize(self) -> None:
        self.init_calls += 1

    def CoUninitialize(self) -> None:
        self.uninit_calls += 1


class _FakeWin32Client:
    def __init__(self, word_app: _FakeWordApp) -> None:
        self._word_app = word_app
        self.dispatched: list[str] = []

    def DispatchEx(self, prog_id: str) -> _FakeWordApp:
        self.dispatched.append(prog_id)
        return self._word_app


def _create_synthetic_pdf_bytes(num_pages: int = 3) -> bytes:
    doc = fitz.open()
    try:
        for i in range(num_pages):
            page = doc.new_page(width=595, height=842)
            page.insert_text((72, 100), f"GostGUAP Synthetic Page {i + 1}", fontsize=18)
        return doc.tobytes()
    finally:
        doc.close()


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    apply_dark_theme(app)
    return app


# ---------------------------------------------------------------------------
# 1. Обратная совместимость ReportOptions.table_continuation_align
# ---------------------------------------------------------------------------


def test_table_continuation_align_defaults_and_validation() -> None:
    opts = ReportOptions()
    assert opts.table_continuation_align == "left"

    # Старый словарь без поля table_continuation_align
    legacy = ReportOptions.from_dict({"table_continuation": True})
    assert legacy.table_continuation is True
    assert legacy.table_continuation_align == "left"

    # Невалидное значение -> безопасный дефолт "left"
    invalid = ReportOptions.from_dict({"table_continuation_align": "center"})
    assert invalid.table_continuation_align == "left"

    # Корректный round-trip "right"
    right = ReportOptions(table_continuation=True, table_continuation_align="right")
    d = right.to_dict()
    assert d["table_continuation_align"] == "right"
    restored = ReportOptions.from_dict(d)
    assert restored.table_continuation_align == "right"


def test_table_continuation_align_legacy_and_zip_gostrep_compat(tmp_path: Path) -> None:
    # v1 JSON .gostrep без нового поля
    legacy_path = tmp_path / "legacy_v1.gostrep"
    legacy_payload = {
        "version": 1,
        "title": TitleData(work_number="2").to_dict(),
        "options": {"include_toc": True, "table_continuation": True},
        "markdown": "## 1 Цель работы\n\nТекст.",
        "assets": {},
    }
    legacy_path.write_text(json.dumps(legacy_payload, ensure_ascii=False), encoding="utf-8")

    loaded_legacy = load_project_bundle(legacy_path)
    try:
        assert loaded_legacy.draft.options.table_continuation is True
        assert loaded_legacy.draft.options.table_continuation_align == "left"
    finally:
        cleanup_temp_dir(loaded_legacy.temp_dir)

    # v2 ZIP .gostrep с table_continuation_align="right"
    zip_path = tmp_path / "modern_v2.gostrep"
    draft = ProjectDraft(
        title=TitleData(work_number="4"),
        options=ReportOptions(table_continuation=True, table_continuation_align="right"),
        markdown="## 1 Раздел\n\nТекст.",
    )
    save_project_bundle(draft, zip_path)
    loaded_zip = load_project_bundle(zip_path)
    try:
        assert loaded_zip.draft.options.table_continuation is True
        assert loaded_zip.draft.options.table_continuation_align == "right"
    finally:
        cleanup_temp_dir(loaded_zip.temp_dir)


# ---------------------------------------------------------------------------
# 2. Парсинг заголовков таблиц
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("Таблица 1 – Сравнение алгоритмов", "1"),
        ("Таблица 1 - Характеристики", "1"),
        ("Таблица 3.2 — Результаты экспериментов\r", "3.2"),
        ("Таблица 12.4", "12.4"),
        ("Таблица А.1 – Приложение", "А.1"),
        ("Продолжение таблицы 1", None),
        ("Продолжение таблицы 3.2", None),
        ("Листинг 1 – Основной модуль", None),
        ("Рисунок 2 – График", None),
        ("Обычный абзац текста.", None),
        ("", None),
    ],
)
def test_parse_table_caption_number(raw: str, expected: str | None) -> None:
    assert parse_table_caption_number(raw) == expected


# ---------------------------------------------------------------------------
# 3. Детекция бэкендов и мягкий fallback
# ---------------------------------------------------------------------------


def test_detect_office_backend_modes(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    fake_soffice = tmp_path / "soffice.exe"
    fake_soffice.write_bytes(b"")

    monkeypatch.setattr("core.office_backend.sys.platform", "win32")

    # Word доступен
    monkeypatch.setattr("core.office_backend._import_word_com_modules", lambda: (object(), object()))
    monkeypatch.setattr("core.office_backend._is_word_com_registered", lambda: True)
    monkeypatch.setattr("core.office_backend._find_libreoffice", lambda: fake_soffice)
    st_word = detect_office_backend()
    assert st_word.mode == "word"
    assert st_word.word_available is True
    assert st_word.pdf_available is True
    assert "MS Word найден" in st_word.summary

    # Word не зарегистрирован, но есть LibreOffice
    monkeypatch.setattr("core.office_backend._is_word_com_registered", lambda: False)
    st_lo = detect_office_backend()
    assert st_lo.mode == "libreoffice"
    assert st_lo.word_available is False
    assert st_lo.libreoffice_available is True
    assert st_lo.pdf_available is True
    assert "LibreOffice найден" in st_lo.summary

    # Нет ни Word, ни LibreOffice -> полностью автономный режим
    monkeypatch.setattr("core.office_backend._find_libreoffice", lambda: None)
    st_none = detect_office_backend()
    assert st_none.mode == "none"
    assert st_none.word_available is False
    assert st_none.libreoffice_available is False
    assert st_none.pdf_available is False
    assert "автономный режим" in st_none.summary


def test_postprocess_docx_autonomous_and_word_fallback_to_libreoffice(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    docx_file = tmp_path / "report.docx"
    docx_file.write_bytes(b"fake docx content")
    pdf_dir = tmp_path / "pdf_out"

    # Автономный режим без движков — без ошибок и предупреждений
    none_status = OfficeBackendStatus(mode="none")
    res_none = postprocess_docx(
        docx_file,
        ReportOptions(),
        backend_status=none_status,
        use_word_postprocess=True,
        export_pdf=True,
        pdf_output_dir=pdf_dir,
    )
    assert res_none.backend_used == "none"
    assert res_none.pdf_path is None
    assert res_none.warnings == []
    assert docx_file.read_bytes() == b"fake docx content"

    # Сбой Word COM -> мягкий fallback на LibreOffice (договорённость A4)
    fake_soffice = tmp_path / "soffice.exe"
    fake_soffice.write_bytes(b"")
    both_status = OfficeBackendStatus(
        word_available=True,
        libreoffice_path=fake_soffice,
        mode="word",
    )

    def _boom(*args: Any, **kwargs: Any) -> Any:
        raise RuntimeError("COM server unavailable")

    def _fake_lo(src: Path, out_dir: Path, soffice: Path, **kwargs: Any) -> Path:
        out_dir.mkdir(parents=True, exist_ok=True)
        out_pdf = out_dir / f"{src.stem}.pdf"
        out_pdf.write_bytes(_create_synthetic_pdf_bytes(1))
        return out_pdf

    monkeypatch.setattr("core.office_backend.postprocess_with_word", _boom)
    monkeypatch.setattr("core.office_backend.export_pdf_with_libreoffice", _fake_lo)

    res_fb = postprocess_docx(
        docx_file,
        ReportOptions(table_continuation=True),
        backend_status=both_status,
        use_word_postprocess=True,
        export_pdf=True,
        pdf_output_dir=pdf_dir,
    )
    assert res_fb.backend_used == "libreoffice"
    assert res_fb.pdf_path is not None and res_fb.pdf_path.is_file()
    assert len(res_fb.warnings) == 1
    assert "COM server unavailable" in res_fb.warnings[0]
    assert docx_file.read_bytes() == b"fake docx content"


# ---------------------------------------------------------------------------
# 4. Постобработка MS Word COM на моках
# ---------------------------------------------------------------------------


def test_word_com_splits_long_table_without_duplicate_col_nums_left_align(tmp_path: Path) -> None:
    docx_file = tmp_path / "long_table.docx"
    docx_file.write_bytes(b"docx")
    pdf_file = tmp_path / "out.pdf"

    fake_doc = _FakeDocument()
    caption = _FakeParagraph("Таблица 3.2 – Результаты замеров времени")
    # Длинная таблица (>5 строк данных), уже имеет строку номеров столбцов из docx_builder
    rows = [
        _FakeRow(["Метод", "Время, мс", "Память, КБ"], page=2, heading=1),
        _FakeRow(["1", "2", "3"], page=2, heading=1),
        _FakeRow(["A", "10", "100"], page=2),
        _FakeRow(["B", "20", "200"], page=2),
        _FakeRow(["C", "30", "300"], page=2),
        _FakeRow(["D", "40", "400"], page=3),
        _FakeRow(["E", "50", "500"], page=3),
        _FakeRow(["F", "60", "600"], page=3),
    ]
    tbl = _FakeTable(fake_doc, rows, caption_para=caption)
    fake_doc.add_table(tbl)

    # Также добавим листинг кода (1x1) и короткую неразрываемую таблицу — они не должны трогаться
    listing_tbl = _FakeTable(
        fake_doc,
        [_FakeRow(["print('hi')"], page=3)],
        caption_para=_FakeParagraph("Листинг 3.1 – Код"),
    )
    fake_doc.add_table(listing_tbl)

    short_same_page = _FakeTable(
        fake_doc,
        [
            _FakeRow(["K", "V"], page=4),
            _FakeRow(["a", "1"], page=4),
        ],
        caption_para=_FakeParagraph("Таблица 3.3 – Короткая"),
    )
    fake_doc.add_table(short_same_page)

    fake_word = _FakeWordApp(fake_doc)
    fake_com = _FakePythonCom()
    fake_client = _FakeWin32Client(fake_word)

    options = ReportOptions(
        include_toc=True,
        numbering_mode="by_lab",
        table_continuation=True,
        table_continuation_align="left",
    )
    result = postprocess_with_word(
        docx_file,
        options,
        pdf_output_path=pdf_file,
        _com_provider=lambda: (fake_com, fake_client),
    )

    assert result.backend_used == "word"
    assert result.toc_updated is True
    assert result.tables_split == 1
    assert result.pdf_path == pdf_file.resolve()
    assert pdf_file.is_file()
    assert fake_doc.saved is True
    assert fake_doc.saved_pdf_calls == [(str(pdf_file.resolve()), WD_FORMAT_PDF)]

    # Повторное обновление полей/оглавления после разбиения таблиц
    # (на каждом проходе: Repaginate -> Fields.Update -> TOC.Update -> Repaginate -> Fields.Update)
    assert fake_doc.toc.update_calls == 2
    assert fake_doc.Fields.update_calls == 4
    assert fake_doc.repaginate_calls >= 4
    assert fake_doc.section.footer.Range.Fields.update_calls == 2

    # Проверяем первую часть таблицы: дубликата строки номеров нет, HeadingFormat отключён
    part1 = fake_doc._tables[0]
    assert [r.texts() for r in part1._rows] == [
        ["Метод", "Время, мс", "Память, КБ"],
        ["1", "2", "3"],
        ["A", "10", "100"],
        ["B", "20", "200"],
        ["C", "30", "300"],
    ]
    assert part1._rows[0].HeadingFormat == 0
    assert part1._rows[1].HeadingFormat == 0

    # Проверяем абзац продолжения над второй частью
    assert len(fake_doc.created_continuation_paras) == 1
    cont_para = fake_doc.created_continuation_paras[0]
    assert cont_para.Range.Text == "Продолжение таблицы 3.2"
    assert cont_para.Format.Alignment == WD_ALIGN_PARAGRAPH_LEFT
    assert cont_para.Format.LeftIndent == 0
    assert cont_para.Format.FirstLineIndent == 0
    assert cont_para.Format.KeepWithNext == -1
    assert cont_para.Range.Font.Name == "Times New Roman"
    assert cont_para.Range.Font.Size == 12
    assert cont_para.Range.Font.Bold == 0

    # Проверяем продолжение таблицы: 1-я строка — номера столбцов, без текстовой шапки
    part2 = fake_doc._tables[1]
    assert [r.texts() for r in part2._rows] == [
        ["1", "2", "3"],
        ["D", "40", "400"],
        ["E", "50", "500"],
        ["F", "60", "600"],
    ]

    # Гарантированная очистка COM-ресурсов (закрытие после атомарного Save .docx и после SaveAs2 PDF)
    assert fake_word.Visible is False
    assert fake_word.DisplayAlerts == 0
    assert fake_doc.closed_args == [False, False]
    assert fake_word.quit_called is True
    assert fake_com.init_calls == 1
    assert fake_com.uninit_calls == 1


def test_word_com_short_split_table_inserts_col_nums_and_right_align(tmp_path: Path) -> None:
    """Короткая таблица (<=5 строк, без строки номеров), но перенесённая на следующую страницу."""
    docx_file = tmp_path / "short_split.docx"
    docx_file.write_bytes(b"docx")

    fake_doc = _FakeDocument()
    caption = _FakeParagraph("Таблица 1 – Параметры системы")
    rows = [
        _FakeRow(["Параметр", "Значение"], page=2, heading=1),
        _FakeRow(["P1", "100"], page=2),
        _FakeRow(["P2", "200"], page=3),
        _FakeRow(["P3", "300"], page=3),
    ]
    tbl = _FakeTable(fake_doc, rows, caption_para=caption)
    fake_doc.add_table(tbl)

    fake_word = _FakeWordApp(fake_doc)
    fake_com = _FakePythonCom()
    fake_client = _FakeWin32Client(fake_word)

    options = ReportOptions(
        table_continuation=True,
        table_continuation_align="right",
    )
    result = postprocess_with_word(
        docx_file,
        options,
        _com_provider=lambda: (fake_com, fake_client),
    )

    assert result.tables_split == 1
    part1 = fake_doc._tables[0]
    part2 = fake_doc._tables[1]

    # Строгий ГОСТ (A3): строка номеров добавлена и в 1-ю часть, и в продолжение
    assert [r.texts() for r in part1._rows] == [
        ["Параметр", "Значение"],
        ["1", "2"],
        ["P1", "100"],
    ]
    assert [r.texts() for r in part2._rows] == [
        ["1", "2"],
        ["P2", "200"],
        ["P3", "300"],
    ]

    # Выравнивание по правому краю
    cont_para = fake_doc.created_continuation_paras[0]
    assert cont_para.Range.Text == "Продолжение таблицы 1"
    assert cont_para.Format.Alignment == WD_ALIGN_PARAGRAPH_RIGHT


def test_word_com_infinite_loop_guard_and_cleanup_on_error(tmp_path: Path) -> None:
    docx_file = tmp_path / "guard.docx"
    docx_file.write_bytes(b"docx")

    # 1) Проверка предохранителя от бесконечного цикла
    fake_doc = _FakeDocument()
    rows = [
        _FakeRow(["A", "B"], page=1),
        _FakeRow(["1", "2"], page=1),
        _FakeRow(["r1", "v1"], page=1),
        _FakeRow(["r2", "v2"], page=2),
        _FakeRow(["r3", "v3"], page=2),
    ]
    tbl = _FakeTable(
        fake_doc,
        rows,
        caption_para=_FakeParagraph("Таблица 5 – Бесконечная"),
        infinite_split_mode=True,
    )
    fake_doc.add_table(tbl)

    fake_word = _FakeWordApp(fake_doc)
    fake_com = _FakePythonCom()
    fake_client = _FakeWin32Client(fake_word)

    result = postprocess_with_word(
        docx_file,
        ReportOptions(table_continuation=True),
        _com_provider=lambda: (fake_com, fake_client),
    )
    assert result.tables_split <= MAX_SPLITS_PER_TABLE
    assert any("лимит" in w.lower() or "прогресса" in w.lower() for w in result.warnings)

    # 2) Гарантированное закрытие Word/doc/CoUninitialize даже при исключении
    err_doc = _FakeDocument(fail_on_save=True)
    err_word = _FakeWordApp(err_doc)
    err_com = _FakePythonCom()
    err_client = _FakeWin32Client(err_word)

    with pytest.raises(RuntimeError, match="Save"):
        postprocess_with_word(
            docx_file,
            ReportOptions(table_continuation=False),
            _com_provider=lambda: (err_com, err_client),
        )

    assert err_doc.closed_args == [False]
    assert err_word.quit_called is True
    assert err_com.init_calls == 1
    assert err_com.uninit_calls == 1


# ---------------------------------------------------------------------------
# 5. Рендеринг PDF через PyMuPDF (синтетический PDF в памяти)
# ---------------------------------------------------------------------------


def test_pdf_preview_renderer_memory_and_cleanup() -> None:
    assert is_pymupdf_available() is True

    pdf_bytes = _create_synthetic_pdf_bytes(num_pages=3)
    with PdfPreviewRenderer(pdf_bytes) as renderer:
        assert renderer.page_count() == 3

        p0 = renderer.render_page_png(0, dpi=72)
        assert p0.startswith(b"\x89PNG\r\n\x1a\n")
        # Повторный вызов возвращает кэшированный объект
        assert renderer.render_page_png(0, dpi=72) is p0

        p0_hi = renderer.render_page_png(0, dpi=144)
        assert p0_hi.startswith(b"\x89PNG\r\n\x1a\n")
        assert len(p0_hi) > len(p0)

        thumbs = renderer.render_thumbnails(dpi=72)
        assert len(thumbs) == 3
        assert all(t.startswith(b"\x89PNG\r\n\x1a\n") for t in thumbs)

        with pytest.raises(IndexError):
            renderer.render_page_png(3)

    assert renderer.is_closed is True

    # Проверка создания и удаления временного PDF на диске (Windows file lock check)
    temp_dir = create_preview_temp_dir()
    pdf_file = temp_dir / "preview.pdf"
    pdf_file.write_bytes(pdf_bytes)
    renderer_file = PdfPreviewRenderer(pdf_file)
    assert renderer_file.render_page_png(1, dpi=72).startswith(b"\x89PNG\r\n\x1a\n")
    renderer_file.close()
    cleanup_preview_path(temp_dir)
    assert not temp_dir.exists()


# ---------------------------------------------------------------------------
# 6. UI-тесты вкладки 4, синхронизации опций и виджетов предпросмотра
# ---------------------------------------------------------------------------


def test_ui_export_tab_backend_states_and_align_sync(
    qapp: QApplication,
    tmp_path: Path,
) -> None:
    # Режим "none"
    win_none = MainWindow(
        presets_path=tmp_path / "p1.json",
        imported_tables_dir=tmp_path / "t1",
        office_status=OfficeBackendStatus(
            word_available=False,
            word_reason="Нет Word",
            libreoffice_path=None,
            mode="none",
            summary="MS Word и LibreOffice не найдены: стандартный автономный режим",
        ),
    )
    try:
        assert "автономный режим" in win_none.office_backend_badge.text()
        assert win_none.use_word_postprocess_check.isEnabled() is False
        assert win_none.use_word_postprocess_check.isChecked() is False
        assert win_none.show_pdf_preview_check.isEnabled() is False
        assert win_none.show_pdf_preview_check.isChecked() is False
        assert win_none.save_pdf_btn.isEnabled() is False

        # Выравнивание недоступно, пока table_continuation выключен
        assert win_none.table_continuation_check.isChecked() is False
        assert win_none.table_continuation_align_combo.isEnabled() is False
        assert win_none.export_table_align_combo.isEnabled() is False

        # Включаем table_continuation -> селекторы на обеих вкладках активируются и синхронизируются
        win_none.table_continuation_check.setChecked(True)
        assert win_none.table_continuation_align_combo.isEnabled() is True
        assert win_none.export_table_align_combo.isEnabled() is True

        # Меняем на вкладке 4 -> меняется и на вкладке 1, и в ReportOptions
        idx_right = win_none.export_table_align_combo.findData("right")
        win_none.export_table_align_combo.setCurrentIndex(idx_right)
        assert win_none.table_continuation_align_combo.currentData() == "right"
        assert win_none.get_report_options().table_continuation_align == "right"

        # Меняем на вкладке 1 -> меняется и на вкладке 4
        idx_left = win_none.table_continuation_align_combo.findData("left")
        win_none.table_continuation_align_combo.setCurrentIndex(idx_left)
        assert win_none.export_table_align_combo.currentData() == "left"
        assert win_none.get_report_options().table_continuation_align == "left"
    finally:
        win_none.close()

    # Режим "word" — оба чекбокса активны и включены по умолчанию
    win_word = MainWindow(
        presets_path=tmp_path / "p2.json",
        imported_tables_dir=tmp_path / "t2",
        office_status=OfficeBackendStatus(
            word_available=True,
            libreoffice_path=None,
            mode="word",
            summary="MS Word найден: автообновление оглавления, точные таблицы и PDF доступны",
        ),
    )
    try:
        assert win_word.use_word_postprocess_check.isEnabled() is True
        assert win_word.use_word_postprocess_check.isChecked() is True
        assert win_word.show_pdf_preview_check.isEnabled() is True
        assert win_word.show_pdf_preview_check.isChecked() is True
        assert win_word.save_pdf_btn.isEnabled() is False
    finally:
        win_word.close()

    # Режим "libreoffice" — Word выключен, PDF включён
    win_lo = MainWindow(
        presets_path=tmp_path / "p3.json",
        imported_tables_dir=tmp_path / "t3",
        office_status=OfficeBackendStatus(
            word_available=False,
            libreoffice_path=tmp_path / "soffice.exe",
            mode="libreoffice",
            summary="LibreOffice найден: доступен предпросмотр PDF",
        ),
    )
    try:
        assert win_lo.use_word_postprocess_check.isEnabled() is False
        assert win_lo.use_word_postprocess_check.isChecked() is False
        assert win_lo.show_pdf_preview_check.isEnabled() is True
        assert win_lo.show_pdf_preview_check.isChecked() is True
    finally:
        win_lo.close()


def test_ui_pdf_preview_panel_and_viewer_dialog(qapp: QApplication) -> None:
    pdf_bytes = _create_synthetic_pdf_bytes(num_pages=3)
    with PdfPreviewRenderer(pdf_bytes) as renderer:
        thumbs = renderer.render_thumbnails(dpi=72)

        panel = PdfPreviewPanel()
        panel.set_preview(renderer, thumbs)
        assert len(panel.page_buttons) == 3
        assert [b.text() for b in panel.page_buttons] == ["Стр. 1", "Стр. 2", "Стр. 3"]

        dlg = PdfPageViewerDialog(renderer, initial_page=0)
        try:
            assert dlg.current_page == 0
            assert "Стр. 1 из 3" in dlg.page_label.text()
            dlg.next_page()
            assert dlg.current_page == 1
            assert "Стр. 2 из 3" in dlg.page_label.text()
            dlg.prev_page()
            assert dlg.current_page == 0

            dlg.zoom_in()
            assert dlg.zoom > 1.0
            dlg.zoom_reset()
            assert dlg.zoom == 1.0
            dlg.zoom_out()
            assert dlg.zoom < 1.0
        finally:
            dlg.close()

        panel.clear_preview()
        assert len(panel.page_buttons) == 0
        panel.close()


def test_ui_build_worker_end_to_end_with_mocked_pdf_and_cleanup(
    qapp: QApplication,
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    """Сквозной тест: сборка .docx -> постобработка (мок) -> миниатюры PDF -> очистка при close()."""
    from core.office_backend import PostprocessResult
    from ui.main_window import BuildReportWorker, BuildWorkerResult

    def _fake_postprocess(
        docx_path: Path,
        options: ReportOptions,
        *,
        backend_status: OfficeBackendStatus | None = None,
        use_word_postprocess: bool = True,
        export_pdf: bool = True,
        pdf_output_dir: Path | None = None,
        status_callback: Any = None,
    ) -> PostprocessResult:
        assert pdf_output_dir is not None
        pdf_out = Path(pdf_output_dir) / f"{docx_path.stem}.pdf"
        pdf_out.write_bytes(_create_synthetic_pdf_bytes(num_pages=2))
        return PostprocessResult(
            docx_path=docx_path,
            pdf_path=pdf_out,
            backend_used="word",
            toc_updated=options.include_toc,
            tables_split=1,
            warnings=[],
        )

    monkeypatch.setattr("ui.main_window.postprocess_docx", _fake_postprocess)

    status_word = OfficeBackendStatus(
        word_available=True,
        mode="word",
        summary="MS Word найден: автообновление оглавления, точные таблицы и PDF доступны",
    )
    win = MainWindow(
        presets_path=tmp_path / "p_e2e.json",
        imported_tables_dir=tmp_path / "t_e2e",
        office_status=status_word,
    )
    preview_dir_created: Path | None = None
    try:
        win.markdown_edit.setPlainText("## 1 Цель работы\n\nКраткое описание.\n\n## Выводы\n\nГотово.\n")
        win.parse_current_markdown()
        doc = win.current_document()
        assert doc is not None

        out_docx = tmp_path / "report_out.docx"
        captured: list[BuildWorkerResult] = []
        worker = BuildReportWorker(
            doc,
            out_docx,
            assets={},
            office_status=status_word,
            use_word_postprocess=True,
            show_pdf_preview=True,
        )
        worker.finished_ok.connect(captured.append)
        worker.run()  # синхронный запуск в тесте

        assert len(captured) == 1
        res = captured[0]
        preview_dir_created = res.preview_dir
        assert res.docx_path.is_file()
        assert res.pdf_path is not None and res.pdf_path.is_file()
        assert len(res.thumbnails) == 2

        win._on_build_finished(res)
        assert win.save_pdf_btn.isEnabled() is True
        assert len(win.pdf_preview_panel.page_buttons) == 2
        assert "разбиений таблиц: 1" in win.build_result_label.text()
    finally:
        win.close()

    # После закрытия окна временный каталог с PDF должен быть гарантированно удалён
    assert preview_dir_created is not None
    assert not preview_dir_created.exists()

