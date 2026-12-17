"""UI smoke-тесты для Этапа 4 (PySide6 offscreen)."""

from __future__ import annotations

import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from docx import Document
from PIL import Image
from PySide6.QtWidgets import QApplication

from ui.assets_panel import FigureSlotCard, ListingSlotCard, TableSlotCard
from ui.main_window import MainWindow
from ui.theme import DARK_STYLESHEET, apply_dark_theme

SAMPLE_MD = """\
## Титульный лист
Кафедра: 41
Преподаватель: И. И. Иванов
Должность: Доцент
Тип работы: Практическая
Номер работы: 3
Тема работы: Анализ структур данных
Дисциплина: Алгоритмы и структуры данных
Группа: 4517
Студент: Е. В. Авдошин
Год: 2026

## 1 Цель работы

В данной работе исследуются алгоритмы. На рисунке 1 показан результат запуска.

[ВСТАВИТЬ СКРИНШОТ — Рисунок 1]
*Что должно быть на скриншоте:* окно терминала с выводом программы
Рисунок 1 – Вывод программы

В листинге 3.1 приведён исходный код модуля.

Листинг 3.1 – Основной скрипт
[ВСТАВИТЬ ТЕКСТ ФАЙЛА solver.py]

В таблице 3.1 сведены результаты замеров.

Таблица 3.1 – Замеры времени
[ВСТАВИТЬ ТАБЛИЦУ — результаты замеров]

## Выводы

Все поставленные задачи выполнены.
"""


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    apply_dark_theme(app)
    return app


def _make_png(path: Path, color: tuple[int, int, int] = (30, 120, 220)) -> Path:
    img = Image.new("RGB", (320, 180), color=color)
    img.save(path, format="PNG")
    return path


def test_dark_theme_qlabel_transparent_background(qapp: QApplication) -> None:
    assert "QLabel {\n    background-color: transparent;\n}" in DARK_STYLESHEET
    assert "QGroupBox::title" in DARK_STYLESHEET
    assert "background-color: transparent;" in qapp.styleSheet()


def test_main_window_init_and_tabs(qapp: QApplication, tmp_path: Path) -> None:
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
    )
    try:
        assert win.tabs.count() == 5
        assert win.validation_badge.text() == "Текст не разобран"
        assert win.syntax_highlight_check.isChecked() is True
    finally:
        win.close()


def test_standalone_title_window_and_export(qapp: QApplication, tmp_path: Path) -> None:
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
    )
    try:
        title_win = win.open_standalone_title_window()
        title_win.title_form.work_title_edit.setText("Отдельный тест титульника")
        title_win.title_form.course_name_edit.setText("Информатика")
        out_path = tmp_path / "standalone_title.docx"
        saved = title_win.export_to(out_path)
        assert saved.is_file()
        doc = Document(str(saved))
        all_text = "\n".join(
            p.text for t in doc.tables for row in t.rows for c in row.cells for p in c.paragraphs
        )
        assert "Отдельный тест титульника" in all_text
        assert "по дисциплине: Информатика" in all_text
        assert "«Информатика»" not in all_text
        title_win.close()
    finally:
        win.close()


def test_parse_markdown_populates_assets_panel_and_hints(
    qapp: QApplication, tmp_path: Path
) -> None:
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
    )
    try:
        win.markdown_edit.setPlainText(SAMPLE_MD)
        result = win.parse_current_markdown()
        assert len(result.document.slots) == 3
        assert win.assets_panel.slot_count() == 3

        cards = win.assets_panel.slot_cards()
        assert isinstance(cards["figure_1"], FigureSlotCard)
        assert isinstance(cards["listing_1"], ListingSlotCard)
        assert isinstance(cards["table_1"], TableSlotCard)

        # Подсказки из ## Титульный лист
        assert win.title_form.apply_hints_btn.isEnabled()
        applied = win.title_form.apply_title_hints()
        assert applied >= 6
        td = win.title_form.get_title_data()
        assert td.work_type == "ПРАКТИЧЕСКОЙ"
        assert td.work_number == "3"
        assert td.teacher_name == "И. И. Иванов"
        assert td.course_name == "Алгоритмы и структуры данных"

        # Пока слоты пустые, валидатор должен показывать ошибки
        assert win.validation_badge.property("badge") == "error"
    finally:
        win.close()


def test_table_clipboard_import_and_figure_reordering(
    qapp: QApplication, tmp_path: Path
) -> None:
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
    )
    try:
        win.markdown_edit.setPlainText(SAMPLE_MD)
        win.parse_current_markdown()
        cards = win.assets_panel.slot_cards()

        fig_card = cards["figure_1"]
        assert isinstance(fig_card, FigureSlotCard)
        img1 = _make_png(tmp_path / "part1.png", (200, 40, 40))
        img2 = _make_png(tmp_path / "part2.png", (40, 200, 40))
        fig_card.set_files([str(img1), str(img2)], emit_signal=True)
        assert fig_card.files() == [str(img1), str(img2)]
        fig_card.list_widget.setCurrentRow(1)
        fig_card.up_btn.click()
        assert fig_card.files() == [str(img2), str(img1)]

        tbl_card = cards["table_1"]
        assert isinstance(tbl_card, TableSlotCard)
        ok = tbl_card.load_from_clipboard_text("N\tВремя, мс\n100\t1.2\n500\t5.8")
        assert ok is True
        assert not tbl_card.preview_table.isHidden()
        assert tbl_card.preview_table.columnCount() == 2
        assert tbl_card.preview_table.rowCount() == 2
        assert Path(tbl_card.files()[0]).is_file()
    finally:
        win.close()


def test_prompt_tab_live_preview_and_sync(qapp: QApplication, tmp_path: Path) -> None:
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
    )
    try:
        win.title_form.work_number_edit.setText("4")
        win.title_form.course_name_edit.setText("Операционные системы")
        win.title_form.work_title_edit.setText("Планировщик потоков")
        win.include_references_check.setChecked(True)
        win.prompt_tab.sync_btn.click()

        win.prompt_tab.requirements_edit.setPlainText("Сравнить FIFO и Round-Robin.")
        prompt_text = win.prompt_tab.current_prompt()
        assert "Операционные системы" in prompt_text
        assert "Планировщик потоков" in prompt_text
        assert "Сравнить FIFO и Round-Robin." in prompt_text
        assert "Список использованных источников" in prompt_text

        win.prompt_tab.copy_to_clipboard()
        assert qapp.clipboard().text() == prompt_text
    finally:
        win.close()


def test_project_save_and_reload_roundtrip(qapp: QApplication, tmp_path: Path) -> None:
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
    )
    try:
        win.markdown_edit.setPlainText(SAMPLE_MD)
        win.parse_current_markdown()
        win.title_form.apply_title_hints()
        win.include_toc_check.setChecked(True)
        win.include_references_check.setChecked(False)

        img = _make_png(tmp_path / "screen.png")
        code_file = tmp_path / "solver.py"
        code_file.write_text("print('ok')\n", encoding="utf-8")
        csv_file = tmp_path / "data.csv"
        csv_file.write_text("N;Time\n10;0.1\n", encoding="utf-8")

        win.assets_panel.set_assets(
            {
                "figure_1": [str(img)],
                "listing_1": [str(code_file)],
                "table_1": [str(csv_file)],
            }
        )
        win._refresh_validation()
        assert win.validation_badge.property("badge") == "ok"

        project_file = tmp_path / "lab3.gostrep"
        saved = win.save_project_to(project_file)
        assert saved.is_file()

        # Сброс и повторная загрузка
        win.new_project()
        assert win.markdown_edit.toPlainText() == ""
        assert win.assets_panel.slot_count() == 0

        win.open_project_from(saved)
        assert win.title_form.get_title_data().work_title == "Анализ структур данных"
        assert win.include_toc_check.isChecked() is True
        assert win.assets_panel.slot_count() == 3
        restored_assets = win.assets_panel.get_assets()
        assert len(restored_assets["figure_1"]) == 1
        assert len(restored_assets["listing_1"]) == 1
        assert len(restored_assets["table_1"]) == 1
        restored_fig = Path(restored_assets["figure_1"][0])
        restored_code = Path(restored_assets["listing_1"][0])
        restored_csv = Path(restored_assets["table_1"][0])
        assert restored_fig.is_file() and restored_fig.read_bytes() == img.read_bytes()
        assert restored_code.is_file() and restored_code.read_bytes() == code_file.read_bytes()
        assert restored_csv.is_file() and restored_csv.read_bytes() == csv_file.read_bytes()
        assert win.validation_badge.property("badge") == "ok"
    finally:
        win.close()
