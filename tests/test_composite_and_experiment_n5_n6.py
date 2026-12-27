"""Автотесты для N5 (составные рисунки а)–г)) и N6 (мастер замеров таблица + график 300 DPI)."""

from __future__ import annotations

import ast
from pathlib import Path

import openpyxl
from PIL import Image
import pytest

from core.experiment_wizard import (
    ExperimentSpec,
    build_experiment_markdown,
    detect_numeric_columns,
    format_rounded_table,
    list_xlsx_sheet_names,
    load_experiment_table_file,
    render_experiment_chart,
)
from core.image_composer import (
    CompositeFigureOptions,
    ImageComposeError,
    choose_grid_layout,
    compose_figures,
    compose_figures_to_png,
    compute_label_font_px,
)
from core.parser import parse_markdown
from ui.composite_figure_dialog import CompositeFigureDialog
from ui.experiment_wizard_dialog import ExperimentWizardDialog
from ui.main_window import MainWindow
from ui.theme import apply_theme


def _assert_no_pyside6(path_str: str) -> None:
    tree = ast.parse(Path(path_str).read_text(encoding="utf-8"))
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                assert not alias.name.startswith("PySide6")
        elif isinstance(node, ast.ImportFrom):
            assert not (node.module or "").startswith("PySide6")


def test_n5_n6_core_modules_have_no_pyside6() -> None:
    _assert_no_pyside6("core/image_composer.py")
    _assert_no_pyside6("core/experiment_wizard.py")


def test_n5_image_composer_layouts_and_font_scaling(tmp_path: Path) -> None:
    imgs = [
        Image.new("RGB", (600, 400), (220, 230, 250)),
        Image.new("RGB", (500, 500), (220, 250, 230)),
        Image.new("RGB", (640, 360), (250, 235, 220)),
        Image.new("RGB", (520, 390), (240, 220, 250)),
    ]
    assert choose_grid_layout(2, "auto") == (2, 1)
    assert choose_grid_layout(2, "1x2") == (1, 2)
    assert choose_grid_layout(3, "3x1") == (3, 1)
    assert choose_grid_layout(4, "2x2") == (2, 2)

    px_12 = compute_label_font_px(1950, 12.0, 16.5)
    px_14 = compute_label_font_px(1950, 14.0, 16.5)
    assert px_14 > px_12 >= 30

    with pytest.raises(ImageComposeError):
        compose_figures(imgs[:1])

    out_png = tmp_path / "composite_4.png"
    opts = CompositeFigureOptions(
        layout="2x2",
        sub_captions=("исходное состояние", "после фильтрации", "результат", "сравнение"),
        draw_border=True,
        label_font_pt=14.0,
    )
    saved = compose_figures_to_png(imgs, out_png, opts)
    assert saved.is_file()
    with Image.open(saved) as check:
        assert check.format == "PNG"
        assert check.width >= 1600
        assert check.height >= 800


def test_n6_experiment_wizard_csv_xlsx_and_chart_300dpi(tmp_path: Path) -> None:
    csv_path = tmp_path / "data.csv"
    csv_path.write_text(
        "N;Время_быстро, с;Время_медл, с\n"
        "100;0,1234;1.5678\n"
        "200;0,2567;3.1234\n"
        "300;0,4111;5.8999\n",
        encoding="utf-8",
    )
    rows = load_experiment_table_file(csv_path)
    assert len(rows) == 4
    assert detect_numeric_columns(rows) == [0, 1, 2]

    rounded_comma = format_rounded_table(rows, decimals=2, column_decimals={0: 0}, decimal_comma=True)
    assert rounded_comma[1] == ["100", "0,12", "1,57"]

    rounded_dot = format_rounded_table(rows, decimals=3, decimal_comma=False)
    assert rounded_dot[1][1] == "0.123"

    spec = ExperimentSpec(
        rows=rows,
        table_caption="Время выполнения сортировки",
        table_anchor="tbl_sort",
        figure_caption="Зависимость времени от размера массива",
        figure_anchor="fig_sort",
        decimals=2,
        column_decimals={0: 0},
        decimal_comma=True,
        chart_type="line",
        x_col=0,
        y_cols=[1, 2],
    )
    md = build_experiment_markdown(spec)
    assert "[табл:tbl_sort]" in md and "[рис:fig_sort]" in md
    assert "{#tbl_sort}" in md
    assert "[ВСТАВИТЬ СКРИНШОТ: Зависимость времени от размера массива {#fig_sort}]" in md
    assert "0,12" in md

    parsed = parse_markdown("## 1 Результаты\n\n" + md)
    assert any(s.kind == "figure" for s in parsed.document.slots)

    chart_path = tmp_path / "chart.png"
    png_bytes = render_experiment_chart(spec, output_path=chart_path, dpi=300)
    assert len(png_bytes) > 5000
    assert chart_path.is_file()
    with Image.open(chart_path) as ch:
        assert ch.format == "PNG"
        assert ch.width >= 1500  # 6.3 in * 300 dpi ~ 1890 px

    # Многолистовой .xlsx
    xlsx_path = tmp_path / "multi.xlsx"
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "Первый"
    ws1.append(["X", "Y"])
    ws1.append([1, 2.5])
    ws2 = wb.create_sheet("Второй")
    ws2.append(["X", "Z"])
    ws2.append([10, 20.75])
    wb.save(xlsx_path)

    assert list_xlsx_sheet_names(xlsx_path) == ["Первый", "Второй"]
    rows2 = load_experiment_table_file(xlsx_path, sheet_name="Второй")
    assert rows2[0] == ["X", "Z"]
    assert rows2[1][1] == "20.75"


@pytest.mark.parametrize("theme_name", ["dark", "light"])
def test_n5_n6_dialogs_and_main_window_1024x700(tmp_path: Path, theme_name: str) -> None:
    from PySide6.QtWidgets import QApplication

    qapp = QApplication.instance() or QApplication([])
    apply_theme(qapp, theme_name)
    img_a = tmp_path / "a.png"
    img_b = tmp_path / "b.png"
    Image.new("RGB", (400, 300), (200, 210, 230)).save(img_a)
    Image.new("RGB", (400, 300), (230, 210, 200)).save(img_b)

    comp = CompositeFigureDialog(
        initial_images=[img_a, img_b],
        default_font_pt=14.0,
        output_dir=tmp_path / "out",
    )
    assert comp.font_pt_spin.value() == 14.0
    assert comp.save_btn.isEnabled()
    comp._on_save()
    assert comp.saved_path is not None and comp.saved_path.is_file()
    comp.close()

    csv_path = tmp_path / "exp.csv"
    csv_path.write_text("X;Y\n1;10.25\n2;20.5\n", encoding="utf-8")
    wiz = ExperimentWizardDialog(output_dir=tmp_path / "charts")
    assert wiz.load_file(csv_path)
    assert wiz.insert_btn.isEnabled()
    assert wiz.table_preview.rowCount() == 2
    wiz._on_insert()
    assert wiz.saved_chart_path is not None and wiz.saved_chart_path.is_file()
    assert "[ВСТАВИТЬ СКРИНШОТ:" in wiz.generated_markdown
    wiz.close()

    win = MainWindow()
    win.resize(1024, 700)
    win.show()
    qapp.processEvents()
    try:
        win.tabs.setCurrentIndex(1)
        qapp.processEvents()
        # Тулбар вкладки 2 не должен вылезать за 1024px
        assert win.md_toolbar_widget.sizeHint().width() <= 1024
        menu_texts = [a.text() for a in win.insert_gost_btn.menu().actions()]
        assert any("Замеры" in t for t in menu_texts)
        cmd_ids = {c.id for c in win._build_palette_commands()}
        assert "experiment_wizard" in cmd_ids
        assert "composite_figure" in cmd_ids
        assert "ai_remove_first_person" in cmd_ids
        assert "ai_table_conclusion" in cmd_ids
    finally:
        win.close()
