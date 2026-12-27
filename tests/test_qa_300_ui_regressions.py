"""Регрессионные UI-тесты по итогам QA-2 перед релизом v3.0.0."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtWidgets import QApplication, QComboBox, QLabel

from core.models import TitleData
from ui.command_palette import CommandPaletteDialog
from ui.main_window import MainWindow
from ui.submission_dialog import SubmissionPackDialog
from ui.theme import apply_theme


def _get_app() -> QApplication:
    app = QApplication.instance()
    if not isinstance(app, QApplication):
        app = QApplication([])
    apply_theme(app, "dark")
    return app


def _pump(app: QApplication, steps: int = 4) -> None:
    for _ in range(steps):
        app.processEvents()


def test_submission_dialog_checkboxes_two_row_grid(tmp_path: Path) -> None:
    """В SubmissionPackDialog 5 чекбоксов разложены в 2 ряда (QGridLayout) и не выходят за окно."""
    qt_app = _get_app()
    docx = tmp_path / "report.docx"
    docx.write_bytes(b"PK\x03\x04test")
    pptx = tmp_path / "slides.pptx"
    pptx.write_bytes(b"PK\x03\x04pptx")

    dlg = SubmissionPackDialog(
        title_data=TitleData(student_name="Иванов И. И.", student_group="4517"),
        doc_type="vkr_bachelor",
        docx_path=docx,
        pptx_path=pptx,
        default_dir=tmp_path,
    )
    try:
        dlg.show()
        _pump(qt_app)
        # 2-й ряд (Исходники + Презентация) расположен строго ниже 1-го ряда
        assert dlg.include_sources_check.y() > dlg.include_docx_check.y()
        assert dlg.include_pptx_check.y() > dlg.include_docx_check.y()
        assert dlg.include_pptx_check.x() > dlg.include_sources_check.x()
        for cb in (
            dlg.include_docx_check,
            dlg.include_blanks_check,
            dlg.include_pdf_check,
            dlg.include_sources_check,
            dlg.include_pptx_check,
        ):
            assert cb.isVisible()
            br = cb.mapTo(dlg, cb.rect().bottomRight())
            assert br.x() <= dlg.width()
    finally:
        dlg.close()


def test_prompt_tab_presentation_controls_layout(tmp_path: Path) -> None:
    """На вкладке 5 в режиме presentation нет наезда «Параметры:» и горизонтального скролла."""
    qt_app = _get_app()
    mw = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        autosave_path=tmp_path / "autosave.gostrep",
        enable_autosave_recovery_prompt=False,
        confirm_on_close=False,
        recent_projects_path=tmp_path / "recent.json",
        ui_settings_path=tmp_path / "ui.json",
        user_dict_path=tmp_path / "dict.json",
        imported_images_dir=tmp_path / "imgs",
    )
    try:
        mw.resize(1024, 700)
        mw.show()
        mw.set_doc_type("presentation")
        mw.tabs.setCurrentIndex(4)
        _pump(qt_app)

        lang_cb = mw.prompt_tab.pres_slides_lang_combo
        spin = mw.prompt_tab.pres_slides_spin
        assert lang_cb.sizeAdjustPolicy() == QComboBox.SizeAdjustPolicy.AdjustToContents
        assert lang_cb.x() >= spin.x() + spin.width()
        labels = [lbl.text() for lbl in mw.prompt_tab.presentation_page.findChildren(QLabel)]
        assert "Параметры:" not in labels
        assert "Слайдов:" in labels
        hbar = mw.prompt_tab.left_scroll.horizontalScrollBar()
        assert hbar is None or hbar.maximum() == 0
    finally:
        mw.close()


def test_command_palette_matches_zashchita_keywords(tmp_path: Path) -> None:
    """Поиск «Защита» в палитре Ctrl+K находит команды презентации и подготовки к защите."""
    qt_app = _get_app()
    mw = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        autosave_path=tmp_path / "autosave.gostrep",
        enable_autosave_recovery_prompt=False,
        confirm_on_close=False,
        recent_projects_path=tmp_path / "recent.json",
        ui_settings_path=tmp_path / "ui.json",
        user_dict_path=tmp_path / "dict.json",
        imported_images_dir=tmp_path / "imgs",
    )
    try:
        pal = CommandPaletteDialog(mw._build_palette_commands(), parent=mw)
        try:
            pal.show()
            pal.search_edit.setText("Защита")
            _pump(qt_app)
            matched_ids = [
                pal.command_list.item(i).data(0x0100).id
                for i in range(pal.command_list.count())
            ]
            assert "presentation_pptx" in matched_ids
            assert "defense_prep" in matched_ids
        finally:
            pal.close()
    finally:
        mw.close()
