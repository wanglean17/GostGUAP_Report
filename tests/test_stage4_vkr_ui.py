"""Offscreen UI-автотесты Этапа 4/6 (v2.0.0): мастер ВКР, прозрачные контейнеры, PromptTab и TitleStandaloneWindow."""

from __future__ import annotations

import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication, QComboBox, QTableWidget

from ui.main_window import MainWindow
from ui.theme import DARK_STYLESHEET
from ui.title_dialog import TitleStandaloneWindow


def _app() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
        app.setStyleSheet(DARK_STYLESHEET)
    return app


def test_theme_uses_targeted_transparent_container_rule() -> None:
    assert 'QWidget[transparentContainer="true"]' in DARK_STYLESHEET
    assert "QGroupBox QWidget {" not in DARK_STYLESHEET


def test_main_window_vkr_sections_and_bundle_button(tmp_path: Path) -> None:
    app = _app()
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        autosave_path=tmp_path / "autosave.gostrep",
    )
    try:
        # Проверяем все 4 типа ВКР
        for dt, expect_cons, expect_rev_default, expect_dp in (
            ("vkr_bachelor", False, False, False),
            ("vkr_master", False, True, False),
            ("vkr_spec_work", True, True, False),
            ("vkr_spec_project", True, True, True),
        ):
            win.set_doc_type(dt, auto_apply_profile=False)
            app.processEvents()
            tf = win.title_form
            assert tf.team_group.isHidden() is True
            assert tf.vkr_header_group.isHidden() is False
            assert tf.assignment_group.isHidden() is False
            assert tf.vkr_companions_group.isHidden() is False
            assert tf.vkr_consultants_group.isHidden() is (not expect_cons)
            assert tf.include_vkr_reviewer_check.isChecked() is expect_rev_default
            assert win.build_vkr_bundle_btn.isHidden() is False
            if expect_cons:
                assert tf.vkr_spec_asg_widget.isHidden() is False
                assert tf.vkr_spec_design_tech_edit.isHidden() is (not expect_dp)
                assert tf.vkr_consultants_table.rowCount() >= (3 if expect_dp else 2)
            else:
                assert tf.vkr_simple_asg_widget.isHidden() is False

            # Вложенные контейнеры имеют transparentContainer=true, а QComboBox/QTableWidget — нет
            for w in (
                tf.work_type_row_widget,
                tf.course_row_widget,
                tf._dept_spacer,
                tf.external_org_fields,
                tf.vkr_order_row_widget,
            ):
                assert w.property("transparentContainer") is True
            for cls in (QComboBox, QTableWidget):
                for ctrl in tf.findChildren(cls):
                    assert ctrl.property("transparentContainer") is not True

        # Возврат на обычный lab скрывает кнопку пакета ВКР и секции ВКР
        win.set_doc_type("lab", auto_apply_profile=False)
        app.processEvents()
        assert win.build_vkr_bundle_btn.isHidden() is True
        assert win.title_form.vkr_header_group.isHidden() is True
        assert win.title_form.vkr_companions_group.isHidden() is True
    finally:
        win.close()


def test_prompt_tab_abstract_context_button(tmp_path: Path) -> None:
    app = _app()
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        autosave_path=tmp_path / "autosave.gostrep",
    )
    try:
        win.markdown_edit.setPlainText(
            "## ВВЕДЕНИЕ\n\nЦель — автоматизация.\n\n"
            "## 1 Глава\n\nТекст.\n\n"
            "## ЗАКЛЮЧЕНИЕ\n\nЗадача решена.\n"
        )
        win.set_doc_type("vkr_bachelor", auto_apply_profile=False)
        win.prompt_tab.target_section_combo.setCurrentText("Реферат (черновик по ГОСТ 7.32)")
        app.processEvents()
        assert win.prompt_tab.pull_abstract_context_btn.isHidden() is False
        extracted = win.prompt_tab.pull_context_from_report()
        assert "Цель — автоматизация" in extracted
        assert "Задача решена" in extracted
        assert "[АВТОСТАТИСТИКА РЕФЕРАТА]" in win.prompt_tab.current_prompt()

        win.prompt_tab.target_section_combo.setCurrentText("Глава 1: Аналитическая часть")
        win.prompt_tab.refresh_preview()
        assert win.prompt_tab.pull_abstract_context_btn.isHidden() is True
    finally:
        win.close()


def test_standalone_title_dialog_shows_only_title_fields_for_vkr(tmp_path: Path) -> None:
    app = _app()
    dlg = TitleStandaloneWindow(
        presets_path=tmp_path / "presets.json",
        doc_type="vkr_spec_project",
    )
    try:
        app.processEvents()
        tf = dlg.title_form
        assert tf.vkr_header_group.isHidden() is False
        assert tf.vkr_consultants_group.isHidden() is False
        assert tf.practice_group.isHidden() is False
        # Поля задания, приказа, отзыва и рецензии скрыты в автономном титульнике!
        assert tf.vkr_order_row_widget.isHidden() is True
        assert tf.assignment_group.isHidden() is True
        assert tf.vkr_companions_group.isHidden() is True
    finally:
        dlg.close()
