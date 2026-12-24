"""Offscreen UI-тесты Этапа 3/6 v2.0.0: переключатель doc_type, TitleFormWidget, PromptTab, TitleStandaloneWindow."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtWidgets import QApplication, QScrollArea
import pytest

from core.models import TitleData
from ui.main_window import MainWindow
from ui.title_dialog import TitleStandaloneWindow


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def _make_window(tmp_path: Path) -> MainWindow:
    return MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        pasted_images_dir=tmp_path / "images",
        autosave_path=tmp_path / "autosave.gostrep",
    )


def test_doc_type_switching_and_profile_recommendation(qapp: QApplication, tmp_path: Path) -> None:
    win = _make_window(tmp_path)
    try:
        assert win.doc_type() == "lab"
        assert win.options_widget.active_profile_id() == "guap_lab_12"
        assert win.profile_hint_bar.isHidden()

        # Без ручных overrides профиль переключается автоматически
        win.set_doc_type("coursework")
        assert win.doc_type() == "coursework"
        assert win.options_widget.active_profile_id() == "guap_gost_14"
        assert win.profile_hint_bar.isHidden()

        # Динамическая видимость секций в TitleFormWidget
        tf = win.title_form
        assert not tf.team_group.isHidden()
        assert not tf.assignment_group.isHidden()
        assert tf.practice_group.isHidden()
        assert tf.external_org_group.isHidden()

        # Переключаем на практику
        win.set_doc_type("internship")
        assert tf.team_group.isHidden()
        assert not tf.practice_group.isHidden()
        assert not tf.assignment_group.isHidden()
        assert not tf.external_org_group.isHidden()

        # Переключаем обратно на лабораторную с ручным выбором профиля -> должна показаться кнопка-подсказка
        win._on_profile_manually_selected()
        win.set_doc_type("lab")
        assert win.options_widget.active_profile_id() == "guap_gost_14"
        assert not win.profile_hint_bar.isHidden()
        win._apply_recommended_profile()
        assert win.options_widget.active_profile_id() == "guap_lab_12"
        assert win.profile_hint_bar.isHidden()
    finally:
        win.close()


def test_insert_skeleton_button_empty_editor(qapp: QApplication, tmp_path: Path) -> None:
    win = _make_window(tmp_path)
    try:
        win.set_doc_type("coursework")
        win.markdown_edit.clear()
        ok = win.insert_doc_type_skeleton(interactive=False)
        assert ok is True
        text = win.markdown_edit.toPlainText()
        assert "## РЕФЕРАТ" in text
        assert "## ВВЕДЕНИЕ" in text
        assert "## ЗАКЛЮЧЕНИЕ" in text
        assert "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ" in text
    finally:
        win.close()


def test_prompt_tab_two_modes_and_append(qapp: QApplication, tmp_path: Path) -> None:
    win = _make_window(tmp_path)
    try:
        pt = win.prompt_tab
        # По умолчанию express
        assert pt.project_submode_combo.isHidden()
        assert "лабораторной работе" in pt.current_prompt()

        # Control work -> чекбокс скриншотов/кода показан и выключен по умолчанию
        win.set_doc_type("control_work")
        assert not pt.include_code_screenshots_check.isHidden()
        assert not pt.include_code_screenshots_check.isChecked()
        assert "НЕ добавляй искусственные слоты скриншотов" in pt.current_prompt()

        # Coursework -> project mode + подрежимы chapter / ide_agent
        win.set_doc_type("coursework")
        assert not pt.project_submode_combo.isHidden()
        assert not pt.target_section_combo.isHidden()
        assert not pt.append_to_editor_check.isHidden()

        idx_ide = pt.project_submode_combo.findData("ide_agent")
        pt.project_submode_combo.setCurrentIndex(idx_ide)
        assert "IDE-агент" in pt.current_prompt()

        # Проверка добавления в конец редактора
        win.markdown_edit.setPlainText("## ВВЕДЕНИЕ\n\nПервый раздел.")
        win._on_ai_draft_append_requested("## 1 Глава\n\nВторой раздел.", [])
        full_md = win.markdown_edit.toPlainText()
        assert "## ВВЕДЕНИЕ" in full_md
        assert "## 1 Глава" in full_md

        # Левая колонка PromptTab обёрнута в QScrollArea
        assert isinstance(pt.left_scroll, QScrollArea)
        assert pt.left_scroll.widgetResizable() is True
        assert pt.project_context_edit.minimumHeight() >= 70
        assert pt.requirements_edit.minimumHeight() >= 100
    finally:
        win.close()


def test_lab_practice_work_sync_and_ui_fixes(qapp: QApplication, tmp_path: Path) -> None:
    win = _make_window(tmp_path)
    try:
        tf = win.title_form
        pt = win.prompt_tab

        # Дублирующие комбобоксы ЛАБОРАТОРНОЙ / ПРАКТИЧЕСКОЙ скрыты визуально
        assert tf.work_type_combo.isHidden()
        assert pt.work_type_combo.isHidden()

        # Переключение в шапке lab -> practice_work синхронизирует TitleFormWidget и PromptTab
        win.set_doc_type("practice_work")
        assert tf.work_type_combo.currentText() == "ПРАКТИЧЕСКОЙ"
        assert pt.work_type_combo.currentText() == "ПРАКТИЧЕСКОЙ"
        assert "практической работе" in pt.current_prompt().lower()

        # Обратная синхронизация: изменение скрытого комбобокса (как в старых тестах) -> doc_type
        tf.work_type_combo.setCurrentText("ЛАБОРАТОРНОЙ")
        assert win.doc_type() == "lab"
        assert pt.work_type_combo.currentText() == "ЛАБОРАТОРНОЙ"
        assert "лабораторной работе" in pt.current_prompt().lower()

        # Смена doc_type очищает устаревший статус сборки на вкладке 4
        win.build_result_label.setText("Готово: old_report.docx")
        win.build_result_label.setVisible(True)
        win.set_doc_type("internship")
        assert win.build_result_label.text() == ""
        assert win.build_result_label.isHidden()

        # Таблица календарного плана имеет нормальную минимальную высоту и скрытую нумерацию строк
        assert tf.calendar_table.minimumHeight() >= 185
        assert tf.calendar_table.verticalHeader().isHidden()

        # Новые поля отзыва профильной организации сохраняются и восстанавливаются
        tf.has_external_org_check.setChecked(True)
        tf.external_org_work_quality_edit.setText("добросовестно и в срок")
        tf.external_org_personal_qualities_edit.setText("ответственным работником")
        meta = tf.get_extra_meta()
        assert meta["external_org_work_quality"] == "добросовестно и в срок"
        assert meta["external_org_personal_qualities"] == "ответственным работником"
        tf.external_org_work_quality_edit.clear()
        tf.external_org_personal_qualities_edit.clear()
        tf.set_extra_meta(meta)
        assert tf.external_org_work_quality_edit.text() == "добросовестно и в срок"
        assert tf.external_org_personal_qualities_edit.text() == "ответственным работником"
    finally:
        win.close()


@pytest.mark.parametrize(
    "doc_type",
    ["lab", "practice_work", "coursework", "internship", "control_work", "essay"],
)
def test_standalone_title_dialog_all_types(
    qapp: QApplication, tmp_path: Path, doc_type: str
) -> None:
    dlg = TitleStandaloneWindow(
        initial_title=TitleData(
            work_title="Тестовая работа",
            course_name="Информатика",
            teacher_name="И. И. Иванов",
            student_group="4517",
            student_name="Е. В. Авдошин",
            year="2026",
        ),
        presets_path=tmp_path / "presets.json",
        doc_type=doc_type,
    )
    try:
        out_path = tmp_path / f"title_{doc_type}.docx"
        saved = dlg.export_to(out_path)
        assert saved.is_file()
        assert saved.stat().st_size > 1000
    finally:
        dlg.close()


def test_stage3_polish_ui_layouts_and_filenames(qapp: QApplication, tmp_path: Path) -> None:
    win = _make_window(tmp_path)
    try:
        win.resize(940, 620)
        win.show()
        qapp.processEvents()

        # 1. Верхняя панель: doc_type_combo вмещает названия ВКР без пересечения с кнопками
        assert 280 <= win.doc_type_combo.width() <= 350
        if qapp.platformName() != "offscreen":
            assert win.doc_type_combo.geometry().right() < win.validation_badge.geometry().left()
        assert not win.doc_type_combo.geometry().intersects(win.new_project_btn.geometry())
        for btn in (
            win.new_project_btn,
            win.open_project_btn,
            win.save_project_btn,
            win.standalone_title_btn,
            win.pdf_extractor_btn,
        ):
            assert btn.geometry().right() <= win.width()

        # 2. PromptTab в проектном режиме: нет горизонтального переполнения внутри QScrollArea
        for dt in ("coursework", "internship"):
            win.set_doc_type(dt)
            win.tabs.setCurrentIndex(4)
            qapp.processEvents()
            pt = win.prompt_tab
            vp_w = pt.left_scroll.viewport().width()
            assert pt.left_panel.width() <= vp_w
            assert pt.left_scroll.horizontalScrollBar().maximum() == 0

        # 3. TitleFormWidget: компактная кафедра и плейсхолдер оценки в отзыве
        win.set_doc_type("internship")
        win.tabs.setCurrentIndex(0)
        qapp.processEvents()
        tf = win.title_form
        assert tf.department_mode_combo.width() <= 180
        assert tf.department_edit.width() <= 90
        assert tf.review_grade_combo.lineEdit() is not None
        assert "отлично" in tf.review_grade_combo.lineEdit().placeholderText()

        # 4. Имя выходного .docx учитывает doc_type
        tf.student_group_edit.setText("4517")
        tf.work_number_edit.setText("2")
        win.set_doc_type("coursework")
        assert win._suggested_docx_name() == "Курсовая_работа_4517.docx"
        win.set_doc_type("internship")
        assert win._suggested_docx_name() == "Отчет_Практика_4517.docx"
        win.set_doc_type("essay")
        assert win._suggested_docx_name() == "Реферат_4517.docx"
    finally:
        win.close()
