"""Offscreen GUI-тесты ProfileEditorDialog и переключения профилей в MainWindow."""

from __future__ import annotations

import os
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication

from core.profiles import ProfileManager
from ui.main_window import MainWindow
from ui.profile_editor_dialog import ProfileEditorDialog


@pytest.fixture(scope="module")
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def test_profile_editor_dialog_crud_and_import_export(qapp, tmp_path: Path) -> None:
    mgr = ProfileManager(user_dir=tmp_path / "profiles")
    dlg = ProfileEditorDialog(mgr, initial_profile_id="guap_lab_12")
    changed_count = 0

    def _on_changed() -> None:
        nonlocal changed_count
        changed_count += 1

    dlg.profiles_changed.connect(_on_changed)

    # Встроенный профиль — read-only
    assert dlg.selected_profile_id() == "guap_lab_12"
    assert dlg.delete_btn.isEnabled() is False
    assert dlg.save_btn.isEnabled() is False
    assert dlg.name_edit.isEnabled() is False
    assert dlg.banner_clone_btn.isHidden() is False

    # Клонирование -> редактируемый пользовательский профиль
    cloned = dlg.clone_current_profile()
    assert cloned is not None
    assert dlg.selected_profile_id() == cloned.id
    assert dlg.delete_btn.isEnabled() is True
    assert dlg.save_btn.isEnabled() is True
    assert dlg.name_edit.isEnabled() is True
    assert changed_count == 1

    # Редактирование и сохранение
    dlg.name_edit.setText("Мой профиль ИТ")
    dlg.references_title_combo.setCurrentText("СПИСОК ЛИТЕРАТУРЫ")
    assert dlg.save_current_profile() is True
    assert mgr.get(cloned.id).name == "Мой профиль ИТ"
    assert mgr.get(cloned.id).references_title == "СПИСОК ЛИТЕРАТУРЫ"
    assert changed_count == 2

    # Экспорт и импорт
    export_file = tmp_path / "my_export.json"
    assert dlg.export_profile_to_path(export_file) is True
    imported = dlg.import_profile_from_path(export_file)
    assert imported is not None
    assert imported.name == "Мой профиль ИТ"
    assert imported.id != cloned.id

    # Удаление
    assert dlg.delete_current_profile() is True
    assert mgr.get(imported.id) is None

    # Битый JSON не должен падать или открывать модальный диалог в прямом методе
    broken = tmp_path / "broken.json"
    broken.write_text("{bad", encoding="utf-8")
    assert dlg.import_profile_from_path(broken) is None
    assert "Ошибка импорта" in dlg.status_label.text()

    dlg.close()


def test_main_window_profile_switching_overrides_and_prompt_sync(qapp, tmp_path: Path) -> None:
    mgr = ProfileManager(user_dir=tmp_path / "profiles")
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        autosave_path=tmp_path / "autosave.gostrep",
        profile_manager=mgr,
    )
    try:
        # Меню «Инструменты» содержит пункт редактора профилей
        action_texts = [a.text() for a in win.tools_menu.actions()]
        assert "Редактор профилей оформления..." in action_texts

        # Переключаем на guap_humanities_14
        idx = win.options_widget.profile_combo.findData("guap_humanities_14")
        assert idx >= 0
        win.options_widget.profile_combo.setCurrentIndex(idx)

        opts = win.get_report_options()
        assert opts.profile_id == "guap_humanities_14"
        assert opts.body_font_size == 14
        assert opts.numbering_mode == "by_section"
        assert opts.references_title == "БИБЛИОГРАФИЧЕСКИЙ СПИСОК"
        assert opts.profile_overrides == {}
        assert win.is_dirty() is True
        assert win.options_widget.reset_overrides_btn.isHidden() is True

        # Промт синхронизирован
        prompt_text = win.prompt_tab.preview_edit.toPlainText()
        assert "Таблица 1.1" in prompt_text
        assert "БИБЛИОГРАФИЧЕСКИЙ СПИСОК" not in prompt_text  # include_refs пока False
        win.include_references_check.setChecked(True)
        win.prompt_tab.sync_btn.click()
        assert "БИБЛИОГРАФИЧЕСКИЙ СПИСОК" in win.prompt_tab.preview_edit.toPlainText()

        # Локальное переопределение опции показывает индикатор и кнопку сброса
        idx_12 = win.body_font_size_combo.findData(12)
        win.body_font_size_combo.setCurrentIndex(idx_12)
        assert win.get_report_options().profile_overrides.get("body_font_size") == 12
        assert win.options_widget.reset_overrides_btn.isHidden() is False
        assert "Переопределено: 1" in win.options_widget.overrides_badge.text()

        # Сброс возвращает значения профиля
        win.options_widget.reset_to_active_profile()
        assert win.get_report_options().body_font_size == 14
        assert win.get_report_options().profile_overrides == {}
        assert win.options_widget.reset_overrides_btn.isHidden() is True

        # to_project_draft сохраняет profile_id и doc_type
        draft = win.to_project_draft()
        assert draft.profile_id == "guap_humanities_14"
        assert draft.doc_type == "lab"
    finally:
        win._autosave_timer.stop()
        win.close()
