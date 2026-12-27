"""Тесты автосохранения, Crash Recovery, недавних проектов (A1) и тем оформления (A2)."""

from __future__ import annotations

import ast
import json
import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PySide6.QtWidgets import QApplication, QMessageBox

from core.models import ProjectDraft
from core.paths import get_asset_path
from core.project_io import save_project_bundle
from core.session_store import (
    AutosaveManager,
    add_recent_project,
    clear_recent_projects,
    load_recent_projects,
    load_ui_settings,
    save_ui_settings,
)
from ui.main_window import MainWindow
from ui.theme import (
    apply_dark_theme,
    apply_light_theme,
    build_stylesheet,
    get_current_theme,
    theme_colors,
)


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def test_core_modules_have_no_pyside6_imports() -> None:
    for rel in ("core/security.py", "core/session_store.py"):
        tree = ast.parse(Path(rel).read_text(encoding="utf-8"), filename=rel)
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    assert not alias.name.startswith(("PySide", "PyQt")), alias.name
            elif isinstance(node, ast.ImportFrom) and node.module:
                assert not node.module.startswith(("PySide", "PyQt")), node.module


# ===========================================================================
# A1: AutosaveManager, Crash Recovery и недавние проекты
# ===========================================================================


def test_autosave_manager_lifecycle_and_legacy_fallback(tmp_path: Path) -> None:
    autosave_dir = tmp_path / "autosave"
    legacy_file = tmp_path / "autosave_recovery.gostrep"
    mgr = AutosaveManager(autosave_dir=autosave_dir, legacy_path=legacy_file)

    assert mgr.find_recovery_candidate() is None

    # Одноразовое обнаружение устаревшего autosave_recovery.gostrep
    save_project_bundle(ProjectDraft(markdown="# Legacy"), legacy_file)
    legacy_cand = mgr.find_recovery_candidate()
    assert legacy_cand is not None
    assert legacy_cand.is_legacy is True
    assert legacy_cand.draft_path == legacy_file

    # Штатное закрытие подчищает и legacy-хвост
    mgr.mark_session_closed()
    assert mgr.find_recovery_candidate() is None
    assert not legacy_file.is_file()

    # Аварийный сценарий: draft.gostrep + session.json остаются после краша
    mgr.mark_session_started()
    save_project_bundle(ProjectDraft(markdown="# Autosaved"), mgr.draft_path)
    mgr.record_autosave(source_project_path=tmp_path / "lab1.gostrep")

    cand = mgr.find_recovery_candidate()
    assert cand is not None
    assert cand.is_legacy is False
    assert cand.source_project_path == str(tmp_path / "lab1.gostrep")
    assert cand.saved_at

    # Очистка при ручном сохранении удаляет draft, не оставляя кандидата
    mgr.clear_autosave()
    assert mgr.find_recovery_candidate() is None


def test_recent_projects_dedup_limit_prune_and_clear(tmp_path: Path) -> None:
    store = tmp_path / "recent_projects.json"
    created: list[Path] = []
    for i in range(12):
        p = tmp_path / f"proj_{i}.gostrep"
        p.write_bytes(b"zip")
        created.append(p)
        add_recent_project(p, store, max_items=10)

    loaded = load_recent_projects(store)
    assert len(loaded) == 10
    assert loaded[0] == str(created[-1].resolve())

    # Повторное открытие старого поднимает его наверх без дубликатов
    add_recent_project(created[5], store, max_items=10)
    loaded2 = load_recent_projects(store)
    assert loaded2[0] == str(created[5].resolve())
    assert len(set(loaded2)) == 10

    # Удаляем один файл — автоматическая очистка несуществующего пути
    created[5].unlink()
    loaded3 = load_recent_projects(store, prune_missing=True)
    assert str(created[5].resolve()) not in loaded3
    assert len(loaded3) == 9

    clear_recent_projects(store)
    assert load_recent_projects(store) == []


def test_main_window_recent_menu_and_autosave_clear_on_save(
    qapp: QApplication, tmp_path: Path
) -> None:
    autosave_file = tmp_path / "autosave" / "draft.gostrep"
    recent_file = tmp_path / "recent.json"
    settings_file = tmp_path / "ui_settings.json"

    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        autosave_path=autosave_file,
        recent_projects_path=recent_file,
        ui_settings_path=settings_file,
        enable_autosave_recovery_prompt=False,
    )
    try:
        win.markdown_edit.setPlainText("## 1 Цель\n\nТекст для автосохранения.")
        win.set_dirty(True)
        assert win.run_autosave() is True
        assert autosave_file.is_file()

        saved_proj = tmp_path / "lab_saved.gostrep"
        win.save_project_to(saved_proj)
        assert not autosave_file.is_file()

        win._rebuild_recent_menu()
        recent_texts = [a.text() for a in win.recent_menu.actions() if a.text()]
        assert saved_proj.name in recent_texts
        assert "Очистить список" in recent_texts

        win._clear_recent_projects()
        assert load_recent_projects(recent_file) == []
    finally:
        win.close()


def test_main_window_recovery_prompt_delete_choice(
    qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    autosave_file = tmp_path / "autosave" / "draft.gostrep"
    autosave_file.parent.mkdir(parents=True, exist_ok=True)
    save_project_bundle(ProjectDraft(markdown="# Recovered"), autosave_file)

    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        autosave_path=autosave_file,
        recent_projects_path=tmp_path / "recent.json",
        ui_settings_path=tmp_path / "ui_settings.json",
        enable_autosave_recovery_prompt=True,
    )
    try:
        monkeypatch.setattr(QMessageBox, "exec", lambda self: 0)
        monkeypatch.setattr(
            QMessageBox,
            "clickedButton",
            lambda self: next(b for b in self.buttons() if "удалить" in b.text().lower()),
        )
        assert win.maybe_prompt_autosave_recovery() is False
        assert not autosave_file.is_file()
    finally:
        win.close()


# ===========================================================================
# A2: Тёмная / Светлая тема поверх Fusion, SVG-иконки и сохранение ui_settings
# ===========================================================================


def test_ui_settings_persistence_and_fallback(tmp_path: Path) -> None:
    settings_path = tmp_path / "ui_settings.json"
    assert load_ui_settings(settings_path) == {
        "theme": "dark",
        "live_preview_enabled": False,
        "spellcheck_enabled": True,
    }

    save_ui_settings({"theme": "light"}, settings_path)
    assert json.loads(settings_path.read_text(encoding="utf-8")) == {
        "theme": "light",
        "live_preview_enabled": False,
        "spellcheck_enabled": True,
    }
    assert load_ui_settings(settings_path)["theme"] == "light"

    # Слияние настроек: изменение превью не затирает тему
    save_ui_settings({"live_preview_enabled": True}, settings_path)
    loaded = load_ui_settings(settings_path)
    assert loaded == {
        "theme": "light",
        "live_preview_enabled": True,
        "spellcheck_enabled": True,
    }

    # Битый JSON или неизвестное значение безопасно откатываются на dark
    settings_path.write_text('{"theme": "neon"}', encoding="utf-8")
    assert load_ui_settings(settings_path)["theme"] == "dark"
    settings_path.write_text("{broken", encoding="utf-8")
    assert load_ui_settings(settings_path)["theme"] == "dark"


def test_light_theme_icons_and_fusion_switching(qapp: QApplication, tmp_path: Path) -> None:
    for icon_name in ("chevron_down_light.svg", "chevron_up_light.svg", "check_light.svg"):
        assert get_asset_path("icons", icon_name).is_file()

    dark_qss = build_stylesheet("dark")
    light_qss = build_stylesheet("light")
    assert "chevron_down.svg" in dark_qss
    assert "chevron_down_light.svg" in light_qss
    assert "check_light.svg" in light_qss
    assert "QHeaderView::section" in light_qss
    assert "QTableWidget" in light_qss
    assert "QComboBox" in light_qss
    assert "QSpinBox" in light_qss
    assert "QDoubleSpinBox" in light_qss
    assert "QCheckBox" in light_qss
    assert "QTabWidget::pane" in light_qss
    assert "QScrollArea" in light_qss
    assert "QSplitter::handle" in light_qss

    settings_file = tmp_path / "ui_settings.json"
    apply_dark_theme(qapp)
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        autosave_path=tmp_path / "autosave" / "draft.gostrep",
        recent_projects_path=tmp_path / "recent.json",
        ui_settings_path=settings_file,
    )
    try:
        assert win.action_theme_dark.isChecked() is True
        assert win.action_theme_light.isChecked() is False

        # Мгновенное переключение на светлую тему и сохранение в ui_settings.json
        style_calls: list[str] = []
        orig_set_style = qapp.setStyle

        def tracked_set_style(style_name):  # noqa: ANN001
            style_calls.append(str(style_name))
            return orig_set_style(style_name)

        qapp.setStyle = tracked_set_style  # type: ignore[method-assign]
        try:
            win.set_ui_theme("light")
        finally:
            qapp.setStyle = orig_set_style  # type: ignore[method-assign]

        assert style_calls == ["Fusion"]
        assert get_current_theme() == "light"
        assert win.action_theme_light.isChecked() is True
        assert win.action_theme_dark.isChecked() is False
        assert load_ui_settings(settings_file)["theme"] == "light"
        assert theme_colors("light")["bg_window"] == "#F4F6FA"

        # Проверка вёрстки на компактных разрешениях (регрессии v2.0.3)
        for w, h in ((1024, 700), (1366, 768)):
            win.resize(w, h)
            qapp.processEvents()
            assert win.width() >= 940
            assert win.height() >= 620

        # Обратное переключение на тёмную тему
        apply_light_theme(qapp)
        win.set_ui_theme("dark")
        assert get_current_theme() == "dark"
        assert load_ui_settings(settings_file)["theme"] == "dark"
    finally:
        win.close()
        apply_dark_theme(qapp)


def test_live_theme_switch_recolors_validation_issues_list(
    qapp: QApplication, tmp_path: Path
) -> None:
    """Регрессия QA-2: живое переключение темы перекрашивает issues_list без залипания."""
    apply_dark_theme(qapp)
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        autosave_path=tmp_path / "autosave" / "draft.gostrep",
        recent_projects_path=tmp_path / "recent.json",
        ui_settings_path=tmp_path / "ui_settings.json",
    )
    try:
        win.markdown_edit.setPlainText(
            "# 1 Введение\n\nТекст с битой ссылкой на рисунок 9.\n\n"
            "[ВСТАВИТЬ СКРИНШОТ: Пустой слот]\n"
        )
        win.tabs.setCurrentIndex(3)
        qapp.processEvents()
        assert win.issues_list.count() >= 2

        dark_expected = {
            theme_colors("dark")["text_error"].lower(),
            theme_colors("dark")["text_warning"].lower(),
        }
        dark_actual = {
            win.issues_list.item(i).foreground().color().name().lower()
            for i in range(win.issues_list.count())
        }
        assert dark_actual.issubset(dark_expected)

        # Переключаем тему на светлую — цвета элементов обязаны обновиться на контрастные
        win.set_ui_theme("light", persist=False)
        qapp.processEvents()
        light_expected = {
            theme_colors("light")["text_error"].lower(),
            theme_colors("light")["text_warning"].lower(),
        }
        light_actual = {
            win.issues_list.item(i).foreground().color().name().lower()
            for i in range(win.issues_list.count())
        }
        assert light_actual.issubset(light_expected)
        assert light_actual.isdisjoint(dark_expected)

        # Обратное переключение на тёмную — снова цвета тёмной темы
        win.set_ui_theme("dark", persist=False)
        qapp.processEvents()
        dark_after = {
            win.issues_list.item(i).foreground().color().name().lower()
            for i in range(win.issues_list.count())
        }
        assert dark_after.issubset(dark_expected)
    finally:
        win.close()
        apply_dark_theme(qapp)


def test_live_theme_switch_preserves_cheatsheet_count_badge_status(
    qapp: QApplication, tmp_path: Path
) -> None:
    """Регрессия QA-2: refresh_theme в Шпаргалке ГОСТ сохраняет статус счётчика ok/warning."""
    apply_dark_theme(qapp)
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        autosave_path=tmp_path / "autosave" / "draft.gostrep",
        recent_projects_path=tmp_path / "recent.json",
        ui_settings_path=tmp_path / "ui_settings.json",
    )
    cheat = None
    try:
        cheat = win.open_gost_cheatsheet_dialog()
        qapp.processEvents()
        assert cheat.count_badge.property("badge") == "ok"

        win.set_ui_theme("light", persist=False)
        qapp.processEvents()
        assert cheat.count_badge.property("badge") == "ok"

        cheat.search_edit.setText("несуществующий_запрос_xyz_12345")
        qapp.processEvents()
        assert cheat.count_badge.property("badge") == "warning"

        win.set_ui_theme("dark", persist=False)
        qapp.processEvents()
        assert cheat.count_badge.property("badge") == "warning"
    finally:
        if cheat is not None:
            cheat.close()
        win.close()
        apply_dark_theme(qapp)
