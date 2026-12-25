"""Тесты этапа 2.1-2 (B4): синхронизация с папкой проекта и дерево каталогов."""

from __future__ import annotations

import ast
import json
from pathlib import Path

import pytest
from PySide6.QtWidgets import QApplication

from core.models import ProjectDraft
from core.parser import parse_markdown
from core.project_io import load_project_bundle, save_project_bundle
from core.project_sync import (
    build_directory_tree,
    format_directory_tree_listing,
    make_portable_source_path,
    safe_resolve_under_root,
    sync_project_code_slots,
)
from ui.assets_panel import AssetsPanel
from ui.theme import apply_dark_theme, apply_light_theme
from ui.tree_dialog import DirectoryTreeDialog


def test_new_core_modules_have_no_pyside6_imports() -> None:
    for rel in ("core/cross_refs.py", "core/project_sync.py"):
        tree = ast.parse(Path(rel).read_text(encoding="utf-8"), filename=rel)
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    assert not alias.name.startswith(("PySide", "PyQt")), alias.name
            elif isinstance(node, ast.ImportFrom) and node.module:
                assert not node.module.startswith(("PySide", "PyQt")), node.module


def test_project_draft_source_project_dir_roundtrip_and_missing_folder(tmp_path: Path) -> None:
    missing_dir = str(tmp_path / "does_not_exist_on_this_pc")
    draft = ProjectDraft(markdown="## 1 Цель\n\nТекст.", source_project_dir=missing_dir)
    bundle = tmp_path / "proj.gostrep"
    save_project_bundle(draft, bundle)

    loaded = load_project_bundle(bundle)
    assert loaded.draft.source_project_dir == missing_dir

    # Старый проект без source_project_dir загружается с ""
    legacy = tmp_path / "legacy.gostrep"
    legacy.write_text(json.dumps({"version": 1, "markdown": "## 1 Цель"}), encoding="utf-8")
    loaded_legacy = load_project_bundle(legacy)
    assert loaded_legacy.draft.source_project_dir == ""


def test_safe_resolve_blocks_path_traversal(tmp_path: Path) -> None:
    root = tmp_path / "repo"
    root.mkdir()
    secret = tmp_path / "secret.py"
    secret.write_text("SECRET = 1\n", encoding="utf-8")
    ok_file = root / "src" / "main.py"
    ok_file.parent.mkdir()
    ok_file.write_text("x = 1\n", encoding="utf-8")

    assert safe_resolve_under_root(root, "../secret.py") is None
    assert safe_resolve_under_root(root, "src/main.py") == ok_file.resolve()
    assert make_portable_source_path(ok_file, root) == "src/main.py"


def test_sync_project_code_slots_autobind_update_missing_and_slice_warning(tmp_path: Path) -> None:
    repo = tmp_path / "repo"
    (repo / "src").mkdir(parents=True)
    app_py = repo / "src" / "app.py"
    app_py.write_text("\n".join(f"line_{i} = {i}" for i in range(1, 21)) + "\n", encoding="utf-8")

    helper_py = repo / "utils" / "helper.py"
    helper_py.parent.mkdir(parents=True)
    helper_py.write_text("def h():\n    return 1\n", encoding="utf-8")

    md = """\
## 1 Код

[ВСТАВИТЬ ТЕКСТ ФАЙЛА src/app.py:1-15]
Листинг – Главный файл

[ВСТАВИТЬ ТЕКСТ ФАЙЛА helper.py]
Листинг – Помощник

[ВСТАВИТЬ ТЕКСТ ФАЙЛА missing.py]
Листинг – Отсутствующий
"""
    doc = parse_markdown(md).document
    hashes: dict[str, str] = {}

    assets1, sources1, sum1 = sync_project_code_slots(doc, repo, {}, {}, file_hashes=hashes)
    assert sum1.auto_bound == 2
    assert sum1.missing == 1
    assert not sum1.slice_warnings

    # Переносимые относительные пути в asset_sources
    all_srcs = [s for vals in sources1.values() for s in vals]
    assert "src/app.py" in all_srcs
    assert "utils/helper.py" in all_srcs

    # Повторный вызов без правок -> unchanged == 2
    assets2, sources2, sum2 = sync_project_code_slots(doc, repo, assets1, sources1, file_hashes=hashes)
    assert sum2.unchanged == 2
    assert sum2.updated == 0

    # Укорачиваем app.py до 5 строк -> updated == 1 и предупреждение по срезу :1-15
    app_py.write_text("a = 1\nb = 2\nc = 3\nd = 4\ne = 5\n", encoding="utf-8")
    _assets3, _sources3, sum3 = sync_project_code_slots(doc, repo, assets2, sources2, file_hashes=hashes)
    assert sum3.updated == 1
    assert len(sum3.slice_warnings) == 1
    assert "src/app.py" in sum3.slice_warnings[0]


def test_build_directory_tree_gitignore_unicode_ascii_and_limits(tmp_path: Path) -> None:
    repo = tmp_path / "myproj"
    (repo / ".git").mkdir(parents=True)
    (repo / ".venv").mkdir()
    (repo / "__pycache__").mkdir()
    (repo / "src" / "sub").mkdir(parents=True)
    (repo / "src" / "main.py").write_text("", encoding="utf-8")
    (repo / "src" / "temp.log").write_text("", encoding="utf-8")
    (repo / "src" / "sub" / "deep.py").write_text("", encoding="utf-8")
    (repo / "README.md").write_text("", encoding="utf-8")
    (repo / ".gitignore").write_text("*.log\n# comment\n", encoding="utf-8")

    tree_uni = build_directory_tree(repo, max_depth=2, use_gitignore=True, ascii_mode=False)
    assert "myproj/" in tree_uni
    assert "├── src/" in tree_uni
    assert "└── README.md" in tree_uni
    assert "main.py" in tree_uni
    assert ".git/" not in tree_uni
    assert ".venv" not in tree_uni
    assert "__pycache__" not in tree_uni
    assert "temp.log" not in tree_uni
    assert "deep.py" not in tree_uni  # depth=2 скрывает уровень 3

    tree_ascii = build_directory_tree(repo, max_depth=3, use_gitignore=True, ascii_mode=True)
    assert "|-- src/" in tree_ascii
    assert "\\-- README.md" in tree_ascii
    assert "deep.py" in tree_ascii

    # Лимит строк
    big = tmp_path / "big"
    big.mkdir()
    for i in range(15):
        (big / f"f_{i:02d}.txt").write_text("", encoding="utf-8")
    trunc = build_directory_tree(big, max_lines=5)
    assert "остальное скрыто" in trunc

    listing = format_directory_tree_listing(tree_uni, caption="Дерево проекта")
    assert listing.startswith("Листинг – Дерево проекта\n\n```text\n")


def test_assets_panel_sync_and_tree_dialog_both_themes(tmp_path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    repo = tmp_path / "repo"
    repo.mkdir()
    (repo / "main.py").write_text("print(1)\n", encoding="utf-8")
    doc = parse_markdown("## 1 Код\n\n[ВСТАВИТЬ ТЕКСТ ФАЙЛА main.py]\nЛистинг – Главный\n").document

    for apply_theme_fn in (apply_dark_theme, apply_light_theme):
        apply_theme_fn(app)
        panel = AssetsPanel(imported_dir=tmp_path / "tbl", pasted_images_dir=tmp_path / "img")
        panel.resize(1000, 620)
        panel.show()
        panel.set_document(doc)
        panel.set_source_project_dir(str(repo))
        summary = panel.sync_with_project(prompt_if_missing=False)
        assert summary is not None
        assert summary.auto_bound == 1
        assert panel.sync_summary_label.isVisible() is True
        assert panel.scroll_area.horizontalScrollBar().maximum() == 0
        panel.close()

        dlg = DirectoryTreeDialog(repo)
        dlg.resize(760, 540)
        dlg.show()
        app.processEvents()
        assert "main.py" in dlg.preview_edit.toPlainText()
        assert "Листинг – Структура каталогов проекта" in dlg.result_markdown()
        dlg.close()

    apply_dark_theme(app)
