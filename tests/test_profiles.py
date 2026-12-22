"""Тесты движка JSON-профилей оформления (core/profiles.py) и схемы .gostrep v2.0.0."""

from __future__ import annotations

import ast
import json
from pathlib import Path
import zipfile

import pytest

from core.models import ProjectDraft, ReportOptions, TitleData
from core.profiles import (
    DEFAULT_PROFILE_ID,
    ProfileError,
    ProfileManager,
    StyleProfile,
)
from core.project_io import (
    MANIFEST_NAME,
    PROJECT_JSON_NAME,
    load_project_bundle,
    save_project_bundle,
)


def test_builtin_profiles_loaded_correctly(tmp_path: Path) -> None:
    mgr = ProfileManager(user_dir=tmp_path / "user_profiles")
    profiles = mgr.list_profiles()
    ids = [p.id for p in profiles]
    assert ids[:3] == ["guap_lab_12", "guap_gost_14", "guap_humanities_14"]
    assert all(p.builtin for p in profiles[:3])
    assert mgr.load_errors == []

    lab = mgr.get("guap_lab_12")
    assert lab is not None
    assert lab.body_font_size == 12
    assert lab.table_caption_align == "right"
    assert lab.em_dash_mode == "en_dash"
    assert lab.caption_dash == "–"
    assert lab.section_page_breaks is False
    assert lab.numbering_mode == "continuous"
    assert lab.conclusion_title == "Выводы"
    assert lab.references_title == "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
    assert lab.use_guap_styles is True

    gost = mgr.get("guap_gost_14")
    assert gost is not None
    assert gost.body_font_size == 14
    assert gost.em_dash_mode == "em_dash"
    assert gost.caption_dash == "—"
    assert gost.table_caption_align == "left"
    assert gost.section_page_breaks is True
    assert gost.conclusion_title == "ЗАКЛЮЧЕНИЕ"

    hum = mgr.get("guap_humanities_14")
    assert hum is not None
    assert hum.body_font_size == 14
    assert hum.numbering_mode == "by_section"
    assert hum.table_caption_align == "left"
    assert hum.section_page_breaks is True
    assert hum.conclusion_title == "ЗАКЛЮЧЕНИЕ"
    assert hum.references_title == "БИБЛИОГРАФИЧЕСКИЙ СПИСОК"


def test_clone_save_delete_and_builtin_protection(tmp_path: Path) -> None:
    user_dir = tmp_path / "profiles"
    mgr = ProfileManager(user_dir=user_dir)

    with pytest.raises(ProfileError):
        mgr.delete_profile("guap_lab_12")

    builtin = mgr.get("guap_lab_12")
    assert builtin is not None
    with pytest.raises(ProfileError):
        mgr.save_profile(builtin)

    cloned = mgr.clone_profile("guap_lab_12", new_id="my_dept_profile", new_name="Кафедра 41")
    assert cloned.builtin is False
    assert cloned.id == "my_dept_profile"
    assert (user_dir / "my_dept_profile.json").is_file()

    cloned.body_font_size = 14
    cloned.references_title = "СПИСОК ЛИТЕРАТУРЫ"
    mgr.save_profile(cloned)

    mgr2 = ProfileManager(user_dir=user_dir)
    reloaded = mgr2.get("my_dept_profile")
    assert reloaded is not None
    assert reloaded.body_font_size == 14
    assert reloaded.references_title == "СПИСОК ЛИТЕРАТУРЫ"

    mgr2.delete_profile("my_dept_profile")
    assert mgr2.get("my_dept_profile") is None
    assert not (user_dir / "my_dept_profile.json").exists()


def test_import_export_and_broken_json_validation(tmp_path: Path) -> None:
    user_dir = tmp_path / "profiles"
    mgr = ProfileManager(user_dir=user_dir)

    export_path = tmp_path / "exported_gost.json"
    mgr.export_profile("guap_gost_14", export_path)
    assert export_path.is_file()

    imported = mgr.import_profile(export_path)
    assert imported.builtin is False
    assert imported.id != "guap_gost_14"
    assert imported.body_font_size == 14

    broken_syntax = tmp_path / "broken.json"
    broken_syntax.write_text("{not valid json", encoding="utf-8")
    with pytest.raises(ProfileError):
        mgr.import_profile(broken_syntax)

    bad_range = tmp_path / "bad_range.json"
    data = json.loads(export_path.read_text(encoding="utf-8"))
    data["margin_left_cm"] = 50.0
    bad_range.write_text(json.dumps(data), encoding="utf-8")
    with pytest.raises(ProfileError):
        mgr.import_profile(bad_range)

    bad_schema = tmp_path / "bad_schema.json"
    data2 = json.loads(export_path.read_text(encoding="utf-8"))
    data2["schema_version"] = 99
    bad_schema.write_text(json.dumps(data2), encoding="utf-8")
    with pytest.raises(ProfileError):
        mgr.import_profile(bad_schema)

    bad_size = tmp_path / "bad_size.json"
    data3 = json.loads(export_path.read_text(encoding="utf-8"))
    data3["body_font_size"] = 17
    bad_size.write_text(json.dumps(data3), encoding="utf-8")
    with pytest.raises(ProfileError):
        mgr.import_profile(bad_size)


def test_resolve_options_with_overrides(tmp_path: Path) -> None:
    mgr = ProfileManager(user_dir=tmp_path / "profiles")
    resolved = mgr.resolve_options(
        "guap_gost_14",
        {"table_caption_align": "right", "code_font_size": 9},
    )
    assert resolved.profile_id == "guap_gost_14"
    assert resolved.body_font_size == 14
    assert resolved.section_page_breaks is True
    assert resolved.em_dash_mode == "em_dash"
    assert resolved.caption_dash == "—"
    assert resolved.table_caption_align == "right"
    assert resolved.code_font_size == 9
    assert resolved.profile_overrides == {
        "table_caption_align": "right",
        "code_font_size": 9,
    }


def test_legacy_gostrep_v1_and_v2_backward_compatibility(tmp_path: Path) -> None:
    # 1. Legacy JSON v1 без profile_id, profile_overrides, doc_type, extra_meta
    v1_path = tmp_path / "legacy_v1.gostrep"
    v1_payload = {
        "version": 1,
        "title": TitleData(work_number="3").to_dict(),
        "options": {
            "include_toc": True,
            "body_font_size": 14,
            "table_caption_align": "left",
            "em_dash_mode": "keep",
        },
        "markdown": "## 1 Введение\nТекст\n",
        "assets": {},
    }
    v1_path.write_text(json.dumps(v1_payload, ensure_ascii=False), encoding="utf-8")
    res_v1 = load_project_bundle(v1_path)
    assert res_v1.draft.profile_id == DEFAULT_PROFILE_ID
    assert res_v1.draft.options.body_font_size == 14
    assert res_v1.draft.options.table_caption_align == "left"
    assert res_v1.draft.options.em_dash_mode == "keep"
    assert res_v1.draft.options.include_toc is True
    assert res_v1.draft.profile_overrides == {
        "body_font_size": 14,
        "table_caption_align": "left",
        "em_dash_mode": "keep",
    }
    assert res_v1.draft.doc_type == "lab"
    assert res_v1.draft.extra_meta == {}

    # 2. Legacy ZIP v2 без новых ключей
    v2_path = tmp_path / "legacy_v2.gostrep"
    with zipfile.ZipFile(v2_path, "w") as zf:
        zf.writestr(MANIFEST_NAME, json.dumps({"format_version": 2, "app_version": "1.3.0"}))
        zf.writestr(PROJECT_JSON_NAME, json.dumps(v1_payload, ensure_ascii=False))
    res_v2 = load_project_bundle(v2_path)
    assert res_v2.draft.profile_id == DEFAULT_PROFILE_ID
    assert res_v2.draft.options.body_font_size == 14
    assert res_v2.draft.profile_overrides["table_caption_align"] == "left"

    # 3. Round-trip нового проекта v2.0.0 с doc_type и extra_meta
    new_path = tmp_path / "modern_v2.gostrep"
    modern_opts = ReportOptions(
        profile_id="guap_humanities_14",
        profile_overrides={"code_font_size": 9},
        body_font_size=14,
        numbering_mode="by_section",
        code_font_size=9,
    )
    modern = ProjectDraft(
        title=TitleData(work_number="1"),
        options=modern_opts,
        markdown="## 1 Раздел\nТекст\n",
        profile_id="guap_humanities_14",
        profile_overrides={"code_font_size": 9},
        doc_type="coursework",
        extra_meta={"supervisor": "Иванов И. И."},
    )
    save_project_bundle(modern, new_path)
    loaded = load_project_bundle(new_path).draft
    assert loaded.profile_id == "guap_humanities_14"
    assert loaded.profile_overrides == {"code_font_size": 9}
    assert loaded.doc_type == "coursework"
    assert loaded.extra_meta == {"supervisor": "Иванов И. И."}
    assert loaded.options.numbering_mode == "by_section"


def test_core_modules_have_no_pyside6_imports() -> None:
    core_dir = Path(__file__).resolve().parent.parent / "core"
    offenders: list[str] = []
    for py_file in sorted(core_dir.glob("*.py")):
        tree = ast.parse(py_file.read_text(encoding="utf-8-sig"), filename=str(py_file))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    if alias.name.startswith("PySide6"):
                        offenders.append(f"{py_file.name}: import {alias.name}")
            elif isinstance(node, ast.ImportFrom):
                if node.module and node.module.startswith("PySide6"):
                    offenders.append(f"{py_file.name}: from {node.module}")
    assert not offenders, f"Найдены запрещённые импорты PySide6 в core/: {offenders}"
