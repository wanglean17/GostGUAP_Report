"""Автотесты для B2: Ollama/LM Studio, точечный ИИ-помощник, Diff и SSRF-инварианты."""

from __future__ import annotations

import ast
import json
from pathlib import Path
from unittest.mock import patch

import pytest

from core.ai_client import (
    AIConfig,
    AIConfigStore,
    _build_request_spec,
    get_provider_preset,
    is_local_ai_url,
    sanitize_secret,
    test_connection,
)
from core.inline_ai import (
    INLINE_AI_ACTIONS,
    build_inline_prompt,
    extract_preceding_table,
    extract_target_paragraph,
    format_prompt_for_clipboard,
    run_inline_ai_action,
)
from core.security import UnsafeURLError, validate_external_url
from ui.ai_diff_dialog import AIDiffDialog, AIOfflinePromptDialog, build_diff_html
from ui.ai_settings_dialog import AISettingsDialog
from ui.theme import apply_theme


def test_inline_ai_module_has_no_pyside6() -> None:
    src = Path("core/inline_ai.py").read_text(encoding="utf-8")
    tree = ast.parse(src)
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                assert not alias.name.startswith("PySide6")
        elif isinstance(node, ast.ImportFrom):
            assert not (node.module or "").startswith("PySide6")


def test_ollama_lmstudio_presets_and_legacy_local_mapping(tmp_path: Path) -> None:
    ollama = get_provider_preset("ollama")
    lmstudio = get_provider_preset("lmstudio")
    assert ollama.base_url == "http://localhost:11434/v1"
    assert not ollama.requires_api_key
    assert lmstudio.base_url == "http://localhost:1234/v1"
    assert not lmstudio.requires_api_key
    # Старый пресет "local" тихо маппируется на "ollama"
    assert get_provider_preset("local").key == "ollama"

    cfg_path = tmp_path / "ai_config.json"
    cfg_path.write_text(
        json.dumps(
            {
                "provider_preset": "local",
                "base_url": "http://localhost:11434/v1",
                "model": "qwen2.5:7b",
            }
        ),
        encoding="utf-8",
    )
    loaded = AIConfigStore(cfg_path).load()
    assert loaded.provider_preset == "ollama"
    assert loaded.is_ready()


def test_ssrf_policy_remains_strict_for_external_loaders() -> None:
    # Внешний SSRF-валидатор ОБЯЗАН продолжать блокировать localhost и 127.0.0.1!
    with pytest.raises(UnsafeURLError):
        validate_external_url("http://localhost:11434/v1")
    with pytest.raises(UnsafeURLError):
        validate_external_url("http://127.0.0.1:1234/v1")
    # Но локальный хелпер ai_client допускает loopback
    assert is_local_ai_url("http://localhost:11434/v1")
    assert is_local_ai_url("http://127.0.0.1:1234/v1")
    assert not is_local_ai_url("https://api.openai.com/v1")


def test_local_endpoint_empty_key_no_auth_header_and_mocked_connection() -> None:
    cfg = AIConfig(
        provider_preset="ollama",
        base_url="http://localhost:11434/v1",
        model="qwen2.5:7b",
        api_key="",
    )
    assert cfg.is_ready()
    url, headers, payload, is_gemini = _build_request_spec(cfg, "sys", "usr")
    assert url == "http://localhost:11434/v1/chat/completions"
    assert "Authorization" not in headers
    assert not is_gemini
    assert sanitize_secret("Ошибка подключения", "") == "Ошибка подключения"

    fake_resp = {
        "model": "qwen2.5:7b",
        "choices": [{"message": {"content": "OK"}}],
    }
    with patch("core.ai_client._perform_json_request", return_value=fake_resp) as m_req:
        ok, msg = test_connection(cfg)
        assert ok
        assert "qwen2.5:7b" in msg
        sent_headers = m_req.call_args.args[1]
        assert "Authorization" not in sent_headers


def test_inline_ai_prompts_and_table_extraction() -> None:
    assert len(INLINE_AI_ACTIONS) == 4
    md = (
        "## 1 Эксперимент\n\n"
        "Таблица 1 – Сравнение алгоритмов {#t_cmp}\n\n"
        "| Метод | Время, мс |\n"
        "| --- | --- |\n"
        "| Быстрая сортировка | 12 |\n"
        "| Пузырьковая | 340 |\n\n"
        "Мы провели эксперимент и мы получили результат."
    )
    tbl = extract_preceding_table(md, len(md))
    assert "Таблица 1 – Сравнение алгоритмов" in tbl
    assert "Быстрая сортировка" in tbl

    s, e, para = extract_target_paragraph(md, len(md) - 3)
    assert "Мы провели эксперимент" in para
    assert md[s:e] == para

    spec_fp = build_inline_prompt("remove_first_person", markdown_text=md, cursor_pos=len(md) - 3)
    assert spec_fp.insert_mode == "replace"
    assert "[^1]" in spec_fp.system_prompt
    assert format_prompt_for_clipboard(spec_fp).startswith(spec_fp.system_prompt)

    spec_tbl = build_inline_prompt("table_conclusion", markdown_text=md, cursor_pos=len(md))
    assert spec_tbl.insert_mode == "insert_after"
    assert "Быстрая сортировка" in spec_tbl.user_message

    spec_lint = build_inline_prompt(
        "lint_fix",
        markdown_text=md,
        cursor_pos=len(md) - 3,
        lint_message="Тавтология слова «мы»",
    )
    assert "Тавтология слова" in spec_lint.user_message

    cfg = AIConfig(
        provider_preset="lmstudio",
        base_url="http://localhost:1234/v1",
        model="local-model",
        api_key="",
    )
    fake_ai = {
        "model": "local-model",
        "choices": [{"message": {"content": "```markdown\nБыл проведён эксперимент, получен результат.\n```"}}],
    }
    with patch("core.ai_client._perform_json_request", return_value=fake_ai):
        out = run_inline_ai_action(cfg, spec_fp)
    assert out == "Был проведён эксперимент, получен результат."


@pytest.mark.parametrize("theme_name", ["dark", "light"])
def test_b2_dialogs_render_in_both_themes(tmp_path: Path, theme_name: str) -> None:
    from PySide6.QtWidgets import QApplication

    app = QApplication.instance() or QApplication([])
    apply_theme(app, theme_name)
    store = AIConfigStore(tmp_path / "ai_config.json")
    settings_dlg = AISettingsDialog(store=store)
    keys = [settings_dlg.provider_combo.itemData(i) for i in range(settings_dlg.provider_combo.count())]
    assert "ollama" in keys and "lmstudio" in keys
    settings_dlg.close()

    spec = build_inline_prompt(
        "remove_first_person",
        markdown_text="Мы сделали вывод.",
        cursor_pos=5,
    )
    off_dlg = AIOfflinePromptDialog(spec)
    assert "Мы сделали вывод." in off_dlg.prompt_preview.toPlainText()
    off_dlg.close()

    diff_dlg = AIDiffDialog(spec, "Был сделан вывод.")
    diff_html = build_diff_html("Мы сделали вывод.", "Был сделан вывод.")
    assert "Мы сделали вывод." in diff_html
    assert "Был сделан вывод." in diff_html
    diff_dlg.close()
