"""Автотесты этапа 4/4 (v1.2.0): BYOK AI-клиент, Windows DPAPI, UI и релиз."""

from __future__ import annotations

import ast
import io
import json
from pathlib import Path
import sys
import threading
import urllib.error
import zipfile

import pytest

from core.ai_client import (
    AI_PROVIDER_PRESETS,
    DEFAULT_SOURCE_MAX_CHARS,
    AICancelledError,
    AIConfig,
    AIConfigStore,
    AIError,
    dpapi_protect,
    dpapi_unprotect,
    format_source_files_for_prompt,
    generate_report_markdown,
    is_dpapi_available,
    is_native_gemini_url,
    sanitize_secret,
    strip_outer_markdown_fence,
    test_connection,
)
from core.models import ProjectDraft, ReportOptions, TitleData
from core.office_backend import OfficeBackendStatus
from core.project_io import save_project_bundle
from core.version import APP_VERSION


PROJECT_ROOT = Path(__file__).resolve().parent.parent


# ---------------------------------------------------------------------------
# 1. Windows DPAPI и безопасность секретов
# ---------------------------------------------------------------------------


@pytest.mark.skipif(not is_dpapi_available(), reason="Windows DPAPI доступен только на Windows")
def test_dpapi_roundtrip_and_encrypted_storage(tmp_path: Path) -> None:
    secret = "sk-test-super-secret-key-9876543210"
    cipher = dpapi_protect(secret)
    assert cipher
    assert secret not in cipher
    assert dpapi_unprotect(cipher) == secret

    cfg_path = tmp_path / "ai_config.json"
    store = AIConfigStore(cfg_path)
    cfg = AIConfig(
        provider_preset="openai",
        base_url="https://api.openai.com/v1",
        model="gpt-4o-mini",
        api_key=secret,
        temperature=0.3,
        timeout_sec=90,
    )
    store.save(cfg)

    raw_disk = cfg_path.read_text(encoding="utf-8")
    assert secret not in raw_disk
    parsed = json.loads(raw_disk)
    assert "api_key" not in parsed
    assert parsed.get("api_key_dpapi")

    loaded = store.load()
    assert loaded.api_key == secret
    assert loaded.model == "gpt-4o-mini"
    assert loaded.temperature == pytest.approx(0.3)
    assert loaded.timeout_sec == 90

    # Очистка ключа
    store.clear_api_key()
    assert store.load().api_key == ""


def test_api_key_never_saved_in_gostrep_project(tmp_path: Path) -> None:
    secret = "sk-never-leak-into-gostrep-123456"
    store = AIConfigStore(tmp_path / "ai_config.json")
    store.save(AIConfig(provider_preset="deepseek", api_key=secret))

    draft = ProjectDraft(
        title=TitleData(work_title="Тестовая ЛР"),
        markdown="## 1 Цель\n\nТекст отчёта.",
        options=ReportOptions(),
    )
    bundle_path = tmp_path / "report.gostrep"
    save_project_bundle(draft, bundle_path)

    with zipfile.ZipFile(bundle_path, "r") as zf:
        for name in zf.namelist():
            content = zf.read(name).decode("utf-8", errors="ignore")
            assert secret not in content
            assert "api_key_dpapi" not in content


# ---------------------------------------------------------------------------
# 2. HTTP-клиент (OpenAI-compatible + нативный Gemini) на моках
# ---------------------------------------------------------------------------


class _FakeHTTPResponse:
    def __init__(self, payload: dict) -> None:
        self._raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")

    def read(self) -> bytes:
        return self._raw

    def __enter__(self) -> _FakeHTTPResponse:
        return self

    def __exit__(self, exc_type, exc, tb) -> bool:  # noqa: ANN001
        return False


def test_openai_compatible_generation_and_fence_strip(monkeypatch: pytest.MonkeyPatch) -> None:
    captured: dict = {}

    def fake_urlopen(req, timeout=0):  # noqa: ANN001
        captured["url"] = req.full_url
        captured["headers"] = dict(req.header_items())
        captured["body"] = json.loads(req.data.decode("utf-8"))
        captured["timeout"] = timeout
        return _FakeHTTPResponse(
            {
                "model": "deepseek-chat",
                "choices": [
                    {
                        "message": {
                            "content": (
                                "```markdown\n"
                                "## 1 Цель работы\n\n"
                                "Код:\n\n"
                                "```python\n"
                                "print('ok')\n"
                                "```\n"
                                "```"
                            )
                        }
                    }
                ],
                "usage": {
                    "prompt_tokens": 120,
                    "completion_tokens": 80,
                    "total_tokens": 200,
                },
            }
        )

    monkeypatch.setattr("urllib.request.urlopen", fake_urlopen)

    cfg = AIConfig(
        provider_preset="deepseek",
        base_url="https://api.deepseek.com/v1",
        model="deepseek-chat",
        api_key="sk-secret-deepseek-9999",
        temperature=0.2,
        timeout_sec=75,
    )
    res = generate_report_markdown(cfg, "SYSTEM", "USER")

    assert captured["url"] == "https://api.deepseek.com/v1/chat/completions"
    assert captured["headers"]["Authorization"] == "Bearer sk-secret-deepseek-9999"
    assert captured["body"]["messages"][0]["role"] == "system"
    assert captured["body"]["messages"][1]["content"] == "USER"
    assert captured["timeout"] == 75

    assert res.stripped_outer_fence is True
    assert res.markdown.startswith("## 1 Цель работы")
    assert "```python\nprint('ok')\n```" in res.markdown
    assert res.total_tokens == 200


def test_native_gemini_generation_and_test_connection(monkeypatch: pytest.MonkeyPatch) -> None:
    assert is_native_gemini_url("https://generativelanguage.googleapis.com/v1beta") is True
    assert is_native_gemini_url("https://generativelanguage.googleapis.com/v1beta/openai") is False

    captured: dict = {}

    def fake_urlopen(req, timeout=0):  # noqa: ANN001
        captured["url"] = req.full_url
        captured["headers"] = {k.lower(): v for k, v in req.header_items()}
        captured["body"] = json.loads(req.data.decode("utf-8"))
        return _FakeHTTPResponse(
            {
                "modelVersion": "gemini-2.5-flash",
                "candidates": [
                    {
                        "content": {
                            "parts": [{"text": "## 1 Введение\n\nТекст из Gemini."}]
                        }
                    }
                ],
                "usageMetadata": {
                    "promptTokenCount": 50,
                    "candidatesTokenCount": 25,
                    "totalTokenCount": 75,
                },
            }
        )

    monkeypatch.setattr("urllib.request.urlopen", fake_urlopen)

    cfg = AIConfig(
        provider_preset="custom",
        base_url="https://generativelanguage.googleapis.com/v1beta",
        model="gemini-2.5-flash",
        api_key="AIzaSyFakeKeyForTest12345",
    )
    ok, msg = test_connection(cfg)
    assert ok is True
    assert "gemini-2.5-flash" in msg

    res = generate_report_markdown(cfg, "SYS_PROMPT", "USER_MSG")
    assert captured["url"].endswith("/models/gemini-2.5-flash:generateContent")
    assert captured["headers"]["x-goog-api-key"] == "AIzaSyFakeKeyForTest12345"
    assert captured["body"]["systemInstruction"]["parts"][0]["text"] == "SYS_PROMPT"
    assert res.markdown == "## 1 Введение\n\nТекст из Gemini."
    assert res.total_tokens == 75


@pytest.mark.parametrize(
    ("code", "expected_fragment"),
    [
        (401, "401"),
        (404, "404"),
        (429, "429"),
    ],
)
def test_http_errors_and_secret_masking(
    monkeypatch: pytest.MonkeyPatch,
    code: int,
    expected_fragment: str,
) -> None:
    secret = "sk-ultra-secret-token-424242"

    def fake_urlopen(req, timeout=0):  # noqa: ANN001
        body = json.dumps({"error": {"message": f"Invalid token {secret}"}}).encode("utf-8")
        raise urllib.error.HTTPError(
            req.full_url,
            code,
            "Err",
            hdrs={},
            fp=io.BytesIO(body),
        )

    monkeypatch.setattr("urllib.request.urlopen", fake_urlopen)

    cfg = AIConfig(
        provider_preset="openai",
        base_url="https://api.openai.com/v1",
        model="gpt-4o-mini",
        api_key=secret,
    )
    ok, msg = test_connection(cfg)
    assert ok is False
    assert expected_fragment in msg
    assert secret not in msg
    assert "***" in msg

    with pytest.raises(AIError) as exc_info:
        generate_report_markdown(cfg, "SYS", "USER")
    assert secret not in str(exc_info.value)


def test_timeout_and_cancel_event(monkeypatch: pytest.MonkeyPatch) -> None:
    def fake_urlopen(req, timeout=0):  # noqa: ANN001
        raise TimeoutError("timed out")

    monkeypatch.setattr("urllib.request.urlopen", fake_urlopen)
    cfg = AIConfig(
        provider_preset="local",
        base_url="http://localhost:11434/v1",
        model="qwen2.5:7b",
        api_key="",
    )
    ok, msg = test_connection(cfg)
    assert ok is False
    assert "таймаут" in msg.lower()

    cancel = threading.Event()
    cancel.set()
    with pytest.raises(AICancelledError):
        generate_report_markdown(cfg, "SYS", "USER", cancel_event=cancel)


def test_strip_outer_markdown_fence_preserves_inner_blocks() -> None:
    raw = "```markdown\n## 1 Тест\n\n```python\nx = 1\n```\n```"
    cleaned, stripped = strip_outer_markdown_fence(raw)
    assert stripped is True
    assert cleaned == "## 1 Тест\n\n```python\nx = 1\n```"

    plain = "## 1 Тест\n\n```python\nx = 1\n```"
    cleaned2, stripped2 = strip_outer_markdown_fence(plain)
    assert stripped2 is False
    assert cleaned2 == plain

    assert sanitize_secret("err key=abcd1234", "abcd1234") == "err key=***"


def test_format_source_files_for_prompt_with_line_numbers_and_limit(tmp_path: Path) -> None:
    f1 = tmp_path / "algo.py"
    f1.write_text("def solve(n):\n    return n * 2\n", encoding="utf-8")
    f2 = tmp_path / "big.txt"
    f2.write_text("x" * 500, encoding="utf-8")

    res = format_source_files_for_prompt([f1], max_chars=DEFAULT_SOURCE_MAX_CHARS)
    assert "=== Файл: algo.py (строк: 2) ===" in res.text
    assert "1: def solve(n):" in res.text
    assert "2:     return n * 2" in res.text
    assert res.exceeded_limit is False
    assert res.truncated is False

    res_lim = format_source_files_for_prompt([f1, f2], max_chars=120, truncate=True)
    assert res_lim.exceeded_limit is True
    assert res_lim.truncated is True
    assert len(res_lim.text) <= 120
    assert res_lim.warnings


# ---------------------------------------------------------------------------
# 3. Архитектурные инварианты и версия релиза
# ---------------------------------------------------------------------------


def test_no_pyside6_imports_in_core() -> None:
    core_dir = PROJECT_ROOT / "core"
    offenders: list[str] = []
    for py_file in sorted(core_dir.glob("*.py")):
        tree = ast.parse(py_file.read_text(encoding="utf-8-sig"), filename=str(py_file))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    if alias.name == "PySide6" or alias.name.startswith("PySide6."):
                        offenders.append(f"{py_file.name}: import {alias.name}")
            elif isinstance(node, ast.ImportFrom):
                mod = node.module or ""
                if mod == "PySide6" or mod.startswith("PySide6."):
                    offenders.append(f"{py_file.name}: from {mod} import ...")
    assert offenders == [], f"Найдены запрещённые импорты PySide6 в core/: {offenders}"


def test_app_version_is_1_3_0_and_presets_complete() -> None:
    from core.ai_client import get_provider_preset

    assert APP_VERSION == "3.0.0"
    keys = {p.key for p in AI_PROVIDER_PRESETS}
    assert {"gemini", "openai", "deepseek", "qwen", "kimi", "grok", "openrouter", "ollama", "lmstudio", "custom"} <= keys
    assert get_provider_preset("local").key == "ollama"


# ---------------------------------------------------------------------------
# 4. Headless UI-тесты AISettingsDialog, PromptTab и MainWindow
# ---------------------------------------------------------------------------


def test_ui_ai_settings_dialog_and_prompt_tab(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from PySide6.QtWidgets import QApplication
    from ui.ai_settings_dialog import AISettingsDialog
    from ui.main_window import MainWindow

    app = QApplication.instance() or QApplication(["pytest", "-platform", "offscreen"])
    assert app is not None

    store = AIConfigStore(tmp_path / "ai_config.json")
    dlg = AISettingsDialog(store=store)
    try:
        # Выбор пресета DeepSeek автоподставляет Base URL и модель
        idx = dlg.provider_combo.findData("deepseek")
        assert idx >= 0
        dlg.provider_combo.setCurrentIndex(idx)
        assert dlg.base_url_edit.text() == "https://api.deepseek.com/v1"
        assert dlg.model_edit.text() == "deepseek-chat"

        dlg.api_key_edit.setText("sk-ui-test-key-7777")
        dlg._on_save()
    finally:
        dlg.close()

    loaded = store.load()
    assert loaded.provider_preset == "deepseek"
    assert loaded.api_key == "sk-ui-test-key-7777"

    # Проверка MainWindow + PromptTab + автопривязка исходников к слотам кода
    src_file = tmp_path / "sort_algo.py"
    src_file.write_text("def bubble(a):\n    return sorted(a)\n", encoding="utf-8")

    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        pasted_images_dir=tmp_path / "pasted",
        office_status=OfficeBackendStatus(word_available=False, libreoffice_path=None),
        ai_config_store=store,
    )
    try:
        assert f"v{APP_VERSION}" in win.windowTitle()
        assert "DeepSeek" in win.prompt_tab.ai_provider_badge.text()

        # Прикрепляем исходник во вкладке 5
        added = win.prompt_tab.add_attached_sources([src_file])
        assert added == 1
        sys_p, user_p = win.prompt_tab.build_api_messages()
        assert "ЖЁСТКИЕ ТРЕБОВАНИЯ" in sys_p
        assert "1: def bubble(a):" in user_p

        # Имитируем успешный ответ от API при пустой вкладке 2
        generated_md = (
            "## 1 Реализация алгоритма\n\n"
            "В листинге 1 приведён фрагмент функции сортировки.\n\n"
            "Листинг 1 – Функция сортировки\n"
            "[ВСТАВИТЬ ТЕКСТ ФАЙЛА sort_algo.py:1-2]\n"
        )
        win._on_ai_draft_generated(generated_md, [str(src_file)])

        assert win.tabs.currentIndex() == 1
        assert "sort_algo.py:1-2" in win.markdown_edit.toPlainText()

        # Исходник должен автоматически привязаться к слоту кода во вкладке 3
        assets = win.assets_panel.get_assets()
        assert any(str(src_file) in files for files in assets.values())

        # И кнопка «Из вкладки 3» на вкладке 5 должна находить этот файл
        win.prompt_tab.clear_attached_sources()
        assert win.prompt_tab.get_attached_sources() == []
        pulled = win.prompt_tab.pull_code_sources_from_assets()
        assert pulled == 1
        assert win.prompt_tab.get_attached_sources() == [str(src_file)]
    finally:
        win.close()
