"""Опциональный BYOK-клиент для генерации черновика отчёта через API нейросетей.

Модуль полностью автономен (только стандартная библиотека Python, без импортов PySide6):
- защищённое локальное хранение API-ключа через Windows DPAPI (crypt32.CryptProtectData);
- универсальный HTTP-клиент (OpenAI-compatible /chat/completions и нативный Google Gemini);
- утилита форматирования прикреплённых исходников с нумерацией строк.
"""

from __future__ import annotations

import base64
import ctypes
from ctypes import wintypes
from dataclasses import dataclass, field
import json
import os
from pathlib import Path
import re
import socket
import sys
import threading
from typing import Any, Sequence
import urllib.error
import urllib.parse
import urllib.request

from core.security import sanitize_secret as _core_sanitize_secret
from core.version import APP_VERSION


DEFAULT_SOURCE_MAX_CHARS = 80_000
DEFAULT_TEMPERATURE = 0.2
DEFAULT_TIMEOUT_SEC = 120
DEFAULT_TEST_TIMEOUT_SEC = 15

_CRYPTPROTECT_UI_FORBIDDEN = 0x1


class AIError(RuntimeError):
    """Базовая ошибка взаимодействия с API нейросети."""


class AICancelledError(AIError):
    """Запрос был отменён пользователем."""


@dataclass(frozen=True)
class AIProviderPreset:
    """Готовый пресет AI-провайдера."""

    key: str
    label: str
    base_url: str
    default_model: str
    requires_api_key: bool = True


AI_PROVIDER_PRESETS: tuple[AIProviderPreset, ...] = (
    AIProviderPreset(
        key="gemini",
        label="Google Gemini",
        base_url="https://generativelanguage.googleapis.com/v1beta/openai",
        default_model="gemini-2.5-flash",
        requires_api_key=True,
    ),
    AIProviderPreset(
        key="openai",
        label="OpenAI (ChatGPT)",
        base_url="https://api.openai.com/v1",
        default_model="gpt-4o-mini",
        requires_api_key=True,
    ),
    AIProviderPreset(
        key="deepseek",
        label="DeepSeek",
        base_url="https://api.deepseek.com/v1",
        default_model="deepseek-chat",
        requires_api_key=True,
    ),
    AIProviderPreset(
        key="qwen",
        label="Qwen (Alibaba DashScope)",
        base_url="https://dashscope-intl.aliyuncs.com/compatible-mode/v1",
        default_model="qwen-plus",
        requires_api_key=True,
    ),
    AIProviderPreset(
        key="kimi",
        label="Kimi (Moonshot AI)",
        base_url="https://api.moonshot.ai/v1",
        default_model="kimi-k2-0711-preview",
        requires_api_key=True,
    ),
    AIProviderPreset(
        key="grok",
        label="Grok (xAI)",
        base_url="https://api.x.ai/v1",
        default_model="grok-3-mini",
        requires_api_key=True,
    ),
    AIProviderPreset(
        key="openrouter",
        label="OpenRouter",
        base_url="https://openrouter.ai/api/v1",
        default_model="google/gemini-2.5-flash",
        requires_api_key=True,
    ),
    AIProviderPreset(
        key="ollama",
        label="Локальная модель (Ollama)",
        base_url="http://localhost:11434/v1",
        default_model="qwen2.5:7b",
        requires_api_key=False,
    ),
    AIProviderPreset(
        key="lmstudio",
        label="Локальная модель (LM Studio)",
        base_url="http://localhost:1234/v1",
        default_model="local-model",
        requires_api_key=False,
    ),
    AIProviderPreset(
        key="custom",
        label="Другой OpenAI-совместимый API",
        base_url="",
        default_model="",
        requires_api_key=True,
    ),
)

AI_PROVIDER_PRESETS_BY_KEY: dict[str, AIProviderPreset] = {
    preset.key: preset for preset in AI_PROVIDER_PRESETS
}

_LEGACY_PRESET_ALIASES: dict[str, str] = {
    "local": "ollama",
}


def normalize_provider_preset_key(key: str) -> str:
    """Преобразовать устаревший ключ пресета (например ``local`` → ``ollama``)."""
    clean = (key or "").strip()
    return _LEGACY_PRESET_ALIASES.get(clean, clean)


def get_provider_preset(key: str) -> AIProviderPreset:
    """Вернуть пресет провайдера по ключу (fallback — custom)."""
    norm = normalize_provider_preset_key(key)
    return AI_PROVIDER_PRESETS_BY_KEY.get(norm, AI_PROVIDER_PRESETS_BY_KEY["custom"])


def is_local_ai_url(base_url: str) -> bool:
    """Проверить, указывает ли URL на локальный loopback-адрес (Ollama / LM Studio).

    Используется исключительно в ``core/ai_client.py``; внешний SSRF-валидатор
    ``core/security.py`` (``allow_local=False``) этим не ослабляется.
    """
    raw = (base_url or "").strip()
    if not raw:
        return False
    try:
        parsed = urllib.parse.urlparse(raw)
    except ValueError:
        return False
    if parsed.scheme not in ("http", "https"):
        return False
    host = (parsed.hostname or "").strip().lower()
    return host in ("localhost", "127.0.0.1", "::1")


@dataclass
class AIConfig:
    """Локальные настройки подключения к API нейросети."""

    provider_preset: str = "gemini"
    base_url: str = "https://generativelanguage.googleapis.com/v1beta/openai"
    model: str = "gemini-2.5-flash"
    api_key: str = ""
    temperature: float = DEFAULT_TEMPERATURE
    timeout_sec: int = DEFAULT_TIMEOUT_SEC

    def is_ready(self) -> bool:
        """Проверить, достаточно ли параметров для отправки запроса."""
        if not self.base_url.strip() or not self.model.strip():
            return False
        if is_local_ai_url(self.base_url):
            return True
        preset = get_provider_preset(self.provider_preset)
        if preset.requires_api_key and not self.api_key.strip():
            return False
        return True

    def summary_label(self) -> str:
        """Короткое описание конфигурации для отображения в UI (без ключа)."""
        preset = get_provider_preset(self.provider_preset)
        model = self.model.strip() or "модель не указана"
        if not self.is_ready():
            return "API не настроен (офлайн-режим)"
        return f"{preset.label} · {model}"


@dataclass
class AIGenerationResult:
    """Результат генерации Markdown-черновика от нейросети."""

    markdown: str
    raw_text: str = ""
    model: str = ""
    prompt_tokens: int | None = None
    completion_tokens: int | None = None
    total_tokens: int | None = None
    stripped_outer_fence: bool = False


@dataclass
class SourceFilesPromptResult:
    """Результат подготовки прикреплённых файлов исходного кода для промта."""

    text: str
    total_chars: int
    exceeded_limit: bool
    truncated: bool
    included_files: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Безопасность секретов и Windows DPAPI
# ---------------------------------------------------------------------------


def sanitize_secret(text: str, secret: str) -> str:
    """Замаскировать API-ключ и известные шаблоны токенов в тексте ошибки или лога."""
    return _core_sanitize_secret(text, secret)


def is_dpapi_available() -> bool:
    """Доступно ли шифрование Windows DPAPI на текущей ОС."""
    return sys.platform == "win32" and hasattr(ctypes, "windll")


class _DATA_BLOB(ctypes.Structure):
    _fields_ = [
        ("cbData", wintypes.DWORD),
        ("pbData", ctypes.POINTER(ctypes.c_char)),
    ]


def dpapi_protect(plaintext: str) -> str:
    """Зашифровать строку через Windows DPAPI и вернуть base64-шифротекст."""
    if not plaintext:
        return ""
    if not is_dpapi_available():
        raise AIError("Windows DPAPI недоступен на текущей платформе.")

    raw = plaintext.encode("utf-8")
    in_buf = ctypes.create_string_buffer(raw, len(raw))
    in_blob = _DATA_BLOB(
        len(raw), ctypes.cast(in_buf, ctypes.POINTER(ctypes.c_char))
    )
    out_blob = _DATA_BLOB()

    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32

    crypt32.CryptProtectData.argtypes = [
        ctypes.POINTER(_DATA_BLOB),
        wintypes.LPCWSTR,
        ctypes.POINTER(_DATA_BLOB),
        ctypes.c_void_p,
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.POINTER(_DATA_BLOB),
    ]
    crypt32.CryptProtectData.restype = wintypes.BOOL

    ok = crypt32.CryptProtectData(
        ctypes.byref(in_blob),
        "GostGUAP_Report_API_Key",
        None,
        None,
        None,
        _CRYPTPROTECT_UI_FORBIDDEN,
        ctypes.byref(out_blob),
    )
    if not ok:
        raise AIError("Не удалось зашифровать API-ключ через Windows DPAPI.")
    try:
        cipher_bytes = ctypes.string_at(out_blob.pbData, out_blob.cbData)
        return base64.b64encode(cipher_bytes).decode("ascii")
    finally:
        if out_blob.pbData:
            kernel32.LocalFree(out_blob.pbData)


def dpapi_unprotect(cipher_b64: str) -> str:
    """Расшифровать base64-шифротекст Windows DPAPI обратно в строку."""
    if not cipher_b64:
        return ""
    if not is_dpapi_available():
        raise AIError("Windows DPAPI недоступен на текущей платформе.")

    try:
        cipher_bytes = base64.b64decode(cipher_b64.encode("ascii"))
    except Exception as exc:  # noqa: BLE001
        raise AIError("Повреждённый формат зашифрованного API-ключа.") from exc

    in_buf = ctypes.create_string_buffer(cipher_bytes, len(cipher_bytes))
    in_blob = _DATA_BLOB(
        len(cipher_bytes), ctypes.cast(in_buf, ctypes.POINTER(ctypes.c_char))
    )
    out_blob = _DATA_BLOB()

    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32

    crypt32.CryptUnprotectData.argtypes = [
        ctypes.POINTER(_DATA_BLOB),
        ctypes.POINTER(wintypes.LPWSTR),
        ctypes.POINTER(_DATA_BLOB),
        ctypes.c_void_p,
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.POINTER(_DATA_BLOB),
    ]
    crypt32.CryptUnprotectData.restype = wintypes.BOOL

    ok = crypt32.CryptUnprotectData(
        ctypes.byref(in_blob),
        None,
        None,
        None,
        None,
        _CRYPTPROTECT_UI_FORBIDDEN,
        ctypes.byref(out_blob),
    )
    if not ok:
        raise AIError("Не удалось расшифровать API-ключ через Windows DPAPI.")
    try:
        plain_bytes = ctypes.string_at(out_blob.pbData, out_blob.cbData)
        return plain_bytes.decode("utf-8")
    finally:
        if out_blob.pbData:
            kernel32.LocalFree(out_blob.pbData)


def get_default_ai_config_path() -> Path:
    """Вернуть путь к локальному конфигу AI в профиле пользователя (вне репозитория)."""
    if sys.platform == "win32":
        local_app_data = os.environ.get("LOCALAPPDATA")
        base = (
            Path(local_app_data)
            if local_app_data
            else Path.home() / "AppData" / "Local"
        )
        return base / "GostGUAP_Report" / "ai_config.json"
    return Path.home() / ".config" / "GostGUAP_Report" / "ai_config.json"


class AIConfigStore:
    """Защищённое локальное хранилище конфигурации AI-клиента."""

    def __init__(self, config_path: Path | str | None = None) -> None:
        self.path = (
            Path(config_path)
            if config_path is not None
            else get_default_ai_config_path()
        )
        self.last_warning: str = ""

    def load(self) -> AIConfig:
        """Загрузить конфигурацию с диска (при отсутствии файла вернуть дефолт)."""
        self.last_warning = ""
        if not self.path.is_file():
            return AIConfig()
        try:
            data = json.loads(self.path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            self.last_warning = "Файл конфигурации AI повреждён, загружены настройки по умолчанию."
            return AIConfig()
        if not isinstance(data, dict):
            return AIConfig()

        preset_key = normalize_provider_preset_key(str(data.get("provider_preset", "gemini")))
        preset = get_provider_preset(preset_key)
        base_url = str(data.get("base_url", preset.base_url))
        model = str(data.get("model", preset.default_model))
        try:
            temperature = float(data.get("temperature", DEFAULT_TEMPERATURE))
        except (TypeError, ValueError):
            temperature = DEFAULT_TEMPERATURE
        try:
            timeout_sec = int(data.get("timeout_sec", DEFAULT_TIMEOUT_SEC))
        except (TypeError, ValueError):
            timeout_sec = DEFAULT_TIMEOUT_SEC

        api_key = ""
        enc_key = str(data.get("api_key_dpapi", "") or "")
        if enc_key:
            if is_dpapi_available():
                try:
                    api_key = dpapi_unprotect(enc_key)
                except AIError:
                    self.last_warning = (
                        "Не удалось расшифровать сохранённый API-ключ — введите его заново."
                    )
                    api_key = ""
            else:
                self.last_warning = (
                    "Ключ зашифрован Windows DPAPI и не может быть прочитан на этой ОС."
                )
        elif data.get("api_key_unencrypted") and not is_dpapi_available():
            api_key = str(data.get("api_key_unencrypted", ""))
            self.last_warning = (
                "Внимание: на данной ОС Windows DPAPI недоступен, ключ хранится без шифрования DPAPI."
            )

        return AIConfig(
            provider_preset=preset_key,
            base_url=base_url,
            model=model,
            api_key=api_key,
            temperature=max(0.0, min(2.0, temperature)),
            timeout_sec=max(10, min(600, timeout_sec)),
        )

    def save(self, config: AIConfig) -> None:
        """Сохранить конфигурацию на диск, зашифровав API-ключ через DPAPI."""
        self.last_warning = ""
        self.path.parent.mkdir(parents=True, exist_ok=True)
        payload: dict[str, Any] = {
            "provider_preset": config.provider_preset,
            "base_url": config.base_url.strip(),
            "model": config.model.strip(),
            "temperature": round(max(0.0, min(2.0, float(config.temperature))), 2),
            "timeout_sec": max(10, min(600, int(config.timeout_sec))),
        }

        key = config.api_key.strip()
        if key:
            if is_dpapi_available():
                payload["api_key_dpapi"] = dpapi_protect(key)
            else:
                payload["api_key_unencrypted"] = key
                self.last_warning = (
                    "Windows DPAPI недоступен на этой ОС — ключ сохранён без DPAPI-шифрования."
                )
        else:
            payload["api_key_dpapi"] = ""

        self.path.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        if sys.platform != "win32":
            try:
                os.chmod(self.path, 0o600)
            except OSError:
                pass

    def clear_api_key(self) -> AIConfig:
        """Очистить сохранённый API-ключ и перезаписать файл конфигурации."""
        cfg = self.load()
        cfg.api_key = ""
        self.save(cfg)
        return cfg

    def is_configured(self) -> bool:
        """Проверить, настроен ли валидный клиент."""
        return self.load().is_ready()


# ---------------------------------------------------------------------------
# Утилиты форматирования и очистки ответа
# ---------------------------------------------------------------------------

_OUTER_MD_FENCE_RE = re.compile(r"^(`{3,})(?:markdown|md)\s*$", re.IGNORECASE)
_OUTER_PLAIN_FENCE_RE = re.compile(r"^(`{3,})\s*$")


def strip_outer_markdown_fence(text: str) -> tuple[str, bool]:
    """Удалить случайную внешнюю обёртку ```markdown ... ``` вокруг всего ответа.

    Возвращает кортеж `(cleaned_text, was_stripped)`. Внутренние блоки кода
    (```python, ```gost-flow и т.д.) не затрагиваются.
    """
    stripped = text.strip()
    if not stripped:
        return "", False

    lines = stripped.splitlines()
    if len(lines) < 2:
        return stripped, False

    first = lines[0].strip()
    last = lines[-1].strip()

    m_md = _OUTER_MD_FENCE_RE.match(first)
    if m_md:
        fence = m_md.group(1)
        if last == fence:
            inner = "\n".join(lines[1:-1]).strip()
            return inner, True

    m_plain = _OUTER_PLAIN_FENCE_RE.match(first)
    if m_plain:
        fence = m_plain.group(1)
        if last == fence:
            middle = lines[1:-1]
            # Если внутри нет других закрытий такого же забора — снимаем обёртку
            if not any(ln.strip().startswith(fence) for ln in middle):
                inner = "\n".join(middle).strip()
                return inner, True

    return stripped, False


def _read_source_text(path: Path) -> str:
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "utf-8", "cp1251"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def format_source_files_for_prompt(
    file_paths: Sequence[str | Path],
    max_chars: int = DEFAULT_SOURCE_MAX_CHARS,
    *,
    truncate: bool = True,
) -> SourceFilesPromptResult:
    """Отформатировать исходники с нумерацией строк для контекста нейросети.

    Нумерация `1: ...`, `2: ...` позволяет модели точно ссылаться на фрагменты
    через `[ВСТАВИТЬ ТЕКСТ ФАЙЛА имя.py:15-64]`.
    """
    parts: list[str] = []
    included: list[str] = []
    warnings: list[str] = []

    for item in file_paths:
        p = Path(item)
        if not p.is_file():
            warnings.append(f"Файл не найден и пропущен: {p.name}")
            continue
        try:
            content = _read_source_text(p)
        except OSError as exc:
            warnings.append(f"Не удалось прочитать {p.name}: {exc}")
            continue

        lines = content.splitlines()
        numbered = "\n".join(f"{idx}: {line}" for idx, line in enumerate(lines, 1))
        block = f"=== Файл: {p.name} (строк: {len(lines)}) ===\n{numbered}"
        parts.append(block)
        included.append(p.name)

    full_text = "\n\n".join(parts)
    total_chars = len(full_text)
    exceeded = max_chars > 0 and total_chars > max_chars
    was_truncated = False

    if exceeded:
        warnings.append(
            f"Суммарный объём исходников ({total_chars:,} симв.) превышает "
            f"рекомендуемый лимит ({max_chars:,} симв.).".replace(",", " ")
        )
        if truncate:
            marker = "\n\n[... исходный код обрезан из-за превышения лимита размера ...]"
            cut_at = max(0, max_chars - len(marker))
            full_text = full_text[:cut_at].rstrip() + marker
            was_truncated = True

    return SourceFilesPromptResult(
        text=full_text,
        total_chars=total_chars,
        exceeded_limit=exceeded,
        truncated=was_truncated,
        included_files=included,
        warnings=warnings,
    )


# ---------------------------------------------------------------------------
# HTTP-клиент (OpenAI-compatible + нативный Google Gemini)
# ---------------------------------------------------------------------------


def is_native_gemini_url(base_url: str) -> bool:
    """Определить, требует ли URL нативного протокола Google Gemini generateContent."""
    low = base_url.strip().lower()
    return "generativelanguage.googleapis.com" in low and "/openai" not in low


def _build_request_spec(
    config: AIConfig,
    system_prompt: str,
    user_message: str,
    *,
    max_tokens: int | None = None,
) -> tuple[str, dict[str, str], dict[str, Any], bool]:
    """Сформировать (url, headers, json_payload, is_native_gemini)."""
    base = config.base_url.strip().rstrip("/")
    model = config.model.strip()
    key = config.api_key.strip()

    if not base:
        raise AIError("Не указан Base URL провайдера.")
    if not model:
        raise AIError("Не указано имя модели.")

    preset = get_provider_preset(config.provider_preset)
    if preset.requires_api_key and not key and not is_local_ai_url(base):
        raise AIError("Не указан API-ключ для выбранного провайдера.")

    headers: dict[str, str] = {
        "Content-Type": "application/json",
        "Accept": "application/json",
        "User-Agent": f"GostGUAP-Report/{APP_VERSION}",
    }

    if is_native_gemini_url(base):
        if ":generateContent" in base:
            url = base
        else:
            model_path = model if model.startswith("models/") else f"models/{model}"
            url = f"{base}/{model_path}:generateContent"
        if key:
            headers["x-goog-api-key"] = key

        gen_cfg: dict[str, Any] = {"temperature": float(config.temperature)}
        if max_tokens is not None:
            gen_cfg["maxOutputTokens"] = max_tokens

        payload: dict[str, Any] = {
            "contents": [
                {
                    "role": "user",
                    "parts": [{"text": user_message}],
                }
            ],
            "generationConfig": gen_cfg,
        }
        if system_prompt.strip():
            payload["systemInstruction"] = {
                "parts": [{"text": system_prompt}],
            }
        return url, headers, payload, True

    # Универсальный OpenAI-compatible протокол
    if base.endswith("/chat/completions"):
        url = base
    else:
        url = f"{base}/chat/completions"
    if key:
        headers["Authorization"] = f"Bearer {key}"

    messages: list[dict[str, str]] = []
    if system_prompt.strip():
        messages.append({"role": "system", "content": system_prompt})
    messages.append({"role": "user", "content": user_message})

    payload = {
        "model": model,
        "messages": messages,
        "temperature": float(config.temperature),
    }
    if max_tokens is not None:
        payload["max_tokens"] = max_tokens
    return url, headers, payload, False


def _extract_error_detail(body_bytes: bytes) -> str:
    if not body_bytes:
        return ""
    text = body_bytes.decode("utf-8", errors="replace").strip()
    try:
        parsed = json.loads(text)
    except json.JSONDecodeError:
        return text[:240]
    if isinstance(parsed, dict):
        err = parsed.get("error")
        if isinstance(err, dict):
            msg = err.get("message") or err.get("status") or ""
            if msg:
                return str(msg)[:240]
        elif isinstance(err, str):
            return err[:240]
        msg = parsed.get("message") or parsed.get("detail")
        if msg:
            return str(msg)[:240]
    return text[:240]


def _format_transport_error(exc: Exception, api_key: str) -> str:
    if isinstance(exc, urllib.error.HTTPError):
        code = exc.code
        detail = ""
        try:
            detail = _extract_error_detail(exc.read())
        except Exception:  # noqa: BLE001
            detail = ""
        if code == 401:
            base_msg = "Ошибка авторизации (HTTP 401): неверный или просроченный API-ключ."
        elif code == 403:
            base_msg = "Доступ запрещён (HTTP 403): проверьте права API-ключа или регион."
        elif code == 404:
            base_msg = "Ресурс не найден (HTTP 404): проверьте Base URL и название модели."
        elif code == 429:
            base_msg = "Превышен лимит запросов / квота API (HTTP 429). Попробуйте позже."
        elif 500 <= code <= 599:
            base_msg = f"Ошибка на стороне сервера провайдера (HTTP {code})."
        else:
            base_msg = f"Ошибка HTTP {code}."
        full = f"{base_msg} {detail}".strip() if detail else base_msg
        return sanitize_secret(full, api_key)

    if isinstance(exc, (TimeoutError, socket.timeout)):
        return "Превышен таймаут ожидания ответа от сервера."

    if isinstance(exc, urllib.error.URLError):
        reason = exc.reason
        if isinstance(reason, (TimeoutError, socket.timeout)):
            return "Превышен таймаут ожидания ответа от сервера."
        return sanitize_secret(
            f"Не удалось подключиться к серверу (проверьте сеть и Base URL): {reason}",
            api_key,
        )

    return sanitize_secret(f"Сетевая ошибка: {exc}", api_key)


def _perform_json_request(
    url: str,
    headers: dict[str, str],
    payload: dict[str, Any],
    *,
    timeout_sec: int,
    api_key: str,
    cancel_event: threading.Event | None = None,
) -> dict[str, Any]:
    if cancel_event is not None and cancel_event.is_set():
        raise AICancelledError("Запрос отменён пользователем.")

    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(url, data=body, headers=headers, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=timeout_sec) as resp:
            if cancel_event is not None and cancel_event.is_set():
                raise AICancelledError("Запрос отменён пользователем.")
            raw = resp.read()
    except AICancelledError:
        raise
    except Exception as exc:  # noqa: BLE001
        if cancel_event is not None and cancel_event.is_set():
            raise AICancelledError("Запрос отменён пользователем.") from exc
        raise AIError(_format_transport_error(exc, api_key)) from exc

    if cancel_event is not None and cancel_event.is_set():
        raise AICancelledError("Запрос отменён пользователем.")

    try:
        parsed = json.loads(raw.decode("utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise AIError("Сервер вернул некорректный JSON-ответ.") from exc

    if not isinstance(parsed, dict):
        raise AIError("Неожиданный формат ответа API.")
    return parsed


def _parse_openai_response(data: dict[str, Any], fallback_model: str) -> AIGenerationResult:
    choices = data.get("choices")
    if not isinstance(choices, list) or not choices:
        raise AIError("API вернул пустой список вариантов ответа (choices).")
    first = choices[0] if isinstance(choices[0], dict) else {}
    message = first.get("message") if isinstance(first.get("message"), dict) else {}
    content = message.get("content", "")
    if isinstance(content, list):
        # Некоторые провайдеры возвращают список частей [{"type": "text", "text": "..."}]
        text_parts = [
            str(part.get("text", ""))
            for part in content
            if isinstance(part, dict) and part.get("text")
        ]
        raw_text = "\n".join(text_parts)
    else:
        raw_text = str(content or "")

    cleaned, stripped = strip_outer_markdown_fence(raw_text)
    usage = data.get("usage") if isinstance(data.get("usage"), dict) else {}
    return AIGenerationResult(
        markdown=cleaned,
        raw_text=raw_text,
        model=str(data.get("model") or fallback_model),
        prompt_tokens=_opt_int(usage.get("prompt_tokens")),
        completion_tokens=_opt_int(usage.get("completion_tokens")),
        total_tokens=_opt_int(usage.get("total_tokens")),
        stripped_outer_fence=stripped,
    )


def _parse_gemini_response(data: dict[str, Any], fallback_model: str) -> AIGenerationResult:
    candidates = data.get("candidates")
    if not isinstance(candidates, list) or not candidates:
        raise AIError("Google Gemini API вернул пустой ответ (candidates).")
    first = candidates[0] if isinstance(candidates[0], dict) else {}
    content = first.get("content") if isinstance(first.get("content"), dict) else {}
    parts = content.get("parts") if isinstance(content.get("parts"), list) else []
    raw_text = "\n".join(
        str(part.get("text", ""))
        for part in parts
        if isinstance(part, dict) and part.get("text")
    )
    cleaned, stripped = strip_outer_markdown_fence(raw_text)
    usage = (
        data.get("usageMetadata")
        if isinstance(data.get("usageMetadata"), dict)
        else {}
    )
    return AIGenerationResult(
        markdown=cleaned,
        raw_text=raw_text,
        model=str(data.get("modelVersion") or fallback_model),
        prompt_tokens=_opt_int(usage.get("promptTokenCount")),
        completion_tokens=_opt_int(usage.get("candidatesTokenCount")),
        total_tokens=_opt_int(usage.get("totalTokenCount")),
        stripped_outer_fence=stripped,
    )


def _opt_int(value: Any) -> int | None:
    if value is None:
        return None
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


def test_connection(
    config: AIConfig,
    *,
    timeout_sec: int = DEFAULT_TEST_TIMEOUT_SEC,
) -> tuple[bool, str]:
    """Проверить доступность эндпоинта, модели и ключа коротким запросом."""
    try:
        url, headers, payload, is_gemini = _build_request_spec(
            config,
            system_prompt="",
            user_message="Ответь одним словом: OK",
            max_tokens=16,
        )
        data = _perform_json_request(
            url,
            headers,
            payload,
            timeout_sec=timeout_sec,
            api_key=config.api_key,
        )
        res = (
            _parse_gemini_response(data, config.model)
            if is_gemini
            else _parse_openai_response(data, config.model)
        )
        model_name = res.model or config.model
        return True, f"Подключение успешно ({model_name})."
    except AIError as exc:
        return False, sanitize_secret(str(exc), config.api_key)
    except Exception as exc:  # noqa: BLE001
        return False, sanitize_secret(f"Ошибка проверки подключения: {exc}", config.api_key)


test_connection.__test__ = False  # type: ignore[attr-defined]


def generate_report_markdown(
    config: AIConfig,
    system_prompt: str,
    user_message: str,
    cancel_event: threading.Event | None = None,
    *,
    max_tokens: int | None = None,
) -> AIGenerationResult:
    """Отправить запрос к нейросети и вернуть готовый Markdown черновика отчёта."""
    try:
        url, headers, payload, is_gemini = _build_request_spec(
            config,
            system_prompt=system_prompt,
            user_message=user_message,
            max_tokens=max_tokens,
        )
        data = _perform_json_request(
            url,
            headers,
            payload,
            timeout_sec=max(10, int(config.timeout_sec)),
            api_key=config.api_key,
            cancel_event=cancel_event,
        )
        result = (
            _parse_gemini_response(data, config.model)
            if is_gemini
            else _parse_openai_response(data, config.model)
        )
        if not result.markdown.strip():
            raise AIError("Нейросеть вернула пустой текст отчёта.")
        return result
    except AICancelledError:
        raise
    except AIError as exc:
        raise AIError(sanitize_secret(str(exc), config.api_key)) from exc
    except Exception as exc:  # noqa: BLE001
        raise AIError(
            sanitize_secret(f"Непредвиденная ошибка генерации: {exc}", config.api_key)
        ) from exc
