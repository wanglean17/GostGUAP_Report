"""Управление автосохранениями, Crash Recovery, недавними проектами и UI-настройками.

Headless-модуль: строго без импортов PySide6.
Все операции записи выполняются атомарно (временный файл -> ``os.replace``).
"""

from __future__ import annotations

import json
import os
import tempfile
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from core.paths import get_data_path

DEFAULT_AUTOSAVE_DIR = get_data_path("autosave")
AUTOSAVE_DRAFT_NAME = "draft.gostrep"
AUTOSAVE_SESSION_NAME = "session.json"
LEGACY_AUTOSAVE_PATH = get_data_path("autosave_recovery.gostrep")

DEFAULT_RECENT_PROJECTS_PATH = get_data_path("recent_projects.json")
MAX_RECENT_PROJECTS = 10

DEFAULT_UI_SETTINGS_PATH = get_data_path("ui_settings.json")
VALID_THEMES = ("dark", "light")
DEFAULT_THEME = "dark"
DEFAULT_UI_SETTINGS: dict[str, Any] = {
    "theme": DEFAULT_THEME,
    "live_preview_enabled": False,
    "spellcheck_enabled": True,
}


def _atomic_write_json(path: Path, payload: Any) -> Path:
    """Атомарно записать JSON-данные в UTF-8 через временный файл и ``os.replace``."""
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{target.name}.",
        suffix=".tmp",
        dir=str(target.parent),
    )
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            json.dump(payload, fh, ensure_ascii=False, indent=2)
            fh.flush()
            try:
                os.fsync(fh.fileno())
            except OSError:
                pass
        os.replace(tmp_path, target)
        return target
    except BaseException:
        tmp_path.unlink(missing_ok=True)
        raise


def _read_json_safe(path: Path) -> Any | None:
    try:
        if not path.is_file():
            return None
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError, UnicodeDecodeError):
        return None


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


# ---------------------------------------------------------------------------
# Автосохранение и Crash Recovery (A1)
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class RecoveryCandidate:
    """Найденный несохранённый автосейв после аварийного завершения."""

    draft_path: Path
    source_project_path: str | None = None
    saved_at: str = ""
    is_legacy: bool = False


class AutosaveManager:
    """Файловый менеджер автосейвов и маркера активной сессии."""

    def __init__(
        self,
        autosave_dir: Path | str | None = None,
        *,
        draft_path: Path | str | None = None,
        legacy_path: Path | str | None = LEGACY_AUTOSAVE_PATH,
    ) -> None:
        if draft_path is not None:
            self.draft_path = Path(draft_path)
            self.autosave_dir = self.draft_path.parent
            self.session_path = self.autosave_dir / f"{self.draft_path.stem}.session.json"
        else:
            self.autosave_dir = Path(autosave_dir) if autosave_dir is not None else DEFAULT_AUTOSAVE_DIR
            self.draft_path = self.autosave_dir / AUTOSAVE_DRAFT_NAME
            self.session_path = self.autosave_dir / AUTOSAVE_SESSION_NAME
        self.legacy_path = Path(legacy_path) if legacy_path is not None else None

    def mark_session_started(self) -> None:
        """Зафиксировать старт активной сессии (вызывать после проверки recovery)."""
        payload = {
            "active": True,
            "pid": os.getpid(),
            "started_at": _utc_now_iso(),
            "has_autosave": self.draft_path.is_file(),
        }
        try:
            _atomic_write_json(self.session_path, payload)
        except OSError:
            pass

    def record_autosave(self, *, source_project_path: str | Path | None = None) -> None:
        """Обновить метаданные сессии после успешной атомарной записи ``draft.gostrep``."""
        payload = {
            "active": True,
            "pid": os.getpid(),
            "saved_at": _utc_now_iso(),
            "has_autosave": True,
            "source_project_path": str(source_project_path) if source_project_path else None,
        }
        try:
            _atomic_write_json(self.session_path, payload)
        except OSError:
            pass

    def clear_autosave(self) -> None:
        """Удалить неактуальный файл автосейва (при ручном сохранении или закрытии)."""
        for candidate in (self.draft_path, self.legacy_path):
            if candidate is None:
                continue
            try:
                if candidate.is_file():
                    candidate.unlink(missing_ok=True)
            except OSError:
                pass
        meta = _read_json_safe(self.session_path)
        if isinstance(meta, dict):
            meta["has_autosave"] = False
            meta["source_project_path"] = None
            meta["saved_at"] = ""
            try:
                _atomic_write_json(self.session_path, meta)
            except OSError:
                pass

    def mark_session_closed(self) -> None:
        """Штатное завершение сессии: очистить автосейв и снять флаг active."""
        self.clear_autosave()
        try:
            if self.session_path.is_file():
                self.session_path.unlink(missing_ok=True)
        except OSError:
            pass

    def find_recovery_candidate(self) -> RecoveryCandidate | None:
        """Вернуть кандидат на восстановление, если обнаружен автосейв прошлой сессии."""
        meta = _read_json_safe(self.session_path)
        if self.draft_path.is_file():
            # Если session.json присутствует с явным флагом active=False и has_autosave=False —
            # значит это не аварийный хвост; во всех остальных случаях предлагаем восстановление.
            if isinstance(meta, dict):
                return RecoveryCandidate(
                    draft_path=self.draft_path,
                    source_project_path=meta.get("source_project_path") or None,
                    saved_at=str(meta.get("saved_at") or ""),
                    is_legacy=False,
                )
            return RecoveryCandidate(
                draft_path=self.draft_path,
                source_project_path=None,
                saved_at="",
                is_legacy=False,
            )

        # Одноразовая проверка устаревшего data/autosave_recovery.gostrep (v2.0.x)
        if self.legacy_path is not None and self.legacy_path.is_file():
            return RecoveryCandidate(
                draft_path=self.legacy_path,
                source_project_path=None,
                saved_at="",
                is_legacy=True,
            )
        return None


# ---------------------------------------------------------------------------
# Недавние проекты (A1)
# ---------------------------------------------------------------------------


def _normalize_project_path(path: Path | str) -> str:
    return str(Path(path).resolve())


def load_recent_projects(
    path: Path | str = DEFAULT_RECENT_PROJECTS_PATH,
    *,
    max_items: int = MAX_RECENT_PROJECTS,
    prune_missing: bool = True,
) -> list[str]:
    """Загрузить список недавних ``.gostrep`` и автоматически отфильтровать пропавшие."""
    store = Path(path)
    raw = _read_json_safe(store)
    if not isinstance(raw, list):
        return []

    seen: set[str] = set()
    result: list[str] = []
    changed = False

    for item in raw:
        if not isinstance(item, str) or not item.strip():
            changed = True
            continue
        norm = _normalize_project_path(item)
        key = norm.lower() if os.name == "nt" else norm
        if key in seen:
            changed = True
            continue
        if prune_missing and not Path(norm).is_file():
            changed = True
            continue
        seen.add(key)
        result.append(norm)
        if len(result) >= max_items:
            if len(raw) > len(result):
                changed = True
            break

    if changed and store.is_file():
        try:
            _atomic_write_json(store, result)
        except OSError:
            pass
    return result


def add_recent_project(
    project_path: Path | str,
    store_path: Path | str = DEFAULT_RECENT_PROJECTS_PATH,
    *,
    max_items: int = MAX_RECENT_PROJECTS,
) -> list[str]:
    """Добавить проект в начало списка недавних (с дедупликацией и лимитом)."""
    norm = _normalize_project_path(project_path)
    norm_key = norm.lower() if os.name == "nt" else norm
    existing = load_recent_projects(store_path, max_items=max_items * 2, prune_missing=True)
    updated = [norm]
    for item in existing:
        item_key = item.lower() if os.name == "nt" else item
        if item_key == norm_key:
            continue
        updated.append(item)
        if len(updated) >= max_items:
            break
    _atomic_write_json(Path(store_path), updated)
    return updated


def clear_recent_projects(store_path: Path | str = DEFAULT_RECENT_PROJECTS_PATH) -> None:
    """Очистить список недавних проектов."""
    _atomic_write_json(Path(store_path), [])


# ---------------------------------------------------------------------------
# Настройки интерфейса (A2: portable data/ui_settings.json)
# ---------------------------------------------------------------------------


def _normalize_ui_settings(raw: Any, base: dict[str, Any] | None = None) -> dict[str, Any]:
    result: dict[str, Any] = dict(DEFAULT_UI_SETTINGS)
    if isinstance(base, dict):
        result.update(base)
    if isinstance(raw, dict):
        if "theme" in raw:
            candidate = str(raw.get("theme", DEFAULT_THEME)).strip().lower()
            result["theme"] = candidate if candidate in VALID_THEMES else result.get("theme", DEFAULT_THEME)
        if "live_preview_enabled" in raw:
            result["live_preview_enabled"] = bool(raw["live_preview_enabled"])
        if "spellcheck_enabled" in raw:
            result["spellcheck_enabled"] = bool(raw["spellcheck_enabled"])
    # Финальная санитизация
    if result.get("theme") not in VALID_THEMES:
        result["theme"] = DEFAULT_THEME
    result["live_preview_enabled"] = bool(result.get("live_preview_enabled", False))
    result["spellcheck_enabled"] = bool(result.get("spellcheck_enabled", True))
    return result


def load_ui_settings(path: Path | str = DEFAULT_UI_SETTINGS_PATH) -> dict[str, Any]:
    """Загрузить настройки UI из ``data/ui_settings.json`` с безопасными дефолтами."""
    raw = _read_json_safe(Path(path))
    return _normalize_ui_settings(raw)


def save_ui_settings(
    settings: dict[str, Any],
    path: Path | str = DEFAULT_UI_SETTINGS_PATH,
) -> dict[str, Any]:
    """Атомарно сохранить настройки UI в ``data/ui_settings.json`` (слияние с текущими)."""
    target = Path(path)
    existing = _read_json_safe(target)
    payload = _normalize_ui_settings(settings, base=existing if isinstance(existing, dict) else None)
    _atomic_write_json(target, payload)
    return payload
