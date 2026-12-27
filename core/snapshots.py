"""Снимки версий (Snapshots) и Diff внутри контейнера .gostrep (N9, строго без PySide6)."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime, timezone
import difflib
import re
from typing import Any, Sequence
import uuid

from core.security import strip_secret_fields

SNAPSHOTS_PREFIX = "snapshots/"
SNAPSHOTS_INDEX_NAME = "snapshots/index.json"
MAX_SNAPSHOTS = 30

_RE_SAFE_SNAP_ID = re.compile(r"^[A-Za-z0-9_-]{3,64}$")


def sanitize_snapshot_id(raw_id: str) -> str:
    """Гарантировать безопасный идентификатор снимка (без path traversal)."""
    cleaned = re.sub(r"[^A-Za-z0-9_-]+", "_", (raw_id or "").strip()).strip("_")
    if len(cleaned) < 3:
        cleaned = f"snap_{uuid.uuid4().hex[:8]}"
    return cleaned[:64]


def is_valid_snapshot_id(snap_id: str) -> bool:
    return bool(_RE_SAFE_SNAP_ID.match(snap_id or ""))


@dataclass
class ProjectSnapshot:
    """Именованный снимок текста отчёта (и опционально титульных данных)."""

    id: str
    name: str
    created_at: str
    markdown: str = ""
    note: str = ""
    char_count: int = 0
    line_count: int = 0
    title_snapshot: dict[str, Any] = field(default_factory=dict)

    def __post_init__(self) -> None:
        self.id = sanitize_snapshot_id(self.id)
        self.name = (self.name or "").strip() or "Снимок"
        if not self.created_at:
            self.created_at = datetime.now(timezone.utc).isoformat(timespec="seconds")
        if self.markdown and self.char_count == 0:
            self.char_count = len(self.markdown)
        if self.markdown and self.line_count == 0:
            self.line_count = len(self.markdown.splitlines())

    def to_meta_dict(self) -> dict[str, Any]:
        """Сериализовать лёгкие метаданные снимка для ``snapshots/index.json``."""
        payload: dict[str, Any] = {
            "id": self.id,
            "name": self.name,
            "created_at": self.created_at,
            "note": self.note,
            "char_count": len(self.markdown) if self.markdown else int(self.char_count),
            "line_count": len(self.markdown.splitlines()) if self.markdown else int(self.line_count),
        }
        if self.title_snapshot:
            payload["title_snapshot"] = strip_secret_fields(dict(self.title_snapshot))
        return payload

    @classmethod
    def from_meta_dict(cls, data: dict[str, Any], markdown: str = "") -> "ProjectSnapshot":
        raw_title = data.get("title_snapshot")
        title_snap = dict(raw_title) if isinstance(raw_title, dict) else {}
        return cls(
            id=str(data.get("id", "")),
            name=str(data.get("name", "Снимок")),
            created_at=str(data.get("created_at", "")),
            markdown=markdown,
            note=str(data.get("note", "")),
            char_count=int(data.get("char_count", len(markdown))),
            line_count=int(data.get("line_count", len(markdown.splitlines()))),
            title_snapshot=title_snap,
        )


@dataclass
class DiffRow:
    """Одна строка side-by-side сравнения двух версий текста."""

    tag: str  # "equal" | "replace" | "delete" | "insert"
    old_line_no: int | None
    old_text: str
    new_line_no: int | None
    new_text: str


def _normalize_title_snapshot(title: Any) -> dict[str, Any]:
    if title is None:
        return {}
    if hasattr(title, "to_dict") and callable(title.to_dict):
        return strip_secret_fields(dict(title.to_dict()))
    if isinstance(title, dict):
        return strip_secret_fields(dict(title))
    return {}


def create_snapshot(
    snapshots: list[ProjectSnapshot],
    name: str,
    markdown: str,
    *,
    note: str = "",
    title: Any = None,
    max_snapshots: int = MAX_SNAPSHOTS,
) -> ProjectSnapshot:
    """Создать и добавить новый снимок в список (с соблюдением лимита ``max_snapshots``)."""
    now = datetime.now(timezone.utc)
    snap_id = f"snap_{now.strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:6]}"
    text = markdown or ""
    snap = ProjectSnapshot(
        id=snap_id,
        name=(name or "").strip() or f"Снимок {now.strftime('%d.%m %H:%M')}",
        created_at=now.isoformat(timespec="seconds"),
        markdown=text,
        note=(note or "").strip(),
        char_count=len(text),
        line_count=len(text.splitlines()),
        title_snapshot=_normalize_title_snapshot(title),
    )
    snapshots.append(snap)
    limit = max(1, int(max_snapshots))
    while len(snapshots) > limit:
        snapshots.pop(0)
    return snap


def get_snapshot(
    snapshots: Sequence[ProjectSnapshot],
    snapshot_id: str,
) -> ProjectSnapshot | None:
    """Найти снимок по ID."""
    for snap in snapshots:
        if snap.id == snapshot_id:
            return snap
    return None


def delete_snapshot(snapshots: list[ProjectSnapshot], snapshot_id: str) -> bool:
    """Удалить снимок по ID. Возвращает True, если снимок был найден и удалён."""
    for idx, snap in enumerate(snapshots):
        if snap.id == snapshot_id:
            snapshots.pop(idx)
            return True
    return False


def restore_snapshot(
    snapshots: list[ProjectSnapshot],
    snapshot_id: str,
    current_markdown: str,
    *,
    current_title: Any = None,
    create_backup: bool = True,
    max_snapshots: int = MAX_SNAPSHOTS,
) -> tuple[ProjectSnapshot, ProjectSnapshot | None]:
    """Подготовить откат к указанному снимку.

    Если ``create_backup=True`` и текущий текст отличается от целевого снимка,
    автоматически создаётся страховочный снимок «Авто-бэкап перед откатом».
    Возвращает кортеж ``(целевой_снимок, страховочный_снимок_или_None)``.
    """
    target = get_snapshot(snapshots, snapshot_id)
    if target is None:
        raise KeyError(f"Снимок не найден: {snapshot_id}")

    backup: ProjectSnapshot | None = None
    if create_backup and (current_markdown or "") != target.markdown:
        backup = create_snapshot(
            snapshots,
            "Авто-бэкап перед откатом",
            current_markdown or "",
            note=f"Создан автоматически перед восстановлением «{target.name}»",
            title=current_title,
            max_snapshots=max_snapshots,
        )
    return target, backup


def compute_unified_diff(
    old_text: str,
    new_text: str,
    *,
    from_label: str = "Снимок",
    to_label: str = "Текущий текст",
    context_lines: int = 3,
) -> str:
    """Построить построчный ``unified_diff`` между двумя текстами."""
    old_lines = (old_text or "").splitlines(keepends=True)
    new_lines = (new_text or "").splitlines(keepends=True)
    diff_iter = difflib.unified_diff(
        old_lines,
        new_lines,
        fromfile=from_label,
        tofile=to_label,
        n=max(0, int(context_lines)),
    )
    return "".join(diff_iter)


def compute_side_by_side_diff(old_text: str, new_text: str) -> list[DiffRow]:
    """Построить side-by-side построчное сравнение двух версий текста."""
    old_lines = (old_text or "").splitlines()
    new_lines = (new_text or "").splitlines()
    matcher = difflib.SequenceMatcher(a=old_lines, b=new_lines)
    rows: list[DiffRow] = []

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            for k in range(i2 - i1):
                rows.append(
                    DiffRow(
                        tag="equal",
                        old_line_no=i1 + k + 1,
                        old_text=old_lines[i1 + k],
                        new_line_no=j1 + k + 1,
                        new_text=new_lines[j1 + k],
                    )
                )
        elif tag == "replace":
            span = max(i2 - i1, j2 - j1)
            for k in range(span):
                has_old = (i1 + k) < i2
                has_new = (j1 + k) < j2
                rows.append(
                    DiffRow(
                        tag="replace",
                        old_line_no=(i1 + k + 1) if has_old else None,
                        old_text=old_lines[i1 + k] if has_old else "",
                        new_line_no=(j1 + k + 1) if has_new else None,
                        new_text=new_lines[j1 + k] if has_new else "",
                    )
                )
        elif tag == "delete":
            for k in range(i2 - i1):
                rows.append(
                    DiffRow(
                        tag="delete",
                        old_line_no=i1 + k + 1,
                        old_text=old_lines[i1 + k],
                        new_line_no=None,
                        new_text="",
                    )
                )
        elif tag == "insert":
            for k in range(j2 - j1):
                rows.append(
                    DiffRow(
                        tag="insert",
                        old_line_no=None,
                        old_text="",
                        new_line_no=j1 + k + 1,
                        new_text=new_lines[j1 + k],
                    )
                )
    return rows


def diff_stats(old_text: str, new_text: str) -> dict[str, int]:
    """Посчитать число добавленных, удалённых и изменённых строк."""
    rows = compute_side_by_side_diff(old_text, new_text)
    added = sum(1 for r in rows if r.tag == "insert")
    removed = sum(1 for r in rows if r.tag == "delete")
    changed = sum(1 for r in rows if r.tag == "replace")
    return {"added": added, "removed": removed, "changed": changed}
