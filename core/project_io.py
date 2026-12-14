"""Save and load .gostrep project draft files."""

from __future__ import annotations

import json
from pathlib import Path

from core.models import ProjectDraft


PROJECT_EXTENSION = ".gostrep"


def save_project(draft: ProjectDraft, path: Path | str) -> Path:
    """Serialize a ProjectDraft to a UTF-8 JSON .gostrep file."""
    file_path = Path(path)
    if file_path.suffix.lower() != PROJECT_EXTENSION:
        file_path = file_path.with_suffix(PROJECT_EXTENSION)
    file_path.parent.mkdir(parents=True, exist_ok=True)
    payload = json.dumps(draft.to_dict(), ensure_ascii=False, indent=2)
    file_path.write_text(payload + "\n", encoding="utf-8")
    return file_path


def load_project(path: Path | str) -> ProjectDraft:
    """Load a ProjectDraft from a .gostrep JSON file."""
    file_path = Path(path)
    raw = json.loads(file_path.read_text(encoding="utf-8"))
    if not isinstance(raw, dict):
        raise ValueError(f"Invalid .gostrep file format: {file_path}")
    return ProjectDraft.from_dict(raw)
