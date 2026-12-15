"""Preset storage for student defaults, teachers, and courses."""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from core.paths import get_data_path


DEFAULT_PRESETS_PATH = get_data_path("presets.json")


@dataclass
class StudentDefaults:
    """Default student profile for title pages."""

    student_name: str = "Е. В. Авдошин"
    student_group: str = "4517"
    department: str = "41"
    year: str = "2026"

    def to_dict(self) -> dict[str, str]:
        return {
            "student_name": self.student_name,
            "student_group": self.student_group,
            "department": self.department,
            "year": self.year,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> StudentDefaults:
        if not data:
            return cls()
        defaults = cls()
        return cls(
            student_name=str(data.get("student_name", defaults.student_name)),
            student_group=str(data.get("student_group", defaults.student_group)),
            department=str(data.get("department", defaults.department)),
            year=str(data.get("year", defaults.year)),
        )


@dataclass
class TeacherPreset:
    """Saved teacher entry."""

    name: str
    position: str = "Старший преподаватель"

    def to_dict(self) -> dict[str, str]:
        return {"name": self.name, "position": self.position}

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> TeacherPreset:
        return cls(
            name=str(data.get("name", "")).strip(),
            position=str(data.get("position", "Старший преподаватель")).strip(),
        )


@dataclass
class CoursePreset:
    """Saved course/discipline entry."""

    name: str
    label: str = "по дисциплине:"

    def to_dict(self) -> dict[str, str]:
        return {"name": self.name, "label": self.label}

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> CoursePreset:
        return cls(
            name=str(data.get("name", "")).strip(),
            label=str(data.get("label", "по дисциплине:")).strip(),
        )


@dataclass
class PresetsStore:
    """Container for user presets persisted in data/presets.json."""

    student: StudentDefaults = field(default_factory=StudentDefaults)
    teachers: list[TeacherPreset] = field(default_factory=list)
    courses: list[CoursePreset] = field(default_factory=list)

    def add_teacher(self, name: str, position: str) -> TeacherPreset:
        clean_name = name.strip()
        clean_position = position.strip()
        if not clean_name:
            raise ValueError("Teacher name must not be empty")
        for existing in self.teachers:
            if existing.name.casefold() == clean_name.casefold():
                existing.position = clean_position
                return existing
        item = TeacherPreset(name=clean_name, position=clean_position)
        self.teachers.append(item)
        return item

    def remove_teacher(self, name: str) -> bool:
        target = name.strip().casefold()
        before = len(self.teachers)
        self.teachers = [t for t in self.teachers if t.name.casefold() != target]
        return len(self.teachers) < before

    def add_course(self, name: str, label: str = "по дисциплине:") -> CoursePreset:
        clean_name = name.strip()
        clean_label = label.strip() or "по дисциплине:"
        if not clean_name:
            raise ValueError("Course name must not be empty")
        for existing in self.courses:
            if existing.name.casefold() == clean_name.casefold():
                existing.label = clean_label
                return existing
        item = CoursePreset(name=clean_name, label=clean_label)
        self.courses.append(item)
        return item

    def remove_course(self, name: str) -> bool:
        target = name.strip().casefold()
        before = len(self.courses)
        self.courses = [c for c in self.courses if c.name.casefold() != target]
        return len(self.courses) < before

    def to_dict(self) -> dict[str, Any]:
        return {
            "student": self.student.to_dict(),
            "teachers": [t.to_dict() for t in self.teachers],
            "courses": [c.to_dict() for c in self.courses],
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> PresetsStore:
        if not data:
            return default_presets()
        return cls(
            student=StudentDefaults.from_dict(data.get("student")),
            teachers=[
                TeacherPreset.from_dict(item)
                for item in data.get("teachers", [])
                if isinstance(item, dict) and str(item.get("name", "")).strip()
            ],
            courses=[
                CoursePreset.from_dict(item)
                for item in data.get("courses", [])
                if isinstance(item, dict) and str(item.get("name", "")).strip()
            ],
        )


def default_presets() -> PresetsStore:
    """Return initial presets with GUAP student defaults."""
    return PresetsStore(
        student=StudentDefaults(
            student_name="Е. В. Авдошин",
            student_group="4517",
            department="41",
            year="2026",
        ),
        teachers=[],
        courses=[],
    )


def load_presets(path: Path | str = DEFAULT_PRESETS_PATH) -> PresetsStore:
    """Load presets from JSON file, returning defaults if missing."""
    file_path = Path(path)
    if not file_path.exists():
        return default_presets()
    raw = json.loads(file_path.read_text(encoding="utf-8"))
    if not isinstance(raw, dict):
        return default_presets()
    return PresetsStore.from_dict(raw)


def save_presets(
    presets: PresetsStore,
    path: Path | str = DEFAULT_PRESETS_PATH,
) -> Path:
    """Save presets to JSON file with UTF-8 encoding."""
    file_path = Path(path)
    file_path.parent.mkdir(parents=True, exist_ok=True)
    payload = json.dumps(presets.to_dict(), ensure_ascii=False, indent=2)
    file_path.write_text(payload + "\n", encoding="utf-8")
    return file_path
