"""Синхронизация кодовых слотов с папкой проекта и генератор дерева каталогов (без PySide6)."""

from __future__ import annotations

from dataclasses import dataclass, field
import fnmatch
from pathlib import Path
import shutil
from typing import AbstractSet, Mapping, Sequence

from core.code_highlighter import count_code_lines, validate_line_range
from core.models import BlockType, DocBlock, ReportDocument
from core.project_io import compute_file_hash

DEFAULT_EXCLUDED_DIRS: frozenset[str] = frozenset(
    {
        ".git",
        ".venv",
        "venv",
        "__pycache__",
        "node_modules",
        "dist",
        "build",
        ".pytest_cache",
        ".idea",
        ".vscode",
        ".mypy_cache",
        ".ruff_cache",
        ".hg",
        ".svn",
    }
)


@dataclass
class ProjectSyncSummary:
    """Сводка синхронизации кодовых слотов с папкой исходного проекта."""

    updated: int = 0
    auto_bound: int = 0
    unchanged: int = 0
    missing: int = 0
    updated_slots: list[str] = field(default_factory=list)
    slice_warnings: list[str] = field(default_factory=list)

    def format_summary(self) -> str:
        parts = [
            f"обновлено: {self.updated}",
            f"автопривязано: {self.auto_bound}",
            f"без изменений: {self.unchanged}",
            f"не найдено: {self.missing}",
        ]
        if self.slice_warnings:
            parts.append(f"предупреждений по срезам: {len(self.slice_warnings)}")
        return "Синхронизация с проектом — " + ", ".join(parts)


def make_portable_source_path(file_path: Path | str, project_dir: Path | str | None) -> str:
    """Вернуть относительный POSIX-путь внутри ``project_dir`` или абсолютный путь."""
    p = Path(file_path).resolve()
    if project_dir:
        try:
            root = Path(project_dir).resolve()
            if p.is_relative_to(root):
                return p.relative_to(root).as_posix()
        except (OSError, ValueError):
            pass
    return str(p)


def safe_resolve_under_root(project_dir: Path | str, raw_path: str) -> Path | None:
    """Безопасно разрешить относительный или абсолютный путь к файлу исходника.

    Для относительных путей блокируется выход за пределы ``project_dir`` (path traversal).
    """
    raw = (raw_path or "").strip()
    if not raw:
        return None
    root = Path(project_dir).resolve()
    candidate = Path(raw)
    if candidate.is_absolute():
        try:
            resolved = candidate.resolve()
        except OSError:
            return None
        return resolved if resolved.is_file() else None

    try:
        resolved = (root / candidate).resolve()
    except OSError:
        return None
    if not resolved.is_relative_to(root):
        return None
    return resolved if resolved.is_file() else None


def _find_unique_file_by_name(
    root: Path,
    filename: str,
    *,
    excluded_names: AbstractSet[str] = DEFAULT_EXCLUDED_DIRS,
    max_scanned: int = 5000,
) -> Path | None:
    target = filename.strip().lower()
    if not target or "/" in filename or "\\" in filename:
        return None
    matches: list[Path] = []
    scanned = 0
    stack = [root]
    while stack:
        current = stack.pop()
        try:
            entries = sorted(current.iterdir(), key=lambda p: p.name.lower())
        except OSError:
            continue
        for entry in entries:
            scanned += 1
            if scanned > max_scanned:
                return matches[0] if len(matches) == 1 else None
            if entry.is_dir():
                if entry.name not in excluded_names:
                    stack.append(entry)
            elif entry.is_file() and entry.name.lower() == target:
                matches.append(entry)
                if len(matches) > 1:
                    return None
    return matches[0] if len(matches) == 1 else None


def _read_text_for_line_count(path: Path) -> str | None:
    try:
        raw = path.read_bytes()
    except OSError:
        return None
    for enc in ("utf-8-sig", "utf-8", "cp1251"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def sync_project_code_slots(
    doc: ReportDocument,
    project_dir: Path | str,
    assets: Mapping[str, Sequence[str]],
    asset_sources: Mapping[str, Sequence[str]],
    *,
    file_hashes: dict[str, str] | None = None,
    auto_bind_empty: bool = True,
) -> tuple[dict[str, list[str]], dict[str, list[str]], ProjectSyncSummary]:
    """Синхронизировать кодовые слоты отчёта с папкой ``project_dir``.

    - Для уже привязанных файлов поддерживает относительные (от ``project_dir``)
      и абсолютные пути, копирует обновлённое содержимое при изменении хэша и
      сохраняет переносимый относительный путь в ``asset_sources``.
    - При ``auto_bind_empty=True`` пытается автоподвязать пустые кодовые слоты
      по ``file_hint`` из маркера ``[ВСТАВИТЬ ТЕКСТ ФАЙЛА ...]``.
    - Проверяет границы всех срезов ``:start-end`` после обновления файлов.
    """
    root = Path(project_dir).resolve()
    summary = ProjectSyncSummary()
    new_assets: dict[str, list[str]] = {k: list(v) for k, v in assets.items()}
    new_sources: dict[str, list[str]] = {k: list(v) for k, v in asset_sources.items()}
    hashes = file_hashes if file_hashes is not None else {}

    blocks_by_slot: dict[str, list[DocBlock]] = {}
    for block in doc.blocks:
        if block.block_type == BlockType.EXTERNAL_LISTING and block.slot_id:
            blocks_by_slot.setdefault(block.slot_id, []).append(block)

    for slot in doc.slots:
        if slot.kind != "listing":
            continue
        slot_id = slot.slot_id
        cur_paths = list(new_assets.get(slot_id, []))
        cur_srcs = list(new_sources.get(slot_id, []))
        slot_blocks = blocks_by_slot.get(slot_id, [])
        slot_changed = False
        resolved_target_file: Path | None = None

        if cur_paths:
            for idx, current_str in enumerate(cur_paths):
                src_hint = cur_srcs[idx].strip() if idx < len(cur_srcs) else ""
                if not src_hint:
                    # Если source не задан, но current_str указывает на существующий файл — считаем его источником
                    src_hint = current_str.strip()
                resolved = safe_resolve_under_root(root, src_hint)
                if resolved is None:
                    summary.missing += 1
                    continue
                resolved_target_file = resolved
                portable = make_portable_source_path(resolved, root)
                while len(cur_srcs) <= idx:
                    cur_srcs.append("")
                cur_srcs[idx] = portable

                src_hash = compute_file_hash(resolved)
                if src_hash is None:
                    summary.missing += 1
                    continue

                cur_path = Path(current_str)
                same_file = False
                if cur_path.is_file():
                    try:
                        same_file = cur_path.resolve() == resolved.resolve()
                    except OSError:
                        same_file = str(cur_path) == str(resolved)

                hash_key = f"{slot_id}::{idx}::{current_str}"
                if same_file:
                    prev_hash = hashes.get(hash_key)
                    if prev_hash is not None and prev_hash != src_hash:
                        summary.updated += 1
                        slot_changed = True
                    else:
                        summary.unchanged += 1
                    hashes[hash_key] = src_hash
                else:
                    cur_hash = compute_file_hash(cur_path)
                    if cur_hash != src_hash:
                        try:
                            if cur_path.parent.is_dir():
                                shutil.copy2(resolved, cur_path)
                            else:
                                cur_paths[idx] = str(resolved)
                        except OSError:
                            cur_paths[idx] = str(resolved)
                        summary.updated += 1
                        slot_changed = True
                        hashes[f"{slot_id}::{idx}::{cur_paths[idx]}"] = src_hash
                    else:
                        summary.unchanged += 1
                        hashes[hash_key] = src_hash

            new_assets[slot_id] = cur_paths
            if any(cur_srcs):
                new_sources[slot_id] = cur_srcs
        elif auto_bind_empty:
            hint = ""
            for b in slot_blocks:
                raw_h = str(b.meta.get("file_hint") or "").strip()
                if raw_h:
                    hint = raw_h
                    break
            matched: Path | None = None
            if hint:
                # 1. Прямое совпадение по относительному пути от корня проекта
                matched = safe_resolve_under_root(root, hint.replace("\\", "/"))
                # 2. Если указано только имя файла — уникальный поиск в дереве проекта
                if matched is None and "/" not in hint and "\\" not in hint:
                    matched = _find_unique_file_by_name(root, hint)
            if matched is not None:
                portable = make_portable_source_path(matched, root)
                new_assets[slot_id] = [str(matched)]
                new_sources[slot_id] = [portable]
                digest = compute_file_hash(matched)
                if digest is not None:
                    hashes[f"{slot_id}::0::{matched}"] = digest
                resolved_target_file = matched
                summary.auto_bound += 1
                slot_changed = True
            else:
                summary.missing += 1

        if slot_changed:
            summary.updated_slots.append(slot_id)

        # Проверка границ срезов :start-end после синхронизации
        if resolved_target_file is not None and slot_blocks:
            code_text = _read_text_for_line_count(resolved_target_file)
            if code_text is not None:
                total_lines = count_code_lines(code_text)
                for b in slot_blocks:
                    l_start = b.meta.get("line_start")
                    l_end = b.meta.get("line_end")
                    if l_start is None and l_end is None:
                        continue
                    err = validate_line_range(total_lines, l_start, l_end)
                    if err:
                        lbl = b.meta.get("file_hint") or resolved_target_file.name
                        summary.slice_warnings.append(f"{lbl}: {err}")

    return new_assets, new_sources, summary


# --------------------------------------------------------------------------
# Генератор дерева каталогов с лёгким stdlib-матчером .gitignore
# --------------------------------------------------------------------------


def parse_gitignore_patterns(root: Path | str) -> list[str]:
    """Прочитать паттерны из корневого ``.gitignore`` (если он существует)."""
    gi_path = Path(root) / ".gitignore"
    if not gi_path.is_file():
        return []
    try:
        raw = gi_path.read_text(encoding="utf-8", errors="ignore")
    except OSError:
        return []
    patterns: list[str] = []
    for line in raw.splitlines():
        s = line.strip()
        if not s or s.startswith("#"):
            continue
        patterns.append(s)
    return patterns


def _match_single_gitignore(rel_posix: str, name: str, is_dir: bool, pattern: str) -> bool:
    pat = pattern.strip()
    if not pat:
        return False
    dir_only = pat.endswith("/")
    if dir_only:
        if not is_dir:
            return False
        pat = pat.rstrip("/")
    anchored = pat.startswith("/")
    if anchored:
        pat = pat.lstrip("/")
    if pat.startswith("**/"):
        pat = pat[3:]
        anchored = False

    if "/" in pat or anchored:
        return fnmatch.fnmatchcase(rel_posix, pat) or (
            is_dir and fnmatch.fnmatchcase(rel_posix + "/", pat + "/")
        )
    return fnmatch.fnmatchcase(name, pat)


def is_ignored_path(
    rel_posix: str,
    *,
    is_dir: bool,
    patterns: Sequence[str] = (),
    excluded_names: AbstractSet[str] = DEFAULT_EXCLUDED_DIRS,
) -> bool:
    """Проверить, исключается ли путь дефолтными правилами или ``.gitignore``."""
    parts = [p for p in rel_posix.split("/") if p]
    name = parts[-1] if parts else rel_posix
    if name in excluded_names:
        return True
    ignored = False
    for raw_pat in patterns:
        negated = raw_pat.startswith("!")
        pat = raw_pat[1:] if negated else raw_pat
        if _match_single_gitignore(rel_posix, name, is_dir, pat):
            ignored = not negated
    return ignored


def build_directory_tree(
    root: Path | str,
    *,
    max_depth: int = 3,
    max_lines: int = 200,
    use_gitignore: bool = True,
    ascii_mode: bool = False,
    extra_excludes: Sequence[str] = (),
) -> str:
    """Построить текстовое дерево каталогов для вставки в ГОСТ-листинг."""
    root_path = Path(root).resolve()
    if not root_path.is_dir():
        raise FileNotFoundError(f"Папка проекта не найдена: {root_path}")

    excluded = set(DEFAULT_EXCLUDED_DIRS)
    for item in extra_excludes:
        if item.strip():
            excluded.add(item.strip())

    patterns = parse_gitignore_patterns(root_path) if use_gitignore else []
    if ascii_mode:
        branch_mid, branch_last, pipe, space = "|-- ", "\\-- ", "|   ", "    "
    else:
        branch_mid, branch_last, pipe, space = "├── ", "└── ", "│   ", "    "

    lines: list[str] = [f"{root_path.name}/"]
    truncated = False
    limit = max(2, int(max_lines))

    def _walk(current: Path, prefix: str, depth: int) -> None:
        nonlocal truncated
        if truncated or depth > max_depth:
            return
        try:
            raw_entries = list(current.iterdir())
        except OSError:
            return

        filtered: list[Path] = []
        for entry in raw_entries:
            try:
                is_dir = entry.is_dir()
                rel_posix = entry.relative_to(root_path).as_posix()
            except (OSError, ValueError):
                continue
            if is_ignored_path(rel_posix, is_dir=is_dir, patterns=patterns, excluded_names=excluded):
                continue
            filtered.append(entry)

        filtered.sort(key=lambda p: (not p.is_dir(), p.name.lower()))
        for idx, entry in enumerate(filtered):
            if len(lines) >= limit:
                truncated = True
                return
            is_last = idx == len(filtered) - 1
            connector = branch_last if is_last else branch_mid
            is_dir = entry.is_dir()
            display_name = f"{entry.name}/" if is_dir else entry.name
            lines.append(f"{prefix}{connector}{display_name}")
            if is_dir and depth < max_depth:
                child_prefix = prefix + (space if is_last else pipe)
                _walk(entry, child_prefix, depth + 1)

    _walk(root_path, "", 1)
    if truncated:
        lines.append(f"... (показано {len(lines)} строк, остальное скрыто)")
    return "\n".join(lines)


def format_directory_tree_listing(
    tree_text: str,
    caption: str = "Структура каталогов проекта",
) -> str:
    """Оформить дерево каталогов в готовый ГОСТ-листинг Markdown."""
    clean_cap = (caption or "Структура каталогов проекта").strip().rstrip(".")
    return f"Листинг – {clean_cap}\n\n```text\n{tree_text.rstrip()}\n```\n"
