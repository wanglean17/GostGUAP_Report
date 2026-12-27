"""Save and load .gostrep project draft files (ZIP v2 container + legacy JSON v1)."""

from __future__ import annotations

import atexit
from dataclasses import dataclass, field
from datetime import datetime, timezone
import hashlib
import json
import os
from pathlib import Path, PurePosixPath, PureWindowsPath
import re
import shutil
import tempfile
from typing import Mapping, Sequence
import zipfile

from core.security import (
    ZipSecurityError,
    is_zip_symlink,
    strip_secret_fields,
    validate_zip_archive,
    validate_zip_member_path,
)
from core.mermaid_renderer import (
    DEFAULT_MERMAID_CACHE_DIR,
    extract_mermaid_blocks_from_markdown,
    find_cached_mermaid_png,
    mermaid_cache_key,
)
from core.models import ProjectDraft
from core.snapshots import (
    MAX_SNAPSHOTS,
    SNAPSHOTS_INDEX_NAME,
    SNAPSHOTS_PREFIX,
    ProjectSnapshot,
    is_valid_snapshot_id,
    sanitize_snapshot_id,
)
from core.version import APP_VERSION


PROJECT_EXTENSION = ".gostrep"
FORMAT_VERSION = 2
LEGACY_FORMAT_VERSION = 1

MANIFEST_NAME = "manifest.json"
PROJECT_JSON_NAME = "project.json"
ASSETS_PREFIX = "assets/"
MERMAID_CACHE_PREFIX = "assets/mermaid_cache/"

_IMAGE_EXTENSIONS: frozenset[str] = frozenset(
    {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp", ".tif", ".tiff", ".svg"}
)
_UNSAFE_FILENAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')
_WHITESPACE_RE = re.compile(r"\s+")

_ACTIVE_TEMP_DIRS: set[Path] = set()


class ProjectIOError(ValueError):
    """Raised when a .gostrep archive is malformed or unsafe."""


@dataclass
class ProjectSaveResult:
    """Result metadata returned by save_project_bundle()."""

    path: Path
    format_version: int = FORMAT_VERSION
    packed_files: int = 0
    deduplicated_files: int = 0
    warnings: list[str] = field(default_factory=list)


@dataclass
class ProjectLoadResult:
    """Result metadata returned by load_project_bundle()."""

    draft: ProjectDraft
    path: Path
    format_version: int = FORMAT_VERSION
    temp_dir: Path | None = None
    mermaid_cache_dir: Path | None = None
    warnings: list[str] = field(default_factory=list)


@dataclass
class AssetRefreshSummary:
    """Summary of refreshing attached assets from their disk source_path."""

    updated: int = 0
    unchanged: int = 0
    missing: int = 0
    updated_slots: list[str] = field(default_factory=list)

    def format_summary(self) -> str:
        return (
            f"Обновлено: {self.updated}, "
            f"без изменений: {self.unchanged}, "
            f"исходник на диске не найден: {self.missing}"
        )


def compute_file_hash(path: Path | str) -> str | None:
    """Return SHA-256 hex digest for an existing file or None."""
    p = Path(path)
    if not p.is_file():
        return None
    try:
        return _sha256_file(p)
    except OSError:
        return None


def refresh_assets_from_disk(
    assets: Mapping[str, Sequence[str]],
    asset_sources: Mapping[str, Sequence[str]],
    *,
    file_hashes: dict[str, str] | None = None,
) -> tuple[dict[str, list[str]], AssetRefreshSummary]:
    """Refresh attached assets whose disk ``source_path`` has changed.

    Entries without a ``source_path`` (for example, clipboard pastes or
    screenshots modified in the built-in image editor) are never overwritten.
    """
    summary = AssetRefreshSummary()
    updated_assets: dict[str, list[str]] = {
        slot_id: list(paths) for slot_id, paths in assets.items()
    }
    hashes = file_hashes if file_hashes is not None else {}

    for slot_id, paths in updated_assets.items():
        sources = list(asset_sources.get(slot_id, []))
        slot_changed = False

        for idx, current_str in enumerate(paths):
            src_str = sources[idx].strip() if idx < len(sources) else ""
            if not src_str:
                continue

            src_path = Path(src_str)
            if not src_path.is_file():
                summary.missing += 1
                continue

            try:
                src_hash = _sha256_file(src_path)
            except OSError:
                summary.missing += 1
                continue

            cur_path = Path(current_str)
            same_file = False
            if cur_path.is_file():
                try:
                    same_file = cur_path.resolve() == src_path.resolve()
                except OSError:
                    same_file = str(cur_path) == str(src_path)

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
                            shutil.copy2(src_path, cur_path)
                        else:
                            paths[idx] = str(src_path.resolve())
                    except OSError:
                        paths[idx] = str(src_path.resolve())
                    summary.updated += 1
                    slot_changed = True
                    hashes[f"{slot_id}::{idx}::{paths[idx]}"] = src_hash
                else:
                    summary.unchanged += 1
                    hashes[hash_key] = src_hash

        if slot_changed:
            summary.updated_slots.append(slot_id)

    return updated_assets, summary


def cleanup_temp_dir(temp_dir: Path | str | None) -> None:
    """Safely remove a managed session extraction directory."""
    if temp_dir is None:
        return
    resolved = Path(temp_dir).resolve()
    _ACTIVE_TEMP_DIRS.discard(resolved)
    if resolved.exists():
        shutil.rmtree(resolved, ignore_errors=True)


def cleanup_all_temp_dirs() -> None:
    """Remove all managed session extraction directories created in this process."""
    for path in list(_ACTIVE_TEMP_DIRS):
        cleanup_temp_dir(path)


atexit.register(cleanup_all_temp_dirs)


def is_zip_project(path: Path | str) -> bool:
    """Return True if *path* is an existing ZIP-based .gostrep container."""
    file_path = Path(path)
    return file_path.is_file() and zipfile.is_zipfile(file_path)


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        while True:
            chunk = fh.read(65536)
            if not chunk:
                break
            digest.update(chunk)
    return digest.hexdigest()


def _sanitize_filename(name: str) -> str:
    base = Path(name).name
    parsed = Path(base)
    raw_stem = parsed.stem
    raw_suffix = parsed.suffix

    stem = _UNSAFE_FILENAME_RE.sub("_", raw_stem)
    stem = _WHITESPACE_RE.sub("_", stem).strip("._")
    if not stem or stem in {".", ".."}:
        stem = "file"
    if len(stem) > 80:
        stem = stem[:80].rstrip("._") or "file"

    suffix = _UNSAFE_FILENAME_RE.sub("", raw_suffix)
    suffix = _WHITESPACE_RE.sub("", suffix)
    if len(suffix) > 16:
        suffix = suffix[:16]

    return f"{stem}{suffix}"


def _asset_category(path: Path) -> str:
    if path.suffix.lower() in _IMAGE_EXTENSIONS:
        return "images"
    return "files"


def _make_unique_archive_path(
    category: str,
    hash8: str,
    safe_name: str,
    used_paths: set[str],
) -> str:
    candidate = f"assets/{category}/{hash8}_{safe_name}"
    if candidate not in used_paths:
        return candidate

    parsed = PurePosixPath(safe_name)
    stem = parsed.stem
    suffix = parsed.suffix
    counter = 2
    while True:
        alt = f"assets/{category}/{hash8}_{stem}_{counter}{suffix}"
        if alt not in used_paths:
            return alt
        counter += 1


def _validate_zip_member_path(member_name: str, extract_root: Path) -> Path:
    """Validate an archive member path against Zip Slip and return its target Path."""
    try:
        return validate_zip_member_path(
            member_name, extract_root, archive_label="архиве .gostrep"
        )
    except ZipSecurityError as exc:
        raise ProjectIOError(str(exc)) from exc


def _is_zip_symlink(info: zipfile.ZipInfo) -> bool:
    return is_zip_symlink(info)


def _resolve_source_file(raw_path: str, base_dir: Path | None) -> Path:
    candidate = Path(raw_path)
    if not candidate.is_absolute() and base_dir is not None:
        return (base_dir / candidate).resolve()
    return candidate


def save_project_bundle(
    draft: ProjectDraft,
    path: Path | str,
    *,
    base_dir: Path | str | None = None,
    mermaid_cache_dirs: Sequence[Path | str] | None = None,
) -> ProjectSaveResult:
    """Atomically save a ProjectDraft as a self-contained ZIP v2 .gostrep archive."""
    file_path = Path(path)
    if file_path.suffix.lower() != PROJECT_EXTENSION:
        file_path = file_path.with_suffix(PROJECT_EXTENSION)
    file_path.parent.mkdir(parents=True, exist_ok=True)

    resolved_base = Path(base_dir).resolve() if base_dir is not None else None
    warnings: list[str] = []
    packed_files = 0
    deduplicated_files = 0

    digest_to_arcpath: dict[str, str] = {}
    used_arcpaths: set[str] = set()
    files_to_write: list[tuple[Path, str]] = []
    serialized_assets: dict[str, list[str]] = {}
    serialized_sources: dict[str, list[str]] = {}

    for slot_id, paths in draft.assets.items():
        slot_entries: list[str] = []
        slot_source_entries: list[str] = []
        raw_sources = draft.asset_sources.get(slot_id, [])
        for idx, raw_p in enumerate(paths):
            if not raw_p:
                continue
            src_hint = raw_sources[idx].strip() if idx < len(raw_sources) else ""
            src = _resolve_source_file(raw_p, resolved_base)
            if not src.is_file():
                warnings.append(
                    f"Файл не найден и не упакован (слот «{slot_id}»): {raw_p}"
                )
                slot_entries.append(raw_p)
                slot_source_entries.append(src_hint)
                continue

            digest = _sha256_file(src)
            if digest in digest_to_arcpath:
                arcpath = digest_to_arcpath[digest]
                deduplicated_files += 1
            else:
                category = _asset_category(src)
                safe_name = _sanitize_filename(src.name)
                arcpath = _make_unique_archive_path(
                    category, digest[:8], safe_name, used_arcpaths
                )
                digest_to_arcpath[digest] = arcpath
                used_arcpaths.add(arcpath)
                files_to_write.append((src, arcpath))
                packed_files += 1

            slot_entries.append(arcpath)
            slot_source_entries.append(src_hint)
        serialized_assets[slot_id] = slot_entries
        if any(slot_source_entries):
            serialized_sources[slot_id] = slot_source_entries

    # Упаковываем кэшированные PNG диаграмм Mermaid, используемых в draft.markdown
    cache_dirs: list[Path | str] = (
        list(mermaid_cache_dirs)
        if mermaid_cache_dirs is not None
        else [DEFAULT_MERMAID_CACHE_DIR]
    )
    seen_mermaid_keys: set[str] = set()
    for m_code in extract_mermaid_blocks_from_markdown(draft.markdown):
        m_key = mermaid_cache_key(m_code)
        if m_key in seen_mermaid_keys:
            continue
        seen_mermaid_keys.add(m_key)
        cached_png = find_cached_mermaid_png(m_code, cache_dirs)
        if cached_png is not None and cached_png.is_file():
            arcpath = f"{MERMAID_CACHE_PREFIX}{m_key}.png"
            if arcpath not in used_arcpaths:
                used_arcpaths.add(arcpath)
                files_to_write.append((cached_png, arcpath))
                packed_files += 1

    project_payload = strip_secret_fields(draft.to_dict())
    project_payload["assets"] = serialized_assets
    if serialized_sources:
        project_payload["asset_sources"] = serialized_sources
    else:
        project_payload.pop("asset_sources", None)

    manifest_payload = {
        "format_version": FORMAT_VERSION,
        "app_version": APP_VERSION,
        "saved_at": datetime.now(timezone.utc).isoformat(),
    }

    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{file_path.name}.",
        suffix=".tmp",
        dir=str(file_path.parent),
    )
    os.close(fd)
    tmp_path = Path(tmp_name)

    try:
        with zipfile.ZipFile(
            tmp_path,
            mode="w",
            compression=zipfile.ZIP_DEFLATED,
            compresslevel=6,
        ) as zf:
            zf.writestr(
                MANIFEST_NAME,
                json.dumps(manifest_payload, ensure_ascii=False, indent=2) + "\n",
            )
            zf.writestr(
                PROJECT_JSON_NAME,
                json.dumps(project_payload, ensure_ascii=False, indent=2) + "\n",
            )
            for src_path, arcpath in files_to_write:
                zf.write(src_path, arcname=arcpath)

            # Упаковка именованных снимков версий (N9) в snapshots/
            raw_snaps = list(getattr(draft, "snapshots", None) or [])
            if raw_snaps:
                trimmed = raw_snaps[-MAX_SNAPSHOTS:]
                index_entries: list[dict[str, object]] = []
                used_snap_ids: set[str] = set()
                for item in trimmed:
                    if isinstance(item, ProjectSnapshot):
                        snap = item
                    elif isinstance(item, dict):
                        snap = ProjectSnapshot.from_meta_dict(
                            item, str(item.get("markdown", ""))
                        )
                    else:
                        continue
                    sid = sanitize_snapshot_id(snap.id)
                    while sid in used_snap_ids:
                        sid = sanitize_snapshot_id(f"{sid}_1")
                    used_snap_ids.add(sid)
                    snap.id = sid
                    meta = snap.to_meta_dict()
                    meta["file"] = f"{SNAPSHOTS_PREFIX}{sid}.md"
                    index_entries.append(meta)
                    zf.writestr(
                        f"{SNAPSHOTS_PREFIX}{sid}.md",
                        (snap.markdown or "").encode("utf-8"),
                    )
                if index_entries:
                    zf.writestr(
                        SNAPSHOTS_INDEX_NAME,
                        json.dumps(
                            {"version": 1, "snapshots": index_entries},
                            ensure_ascii=False,
                            indent=2,
                        )
                        + "\n",
                    )

        os.replace(tmp_path, file_path)
    except BaseException:
        tmp_path.unlink(missing_ok=True)
        raise

    return ProjectSaveResult(
        path=file_path,
        format_version=FORMAT_VERSION,
        packed_files=packed_files,
        deduplicated_files=deduplicated_files,
        warnings=warnings,
    )


def _load_zip_project(
    file_path: Path,
    *,
    extract_dir: Path | str | None = None,
) -> ProjectLoadResult:
    warnings: list[str] = []
    created_temp_dir: Path | None = None

    with zipfile.ZipFile(file_path, mode="r") as zf:
        infos = zf.infolist()

        # First-pass validation of every member before touching the filesystem
        # (symlinks, Zip Slip, file count, total size and compression ratio limits).
        probe_root = Path(extract_dir).resolve() if extract_dir is not None else Path(
            tempfile.gettempdir()
        ).resolve() / "__gostguap_probe__"
        try:
            validate_zip_archive(
                zf,
                extract_root=probe_root,
                archive_label="архиве .gostrep",
            )
        except ZipSecurityError as exc:
            raise ProjectIOError(str(exc)) from exc

        names_set = {info.filename.replace("\\", "/") for info in infos}
        if PROJECT_JSON_NAME not in names_set:
            raise ProjectIOError(
                f"В архиве .gostrep отсутствует {PROJECT_JSON_NAME}: {file_path}"
            )

        format_version = FORMAT_VERSION
        if MANIFEST_NAME in names_set:
            raw_manifest = json.loads(zf.read(MANIFEST_NAME).decode("utf-8"))
            if not isinstance(raw_manifest, dict):
                raise ProjectIOError(f"Некорректный {MANIFEST_NAME} в {file_path}")
            format_version = int(raw_manifest.get("format_version", FORMAT_VERSION))

        raw_project = json.loads(zf.read(PROJECT_JSON_NAME).decode("utf-8"))
        if not isinstance(raw_project, dict):
            raise ProjectIOError(f"Некорректный {PROJECT_JSON_NAME} в {file_path}")
        draft = ProjectDraft.from_dict(raw_project)

        # Загрузка снимков версий (N9), если папка snapshots/ присутствует
        loaded_snapshots: list[ProjectSnapshot] = []
        if SNAPSHOTS_INDEX_NAME in names_set:
            try:
                raw_idx = json.loads(zf.read(SNAPSHOTS_INDEX_NAME).decode("utf-8"))
                entries = (
                    raw_idx.get("snapshots", [])
                    if isinstance(raw_idx, dict)
                    else (raw_idx if isinstance(raw_idx, list) else [])
                )
                for meta in entries[:MAX_SNAPSHOTS]:
                    if not isinstance(meta, dict):
                        continue
                    sid = str(meta.get("id", "")).strip()
                    if not is_valid_snapshot_id(sid):
                        continue
                    md_arc = f"{SNAPSHOTS_PREFIX}{sid}.md"
                    if md_arc in names_set:
                        md_text = zf.read(md_arc).decode("utf-8", errors="replace")
                    else:
                        md_text = ""
                    loaded_snapshots.append(ProjectSnapshot.from_meta_dict(meta, md_text))
            except (ValueError, KeyError, UnicodeDecodeError) as exc:
                warnings.append(f"Не удалось прочитать снимки версий в архиве: {exc}")
        draft.snapshots = loaded_snapshots

        if extract_dir is not None:
            target_root = Path(extract_dir).resolve()
            target_root.mkdir(parents=True, exist_ok=True)
        else:
            created_temp_dir = Path(
                tempfile.mkdtemp(prefix="gostguap_project_")
            ).resolve()
            _ACTIVE_TEMP_DIRS.add(created_temp_dir)
            target_root = created_temp_dir

        try:
            for info in infos:
                norm_name = info.filename.replace("\\", "/")
                if info.is_dir() or not norm_name.startswith(ASSETS_PREFIX):
                    continue
                dest = _validate_zip_member_path(norm_name, target_root)
                dest.parent.mkdir(parents=True, exist_ok=True)
                with zf.open(info, "r") as src_stream, dest.open("wb") as dst_stream:
                    shutil.copyfileobj(src_stream, dst_stream)

            restored_assets: dict[str, list[str]] = {}
            for slot_id, paths in draft.assets.items():
                restored_list: list[str] = []
                for raw_p in paths:
                    norm_p = raw_p.replace("\\", "/")
                    if norm_p.startswith(ASSETS_PREFIX):
                        dest = _validate_zip_member_path(norm_p, target_root)
                        if dest.is_file():
                            restored_list.append(str(dest))
                        else:
                            warnings.append(
                                f"Вложение отсутствует в архиве (слот «{slot_id}»): {raw_p}"
                            )
                            restored_list.append(raw_p)
                    else:
                        restored_list.append(raw_p)
                        if raw_p and not Path(raw_p).is_file():
                            warnings.append(
                                f"Внешний файл не найден на диске (слот «{slot_id}»): {raw_p}"
                            )
                restored_assets[slot_id] = restored_list

            draft.assets = restored_assets
        except BaseException:
            if created_temp_dir is not None:
                cleanup_temp_dir(created_temp_dir)
            raise

    mc_dir = target_root / "assets" / "mermaid_cache"
    return ProjectLoadResult(
        draft=draft,
        path=file_path,
        format_version=format_version,
        temp_dir=target_root,
        mermaid_cache_dir=mc_dir if mc_dir.is_dir() else None,
        warnings=warnings,
    )


def _load_legacy_json_project(file_path: Path) -> ProjectLoadResult:
    raw = json.loads(file_path.read_text(encoding="utf-8"))
    if not isinstance(raw, dict):
        raise ProjectIOError(f"Invalid .gostrep file format: {file_path}")
    draft = ProjectDraft.from_dict(raw)

    warnings: list[str] = []
    base_dir = file_path.parent
    for slot_id, paths in draft.assets.items():
        for raw_p in paths:
            if not raw_p:
                continue
            resolved = _resolve_source_file(raw_p, base_dir)
            if not resolved.is_file():
                warnings.append(
                    f"Файл из старого проекта не найден на диске (слот «{slot_id}»): {raw_p}"
                )

    return ProjectLoadResult(
        draft=draft,
        path=file_path,
        format_version=LEGACY_FORMAT_VERSION,
        temp_dir=None,
        warnings=warnings,
    )


def load_project_bundle(
    path: Path | str,
    *,
    extract_dir: Path | str | None = None,
) -> ProjectLoadResult:
    """Load a .gostrep project (ZIP v2 container or legacy JSON v1)."""
    file_path = Path(path)
    if not file_path.is_file():
        raise FileNotFoundError(f"Файл проекта не найден: {file_path}")

    if zipfile.is_zipfile(file_path):
        return _load_zip_project(file_path, extract_dir=extract_dir)
    return _load_legacy_json_project(file_path)


def save_project(
    draft: ProjectDraft,
    path: Path | str,
    *,
    base_dir: Path | str | None = None,
) -> Path:
    """Serialize a ProjectDraft to a self-contained ZIP .gostrep file."""
    return save_project_bundle(draft, path, base_dir=base_dir).path


def load_project(path: Path | str) -> ProjectDraft:
    """Load a ProjectDraft from a .gostrep file (ZIP v2 or legacy JSON v1)."""
    return load_project_bundle(path).draft
