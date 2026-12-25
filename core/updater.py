"""Опциональная проверка обновлений через GitHub Releases API (stdlib, без PySide6)."""

from __future__ import annotations

from dataclasses import dataclass
import json
import re
import urllib.error
import urllib.parse
import urllib.request

from core.security import UnsafeURLError, safe_urlopen, validate_external_url
from core.version import APP_VERSION

GITHUB_REPO = "wanglean17/GostGUAP_Report"
GITHUB_REPO_URL = f"https://github.com/{GITHUB_REPO}"
GITHUB_RELEASES_URL = f"{GITHUB_REPO_URL}/releases"

_VERSION_NUMS_RE = re.compile(r"^\s*[vV]?(\d+(?:\.\d+)*)")
_PRERELEASE_RE = re.compile(r"^\s*[vV]?\d+(?:\.\d+)*[-+]([0-9A-Za-z.\-]+)")
_RELEASE_TAG_PATH_RE = re.compile(r"/releases/tag/([^/?#]+)")
_REDIRECT_CODES = frozenset({301, 302, 303, 307, 308})


@dataclass(frozen=True)
class UpdateCheckResult:
    """Результат проверки обновлений приложения."""

    status: str  # "update_available" | "up_to_date" | "error"
    current_version: str
    latest_version: str = ""
    release_url: str = ""
    release_notes: str = ""
    asset_url: str = ""
    error_message: str = ""


def parse_version(version_str: str) -> tuple[int, ...]:
    """Безопасно разобрать строку версии (``v1.3.0``, ``1.3.0``, ``1.2.1-beta``)."""
    if not version_str:
        return ()
    m = _VERSION_NUMS_RE.match(version_str)
    if not m:
        return ()
    return tuple(int(part) for part in m.group(1).split("."))


def _is_prerelease(version_str: str) -> bool:
    if not version_str:
        return False
    m = _PRERELEASE_RE.match(version_str)
    if not m:
        return False
    suffix = m.group(1)
    # Build-метаданные (+build) не делают версию пререлизом
    return "-" in version_str.lstrip("vV") and bool(suffix)


def _normalize_version_tuple(ver: tuple[int, ...], length: int) -> tuple[int, ...]:
    if len(ver) >= length:
        return ver
    return ver + (0,) * (length - len(ver))


def is_newer_version(latest: str, current: str) -> bool:
    """Вернуть ``True``, если ``latest`` строго новее ``current``.

    Учитывает нормализацию длины (``1.3`` == ``1.3.0``) и пререлизы
    (``1.3.0`` новее ``1.3.0-beta``, а ``1.3.1-beta`` новее ``1.3.0``).
    """
    lat_nums = parse_version(latest)
    cur_nums = parse_version(current)
    if not lat_nums:
        return False
    if not cur_nums:
        return True

    max_len = max(len(lat_nums), len(cur_nums))
    lat_norm = _normalize_version_tuple(lat_nums, max_len)
    cur_norm = _normalize_version_tuple(cur_nums, max_len)
    if lat_norm != cur_norm:
        return lat_norm > cur_norm

    lat_pre = _is_prerelease(latest)
    cur_pre = _is_prerelease(current)
    if cur_pre and not lat_pre:
        return True
    return False


def _pick_release_asset_url(assets: object) -> str:
    """Выбрать ссылку на релизный пакет (приоритет: Windows ``.zip`` → ``.exe``)."""
    if not isinstance(assets, list):
        return ""
    zip_url = ""
    win_zip_url = ""
    exe_url = ""
    for item in assets:
        if not isinstance(item, dict):
            continue
        name = str(item.get("name") or "").lower()
        url = str(item.get("browser_download_url") or "").strip()
        if not url:
            continue
        if name.endswith(".zip"):
            if "win" in name and not win_zip_url:
                win_zip_url = url
            elif not zip_url:
                zip_url = url
        elif name.endswith(".exe") and not exe_url:
            exe_url = url
    return win_zip_url or zip_url or exe_url


def _trim_release_notes(body: object, max_len: int = 500) -> str:
    if not isinstance(body, str):
        return ""
    cleaned = body.strip()
    if len(cleaned) <= max_len:
        return cleaned
    return cleaned[: max_len - 1].rstrip() + "…"


def _extract_tag_from_release_url(url: str) -> str:
    """Извлечь тег версии из URL вида ``.../releases/tag/<tag>``."""
    if not url:
        return ""
    path = urllib.parse.urlsplit(url).path
    match = _RELEASE_TAG_PATH_RE.search(path)
    if not match:
        return ""
    return urllib.parse.unquote(match.group(1)).strip()


def _check_updates_via_web_redirect(
    clean_repo: str,
    current_version: str,
    timeout: float,
) -> UpdateCheckResult | None:
    """Резервная проверка версии через веб-редирект ``/releases/latest`` (без лимита API)."""
    web_latest_url = f"https://github.com/{clean_repo}/releases/latest"
    target_url = ""

    for method in ("HEAD", "GET"):
        req = urllib.request.Request(
            web_latest_url,
            headers={
                "Accept": "text/html,application/xhtml+xml",
                "User-Agent": f"GostGUAP-Report/{current_version}",
            },
            method=method,
        )
        try:
            with safe_urlopen(req, timeout=timeout, allow_local=False) as response:
                headers = getattr(response, "headers", None)
                location = headers.get("Location") if headers is not None else None
                if isinstance(location, str) and location.strip():
                    target_url = urllib.parse.urljoin(web_latest_url, location.strip())
                else:
                    final_url = response.geturl() if hasattr(response, "geturl") else ""
                    if isinstance(final_url, str) and final_url.strip():
                        target_url = final_url.strip()
                break
        except urllib.error.HTTPError as exc:
            if exc.code in _REDIRECT_CODES:
                headers = exc.headers
                location = headers.get("Location") if headers is not None else None
                if isinstance(location, str) and location.strip():
                    candidate = urllib.parse.urljoin(web_latest_url, location.strip())
                    try:
                        validate_external_url(candidate, allow_local=False, resolve_dns=False)
                        target_url = candidate
                    except UnsafeURLError:
                        return None
                break
            if exc.code == 405 and method == "HEAD":
                continue
            return None
        except Exception:  # noqa: BLE001
            return None

    tag_name = _extract_tag_from_release_url(target_url)
    if not tag_name or not parse_version(tag_name):
        return None

    latest_clean = tag_name.lstrip("vV")
    release_url = f"https://github.com/{clean_repo}/releases/tag/{tag_name}"
    status = "update_available" if is_newer_version(latest_clean, current_version) else "up_to_date"
    return UpdateCheckResult(
        status=status,
        current_version=current_version,
        latest_version=latest_clean,
        release_url=release_url,
        release_notes="",
        asset_url="",
    )


def check_for_updates(
    current_version: str = APP_VERSION,
    repo: str = GITHUB_REPO,
    timeout: float = 5.0,
) -> UpdateCheckResult:
    """Проверить наличие новой версии в GitHub Releases API.

    Никогда не бросает необработанное исключение; при отсутствии сети,
    таймауте, HTTP-ошибке или битом JSON возвращает ``status="error"``.
    """
    clean_repo = (repo or GITHUB_REPO).strip().strip("/")
    api_url = f"https://api.github.com/repos/{clean_repo}/releases/latest"
    fallback_url = f"https://github.com/{clean_repo}/releases"

    request = urllib.request.Request(
        api_url,
        headers={
            "Accept": "application/vnd.github+json",
            "User-Agent": f"GostGUAP-Report/{current_version}",
        },
        method="GET",
    )

    try:
        with safe_urlopen(request, timeout=timeout, allow_local=False) as response:
            raw_bytes = response.read()
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            return UpdateCheckResult(
                status="error",
                current_version=current_version,
                release_url=fallback_url,
                error_message="Опубликованные релизы на GitHub пока не найдены (HTTP 404).",
            )
        if exc.code in (403, 429):
            web_result = _check_updates_via_web_redirect(
                clean_repo=clean_repo,
                current_version=current_version,
                timeout=timeout,
            )
            if web_result is not None:
                return web_result
            return UpdateCheckResult(
                status="error",
                current_version=current_version,
                release_url=fallback_url,
                error_message=(
                    f"Превышен лимит запросов к GitHub API (HTTP {exc.code}). Попробуйте позже."
                ),
            )
        return UpdateCheckResult(
            status="error",
            current_version=current_version,
            release_url=fallback_url,
            error_message=f"GitHub API вернул ошибку HTTP {exc.code}.",
        )
    except (urllib.error.URLError, TimeoutError, OSError):
        return UpdateCheckResult(
            status="error",
            current_version=current_version,
            release_url=fallback_url,
            error_message="Не удалось подключиться к GitHub. Проверьте интернет-соединение.",
        )
    except Exception as exc:  # noqa: BLE001
        return UpdateCheckResult(
            status="error",
            current_version=current_version,
            release_url=fallback_url,
            error_message=f"Ошибка при проверке обновлений: {exc}",
        )

    try:
        payload = json.loads(raw_bytes.decode("utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError, ValueError):
        return UpdateCheckResult(
            status="error",
            current_version=current_version,
            release_url=fallback_url,
            error_message="Получен некорректный ответ (JSON) от GitHub API.",
        )

    if not isinstance(payload, dict):
        return UpdateCheckResult(
            status="error",
            current_version=current_version,
            release_url=fallback_url,
            error_message="Неожиданный формат ответа от GitHub API.",
        )

    tag_name = str(payload.get("tag_name") or "").strip()
    if not tag_name or not parse_version(tag_name):
        return UpdateCheckResult(
            status="error",
            current_version=current_version,
            release_url=fallback_url,
            error_message="В ответе GitHub Release не найден корректный номер версии.",
        )

    release_url = str(payload.get("html_url") or fallback_url).strip() or fallback_url
    release_notes = _trim_release_notes(payload.get("body"))
    asset_url = _pick_release_asset_url(payload.get("assets"))
    latest_clean = tag_name.lstrip("vV")

    if is_newer_version(latest_clean, current_version):
        return UpdateCheckResult(
            status="update_available",
            current_version=current_version,
            latest_version=latest_clean,
            release_url=release_url,
            release_notes=release_notes,
            asset_url=asset_url,
        )

    return UpdateCheckResult(
        status="up_to_date",
        current_version=current_version,
        latest_version=latest_clean,
        release_url=release_url,
        release_notes=release_notes,
        asset_url=asset_url,
    )
