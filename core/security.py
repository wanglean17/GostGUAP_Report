"""Модуль безопасности (ИБ): защита ZIP, валидация URL (SSRF) и маскирование секретов.

Headless-модуль: строго без импортов PySide6.
"""

from __future__ import annotations

import ipaddress
import re
import socket
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from collections.abc import Callable, Iterable
from dataclasses import dataclass
from pathlib import Path, PurePosixPath, PureWindowsPath
from typing import Any


class SecurityError(ValueError):
    """Базовое исключение проверок безопасности."""


class ZipSecurityError(SecurityError):
    """Нарушение безопасности ZIP-архива (Zip Slip, symlink, zip-бомба)."""


class UnsafeURLError(SecurityError):
    """Небезопасный URL (недопустимая схема, локальный/приватный адрес, SSRF)."""


# ---------------------------------------------------------------------------
# 1. Защита ZIP-архивов (.gostrep, .docx) от Zip Slip, symlink и zip-бомб
# ---------------------------------------------------------------------------

DEFAULT_MAX_ZIP_FILES = 500
DEFAULT_MAX_ZIP_TOTAL_UNCOMPRESSED = 250 * 1024 * 1024  # 250 МБ
DEFAULT_MAX_ZIP_FILE_UNCOMPRESSED = 100 * 1024 * 1024   # 100 МБ
DEFAULT_MAX_ZIP_RATIO = 100.0
DEFAULT_ZIP_RATIO_MIN_BYTES = 1 * 1024 * 1024           # 1 МБ (XML в .docx не даёт ложных срабатываний)


@dataclass(frozen=True)
class ZipLimits:
    """Пороговые ограничения распаковки/чтения ZIP-архивов."""

    max_files: int = DEFAULT_MAX_ZIP_FILES
    max_total_uncompressed: int = DEFAULT_MAX_ZIP_TOTAL_UNCOMPRESSED
    max_file_uncompressed: int = DEFAULT_MAX_ZIP_FILE_UNCOMPRESSED
    max_ratio: float = DEFAULT_MAX_ZIP_RATIO
    ratio_check_min_bytes: int = DEFAULT_ZIP_RATIO_MIN_BYTES


DEFAULT_ZIP_LIMITS = ZipLimits()


def is_zip_symlink(info: zipfile.ZipInfo) -> bool:
    """Вернуть True, если запись в ZIP является символической ссылкой."""
    mode = (info.external_attr >> 16) & 0o170000
    return mode == 0o120000


def validate_zip_member_path(
    member_name: str,
    extract_root: Path,
    *,
    archive_label: str = "архиве",
) -> Path:
    """Проверить имя записи ZIP против Zip Slip и вернуть безопасный целевой путь."""
    if not member_name or "\x00" in member_name:
        raise ZipSecurityError(
            f"Некорректное имя файла в {archive_label}: {member_name!r}"
        )

    normalized = member_name.replace("\\", "/")
    posix_path = PurePosixPath(normalized)
    win_path = PureWindowsPath(member_name)

    if normalized.startswith("/") or posix_path.is_absolute() or win_path.is_absolute():
        raise ZipSecurityError(
            f"Небезопасный абсолютный путь в {archive_label} (Zip Slip): {member_name}"
        )

    for part in posix_path.parts:
        if part in ("..", ""):
            raise ZipSecurityError(
                f"Небезопасный путь в {archive_label} (Zip Slip): {member_name}"
            )
        if ":" in part:
            raise ZipSecurityError(
                f"Небезопасный путь с диском в {archive_label} (Zip Slip): {member_name}"
            )

    root_resolved = extract_root.resolve()
    target_resolved = (root_resolved / Path(*posix_path.parts)).resolve()
    if not target_resolved.is_relative_to(root_resolved):
        raise ZipSecurityError(
            f"Попытка выхода за пределы каталога распаковки ({archive_label}): {member_name}"
        )
    return target_resolved


def validate_zip_infos(
    infos: Iterable[zipfile.ZipInfo],
    *,
    limits: ZipLimits = DEFAULT_ZIP_LIMITS,
    extract_root: Path | None = None,
    archive_label: str = "архиве",
) -> None:
    """Проверить список ``ZipInfo`` на symlinks, Zip Slip и признаки zip-бомбы."""
    count = 0
    total_uncompressed = 0

    for info in infos:
        count += 1
        if count > limits.max_files:
            raise ZipSecurityError(
                f"Слишком много файлов в {archive_label}: более {limits.max_files} "
                "(возможно, повреждённый архив или zip-бомба)."
            )

        if is_zip_symlink(info):
            raise ZipSecurityError(
                f"Символическая ссылка в {archive_label} запрещена: {info.filename}"
            )

        if extract_root is not None:
            validate_zip_member_path(info.filename, extract_root, archive_label=archive_label)
        else:
            # Базовая проверка пути без привязки к конкретной папке распаковки
            _validate_relative_zip_name(info.filename, archive_label=archive_label)

        if info.is_dir():
            continue

        file_size = max(0, int(info.file_size))
        compress_size = max(0, int(info.compress_size))

        if file_size > limits.max_file_uncompressed:
            limit_mb = limits.max_file_uncompressed / (1024 * 1024)
            actual_mb = file_size / (1024 * 1024)
            raise ZipSecurityError(
                f"Файл «{info.filename}» в {archive_label} слишком велик "
                f"({actual_mb:.1f} МБ при лимите {limit_mb:.0f} МБ)."
            )

        total_uncompressed += file_size
        if total_uncompressed > limits.max_total_uncompressed:
            limit_mb = limits.max_total_uncompressed / (1024 * 1024)
            actual_mb = total_uncompressed / (1024 * 1024)
            raise ZipSecurityError(
                f"Суммарный распакованный размер {archive_label} превышает лимит "
                f"({actual_mb:.1f} МБ > {limit_mb:.0f} МБ; возможная zip-бомба)."
            )

        if file_size >= limits.ratio_check_min_bytes:
            if compress_size == 0:
                raise ZipSecurityError(
                    f"Подозрительная степень сжатия файла «{info.filename}» в {archive_label} "
                    "(нулевой сжатый размер при большом объёме данных)."
                )
            ratio = file_size / compress_size
            if ratio > limits.max_ratio:
                raise ZipSecurityError(
                    f"Подозрительная степень сжатия файла «{info.filename}» в {archive_label}: "
                    f"{ratio:.1f}× превышает лимит {limits.max_ratio:.0f}× (возможная zip-бомба)."
                )


def _validate_relative_zip_name(member_name: str, *, archive_label: str) -> None:
    if not member_name or "\x00" in member_name:
        raise ZipSecurityError(
            f"Некорректное имя файла в {archive_label}: {member_name!r}"
        )
    normalized = member_name.replace("\\", "/")
    posix_path = PurePosixPath(normalized)
    win_path = PureWindowsPath(member_name)
    if normalized.startswith("/") or posix_path.is_absolute() or win_path.is_absolute():
        raise ZipSecurityError(
            f"Небезопасный абсолютный путь в {archive_label} (Zip Slip): {member_name}"
        )
    for part in posix_path.parts:
        if part in ("..", "") or ":" in part:
            raise ZipSecurityError(
                f"Небезопасный путь в {archive_label} (Zip Slip): {member_name}"
            )


def validate_zip_archive(
    archive: zipfile.ZipFile | Path | str,
    *,
    limits: ZipLimits = DEFAULT_ZIP_LIMITS,
    extract_root: Path | None = None,
    archive_label: str = "архиве",
) -> None:
    """Проверить открытый ``ZipFile`` или файл архива по пути."""
    if isinstance(archive, zipfile.ZipFile):
        validate_zip_infos(
            archive.infolist(),
            limits=limits,
            extract_root=extract_root,
            archive_label=archive_label,
        )
        return

    path = Path(archive)
    if not path.is_file():
        raise FileNotFoundError(f"Файл архива не найден: {path}")
    try:
        with zipfile.ZipFile(path, mode="r") as zf:
            validate_zip_infos(
                zf.infolist(),
                limits=limits,
                extract_root=extract_root,
                archive_label=archive_label,
            )
    except zipfile.BadZipFile as exc:
        raise ZipSecurityError(f"Повреждённый ZIP-архив ({archive_label}): {path.name}") from exc


# ---------------------------------------------------------------------------
# 2. Валидатор внешних URL против SSRF и безопасный обработчик редиректов
# ---------------------------------------------------------------------------

_BLOCKED_NETWORKS = (
    ipaddress.ip_network("0.0.0.0/8"),
    ipaddress.ip_network("10.0.0.0/8"),
    ipaddress.ip_network("100.64.0.0/10"),
    ipaddress.ip_network("127.0.0.0/8"),
    ipaddress.ip_network("169.254.0.0/16"),
    ipaddress.ip_network("172.16.0.0/12"),
    ipaddress.ip_network("192.168.0.0/16"),
    ipaddress.ip_network("::/128"),
    ipaddress.ip_network("::1/128"),
    ipaddress.ip_network("fc00::/7"),
    ipaddress.ip_network("fe80::/10"),
)

_BLOCKED_HOSTNAMES = {"localhost", "localhost.localdomain", "ip6-localhost", "ip6-loopback"}


def _is_blocked_ip(ip_obj: ipaddress.IPv4Address | ipaddress.IPv6Address) -> bool:
    # Разворачиваем IPv4-mapped IPv6 (например ::ffff:127.0.0.1)
    if isinstance(ip_obj, ipaddress.IPv6Address) and ip_obj.ipv4_mapped is not None:
        return _is_blocked_ip(ip_obj.ipv4_mapped)
    for net in _BLOCKED_NETWORKS:
        if ip_obj in net:
            return True
    return ip_obj.is_multicast or ip_obj.is_reserved or ip_obj.is_unspecified


def validate_external_url(
    url: str,
    *,
    allow_local: bool = False,
    resolve_dns: bool = True,
    allowed_schemes: tuple[str, ...] = ("http", "https"),
    resolver: Callable[..., list[Any]] | None = None,
) -> str:
    """Проверить URL на соответствие политике безопасности (защита от SSRF).

    Args:
        url: Исходный URL.
        allow_local: Разрешить localhost/приватные адреса (например, для будущего Ollama).
        resolve_dns: Выполнять ли проверку IP через ``socket.getaddrinfo``.
        allowed_schemes: Разрешённые схемы URL.
        resolver: Опциональная подмена ``socket.getaddrinfo`` для тестов.

    Returns:
        Очищенную строку URL.

    Raises:
        UnsafeURLError: если схема, хост или IP-адрес запрещены.
    """
    clean = (url or "").strip()
    if not clean:
        raise UnsafeURLError("Пустой URL.")
    if any(ch in clean for ch in ("\r", "\n", "\x00")):
        raise UnsafeURLError("URL содержит недопустимые управляющие символы.")

    parsed = urllib.parse.urlsplit(clean)
    scheme = (parsed.scheme or "").lower()
    if scheme not in allowed_schemes:
        allowed_str = ", ".join(allowed_schemes)
        raise UnsafeURLError(
            f"Запрещённая схема URL «{scheme or '(пусто)'}». Разрешены только: {allowed_str}."
        )

    hostname = (parsed.hostname or "").strip().lower().rstrip(".")
    if not hostname:
        raise UnsafeURLError("В URL не указано имя хоста.")

    if allow_local:
        return clean

    if hostname in _BLOCKED_HOSTNAMES or hostname.endswith(".localhost"):
        raise UnsafeURLError(f"Доступ к локальному адресу «{hostname}» запрещён политикой безопасности.")

    # Проверка IP-литерала
    try:
        ip_literal = ipaddress.ip_address(hostname)
    except ValueError:
        ip_literal = None

    if ip_literal is not None:
        if _is_blocked_ip(ip_literal):
            raise UnsafeURLError(
                f"Доступ к внутреннему или зарезервированному IP-адресу «{hostname}» запрещён."
            )
        return clean

    # DNS-резолв и проверка всех возвращённых адресов
    if resolve_dns:
        lookup = resolver or socket.getaddrinfo
        port = parsed.port or (443 if scheme == "https" else 80)
        try:
            addr_infos = lookup(hostname, port, type=socket.SOCK_STREAM)
        except OSError as exc:
            raise UnsafeURLError(
                f"Не удалось разрешить доменное имя «{hostname}»: {exc}"
            ) from exc

        checked_any = False
        for info in addr_infos:
            sockaddr = info[4] if len(info) >= 5 else ()
            if not sockaddr:
                continue
            raw_ip = str(sockaddr[0]).split("%", 1)[0]
            try:
                resolved_ip = ipaddress.ip_address(raw_ip)
            except ValueError:
                continue
            checked_any = True
            if _is_blocked_ip(resolved_ip):
                raise UnsafeURLError(
                    f"Домен «{hostname}» разрешается во внутренний IP-адрес «{raw_ip}» (блокировка SSRF)."
                )
        if not checked_any:
            raise UnsafeURLError(f"Не удалось получить IP-адрес для домена «{hostname}».")

    return clean


class _SafeRedirectHandler(urllib.request.HTTPRedirectHandler):
    """Обработчик HTTP-редиректов с повторной SSRF-проверкой каждого адреса."""

    def __init__(self, *, allow_local: bool = False, max_redirects: int = 5) -> None:
        super().__init__()
        self._allow_local = allow_local
        self._max_redirects = max_redirects
        self._redirect_count = 0

    def redirect_request(  # noqa: PLR0913
        self,
        req: urllib.request.Request,
        fp: Any,
        code: int,
        msg: str,
        headers: Any,
        newurl: str,
    ) -> urllib.request.Request | None:
        self._redirect_count += 1
        if self._redirect_count > self._max_redirects:
            raise UnsafeURLError(
                f"Превышено максимальное число HTTP-редиректов ({self._max_redirects})."
            )
        target = urllib.parse.urljoin(req.full_url, newurl)
        validate_external_url(target, allow_local=self._allow_local)
        return super().redirect_request(req, fp, code, msg, headers, target)


def safe_urlopen(
    req_or_url: urllib.request.Request | str,
    *,
    timeout: float = 15.0,
    allow_local: bool = False,
    max_redirects: int = 5,
    resolve_dns: bool = True,
) -> Any:
    """Выполнить HTTP-запрос с SSRF-проверкой начального URL и всех редиректов."""
    url = req_or_url.full_url if isinstance(req_or_url, urllib.request.Request) else str(req_or_url)
    validate_external_url(url, allow_local=allow_local, resolve_dns=resolve_dns)
    opener = urllib.request.build_opener(
        _SafeRedirectHandler(allow_local=allow_local, max_redirects=max_redirects)
    )
    return opener.open(req_or_url, timeout=timeout)


# ---------------------------------------------------------------------------
# 3. Санитайзер секретов (API-ключи, токены, заголовки авторизации)
# ---------------------------------------------------------------------------

_SECRET_PATTERNS: tuple[tuple[re.Pattern[str], str], ...] = (
    # Bearer-токены
    (re.compile(r"(?i)(Bearer\s+)[A-Za-z0-9._\-+/=]{8,}"), r"\1***"),
    # Заголовки x-api-key / x-goog-api-key / Authorization
    (re.compile(r"(?i)(x-(?:goog-)?api-key\s*[:=]\s*)[^\s\"'&,;]+"), r"\1***"),
    # Query-параметры ?key=... / &api_key=... / &token=...
    (re.compile(r"(?i)([?&](?:api_?key|access_?token|auth_?token|key|token)=)[^&\s\"']+"), r"\1***"),
    # Известные форматы ключей провайдеров (OpenAI / DeepSeek / Anthropic / Google Gemini / GitHub)
    (re.compile(r"\bsk-(?:proj-|ant-)?[A-Za-z0-9_\-]{12,}\b"), "***"),
    (re.compile(r"\bAIza[A-Za-z0-9_\-]{20,}\b"), "***"),
    (re.compile(r"\bgh[pousr]_[A-Za-z0-9_]{20,}\b"), "***"),
    # JSON-поля с ключами/секретами
    (
        re.compile(r'(?i)("(?:api_?key|secret|access_?token|auth_?token|password)"\s*:\s*")[^"]+(")'),
        r"\1***\2",
    ),
)

_SENSITIVE_DICT_KEYS = frozenset(
    {"api_key", "apikey", "api-key", "secret", "access_token", "auth_token", "authorization", "x-goog-api-key", "x-api-key"}
)


def sanitize_secret(text: str, secret: str = "") -> str:
    """Замаскировать конкретный API-ключ и известные шаблоны токенов в тексте."""
    if not text:
        return text
    masked = str(text)
    if secret:
        clean_secret = secret.strip()
        if len(clean_secret) >= 4:
            masked = masked.replace(clean_secret, "***")
            encoded = urllib.parse.quote(clean_secret, safe="")
            if encoded and encoded != clean_secret:
                masked = masked.replace(encoded, "***")
    for pattern, repl in _SECRET_PATTERNS:
        masked = pattern.sub(repl, masked)
    return masked


def contains_secret_key_field(data: Any) -> list[str]:
    """Рекурсивно найти непустые поля с секретами/API-ключами в структуре словаря."""
    found: list[str] = []

    def _walk(node: Any, prefix: str) -> None:
        if isinstance(node, dict):
            for k, v in node.items():
                key_str = str(k)
                path = f"{prefix}.{key_str}" if prefix else key_str
                if key_str.lower() in _SENSITIVE_DICT_KEYS and isinstance(v, str) and v.strip():
                    found.append(path)
                else:
                    _walk(v, path)
        elif isinstance(node, list):
            for idx, item in enumerate(node):
                _walk(item, f"{prefix}[{idx}]")

    _walk(data, "")
    return found


def strip_secret_fields(data: Any) -> Any:
    """Вернуть копию JSON-совместимой структуры без полей API-ключей/токенов."""
    if isinstance(data, dict):
        cleaned: dict[str, Any] = {}
        for k, v in data.items():
            if str(k).lower() in _SENSITIVE_DICT_KEYS:
                continue
            cleaned[k] = strip_secret_fields(v)
        return cleaned
    if isinstance(data, list):
        return [strip_secret_fields(item) for item in data]
    return data
