"""Разрешение путей к read-only ресурсам и пользовательским данным (Python / PyInstaller)."""

from __future__ import annotations

import sys
from pathlib import Path


def is_frozen() -> bool:
    """True, если приложение запущено из собранного PyInstaller-пакета."""
    return bool(getattr(sys, "frozen", False))


def get_bundle_dir() -> Path:
    """Корневая папка read-only ресурсов (``assets/``): ``sys._MEIPASS`` или корень проекта."""
    if is_frozen():
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            return Path(meipass)
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def get_app_data_dir() -> Path:
    """Папка записываемых пользовательских данных (``data/``) рядом с .exe или в корне проекта."""
    if is_frozen():
        return Path(sys.executable).resolve().parent / "data"
    return Path(__file__).resolve().parent.parent / "data"


def get_asset_path(*parts: str) -> Path:
    """Полный путь к read-only ресурсу внутри ``assets/``."""
    return get_bundle_dir() / "assets" / Path(*parts)


def get_data_path(*parts: str) -> Path:
    """Полный путь к пользовательскому файлу или папке внутри ``data/``."""
    return get_app_data_dir() / Path(*parts)
