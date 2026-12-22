"""Точка входа headless CLI приложения GostGUAP Report (без PySide6)."""

from __future__ import annotations

import sys

from core.cli_runner import main

if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
