@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo [GostGUAP Report] Создаю виртуальное окружение...
    python -m venv .venv
    if errorlevel 1 (
        echo [Ошибка] Python не найден. Установите Python 3.11+ и добавьте его в PATH.
        pause
        exit /b 1
    )
    echo [GostGUAP Report] Устанавливаю зависимости...
    ".venv\Scripts\python.exe" -m pip install --upgrade pip
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 (
        echo [Ошибка] Не удалось установить зависимости.
        pause
        exit /b 1
    )
)

".venv\Scripts\python.exe" main.py
if errorlevel 1 pause