@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"

set "VENV_DIR=.venv"
set "VENV_PY=%VENV_DIR%\Scripts\python.exe"
set "VENV_PYW=%VENV_DIR%\Scripts\pythonw.exe"

if not exist "%VENV_PY%" (
    echo [GostGUAP Report] Создание виртуального окружения .venv...
    where py >nul 2>&1
    if %ERRORLEVEL% equ 0 (
        py -3 -m venv "%VENV_DIR%"
    ) else (
        python -m venv "%VENV_DIR%"
    )
    if %ERRORLEVEL% neq 0 (
        echo [Ошибка] Не удалось создать виртуальное окружение. Проверьте установку Python 3.11+.
        pause
        exit /b 1
    )
    echo [GostGUAP Report] Установка зависимостей из requirements.txt...
    "%VENV_PY%" -m pip install --upgrade pip
    "%VENV_PY%" -m pip install -r requirements.txt
    if %ERRORLEVEL% neq 0 (
        echo [Ошибка] Не удалось установить зависимости.
        pause
        exit /b 1
    )
)

if exist "%VENV_PYW%" (
    start "" "%VENV_PYW%" "%~dp0main.py"
) else (
    "%VENV_PY%" "%~dp0main.py"
)
endlocal
