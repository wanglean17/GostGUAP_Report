# Сборка автономного Windows-приложения GostGUAP Report через PyInstaller
[CmdletBinding()]
param(
    [switch]$SkipInstall
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$ProjectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $ProjectRoot

$VenvDir = Join-Path $ProjectRoot ".venv"
$VenvPy = Join-Path $VenvDir "Scripts\python.exe"

if (-not (Test-Path $VenvPy)) {
    Write-Host "[build] Создаю виртуальное окружение .venv..."
    if (Get-Command py -ErrorAction SilentlyContinue) {
        & py -3 -m venv $VenvDir
    } else {
        & python -m venv $VenvDir
    }
    if ($LASTEXITCODE -ne 0) {
        throw "Не удалось создать виртуальное окружение .venv."
    }
    & $VenvPy -m pip install --upgrade pip
    & $VenvPy -m pip install -r (Join-Path $ProjectRoot "requirements.txt")
    if ($LASTEXITCODE -ne 0) {
        throw "Не удалось установить зависимости из requirements.txt."
    }
}

if (-not $SkipInstall) {
    & $VenvPy -c "import PyInstaller" 2>$null
    if ($LASTEXITCODE -ne 0) {
        Write-Host "[build] Устанавливаю PyInstaller в .venv..."
        & $VenvPy -m pip install pyinstaller
        if ($LASTEXITCODE -ne 0) {
            throw "Не удалось установить PyInstaller."
        }
    }
}

Write-Host "[build] Запускаю PyInstaller (--onedir --windowed)..."
$PyInstallerArgs = @(
    "-m", "PyInstaller",
    "--noconfirm",
    "--clean",
    "--onedir",
    "--windowed",
    "--name", "GostGUAP_Report",
    "--add-data", "assets;assets",
    "--collect-submodules", "pygments.lexers",
    "--collect-data", "latex2mathml",
    "--hidden-import", "pygments.lexers",
    "--hidden-import", "latex2mathml",
    "main.py"
)

& $VenvPy @PyInstallerArgs
if ($LASTEXITCODE -ne 0) {
    throw "Сборка PyInstaller завершилась с кодом $LASTEXITCODE."
}

$ExePath = Join-Path $ProjectRoot "dist\GostGUAP_Report\GostGUAP_Report.exe"
if (-not (Test-Path $ExePath)) {
    throw "Исполняемый файл не найден после сборки: $ExePath"
}

Write-Host "[build] Готово! Приложение собрано: $ExePath"
