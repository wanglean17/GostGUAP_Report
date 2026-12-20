# Сборка автономного Windows-приложения GostGUAP Report через PyInstaller
[CmdletBinding()]
param(
    [switch]$SkipInstall,
    [switch]$SkipZip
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

$AppVersion = (& $VenvPy -c "from core.version import APP_VERSION; print(APP_VERSION)").Trim()
if (-not $AppVersion) {
    throw "Не удалось определить APP_VERSION из core/version.py."
}

Write-Host "[build] Запускаю PyInstaller (--onedir --windowed) для GostGUAP Report v$AppVersion..."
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
    "--collect-binaries", "pymupdf",
    "--hidden-import", "pygments.lexers",
    "--hidden-import", "latex2mathml",
    "--hidden-import", "fitz",
    "--hidden-import", "pymupdf",
    "--hidden-import", "win32com",
    "--hidden-import", "win32com.client",
    "--hidden-import", "pythoncom",
    "--hidden-import", "pywintypes",
    "main.py"
)

& $VenvPy @PyInstallerArgs
if ($LASTEXITCODE -ne 0) {
    throw "Сборка PyInstaller завершилась с кодом $LASTEXITCODE."
}

$DistAppDir = Join-Path $ProjectRoot "dist\GostGUAP_Report"
$ExePath = Join-Path $DistAppDir "GostGUAP_Report.exe"
if (-not (Test-Path $ExePath)) {
    throw "Исполняемый файл не найден после сборки: $ExePath"
}

Write-Host "[build] Готово! Приложение собрано: $ExePath"

if (-not $SkipZip) {
    $ZipName = "GostGUAP_Report-v$AppVersion-win64.zip"
    $ZipPath = Join-Path $ProjectRoot "dist\$ZipName"
    if (Test-Path $ZipPath) {
        Remove-Item -LiteralPath $ZipPath -Force
    }
    Write-Host "[build] Упаковываю релизный архив: $ZipPath..."
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [System.IO.Compression.ZipFile]::CreateFromDirectory(
        $DistAppDir,
        $ZipPath,
        [System.IO.Compression.CompressionLevel]::Optimal,
        $true
    )
    Write-Host "[build] Архив создан: $ZipPath"
}
