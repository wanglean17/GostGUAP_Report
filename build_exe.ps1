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
    "--collect-submodules", "pdf2docx",
    "--collect-data", "latex2mathml",
    "--collect-data", "matplotlib",
    "--collect-binaries", "pymupdf",
    "--hidden-import", "pygments.lexers",
    "--hidden-import", "latex2mathml",
    "--hidden-import", "fitz",
    "--hidden-import", "pymupdf",
    "--hidden-import", "pdf2docx",
    "--hidden-import", "PIL",
    "--hidden-import", "PIL.Image",
    "--hidden-import", "matplotlib",
    "--hidden-import", "matplotlib.backends.backend_agg",
    "--hidden-import", "core.pdf_extractor",
    "--hidden-import", "core.chart_builder",
    "--hidden-import", "core.gost_flowchart",
    "--hidden-import", "core.mermaid_renderer",
    "--hidden-import", "core.profiles",
    "--hidden-import", "core.doc_types",
    "--hidden-import", "core.blank_generator",
    "--hidden-import", "core.ai_client",
    "--hidden-import", "ui.ai_settings_dialog",
    "--hidden-import", "ui.chart_dialog",
    "--hidden-import", "ui.flowchart_dialog",
    "--hidden-import", "ui.pdf_extractor_dialog",
    "--hidden-import", "ui.profile_editor_dialog",
    "--hidden-import", "win32com",
    "--hidden-import", "win32com.client",
    "--hidden-import", "pythoncom",
    "--hidden-import", "pywintypes",
    "--exclude-module", "tkinter",
    "--exclude-module", "_tkinter",
    "--exclude-module", "PyQt5",
    "--exclude-module", "PyQt6",
    "--exclude-module", "wx",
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
