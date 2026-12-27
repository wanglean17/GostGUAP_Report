# Сборка автономного Windows-приложения GostGUAP Report через PyInstaller + Inno Setup
[CmdletBinding()]
param(
    [switch]$SkipInstall,
    [switch]$SkipZip,
    [switch]$SkipInstaller,
    [switch]$RequireInstaller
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

$IconPath = Join-Path $ProjectRoot "assets\icons\app_icon.ico"
if (-not (Test-Path $IconPath)) {
    throw "Не найдена иконка приложения: $IconPath"
}

Write-Host "[build] Запускаю PyInstaller (--onedir --windowed) для GostGUAP Report v$AppVersion..."
$PyInstallerArgs = @(
    "-m", "PyInstaller",
    "--noconfirm",
    "--clean",
    "--onedir",
    "--windowed",
    "--name", "GostGUAP_Report",
    "--icon", $IconPath,
    "--add-data", "assets;assets",
    "--collect-submodules", "pygments.lexers",
    "--collect-submodules", "pdf2docx",
    "--collect-submodules", "pptx",
    "--collect-data", "pptx",
    "--collect-data", "latex2mathml",
    "--collect-data", "matplotlib",
    "--collect-binaries", "pymupdf",
    "--hidden-import", "PySide6.QtSvg",
    "--hidden-import", "pygments.lexers",
    "--hidden-import", "latex2mathml",
    "--hidden-import", "fitz",
    "--hidden-import", "pymupdf",
    "--hidden-import", "pdf2docx",
    "--hidden-import", "pptx",
    "--hidden-import", "xlsxwriter",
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
    "--hidden-import", "core.security",
    "--hidden-import", "core.session_store",
    "--hidden-import", "core.cross_refs",
    "--hidden-import", "core.project_sync",
    "--hidden-import", "core.prompt_pipeline",
    "--hidden-import", "core.project_starter",
    "--hidden-import", "core.gost_cheatsheet",
    "--hidden-import", "core.doc_stats",
    "--hidden-import", "core.experiment_wizard",
    "--hidden-import", "core.footnotes",
    "--hidden-import", "core.image_composer",
    "--hidden-import", "core.inline_ai",
    "--hidden-import", "core.ipynb_importer",
    "--hidden-import", "core.live_preview",
    "--hidden-import", "core.spellcheck",
    "--hidden-import", "core.table_markdown",
    "--hidden-import", "core.normcontrol",
    "--hidden-import", "core.diagram_builder",
    "--hidden-import", "core.snapshots",
    "--hidden-import", "core.submission_packer",
    "--hidden-import", "core.pptx_builder",
    "--hidden-import", "core.pptx_extractor",
    "--hidden-import", "core.pptx_markdown",
    "--hidden-import", "core.defense_prep",
    "--hidden-import", "core.semester_batch",
    "--hidden-import", "ui.ai_settings_dialog",
    "--hidden-import", "ui.ai_diff_dialog",
    "--hidden-import", "ui.chart_dialog",
    "--hidden-import", "ui.flowchart_dialog",
    "--hidden-import", "ui.pdf_extractor_dialog",
    "--hidden-import", "ui.profile_editor_dialog",
    "--hidden-import", "ui.cheatsheet_dialog",
    "--hidden-import", "ui.tree_dialog",
    "--hidden-import", "ui.command_palette",
    "--hidden-import", "ui.composite_figure_dialog",
    "--hidden-import", "ui.diagram_dialog",
    "--hidden-import", "ui.experiment_wizard_dialog",
    "--hidden-import", "ui.formula_dialog",
    "--hidden-import", "ui.normcontrol_dialog",
    "--hidden-import", "ui.snapshots_dialog",
    "--hidden-import", "ui.spell_highlighter",
    "--hidden-import", "ui.submission_dialog",
    "--hidden-import", "ui.table_editor_dialog",
    "--hidden-import", "ui.presentation_dialog",
    "--hidden-import", "ui.semester_batch_dialog",
    "--hidden-import", "win32com",
    "--hidden-import", "win32com.client",
    "--hidden-import", "pythoncom",
    "--hidden-import", "pywintypes",
    # Исключаем неиспользуемые GUI-фреймворки, модули Qt и тестовые пакеты (C2)
    "--exclude-module", "tkinter",
    "--exclude-module", "_tkinter",
    "--exclude-module", "PyQt5",
    "--exclude-module", "PyQt6",
    "--exclude-module", "wx",
    "--exclude-module", "PySide6.QtNetwork",
    "--exclude-module", "PySide6.QtQml",
    "--exclude-module", "PySide6.QtQuick",
    "--exclude-module", "PySide6.QtQuickWidgets",
    "--exclude-module", "PySide6.QtPdf",
    "--exclude-module", "PySide6.QtPdfWidgets",
    "--exclude-module", "PySide6.QtOpenGL",
    "--exclude-module", "PySide6.QtOpenGLWidgets",
    "--exclude-module", "PySide6.QtWebEngine",
    "--exclude-module", "PySide6.QtWebEngineCore",
    "--exclude-module", "PySide6.QtWebEngineWidgets",
    "--exclude-module", "PySide6.QtWebChannel",
    "--exclude-module", "PySide6.QtWebSockets",
    "--exclude-module", "PySide6.QtMultimedia",
    "--exclude-module", "PySide6.QtMultimediaWidgets",
    "--exclude-module", "PySide6.Qt3DCore",
    "--exclude-module", "PySide6.Qt3DRender",
    "--exclude-module", "PySide6.Qt3DInput",
    "--exclude-module", "PySide6.Qt3DLogic",
    "--exclude-module", "PySide6.Qt3DExtras",
    "--exclude-module", "PySide6.Qt3DAnimation",
    "--exclude-module", "PySide6.QtSql",
    "--exclude-module", "PySide6.QtBluetooth",
    "--exclude-module", "PySide6.QtNfc",
    "--exclude-module", "PySide6.QtPositioning",
    "--exclude-module", "PySide6.QtSensors",
    "--exclude-module", "PySide6.QtSerialPort",
    "--exclude-module", "PySide6.QtDesigner",
    "--exclude-module", "PySide6.QtHelp",
    "--exclude-module", "PySide6.QtTest",
    "--exclude-module", "PySide6.QtCharts",
    "--exclude-module", "PySide6.QtDataVisualization",
    "--exclude-module", "PySide6.QtGraphs",
    "--exclude-module", "pytest",
    "--exclude-module", "_pytest",
    "--exclude-module", "IPython",
    "--exclude-module", "jupyter",
    "--exclude-module", "scipy",
    "--exclude-module", "matplotlib.tests",
    "--exclude-module", "matplotlib.backends.backend_qtagg",
    "--exclude-module", "matplotlib.backends.backend_qt5agg",
    "--exclude-module", "matplotlib.backends.backend_qt",
    "--exclude-module", "matplotlib.backends.backend_tkagg",
    "--exclude-module", "matplotlib.backends.backend_wxagg",
    "--exclude-module", "matplotlib.backends.backend_gtk3agg",
    "--exclude-module", "matplotlib.backends.backend_gtk4agg",
    "--exclude-module", "matplotlib.backends.backend_macosx",
    "--exclude-module", "matplotlib.backends.backend_webagg",
    "--exclude-module", "matplotlib.backends.backend_nbagg",
    "--exclude-module", "PIL.AvifImagePlugin",
    "--exclude-module", "PIL._avif",
    "--exclude-module", "PIL.ImageTk",
    "--exclude-module", "PIL._imagingtk",
    "main.py"
)

& $VenvPy @PyInstallerArgs
if ($LASTEXITCODE -ne 0) {
    throw "Сборка PyInstaller завершилась с кодом $LASTEXITCODE."
}

$DistAppDir = Join-Path $ProjectRoot "dist\GostGUAP_Report"
$InternalDir = Join-Path $DistAppDir "_internal"
$ExePath = Join-Path $DistAppDir "GostGUAP_Report.exe"
if (-not (Test-Path $ExePath)) {
    throw "Исполняемый файл не найден после сборки: $ExePath"
}

# Безопасная подчистка неиспользуемых бинарников/переводов из _internal (C2)
# Сохраняем cv2.pyd (нужен pdf2docx), pymupdf, PySide6.QtSvg + qsvg/qsvgicon/qico, numpy, matplotlib Agg.
if (Test-Path $InternalDir) {
    $PruneExact = @(
        "PySide6\opengl32sw.dll",
        "PySide6\Qt6Pdf.dll",
        "PySide6\Qt6Quick.dll",
        "PySide6\Qt6Qml.dll",
        "PySide6\Qt6QmlModels.dll",
        "PySide6\Qt6QmlMeta.dll",
        "PySide6\Qt6QmlWorkerScript.dll",
        "PySide6\Qt6OpenGL.dll",
        "PySide6\Qt6Network.dll",
        "PySide6\QtNetwork.pyd",
        "PySide6\Qt6VirtualKeyboard.dll",
        "PySide6\plugins\imageformats\qpdf.dll",
        "PySide6\plugins\platforminputcontexts\qtvirtualkeyboardplugin.dll",
        "PySide6\plugins\tls",
        "PySide6\plugins\networkinformation",
        "matplotlib\mpl-data\sample_data"
    )
    $PrunedBytes = [int64]0
    foreach ($rel in $PruneExact) {
        $target = Join-Path $InternalDir $rel
        if (Test-Path $target) {
            $item = Get-Item -LiteralPath $target
            if ($item.PSIsContainer) {
                $sz = (Get-ChildItem -LiteralPath $target -Recurse -File | Measure-Object -Property Length -Sum).Sum
                if ($sz) { $PrunedBytes += [int64]$sz }
                Remove-Item -LiteralPath $target -Recurse -Force
            } else {
                $PrunedBytes += [int64]$item.Length
                Remove-Item -LiteralPath $target -Force
            }
        }
    }

    # FFmpeg video I/O DLL из OpenCV (pdf2docx использует только обработку изображений cv2, без видео)
    $Cv2Dir = Join-Path $InternalDir "cv2"
    if (Test-Path $Cv2Dir) {
        Get-ChildItem -LiteralPath $Cv2Dir -Filter "opencv_videoio_ffmpeg*.dll" -File | ForEach-Object {
            $PrunedBytes += [int64]$_.Length
            Remove-Item -LiteralPath $_.FullName -Force
        }
    }

    # AVIF-кодек Pillow (не используется приложением)
    $PilDir = Join-Path $InternalDir "PIL"
    if (Test-Path $PilDir) {
        Get-ChildItem -LiteralPath $PilDir -Filter "_avif*.pyd" -File | ForEach-Object {
            $PrunedBytes += [int64]$_.Length
            Remove-Item -LiteralPath $_.FullName -Force
        }
    }

    # Переводы Qt: оставляем только русский и английский (*_ru.qm, *_en.qm)
    $QtTranslationsDir = Join-Path $InternalDir "PySide6\translations"
    if (Test-Path $QtTranslationsDir) {
        Get-ChildItem -LiteralPath $QtTranslationsDir -Filter "*.qm" -File | ForEach-Object {
            if ($_.Name -notmatch "_(ru|en)\.qm$") {
                $PrunedBytes += [int64]$_.Length
                Remove-Item -LiteralPath $_.FullName -Force
            }
        }
    }

    $PrunedMB = [math]::Round($PrunedBytes / 1MB, 2)
    Write-Host "[build] Оптимизация _internal (C2): удалено $PrunedMB МБ неиспользуемых бинарников и локалей."
}

Write-Host "[build] Готово! Приложение собрано: $ExePath"

$ReleaseArtifacts = New-Object System.Collections.Generic.List[string]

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
    $ReleaseArtifacts.Add($ZipPath)
}

# Сборка Windows-инсталлятора через Inno Setup (ISCC.exe), если установлен
if (-not $SkipInstaller) {
    $IssPath = Join-Path $ProjectRoot "installer\GostGUAP_Report.iss"
    $IsccExe = $null
    $IsccCmd = Get-Command ISCC.exe -ErrorAction SilentlyContinue
    if ($IsccCmd) {
        $IsccExe = $IsccCmd.Source
    } else {
        $IsccCandidates = @(
            (Join-Path ${env:ProgramFiles(x86)} "Inno Setup 6\ISCC.exe"),
            (Join-Path $env:ProgramFiles "Inno Setup 6\ISCC.exe"),
            (Join-Path $env:LOCALAPPDATA "Programs\Inno Setup 6\ISCC.exe")
        )
        foreach ($cand in $IsccCandidates) {
            if ($cand -and (Test-Path $cand)) {
                $IsccExe = $cand
                break
            }
        }
    }

    if ($IsccExe -and (Test-Path $IssPath)) {
        Write-Host "[build] Найден Inno Setup ($IsccExe). Собираю Setup.exe..."
        & $IsccExe "/DMyAppVersion=$AppVersion" $IssPath
        if ($LASTEXITCODE -ne 0) {
            throw "Сборка инсталлятора Inno Setup завершилась с кодом $LASTEXITCODE."
        }
        $SetupPath = Join-Path $ProjectRoot "dist\GostGUAP_Report-v$AppVersion-win64-Setup.exe"
        if (-not (Test-Path $SetupPath)) {
            throw "Установщик не найден после сборки Inno Setup: $SetupPath"
        }
        Write-Host "[build] Инсталлятор создан: $SetupPath"
        $ReleaseArtifacts.Add($SetupPath)
    } else {
        $msg = "[build] [info] Inno Setup (ISCC.exe) не найден локально — сборка Setup.exe пропущена (собирается автоматически в GitHub Actions Release)."
        if ($RequireInstaller) {
            throw "Inno Setup (ISCC.exe) обязателен при флаге -RequireInstaller, но не найден."
        }
        Write-Host $msg
    }
}

# Генерация SHA256SUMS.txt (UTF-8 без BOM) для всех релизных артефактов (U3)
if ($ReleaseArtifacts.Count -gt 0) {
    $SumsPath = Join-Path $ProjectRoot "dist\SHA256SUMS.txt"
    $Lines = New-Object System.Collections.Generic.List[string]
    foreach ($artifact in $ReleaseArtifacts) {
        $hashObj = Get-FileHash -LiteralPath $artifact -Algorithm SHA256
        $hashHex = $hashObj.Hash.ToLowerInvariant()
        $fileName = [System.IO.Path]::GetFileName($artifact)
        $Lines.Add("$hashHex  $fileName")
    }
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($SumsPath, (($Lines -join "`n") + "`n"), $utf8NoBom)
    Write-Host "[build] Хэш-суммы записаны: $SumsPath"
}
