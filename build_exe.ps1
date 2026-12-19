# PowerPoint 애니메이션 단계 분할 PDF 변환기 단일 .exe 패키징 스크립트
$ErrorActionPreference = "Stop"

$ProjectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $ProjectRoot

$PythonExe = Join-Path $ProjectRoot ".venv\Scripts\python.exe"
if (-not (Test-Path $PythonExe)) {
    throw "가상환경 Python을 찾을 수 없습니다: $PythonExe"
}

$AppName = "PPT애니메이션PDF변환기"

$ExcludeModules = @(
    "pytest", "_pytest", "coverage", "fitz", "pymupdf", "PIL",
    "numpy", "onnxruntime", "networkx", "matplotlib", "tkinter",
    "PySide6.QtWebEngineCore", "PySide6.QtWebEngineWidgets", "PySide6.QtWebChannel",
    "PySide6.Qt3DCore", "PySide6.Qt3DRender", "PySide6.Qt3DInput",
    "PySide6.QtCharts", "PySide6.QtDataVisualization",
    "PySide6.QtMultimedia", "PySide6.QtMultimediaWidgets",
    "PySide6.QtQml", "PySide6.QtQuick", "PySide6.QtQuickWidgets",
    "PySide6.QtSql", "PySide6.QtPdf", "PySide6.QtPdfWidgets",
    "PySide6.QtTest", "PySide6.QtDesigner", "PySide6.QtHelp"
)

$PyInstallerArgs = @(
    "-m", "PyInstaller",
    "--noconfirm",
    "--clean",
    "--onefile",
    "--windowed",
    "--name", $AppName,
    "--paths", "src",
    "--hidden-import", "pythoncom",
    "--hidden-import", "pywintypes",
    "--hidden-import", "win32com.client",
    "--hidden-import", "pikepdf._cpphelpers"
)

foreach ($mod in $ExcludeModules) {
    $PyInstallerArgs += @("--exclude-module", $mod)
}

$PyInstallerArgs += "main.py"

& $PythonExe @PyInstallerArgs
if ($LASTEXITCODE -ne 0) {
    throw "PyInstaller 빌드에 실패했습니다 (종료 코드: $LASTEXITCODE)"
}

$BuiltExe = Join-Path $ProjectRoot "dist\$AppName.exe"
if (-not (Test-Path $BuiltExe)) {
    throw "생성된 실행 파일을 찾을 수 없습니다: $BuiltExe"
}

$SizeMB = [math]::Round((Get-Item $BuiltExe).Length / 1MB, 2)
Write-Host "빌드 성공: $BuiltExe ($SizeMB MB)"
