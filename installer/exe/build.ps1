param(
    [string]$Python = 'python',
    [Parameter(Mandatory)][string]$Compiler
)
$ErrorActionPreference = 'Stop'
$pythonExe = (Get-Command $Python -CommandType Application | Select-Object -First 1).Source
$compilerExe = (Get-Command $Compiler -CommandType Application | Select-Object -First 1).Source
$repo = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path
$previousPath = $env:Path
$previousCache = $env:PYINSTALLER_CONFIG_DIR

Push-Location $repo
try {
    # Search the interpreter and Windows directories for native libraries.
    # DLLs from other desktop tools on PATH can shadow Windows ICU.
    $env:Path = "$(Split-Path $pythonExe);$env:SystemRoot\System32;$env:SystemRoot"
    $env:PYINSTALLER_CONFIG_DIR = Join-Path $repo 'build\pyinstaller-cache'
    $icon = Join-Path $repo 'app_icon.ico'
    & $pythonExe -m PyInstaller --clean --noconfirm --onefile --windowed --name ExcelFill --paths scripts --icon $icon --add-data "$icon;." --workpath build\pyinstaller --distpath build\excel-fill --specpath build app.py
    if ($LASTEXITCODE -ne 0) { throw 'Failed to build ExcelFill.exe.' }
    & $compilerExe (Join-Path $PSScriptRoot 'ExcelFill.iss')
    if ($LASTEXITCODE -ne 0) { throw 'Failed to compile the installer.' }
} finally {
    Pop-Location
    $env:Path = $previousPath
    $env:PYINSTALLER_CONFIG_DIR = $previousCache
}
