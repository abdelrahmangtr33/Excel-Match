param([string]$Python = 'python')
$ErrorActionPreference = 'Stop'
$repo = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$stage = Join-Path $repo 'build\portable'
$pythonDir = Join-Path $stage 'python'
$zip = Join-Path $repo 'build\python-3.14.6-embed-amd64.zip'
$url = 'https://www.python.org/ftp/python/3.14.6/python-3.14.6-embed-amd64.zip'

New-Item -ItemType Directory -Path (Split-Path $zip), $stage -Force | Out-Null
if (-not (Test-Path -LiteralPath $zip)) {
    Invoke-WebRequest -Uri $url -OutFile $zip
}
Expand-Archive -LiteralPath $zip -DestinationPath $pythonDir -Force

$packages = & $Python -c 'from pathlib import Path; import PyQt6; print(Path(PyQt6.__file__).parent.parent)'
if ($LASTEXITCODE -ne 0) { throw 'Could not locate Python packages.' }
$destPackages = Join-Path $pythonDir 'Lib\site-packages'
New-Item -ItemType Directory -Path $destPackages -Force | Out-Null
foreach ($name in @('PyQt6', 'openpyxl', 'rapidfuzz', 'rapidfuzz.libs', 'et_xmlfile')) {
    $source = Join-Path $packages $name
    if (-not (Test-Path -LiteralPath $source)) { throw "Missing required package: $name" }
    Copy-Item -LiteralPath $source -Destination (Join-Path $destPackages $name) -Recurse -Force
}

Copy-Item -LiteralPath (Join-Path $repo 'app.py'), (Join-Path $repo 'app_icon.ico') -Destination $stage -Force
Copy-Item -LiteralPath (Join-Path $repo 'scripts') -Destination (Join-Path $stage 'scripts') -Recurse -Force
$indexDir = Join-Path $stage 'index'
New-Item -ItemType Directory -Path $indexDir -Force | Out-Null
Copy-Item -LiteralPath (Join-Path $repo 'web\assets\library_index.json') -Destination (Join-Path $indexDir 'library_index.json') -Force
@('python314.zip', '.', 'Lib/site-packages', '..', '../scripts', 'import site') |
    Set-Content -LiteralPath (Join-Path $pythonDir 'python314._pth') -Encoding ascii

& (Join-Path $pythonDir 'python.exe') -c 'import PyQt6.QtCore, openpyxl, rapidfuzz; print(PyQt6.QtCore.QT_VERSION_STR)'
if ($LASTEXITCODE -ne 0) { throw 'Portable runtime import check failed.' }
