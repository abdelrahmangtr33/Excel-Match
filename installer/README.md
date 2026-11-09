# Windows installer

Download `ExcelMatch-Setup-v1.8.0.exe` from the private [GitHub Releases page](https://github.com/abdelrahmangtr33/excel-match-v1/releases/latest).
Open it and follow the installer. It installs the Windows desktop app, a
private Python runtime, its approved library index, Start Menu shortcut,
optional desktop shortcut, and an uninstaller. No separate Python installation
is needed on the destination computer.

The installer includes `web/assets/library_index.json`, which contains
private production-derived data. Keep this repository and releases private.
The local `index/library_index.json` is intentionally not committed.

To build locally on Windows with Python 3.14 and Inno Setup 6/7 installed:

```powershell
python -m pip install -r requirements.txt
./installer/build_portable.ps1
$compiler = @(
  "$env:LOCALAPPDATA\Programs\Inno Setup 7\ISCC.exe",
  "$env:ProgramFiles\Inno Setup 7\ISCC.exe",
  "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
  "$env:ProgramFiles\Inno Setup 6\ISCC.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $compiler) { throw "Inno Setup 6 or 7 is required." }
& $compiler installer\ExcelMatch.iss
```

The resulting setup file is in `dist/`. The GitHub Actions installer workflow
builds and publishes the same file after its checks pass. When a release tag
already exists, the workflow leaves that published version unchanged.
