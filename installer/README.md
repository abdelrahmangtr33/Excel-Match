# Windows installer

Download the **1.9.0** Windows installer from [GitHub Releases](https://github.com/abdelrahmangtr33/excel-match-v1/releases/tag/v1.9.0). The [installation and library instructions](../README.md#تنزيل-التطبيق-وتثبيته) link to the existing optional library archive and explain where to put your reference workbooks.

Build the standalone installer from the repository root on Windows with Python, PyInstaller and Inno Setup:

```powershell
python -m pip install -r requirements.txt PyInstaller
./installer/exe/build.ps1 -Compiler 'C:\Program Files (x86)\Inno Setup 6\ISCC.exe'
```

The current build produces `dist/ExcelFill-Setup-v1.9.0.exe`. The installer uses the independent **Excel Fill** installation, with its own app ID and Start menu entry.

## Legacy installer (1.8.0)

The previous `ExcelMatch-Setup-v1.8.0.exe` is available on the private [1.8.0 release page](https://github.com/abdelrahmangtr33/excel-match-v1/releases/tag/v1.8.0).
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
