# Windows installer

Download `ExcelMatch-Setup-v1.8.0.exe` from the private GitHub Releases page.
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
& 'C:\Program Files\Inno Setup 7\ISCC.exe' installer\ExcelMatch.iss
```

The resulting setup file is in `dist/`. The GitHub Actions installer workflow
builds and publishes the same file after its checks pass.
