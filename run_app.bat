@echo off
cd /d "%~dp0"

set "PYEXE="
if exist "%~dp0.venv\Scripts\python.exe" set "PYEXE=%~dp0.venv\Scripts\python.exe"
if not defined PYEXE if exist "C:\Python315\python.exe" set "PYEXE=C:\Python315\python.exe"
if not defined PYEXE (
  where python >nul 2>nul && set "PYEXE=python"
)
if not defined PYEXE (
  echo Python is not installed or not on PATH.
  pause
  exit /b 1
)

"%PYEXE%" app.py
if errorlevel 1 (
  echo.
  echo The app exited with an error. Read the message above.
  pause
)
