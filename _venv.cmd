@echo off
rem Shared: reads venv_path.txt and sets VENV_PY. No fallback to another environment.
rem Default location: .venv next to this file (override: create venv_path.txt or set FOILCAST_VENV).
set "VENV_DIR="
if exist "%~dp0venv_path.txt" set /p VENV_DIR=<"%~dp0venv_path.txt"
if not defined VENV_DIR if defined FOILCAST_VENV set "VENV_DIR=%FOILCAST_VENV%"
if not defined VENV_DIR set "VENV_DIR=%~dp0.venv"
set "VENV_PY=%VENV_DIR%\Scripts\python.exe"
set "VENV_PYW=%VENV_DIR%\Scripts\pythonw.exe"
if not exist "%VENV_PY%" (
  echo [ERROR] %VENV_PY% not found. Run 01_install_dependencies.bat first.
  exit /b 1
)
exit /b 0
