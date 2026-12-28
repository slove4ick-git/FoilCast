@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
call "%~dp0_venv.cmd" || (pause & exit /b 1)
start "" "%VENV_PYW%" run_foilcast.py
