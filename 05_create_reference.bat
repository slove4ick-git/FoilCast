@echo off
setlocal
chcp 65001 >nul
rem D3: еталон зі СПРАВЖНІХ файлів (найновіші в папці input) — знеособлена копія в tests\reference.
rem Ключ «справжній код ↔ анонімний» пишеться в output\reference_key_*.csv — нікому не передавайте.
cd /d "%~dp0"
call "%~dp0_venv.cmd" || (pause & exit /b 1)
"%VENV_PY%" tools\make_reference.py %*
if errorlevel 1 goto :fail
"%VENV_PY%" tests\reference_test.py
pause
exit /b 0
:fail
echo [ПОМИЛКА] Еталон не створено.
pause
exit /b 1
