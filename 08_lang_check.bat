@echo off
setlocal EnableExtensions
chcp 65001 >nul
rem 0.6.1: перевірка мов на ЦЬОМУ ПК (Windows, справжні шрифти): вікна uk / en / zh-CN, китайські символи без «квадратиків»,
rem тексти не обрізані. Дані синтетичні; input\, output\, settings.json не змінюються. Звіт: logs\lang_check_*\report.html
cd /d "%~dp0"
set "EXE=dist\FoilCast\FoilCast_DEBUG.exe"
if exist "%EXE%" (
  set "LOGS=dist\FoilCast\logs"
  "%EXE%" --lang-check
) else (
  set "LOGS=logs"
  call "%~dp0_venv.cmd" || exit /b 1
  "%VENV_PY%" run_foilcast.py --lang-check
)
set RC=%errorlevel%
set "LAST="
for /f "delims=" %%F in ('dir /b /ad /o-d "%LOGS%\lang_check_*" 2^>nul') do if not defined LAST set "LAST=%%F"
if defined LAST start "" "%LOGS%\%LAST%\report.html"
echo.
if "%RC%"=="0" (echo РЕЗУЛЬТАТ: PASS) else (echo РЕЗУЛЬТАТ: FAIL — див. report.html)
pause
exit /b %RC%
