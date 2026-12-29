@echo off
setlocal EnableExtensions
chcp 65001 >nul
rem FoilCast — встановлення залежностей. venv: змінна FOILCAST_VENV або .venv поруч із цим файлом (без fallback).
rem Ідемпотентно: повторний запуск не видаляє venv, input, output, settings.json, ui_settings.json.
cd /d "%~dp0"
if defined FOILCAST_VENV (set "VENV_DIR=%FOILCAST_VENV%") else (set "VENV_DIR=%~dp0.venv")
set "VENV_PY=%VENV_DIR%\Scripts\python.exe"

if exist "%VENV_PY%" (
  echo venv вже існує: %VENV_DIR%
) else (
  set "BASE_PY="
  where py >nul 2>nul && set "BASE_PY=py -3"
  if not defined BASE_PY (
    where python >nul 2>nul && set "BASE_PY=python"
  )
  if not defined BASE_PY (
    echo [ПОМИЛКА] Не знайдено Python ^(py.exe або python.exe^). Встановіть Python 3.12/3.13.
    goto :fail
  )
  echo Створення venv: %VENV_DIR%
  call %%BASE_PY%% -m venv "%VENV_DIR%"
  if errorlevel 1 goto :fail
)
if not exist "%VENV_PY%" (
  echo [ПОМИЛКА] Після створення не знайдено %VENV_PY%
  goto :fail
)

"%VENV_PY%" -m pip install --upgrade pip
if errorlevel 1 goto :fail
"%VENV_PY%" -m pip install -r requirements.txt -r requirements-build.txt
if errorlevel 1 goto :fail
"%VENV_PY%" -m pip check
if errorlevel 1 goto :fail
"%VENV_PY%" -c "import PySide6.QtWidgets, openpyxl, xlrd, PyInstaller, cryptography.hazmat.primitives.asymmetric.ed25519; print('Імпорти OK')"
if errorlevel 1 goto :fail

> venv_path.txt echo %VENV_DIR%
echo Шлях venv записано у venv_path.txt

echo Самоперевірка engine (синтетичні дані)...
"%VENV_PY%" tests\selftest.py
if errorlevel 1 goto :fail
echo Прогноз списання: методи 1.17.0 (синтетичні дані)...
"%VENV_PY%" tests\demand_test.py
if errorlevel 1 goto :fail
echo Перевірка автооновлення (синтетичні дані)...
"%VENV_PY%" tests\update_test.py
if errorlevel 1 goto :fail
echo Smoke-тест GUI (offscreen, синтетичні дані)...
"%VENV_PY%" tests\gui_smoke.py
if errorlevel 1 goto :fail
echo Перевірка на еталоні (якщо створено)...
"%VENV_PY%" tests\reference_test.py
if errorlevel 1 goto :fail

echo.
echo Готово.
if not defined FOILCAST_NOPAUSE pause
exit /b 0

:fail
echo.
echo [ПОМИЛКА] Встановлення не завершено. Див. повідомлення вище.
if not defined FOILCAST_NOPAUSE pause
exit /b 1
