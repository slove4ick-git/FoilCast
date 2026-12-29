@echo off
setlocal EnableExtensions
chcp 65001 >nul
rem Зібрати й перевірити реліз наявним ключем підпису та закоміченим відкритим ключем.
rem Використання: 09_make_release.bat "<existing private key .pem>"
rem Для зашифрованого ключа задайте FOILCAST_KEY_PASS.
cd /d "%~dp0"
call "%~dp0_venv.cmd" || (pause & exit /b 1)
if "%~1"=="" (
  echo [ERROR] An existing signing key path is required. No key will be generated.
  goto :fail
)
set "KEY=%~f1"
if not exist "%KEY%" (
  echo [ERROR] The specified signing key does not exist.
  goto :fail
)
set "PASS_ARG="
if defined FOILCAST_KEY_PASS set "PASS_ARG=--passphrase-env FOILCAST_KEY_PASS"

echo [1/3] Checking the existing key against committed foilcast\update_keys.json
"%VENV_PY%" tools\gen_keys.py --check-existing "%KEY%" %PASS_ARG%
if errorlevel 1 goto :fail

echo.
echo [2/3] Portable build
set "FOILCAST_NOPAUSE=1"
call "%~dp003_build_portable_exe.bat"
if errorlevel 1 goto :fail

echo.
echo [3/3] Release files and checks
"%VENV_PY%" tools\make_release.py --key "%KEY%" %PASS_ARG%
if errorlevel 1 goto :fail
echo.
echo Done: dist\public (see RELEASE_REPORT.md).
if not defined FOILCAST_NOPAUSE pause
exit /b 0

:fail
echo.
echo [ERROR] Release not created. See the messages above.
if not defined FOILCAST_NOPAUSE pause
exit /b 1
