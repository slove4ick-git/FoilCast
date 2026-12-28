@echo off
setlocal EnableExtensions
chcp 65001 >nul
rem 0.9.0: signed release for GitHub Release and (optionally) an update folder. No addresses are stored in the code.
rem Usage: 06_publish_update.bat "<private key .pem outside the repository>" ["<update folder>"]
rem Optional: set FOILCAST_KEY_PASS=<passphrase> if the key is encrypted.
cd /d "%~dp0"
if "%~1"=="" (
  echo [ERROR] Specify the private key: 06_publish_update.bat "<keys>-update-XXXX.pem" ["\\<server>\<share>\FoilCast"]
  echo         Create a key once: "%%VENV_PY%%" tools\gen_keys.py --private-dir "<keys>"
  pause
  exit /b 1
)
call "%~dp0_venv.cmd" || (pause & exit /b 1)

set "PASS_ARG="
if defined FOILCAST_KEY_PASS set "PASS_ARG=--passphrase-env FOILCAST_KEY_PASS"
if "%~2"=="" (
  "%VENV_PY%" "%~dp0tools\publish_release.py" --key "%~1" %PASS_ARG%
) else (
  "%VENV_PY%" "%~dp0tools\publish_release.py" --key "%~1" --folder "%~2" %PASS_ARG%
)
if errorlevel 1 (
  echo.
  echo [ERROR] Release was not published. See the message above.
  pause
  exit /b 1
)
pause
exit /b 0
