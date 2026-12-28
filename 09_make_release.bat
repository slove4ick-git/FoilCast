@echo off
setlocal EnableExtensions
chcp 65001 >nul
rem 0.1.0: full public release on Windows in one command:
rem   1) signing key (outside the source folder; created once) + public key in foilcast\update_keys.json
rem   2) portable build (03_build_portable_exe.bat: PyInstaller onedir + EXE selftest)
rem   3) tools\make_release.py: portable ZIP + source ZIP + latest.json/.sig + SHA256SUMS(.sig) + RELEASE_REPORT.md
rem Usage: 09_make_release.bat ["<private key .pem>"]
rem Default key folder: %USERPROFILE%\FoilCast_keys (back it up; never commit it).
rem Optional: set FOILCAST_KEY_PASS=<passphrase> for an encrypted key.
cd /d "%~dp0"
call "%~dp0_venv.cmd" || (pause & exit /b 1)
set "KEYDIR=%USERPROFILE%\FoilCast_keys"
set "KEY="
if not "%~1"=="" set "KEY=%~f1"
if not defined KEY if exist "%KEYDIR%" for %%F in ("%KEYDIR%\foilcast-update-*.pem") do set "KEY=%%~fF"
set "PASS_ARG="
if defined FOILCAST_KEY_PASS set "PASS_ARG=--passphrase-env FOILCAST_KEY_PASS"

if not defined KEY (
  echo [1/3] No signing key found - creating a new Ed25519 key in %KEYDIR%
  "%VENV_PY%" tools\gen_keys.py --private-dir "%KEYDIR%" --comment "FoilCast publisher" %PASS_ARG%
  if errorlevel 1 goto :fail
  for %%F in ("%KEYDIR%\foilcast-update-*.pem") do set "KEY=%%~fF"
) else (
  echo [1/3] Signing key: %KEY%
  "%VENV_PY%" tools\gen_keys.py --register-existing "%KEY%" --comment "FoilCast publisher" %PASS_ARG%
  if errorlevel 1 goto :fail
)
if not defined KEY goto :fail

echo.
echo [2/3] Portable build
set "FOILCAST_NOPAUSE=1"
call "%~dp003_build_portable_exe.bat"
if errorlevel 1 goto :fail
set "FOILCAST_NOPAUSE="

echo.
echo [3/3] Release files and checks
"%VENV_PY%" tools\make_release.py --key "%KEY%" %PASS_ARG%
if errorlevel 1 goto :fail
echo.
echo Done: dist\public (see RELEASE_REPORT.md). Back up %KEYDIR% to offline media.
echo Commit foilcast\update_keys.json if it changed (public key only).
pause
exit /b 0

:fail
echo.
echo [ERROR] Release not created. See the messages above.
pause
exit /b 1
