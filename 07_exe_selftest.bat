@echo off
setlocal EnableExtensions
chcp 65001 >nul
rem 1.23.0: самоперевірка ЗІБРАНОЇ програми без вікна (dist\FoilCast). Дані — синтетичні, у тимчасовій папці;
rem input\, output\, settings.json не змінюються. Звіти — dist\FoilCast\logs\selftest_*.txt
cd /d "%~dp0"
set "D=dist\FoilCast"
if not exist "%D%\FoilCast_DEBUG.exe" (
  echo [ПОМИЛКА] Не знайдено %D%\FoilCast_DEBUG.exe — спершу 03_build_portable_exe.bat
  pause
  exit /b 1
)
echo 1/2 FoilCast_DEBUG.exe --selftest (консольна збірка)
"%D%\FoilCast_DEBUG.exe" --selftest
set RC1=%errorlevel%
echo.
echo 2/2 FoilCast.exe --selftest (віконна збірка, вікно не відкривається)
start "" /wait "%D%\FoilCast.exe" --selftest
set RC2=%errorlevel%
for /f "delims=" %%F in ('dir /b /o-d "%D%\logs\selftest_*.txt" 2^>nul') do (
  set "LAST=%%F"
  goto :show
)
:show
if defined LAST (
  echo.
  echo Звіт віконної збірки: %D%\logs\%LAST%
  type "%D%\logs\%LAST%"
)
echo.
echo DEBUG=%RC1% GUI=%RC2% (0 — PASS)
if not "%RC1%"=="0" goto :bad
if not "%RC2%"=="0" goto :bad
echo Самоперевірка EXE: PASS
pause
exit /b 0
:bad
echo [ПОМИЛКА] Самоперевірка EXE: FAIL — див. звіт вище
pause
exit /b 1
