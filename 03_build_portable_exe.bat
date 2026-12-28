@echo off
setlocal EnableExtensions
chcp 65001 >nul
rem Збірка portable onedir: GUI, DEBUG і окремий updater.
rem Короткі шляхи work/dist у %TEMP%\fcb; чинна dist\FoilCast замінюється лише після успішної збірки.
cd /d "%~dp0"
call "%~dp0_venv.cmd" || (pause & exit /b 1)
set "B=%TEMP%\fcb"
if exist "%B%" rmdir /s /q "%B%"
mkdir "%B%" || goto :fail

"%VENV_PY%" -m PyInstaller --noconfirm --clean --workpath "%B%\w" --distpath "%B%\d" FoilCast.spec
if errorlevel 1 goto :fail
if not exist "%B%\d\FoilCast\FoilCast.exe" goto :fail
if not exist "%B%\d\FoilCast\FoilCast_DEBUG.exe" goto :fail
if not exist "%B%\d\FoilCast\FoilCastUpdater.exe" goto :fail

rem Перевірка нової збірки до заміни: версія через CLI DEBUG-EXE
"%B%\d\FoilCast\FoilCast_DEBUG.exe" --version
if errorlevel 1 goto :fail

rem Ресурси поруч із EXE (settings.json, README, ліцензії, порожні input/output/logs)
copy /y settings.json "%B%\d\FoilCast\" >nul
copy /y README.md "%B%\d\FoilCast\" >nul
copy /y CHANGELOG.md "%B%\d\FoilCast\" >nul
copy /y LICENSE "%B%\d\FoilCast\" >nul
copy /y NOTICE "%B%\d\FoilCast\" >nul
copy /y THIRD_PARTY_LICENSES.md "%B%\d\FoilCast\" >nul
xcopy /E /I /Y /Q templates "%B%\d\FoilCast\templates" >nul
if errorlevel 1 goto :fail
mkdir "%B%\d\FoilCast\input" "%B%\d\FoilCast\output" "%B%\d\FoilCast\logs" 2>nul

rem 1.23.0: самоперевірка НОВОЇ збірки без вікна (синтетичні дані: фольга, лаки, план оплат, вікно offscreen).
rem FAIL — збірку не встановлено, чинна dist\FoilCast не змінюється.
echo.
echo Самоперевірка нової збірки: FoilCast_DEBUG.exe --selftest
"%B%\d\FoilCast\FoilCast_DEBUG.exe" --selftest
if errorlevel 1 (
  echo [ПОМИЛКА] Самоперевірка EXE не пройдена — звіт у %B%\d\FoilCast\logs
  goto :fail
)

if exist "dist\FoilCast" (
  if exist "dist\FoilCast_prev" rmdir /s /q "dist\FoilCast_prev"
  move "dist\FoilCast" "dist\FoilCast_prev" >nul || goto :fail
)
if not exist dist mkdir dist
robocopy "%B%\d\FoilCast" "dist\FoilCast" /E /NFL /NDL /NJH /NJS >nul
if errorlevel 8 goto :fail
echo.
echo Готово: dist\FoilCast\FoilCast.exe (попередня збірка — dist\FoilCast_prev)
echo Для публікації підписаного оновлення виконайте 06_publish_update.bat "<ключ .pem>" ["<папка оновлень>"] після зміни VERSION у foilcast\engine\__init__.py
if not defined FOILCAST_NOPAUSE pause
exit /b 0

:fail
echo.
echo [ПОМИЛКА] Збірку не завершено; чинну dist\FoilCast не змінено.
if not defined FOILCAST_NOPAUSE pause
exit /b 1
