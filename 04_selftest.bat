@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
call "%~dp0_venv.cmd" || (pause & exit /b 1)
"%VENV_PY%" tests\selftest.py
set RC1=%errorlevel%
"%VENV_PY%" tests\demand_test.py
set RC5=%errorlevel%
"%VENV_PY%" tests\update_test.py
set RC2=%errorlevel%
"%VENV_PY%" tests\profile_test.py
set RC6=%errorlevel%
"%VENV_PY%" tests\golden.py --check
set RC7=%errorlevel%
"%VENV_PY%" tests\import_test.py
set RC8=%errorlevel%
"%VENV_PY%" tests\phase4_test.py
set RC9=%errorlevel%
"%VENV_PY%" tests\gui_phase4_test.py
set RC10=%errorlevel%
"%VENV_PY%" tests\i18n_test.py
set RC11=%errorlevel%
"%VENV_PY%" tests\gui_phase5_test.py
set RC12=%errorlevel%
"%VENV_PY%" tests\phase6_test.py
set RC13=%errorlevel%
"%VENV_PY%" tests\phase5b_test.py
set RC14=%errorlevel%
"%VENV_PY%" tests\phase7_test.py
set RC15=%errorlevel%
"%VENV_PY%" tests\phase6b_test.py
set RC15=%errorlevel%
"%VENV_PY%" tests\gui_smoke.py
set RC3=%errorlevel%
"%VENV_PY%" tests\reference_test.py
set RC4=%errorlevel%
echo selftest=%RC1% updates=%RC2% gui_smoke=%RC3% reference=%RC4% demand=%RC5% profiles=%RC6% golden=%RC7% import=%RC8% phase4=%RC9% gui_phase4=%RC10% i18n=%RC11% gui_phase5=%RC12% phase6=%RC13% phase5b=%RC14% phase7=%RC15% phase6b=%RC15%
pause
