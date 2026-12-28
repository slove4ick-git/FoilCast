# -*- mode: python ; coding: utf-8 -*-
# PyInstaller onedir: FoilCast.exe (GUI) + FoilCast_DEBUG.exe (консоль) зі спільною папкою _internal.
# Без --collect-all PySide6 і без спекулятивних hiddenimports: штатні хуки для фактично імпортованих
# QtCore/QtGui/QtWidgets; openpyxl, et_xmlfile, xlrd знаходяться аналізом імпортів.
import os

ROOT = os.path.abspath(SPECPATH)

a = Analysis(
    [os.path.join(ROOT, "run_foilcast.py")],
    pathex=[ROOT],
    binaries=[],
    # locales/ і profiles/ — дані, які engine читає з диска (foilcast/engine/terms.py, profile.py): без них EXE не стартує
    datas=[(os.path.join(ROOT, "assets", "app.ico"), "assets"), (os.path.join(ROOT, "assets", "app.png"), "assets"),
           (os.path.join(ROOT, "assets", "fonts"), os.path.join("assets", "fonts")),
           (os.path.join(ROOT, "foilcast", "locales"), os.path.join("foilcast", "locales")),
           (os.path.join(ROOT, "foilcast", "profiles"), os.path.join("foilcast", "profiles")),
           # 0.9.0: довірені відкриті ключі підпису оновлень (engine/updates.py, KEYS_FILE); cryptography (Ed25519)
           # знаходиться аналізом імпортів у verify_signature і штатним хуком pyinstaller-hooks-contrib
           (os.path.join(ROOT, "foilcast", "update_keys.json"), "foilcast")],
    hiddenimports=[],
    hookspath=[],
    runtime_hooks=[],
    excludes=["tkinter", "unittest", "pydoc", "tests"],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe_gui = EXE(pyz, a.scripts, [], exclude_binaries=True, name="FoilCast", console=False, icon=os.path.join(ROOT, "assets", "app.ico"),
              debug=False, strip=False, upx=False)
exe_dbg = EXE(pyz, a.scripts, [], exclude_binaries=True, name="FoilCast_DEBUG", console=True, icon=os.path.join(ROOT, "assets", "app.ico"),
              debug=False, strip=False, upx=False)

# One-file updater uses only the standard library and remains independent of _internal,
# so it can safely replace the application's bundled runtime after the GUI exits.
updater_analysis = Analysis(
    [os.path.join(ROOT, "foilcast", "updater.py")],
    pathex=[ROOT],
    binaries=[],
    datas=[],
    hiddenimports=[],
    hookspath=[],
    runtime_hooks=[],
    excludes=["tkinter", "unittest", "pydoc", "tests"],
    noarchive=False,
)
updater_pyz = PYZ(updater_analysis.pure)
updater_exe = EXE(
    updater_pyz,
    updater_analysis.scripts,
    updater_analysis.binaries,
    updater_analysis.datas,
    [],
    name="FoilCastUpdater",
    console=False,
    icon=os.path.join(ROOT, "assets", "app.ico"),
    debug=False,
    strip=False,
    upx=False,
)
coll = COLLECT(
    exe_gui,
    exe_dbg,
    updater_exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name="FoilCast",
)
