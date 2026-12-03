# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec for PartsListHelper.

Build (on Windows):
    .venv\\Scripts\\python -m pip install pyinstaller
    .venv\\Scripts\\python -m PyInstaller --noconfirm --clean partslisthelper.spec

Produces a single windowed executable: dist/PartsListHelper.exe
build_exe.bat runs the tests first and then this spec.

Bundled read-only data: config/field_map.yaml, config/sample_schema.json and
config/email.yaml.
app.settings.resource_path() resolves them through sys._MEIPASS, so they must
land in the "config" folder of the bundle. Per-user files (config.yaml,
schema.json, session.bin, the webview profile and logs) live in
%APPDATA%\\PartsListHelper at runtime and are never bundled.
"""
import os

block_cipher = None

from PyInstaller.utils.hooks import collect_data_files, collect_submodules

datas = [
    ("config/field_map.yaml", "config"),
    ("config/sample_schema.json", "config"),
    ("config/email.yaml", "config"),
]
datas = [(src, dst) for (src, dst) in datas if os.path.exists(src)]
print("Bundling:", [s for s, _ in datas])

# pywebview 6 ships its own PyInstaller hook (webview/__pyinstaller, registered
# through the pyinstaller40 entry point), so its js/lib payload is collected
# automatically. Collect the data and submodules explicitly as well so the
# EdgeChromium/WinForms backends survive --clean builds.
datas += collect_data_files("webview")

hiddenimports = [
    "docx",
    "openpyxl",
    "yaml",
    "requests",
    "webview",
    "webview.platforms.edgechromium",
    "webview.platforms.winforms",
    "clr",
    "clr_loader",
    "pythonnet",
    "win32com",
    "win32com.client",
    "pythoncom",
    "pywintypes",
]
hiddenimports += collect_submodules("webview")

# tkinterdnd2 is optional: the wizard falls back to a plain Tk root without it.
try:
    import tkinterdnd2  # noqa: F401
except ImportError:
    pass
else:
    datas += collect_data_files("tkinterdnd2")
    hiddenimports.append("tkinterdnd2")

a = Analysis(
    ["main.py"],
    pathex=[],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name="PartsListHelper",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,          # windowed GUI app (no console window)
    disable_windowed_traceback=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
