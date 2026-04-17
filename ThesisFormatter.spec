# -*- mode: python ; coding: utf-8 -*-

from pathlib import Path

from PyInstaller.utils.hooks import collect_submodules


project_root = Path(SPECPATH)
src_root = project_root / "src"
entrypoint = src_root / "thesis_formatter" / "main.py"

hiddenimports = sorted(
    set(
        [
            "pythoncom",
            "pywintypes",
            "win32com",
            "win32com.client",
            "win32com.client.gencache",
            "win32timezone",
        ]
        + collect_submodules("win32com")
    )
)

datas = [
    (str(project_root / "README.md"), "."),
]


a = Analysis(
    [str(entrypoint)],
    pathex=[str(src_root)],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="ThesisFormatter",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="ThesisFormatter",
)
