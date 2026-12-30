# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec for the no-Python EE Assistant launcher.

Build with scripts/launcher/build_exe.ps1. PowerShell scripts are copied
beside the exe afterwards; they are not packed into the archive.
"""

from pathlib import Path

from PyInstaller.utils.hooks import collect_submodules

spec_dir = Path(SPECPATH)
hidden = []
for package in ("uvicorn", "fastapi", "starlette", "anyio", "pydantic"):
    hidden += collect_submodules(package)
hidden += ["multipart", "jinja2", "pydantic_core"]

a = Analysis(
    [str(spec_dir / "app.py")],
    pathex=[str(spec_dir)],
    binaries=[],
    datas=[
        (str(spec_dir / "templates"), "templates"),
        (str(spec_dir / "static"), "static"),
    ],
    hiddenimports=hidden,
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
    name="EE-Assistant",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="EE-Assistant",
)
