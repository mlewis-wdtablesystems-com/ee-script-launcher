# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec for Electronics Engineering Assistant Lite.

Build with scripts/launcher/build_lite.ps1. Only the Lite entry point is packed.
PowerShell scripts are copied beside the exe afterwards.
"""

from pathlib import Path

from PyInstaller.utils.hooks import collect_submodules

spec_dir = Path(SPECPATH)
hidden = []
for package in ("uvicorn", "fastapi", "starlette", "anyio", "pydantic"):
    hidden += collect_submodules(package)
hidden += ["multipart", "jinja2", "pydantic_core", "lite_credentials"]

a = Analysis(
    [str(spec_dir / "lite_main.py")],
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
    name="Electronics Engineering Assistant Lite",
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
    name="Electronics Engineering Assistant Lite",
)
