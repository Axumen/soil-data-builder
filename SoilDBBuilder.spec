# -*- mode: python ; coding: utf-8 -*-
import re
import sys

from PyInstaller.utils.win32.versioninfo import (
    FixedFileInfo, StringFileInfo, StringStruct, StringTable, VarFileInfo, VarStruct,
    VSVersionInfo)

sys.path.insert(0, SPECPATH)
from app_version import VERSION                                    # noqa: E402

if not re.fullmatch(r"\d+\.\d+\.\d+", VERSION):
    raise SystemExit("app_version.VERSION must be MAJOR.MINOR.PATCH, got %r" % VERSION)
_nums = tuple(int(n) for n in VERSION.split(".")) + (0,)

# Shown in the exe's Properties > Details on Windows.
version_info = VSVersionInfo(
    ffi=FixedFileInfo(filevers=_nums, prodvers=_nums),
    kids=[
        StringFileInfo([StringTable("040904B0", [
            StringStruct("FileDescription", "Soil Investigation - Excel Tools"),
            StringStruct("FileVersion", VERSION),
            StringStruct("InternalName", "SoilDBBuilder"),
            StringStruct("OriginalFilename", "SoilDBBuilder.exe"),
            StringStruct("ProductName", "SoilDBBuilder"),
            StringStruct("ProductVersion", VERSION),
        ])]),
        VarFileInfo([VarStruct("Translation", [0x0409, 1200])]),
    ],
)

a = Analysis(
    ['app.py'],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=[],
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
    a.binaries,
    a.datas,
    [],
    name='SoilDBBuilder',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    version=version_info,
)
