# -*- mode: python ; coding: utf-8 -*-
# PyInstaller가 spec을 실행할 때 SPEC(스펙 파일의 절대 경로)을 넣어 줌 → cwd와 무관
import os

_spec_dir = os.path.dirname(os.path.abspath(SPEC))
_project_root = os.path.abspath(os.path.join(_spec_dir, os.pardir))
_script = os.path.join(_project_root, "run_mutomo3_search.py")
_pathex = os.path.join(_project_root, "src")

a = Analysis(
    [_script],
    pathex=[_pathex],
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
    name="Mutomo3_Search",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
