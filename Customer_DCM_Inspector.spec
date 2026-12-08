# -*- mode: python ; coding: utf-8 -*-

from pathlib import Path
from PyInstaller.utils.hooks import collect_submodules, get_package_paths
from pya2l.parser import get_architecture

parser_path = get_package_paths('pya2l')[1]
parser_dll = str(Path(parser_path) / 'a2l_grpc' / ('a2l_grpc_windows_' + get_architecture() + '.dll'))

a = Analysis(
    ['Customer_DCM_Inspector.py'],
    pathex=[parser_path],
    binaries=[(parser_dll, 'pya2l/a2l_grpc')],
    datas=[('docs/VDAS_Icon.ico', 'docs'), ('docs/VDAS_GUI_Banner.png', 'docs')],
    hiddenimports=collect_submodules('protobuf'),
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
    name='VDAS',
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
    icon=['docs/VDAS_Icon.ico'],
)
