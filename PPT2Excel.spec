# -*- mode: python ; coding: utf-8 -*-
# PyInstaller spec for PPT2Excel GUI

import sys
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

block_cipher = None

a = Analysis(
    ['app.py'],
    pathex=[],
    binaries=[],
    datas=[
        # Include lxml and openpyxl data files
        *collect_data_files('lxml'),
        *collect_data_files('openpyxl'),
    ],
    hiddenimports=[
        'lxml._elementpath',
        'lxml.etree',
        'openpyxl',
        'openpyxl.cell._writer',
        'openpyxl.chart',
        'openpyxl.utils',
        'zipfile',
        're',
        'excel',
    ],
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
    name='PPT2Excel',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,          # No console window
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    # icon='assets/icon.ico',  # Uncomment if you add an icon
)
