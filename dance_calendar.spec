# -*- mode: python ; coding: utf-8 -*-

block_cipher = None

a = Analysis(
    ['dance_calendar_optimizer.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('texty', 'texty'),  # Include texty folder with all groups/data
    ],
    hiddenimports=[
        'customtkinter',
        'PIL._tkinter_finder',
        'openpyxl',
        'pandas',
        'numpy',
        'reading_data',
        'func',
        'openpyxl.cell._writer',
        'openpyxl.styles.stylesheet',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'PyQt5',
        'PyQt6',
        'PySide2',
        'PySide6',
        'kivy',
        'kivymd',
        'matplotlib',
        'IPython',
        'jupyter',
        'notebook',
        'scipy',
        'pygame',
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='Dance Calendar Optimizer',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,  # Hide console window (set to True for debugging)
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon='icon.ico',  # Icon file in the same directory as spec file
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='Dance Calendar Optimizer',
)