
# -*- mode: python ; coding: utf-8 -*-

from PyInstaller.utils.hooks import collect_all

# Collect required package files
tkcalendar_datas, tkcalendar_binaries, tkcalendar_hiddenimports = collect_all('tkcalendar')
cryptography_datas, cryptography_binaries, cryptography_hiddenimports = collect_all('cryptography')

a = Analysis(
    ['BILLSOFT.py'],
    pathex=[],

    binaries=(
        tkcalendar_binaries +
        cryptography_binaries
    ),

    datas=(
        tkcalendar_datas +
        cryptography_datas
    ),

    hiddenimports=[
        'flask',
        'werkzeug',
        'jinja2',
        'itsdangerous',
        'click',
        'blinker',
        'win32print',
        'win32timezone',
        'pythoncom',
        'pywintypes',
        'tkcalendar',
        'tkcalendar.dateentry',
        'reportlab',
        'reportlab.pdfgen.canvas',
        'openpyxl',
        'PIL',
        'PIL.Image',
    ] + tkcalendar_hiddenimports + cryptography_hiddenimports,

    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='BillSoft',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name='BillSoft',
)
