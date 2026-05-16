# -*- mode: python ; coding: utf-8 -*-
"""
NodoLeads.spec — PyInstaller build spec.
Genera dist/NodoLeads/ (carpeta, no archivo único).

IMPORTANTE: Se usa --onedir en lugar de --onefile porque NodoLeads.exe
se spawna a sí mismo como subprocess para correr pipeline.py.
Con --onefile cada spawn re-extraería el bundle (~80MB) y fallaría con
"Failed to import encodings module". Con --onedir no hay extracción en
cada ejecución, el subprocess usa el mismo directorio directamente.

Uso:
    pyinstaller NodoLeads.spec --clean
"""

import sys
from pathlib import Path

BASE = Path(SPECPATH)

block_cipher = None

a = Analysis(
    [str(BASE / 'app.py')],
    pathex=[str(BASE)],
    binaries=[],
    datas=[
        # Incluir assets de imágenes
        (str(BASE / 'Imagenes'), 'Imagenes'),
        # Incluir geodata y módulo app_data
        (str(BASE / 'app_data'), 'app_data'),
        # Incluir scripts de tools (se ejecutan como subprocess)
        (str(BASE / 'tools'), 'tools'),
        # Incluir .env si existe (para API keys)
        *([( str(BASE / '.env'), '.')] if (BASE / '.env').exists() else []),
    ],
    hiddenimports=[
        'PySide6.QtCore',
        'PySide6.QtGui',
        'PySide6.QtWidgets',
        'PySide6.QtNetwork',
        'pandas',
        'pandas._libs.tslibs.np_datetime',
        'pandas._libs.tslibs.nattype',
        'pandas._libs.tslibs.timezones',
        'rapidfuzz',
        'xlsxwriter',
        'openpyxl',
        'openpyxl.styles',
        'bs4',
        'lxml',
        'httpx',
        'dotenv',
        'PIL',
        'PIL.Image',
        'zipfile',
        'unicodedata',
        'encodings',
        'encodings.utf_8',
        'encodings.latin_1',
        'encodings.cp1252',
        'encodings.ascii',
        'playwright',
        'playwright.async_api',
        'playwright.sync_api',
        'playwright._impl._driver',
        'greenlet',
        'greenlet._greenlet',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['pymongo', 'pytest', 'PyQt5', 'PyQt6', 'tkinter'],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

# --onedir: exclude_binaries=True → los binarios van en COLLECT
exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,          # <-- clave para onedir
    name='NodoLeads',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,                  # Sin ventana de consola
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=str(BASE / '.tmp' / 'nodo_icon.ico') if (BASE / '.tmp' / 'nodo_icon.ico').exists()
         else (str(BASE / 'Imagenes' / 'NODO_Consultores_logo.jpg')
               if (BASE / 'Imagenes' / 'NODO_Consultores_logo.jpg').exists()
               else None),
    version_file=None,
)

# COLLECT agrupa todo en dist/NodoLeads/
coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='NodoLeads',
)
