# -*- mode: python ; coding: utf-8 -*-
# Versione 6.2.2 (correzioni del check completo: euro nell'editor, OCR capovolto, salvataggio sicuro, Annulla)
# Compilazione:  py -m PyInstaller --noconfirm pdf_factory_studio_v6.2.2.spec
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

block_cipher = None

# File dati: icona, lingue OCR, grafica Pop (font, icone, tema), temi di CustomTkinter e trascinamento file
datas = [
    ('Icona.ico', '.'),
    ('tessdata', 'tessdata'),
    ('assets', 'assets'),
]
datas += collect_data_files('customtkinter')
datas += collect_data_files('tkinterdnd2')

# Moduli da importare esplicitamente
hiddenimports = [
    'customtkinter',
    'pdf2docx',
    'pymupdf',
    'docx',
    'PIL',
    'PIL.ImageTk',
    'tkinterdnd2',
    'pop_stile',
    'lingua',
    'traduzioni_en',
]
hiddenimports += collect_submodules('customtkinter')
hiddenimports += collect_submodules('pdf2docx')

a = Analysis(
    ['pdf_suite.py'],
    pathex=[],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['pytest'],
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='PDF Factory Studio v6.2.2',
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
    icon=['Icona.ico'],
)
