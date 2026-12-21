# -*- mode: python ; coding: utf-8 -*-
# Versione per Mac (va compilata SU un Mac, ad es. con GitHub Actions):
#   python -m PyInstaller --noconfirm pdf_suite_mac.spec   ->  dist/PDF Factory Studio.app
# Serve Icona.icns (il workflow la crea da Icona.ico).
import os
from PyInstaller.utils.hooks import collect_data_files, collect_submodules, collect_dynamic_libs

VERSIONE = "6.5"

datas = [('tessdata', 'tessdata'), ('assets', 'assets'),
         ('LICENSE', '.'), ('THIRD_PARTY_LICENSES.txt', '.')]   # licenze mostrate in Informazioni
datas += collect_data_files('customtkinter')
datas += collect_data_files('tkinterdnd2')
datas += collect_data_files('pptx')
datas += collect_data_files('docx')

hiddenimports = ['customtkinter', 'pdf2docx', 'pymupdf', 'docx', 'PIL', 'PIL.ImageTk', 'pillow_heif', 'tkinterdnd2', 'pop_stile', 'lingua', 'traduzioni_en',
                 'pdf_traduci', 'lingue_traduzione', 'ctranslate2', 'sentencepiece',
                 'pdf_office', 'pptx', 'openpyxl', 'fontTools.ttLib',
                 'pdf_scansiona', 'pdf_scansiona_ui', 'cv2']
hiddenimports += collect_submodules('customtkinter')
hiddenimports += collect_submodules('pdf2docx')
hiddenimports += collect_submodules('pptx')
hiddenimports += collect_submodules('openpyxl')

# DLL/dylib native di ctranslate2 e sentencepiece (su Mac stanno dentro i pacchetti stessi)
binaries = collect_dynamic_libs('ctranslate2') + collect_dynamic_libs('sentencepiece')

a = Analysis(
    ['pdf_suite.py'],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    excludes=['pytest'],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='PDF Factory Studio',
    debug=False,
    strip=False,
    upx=False,
    console=False,
    argv_emulation=False,
)
coll = COLLECT(exe, a.binaries, a.datas, strip=False, upx=False, name='PDF Factory Studio')
app = BUNDLE(
    coll,
    name='PDF Factory Studio.app',
    icon='Icona.icns' if os.path.exists('Icona.icns') else None,
    bundle_identifier='it.pdfsuite.app',
    version=VERSIONE,
    info_plist={
        'CFBundleDisplayName': 'PDF Factory Studio',
        'CFBundleShortVersionString': VERSIONE,
        'NSHighResolutionCapable': True,
        'CFBundleDevelopmentRegion': 'en',
        'CFBundleLocalizations': ['en', 'it'],
        'LSMinimumSystemVersion': '11.0',
    },
)
