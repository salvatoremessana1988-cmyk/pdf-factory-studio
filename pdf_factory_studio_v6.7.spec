# -*- mode: python ; coding: utf-8 -*-
# Versione 6.7 (controllo completo: 29 correzioni, foto HEIC, TIFF a più pagine, segnalibri)
# Compilazione:  py -m PyInstaller --noconfirm pdf_factory_studio_v6.7.spec
from PyInstaller.utils.hooks import collect_data_files, collect_submodules, collect_dynamic_libs

block_cipher = None

# File dati: icona, lingue OCR, grafica Pop (font, icone, tema), temi di CustomTkinter e trascinamento file
datas = [
    ('Icona.ico', '.'),
    ('tessdata', 'tessdata'),
    ('assets', 'assets'),
    ('LICENSE', '.'),                     # licenza GNU AGPL v3 (mostrata in Informazioni)
    ('THIRD_PARTY_LICENSES.txt', '.'),    # licenze delle librerie incluse
]
datas += collect_data_files('customtkinter')
datas += collect_data_files('tkinterdnd2')
datas += collect_data_files('pptx')       # modello vuoto di PowerPoint (PDF in PowerPoint)
datas += collect_data_files('docx')

# Moduli da importare esplicitamente
hiddenimports = [
    'customtkinter',
    'pdf2docx',
    'pymupdf',
    'docx',
    'PIL',
    'PIL.ImageTk',
    'pillow_heif',
    '_pillow_heif',
    'tkinterdnd2',
    'pop_stile',
    'lingua',
    'traduzioni_en',
    'pdf_traduci',
    'lingue_traduzione',
    'ctranslate2',
    'sentencepiece',
    'pdf_office',
    'pptx',
    'openpyxl',
    'fontTools.ttLib',
    'pdf_scansiona',
    'pdf_scansiona_ui',
    'pdf_firma',
    'pdf_firma_ui',
    'cv2',
]
hiddenimports += collect_submodules('customtkinter')
hiddenimports += collect_submodules('pdf2docx')
hiddenimports += collect_submodules('pptx')
hiddenimports += collect_submodules('openpyxl')

# DLL native di ctranslate2 e sentencepiece. La wheel di sentencepiece per Windows tiene le sue DLL
# (msvcp140-*.dll, vcomp140-*.dll) in site-packages\sentencepiece.libs, che sentencepiece\__init__.py
# cerca accanto alla cartella del pacchetto: vanno messe nella stessa cartella dentro l'exe.
import glob, os, sentencepiece
binaries = collect_dynamic_libs('ctranslate2') + collect_dynamic_libs('sentencepiece')
_sp_libs = os.path.join(os.path.dirname(os.path.dirname(sentencepiece.__file__)), 'sentencepiece.libs')
binaries += [(dll, 'sentencepiece.libs') for dll in glob.glob(os.path.join(_sp_libs, '*.dll'))]

a = Analysis(
    ['pdf_suite.py'],
    pathex=[],
    binaries=binaries,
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
    name='PDF Factory Studio v6.7',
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
