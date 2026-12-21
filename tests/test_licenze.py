# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
"""La licenza AGPL e le licenze di terze parti devono esserci e finire dentro l'app."""
import os

CARTELLA = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _leggi(nome):
    with open(os.path.join(CARTELLA, nome), encoding="utf-8") as f:
        return f.read()


def test_licenza_agpl():
    testo = _leggi("LICENSE")
    assert "GNU AFFERO GENERAL PUBLIC LICENSE" in testo and "Version 3, 19 November 2007" in testo


def test_licenze_terze_parti():
    testo = _leggi("THIRD_PARTY_LICENSES.txt")
    for nome in ("PyMuPDF", "Tesseract", "Tiedemann", "Thottingal", "CC BY 4.0", "SIL Open Font License",
                 "python-pptx", "openpyxl", "pillow-heif", "libheif", "x265"):
        assert nome in testo, nome


def test_spec_includono_le_licenze():
    for spec in ("pdf_factory_studio_v6.7.spec", "pdf_suite_mac.spec"):
        testo = _leggi(spec)
        assert "'LICENSE'" in testo and "'THIRD_PARTY_LICENSES.txt'" in testo, spec
