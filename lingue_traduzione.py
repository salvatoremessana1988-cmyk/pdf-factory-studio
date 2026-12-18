# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
"""Lingue di Traduci PDF (traduzione offline): italiano, inglese, cinese e francese.

Per ogni lingua: nome in italiano, nome in inglese, lingua OCR (Tesseract) per le pagine scansionate.
I modelli di traduzione vanno sempre da o verso l'inglese: le altre coppie passano dall'inglese.
"""

# (codice, italiano, inglese, ocr)
_LINGUE = [
    ("it", "Italiano", "Italian", "ita"),
    ("en", "Inglese", "English", "eng"),
    ("zh", "Cinese", "Chinese", "chi_sim"),
    ("fr", "Francese", "French", "fra"),
]

AUTOMATICA = "auto"
NOME_AUTOMATICA = {"it": "Rileva lingua", "en": "Detect language"}

# Lingue scritte da destra a sinistra (nessuna tra quelle attuali; resta per quelle future)
DESTRA_SINISTRA = set()

CODICI = [c for c, *_ in _LINGUE]
_PER_CODICE = {c: (it, en, ocr) for c, it, en, ocr in _LINGUE}


def nome(codice, lingua_interfaccia="it"):
    """Nome della lingua nella lingua dell'interfaccia ('it' o 'en')."""
    if codice == AUTOMATICA:
        return NOME_AUTOMATICA.get(lingua_interfaccia, NOME_AUTOMATICA["en"])
    voce = _PER_CODICE.get(codice)
    if not voce:
        return codice
    return voce[0] if lingua_interfaccia == "it" else voce[1]


def elenco(lingua_interfaccia="it"):
    """[(codice, nome)] nell'ordine fisso: italiano, inglese, poi le altre."""
    return [(c, nome(c, lingua_interfaccia)) for c in CODICI]


def codice_ocr(codice):
    """Lingua di Tesseract per l'OCR delle scansioni ('' se non c'è)."""
    voce = _PER_CODICE.get(codice)
    return voce[2] if voce else ""
