# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
"""Lingua dell'interfaccia (italiano / inglese).

Tutti i testi del programma sono scritti in italiano e passano da tr():
    tr("Unisci PDF")                     -> "Merge PDF" se la lingua è l'inglese
    tr("Pagina {n} di {tot}", n=1, tot=3) -> "Page 1 of 3"

Al primo avvio si usa la lingua del sistema (italiano se il sistema è in
italiano, altrimenti inglese); la scelta fatta poi dalle impostazioni viene
salvata in impostazioni.json nella cartella dei dati dell'utente.
"""
import json
import locale
import os
import subprocess
import sys

from traduzioni_en import EN

LINGUE = {"it": "Italiano", "en": "English"}
LINGUA = "it"          # lingua attiva (i test del motore restano in italiano)
_MANCANTI = set()      # testi senza traduzione incontrati (solo per i controlli)
_INVERSO = None


def _cartella_impostazioni():
    if sys.platform == "darwin":
        return os.path.join(os.path.expanduser("~"), "Library", "Application Support", "PDFSuite")
    base = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    return os.path.join(base, "PDFSuite")


PERCORSO_IMPOSTAZIONI = os.path.join(_cartella_impostazioni(), "impostazioni.json")


def tr(testo, **valori):
    """Traduce un testo dell'interfaccia nella lingua attiva."""
    if LINGUA == "en" and testo:
        tradotto = EN.get(testo)
        if tradotto is None:
            _MANCANTI.add(testo)
            tradotto = testo
        testo = tradotto
    return testo.format(**valori) if valori else testo


def originale(testo):
    """Dal testo mostrato (anche tradotto) al testo italiano: serve per i menu a tendina."""
    global _INVERSO
    if LINGUA == "it":
        return testo
    if _INVERSO is None:
        _INVERSO = {v: k for k, v in EN.items()}
    return _INVERSO.get(testo, testo)


def lingua_di_sistema():
    """'it' se il sistema operativo è in italiano, altrimenti 'en'."""
    codice = ""
    try:
        if sys.platform == "win32":
            import ctypes
            lcid = ctypes.windll.kernel32.GetUserDefaultUILanguage()
            return "it" if (lcid & 0x3FF) == 0x10 else "en"   # 0x10 = LANG_ITALIAN
        if sys.platform == "darwin":
            out = subprocess.run(["defaults", "read", "-g", "AppleLanguages"], capture_output=True,
                                 text=True, timeout=3).stdout
            codice = out.replace("(", "").replace('"', "").strip().split(",")[0].strip()
    except Exception:
        codice = ""
    if not codice:
        for var in ("LC_ALL", "LC_MESSAGES", "LANG", "LANGUAGE"):
            if os.environ.get(var):
                codice = os.environ[var]
                break
    if not codice:
        try:
            codice = locale.getlocale()[0] or ""
        except Exception:
            codice = ""
    return "it" if codice.lower().startswith("it") else "en"


def _leggi_impostazioni():
    try:
        with open(PERCORSO_IMPOSTAZIONI, encoding="utf-8") as f:
            dati = json.load(f)
        return dati if isinstance(dati, dict) else {}
    except Exception:
        return {}


def imposta_lingua(codice):
    global LINGUA
    LINGUA = codice if codice in LINGUE else "en"


def inizializza():
    """All'avvio: lingua salvata nelle impostazioni, altrimenti quella del sistema."""
    salvata = _leggi_impostazioni().get("lingua")
    imposta_lingua(salvata if salvata in LINGUE else lingua_di_sistema())
    return LINGUA


def leggi_valore(chiave, predefinito=None):
    """Altre preferenze salvate nello stesso file (es. gli strumenti usati di recente)."""
    return _leggi_impostazioni().get(chiave, predefinito)


def salva_valore(chiave, valore):
    dati = _leggi_impostazioni()
    dati[chiave] = valore
    try:
        os.makedirs(os.path.dirname(PERCORSO_IMPOSTAZIONI), exist_ok=True)
        with open(PERCORSO_IMPOSTAZIONI, "w", encoding="utf-8") as f:
            json.dump(dati, f, ensure_ascii=False, indent=2)
    except OSError:
        pass


def salva_lingua(codice):
    """Cambia lingua e la ricorda per i prossimi avvii."""
    imposta_lingua(codice)
    dati = _leggi_impostazioni()
    dati["lingua"] = LINGUA
    try:
        os.makedirs(os.path.dirname(PERCORSO_IMPOSTAZIONI), exist_ok=True)
        with open(PERCORSO_IMPOSTAZIONI, "w", encoding="utf-8") as f:
            json.dump(dati, f, ensure_ascii=False, indent=2)
    except OSError:
        pass   # senza permessi la lingua vale solo fino alla chiusura
