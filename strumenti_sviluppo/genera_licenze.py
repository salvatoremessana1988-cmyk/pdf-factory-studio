# SPDX-License-Identifier: AGPL-3.0-or-later
"""Crea THIRD_PARTY_LICENSES.txt: l'elenco dei componenti di terze parti inclusi in
PDF Factory Studio, con il testo delle loro licenze.

Uso (dalla cartella del progetto, con le librerie di requirements.txt installate):
    py strumenti_sviluppo/genera_licenze.py

Le licenze delle librerie Python si leggono dai pacchetti installati; quelle dei
componenti non Python (Tesseract, Leptonica, Tcl/Tk, Python, icone...) sono nella
cartella licenze/. Da rilanciare quando si aggiunge o si toglie una libreria.
"""
import os
import sys
from importlib import metadata

RADICE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LICENZE = os.path.join(RADICE, "licenze")
USCITA = os.path.join(RADICE, "THIRD_PARTY_LICENSES.txt")

# Librerie Python incluse nell'app (quelle di requirements.txt e le loro dipendenze).
# Esclusi gli strumenti usati solo per compilare o provare (PyInstaller, pytest).
LIBRERIE = [
    # nome del pacchetto, licenza, file con il testo (None = cercalo nel pacchetto)
    ("PyMuPDF", "GNU AGPL v3.0 (MuPDF: Artifex Software, Inc.)", None),
    ("pymupdf4llm", "GNU AGPL v3.0 (Artifex Software, Inc.)", "@LICENSE"),
    ("pdf2docx", "MIT", None),
    ("python-docx", "MIT", None),
    ("python-pptx", "MIT", None),
    ("XlsxWriter", "BSD-2-Clause", None),
    ("openpyxl", "MIT", None),
    ("et_xmlfile", "MIT", None),
    ("customtkinter", "MIT", None),
    ("darkdetect", "BSD-3-Clause", None),
    ("tkinterdnd2", "MIT", None),
    ("pillow", "MIT-CMU", None),
    ("pillow-heif", "BSD-3-Clause", None),
    ("ctranslate2", "MIT", "ctranslate2.txt"),
    ("sentencepiece", "Apache-2.0", "apache-2.0.txt"),
    ("numpy", "BSD-3-Clause", None),
    ("opencv-python-headless", "Apache-2.0", None),
    ("onnxruntime", "MIT", "onnxruntime.txt"),
    ("fonttools", "MIT", None),
    ("lxml", "BSD-3-Clause", None),
    ("fire", "Apache-2.0", None),
    ("termcolor", "MIT", None),
    ("networkx", "BSD-3-Clause", None),
    ("psutil", "BSD-3-Clause", None),
    ("PyYAML", "MIT", None),
    ("tabulate", "MIT", None),
    ("protobuf", "BSD-3-Clause", None),
    ("flatbuffers", "Apache-2.0", None),
    ("packaging", "Apache-2.0 OR BSD-2-Clause", None),
    ("typing_extensions", "PSF-2.0", None),
]

INTESTAZIONE = """\
PDF Factory Studio - Third-party software / Software di terze parti
===================================================================

PDF Factory Studio is free software, released under the GNU Affero General Public
License v3.0 or later (see LICENSE). Source code:
https://github.com/salvatoremessana1988-cmyk/pdf-factory-studio

PDF Factory Studio includes or uses the following third-party components.
Each one remains under its own license, reproduced below.
PDF Factory Studio include o usa i seguenti componenti di terze parti, ognuno con la
propria licenza, riportata qui sotto.
"""

ALTRI = [
    ("Python", "Python Software Foundation License", "python.txt",
     "Python interpreter and standard library, bundled by PyInstaller."),
    ("Tcl/Tk", "Tcl/Tk license (BSD-style)", ["tcl.txt", "tk.txt"],
     "Graphical toolkit used through tkinter."),
    ("MuPDF third-party libraries", "various", None,
     "PyMuPDF contains MuPDF and the libraries it is built with, among them: FreeType "
     "(FreeType License), HarfBuzz (MIT), jbig2dec (AGPL-3.0), Little CMS (MIT), libjpeg "
     "(IJG License), OpenJPEG (BSD-2-Clause), zlib (zlib License), Gumbo (Apache-2.0), "
     "Tesseract OCR and Leptonica (see below). Details: https://mupdf.com/licensing and "
     "https://github.com/ArtifexSoftware/mupdf/tree/master/thirdparty"),
    ("Tesseract OCR", "Apache-2.0", "apache-2.0.txt",
     "OCR engine (built into MuPDF). https://github.com/tesseract-ocr/tesseract"),
    ("Tesseract language data (tessdata_fast)", "Apache-2.0", None,
     "Files in tessdata/ (eng, ita, fra, deu, spa, osd) and the languages downloaded on first "
     "use. https://github.com/tesseract-ocr/tessdata_fast - license text: see Tesseract OCR above."),
    ("Leptonica", "BSD-2-Clause (Leptonica license)", "leptonica.txt",
     "Image library used by Tesseract. http://www.leptonica.org"),
    ("libheif and libde265", "GNU LGPL v3.0", ["lgpl-3.0.txt", "gpl-3.0.txt"],
     "HEIC photos (distributed with pillow-heif, as separate DLLs). Source code: "
     "https://github.com/strukturag/libheif - https://github.com/strukturag/libde265"),
    ("x265", "GNU GPL v2.0 or later", "gpl-2.0.txt",
     "Distributed with pillow-heif, as a separate DLL. Source code: "
     "https://github.com/Multicorewareinc/x265"),
    ("GCC and MinGW-w64 runtime libraries", "GPL-3.0 with GCC Runtime Library Exception; winpthreads: MIT and BSD",
     ["gcc-runtime.txt", "winpthreads.txt"],
     "libgcc, libstdc++ and winpthreads, distributed with pillow-heif. GPL v3.0 text: see libheif above."),
    ("Space Grotesk font", "SIL Open Font License 1.1", "../assets/fonts/OFL_SpaceGrotesk.txt",
     "Copyright 2020 The Space Grotesk Project Authors."),
    ("Archivo Black font", "SIL Open Font License 1.1", "../assets/fonts/OFL_ArchivoBlack.txt",
     "Copyright 2017 The Archivo Black Project Authors."),
    ("Great Vibes font", "SIL Open Font License 1.1", "../assets/firme/OFL_GreatVibes.txt",
     "Copyright 2015 The Great Vibes Pro Project Authors. Used for typed signatures in Sign PDF."),
    ("Dancing Script font", "SIL Open Font License 1.1", "../assets/firme/OFL_DancingScript.txt",
     "Copyright 2016 The Dancing Script Project Authors, with Reserved Font Name 'Dancing Script'. Used for typed signatures in Sign PDF."),
    ("Caveat font", "SIL Open Font License 1.1", "../assets/firme/OFL_Caveat.txt",
     "Copyright 2014 The Caveat Project Authors. Used for typed signatures in Sign PDF."),
    ("Sacramento font", "SIL Open Font License 1.1", "../assets/firme/OFL_Sacramento.txt",
     "Copyright (c) 2012 Brian J. Bonislawsky DBA Astigmatic (AOETI), with Reserved Font Name 'Sacramento'. Used for typed signatures in Sign PDF."),
    ("Mrs Saint Delafield font", "SIL Open Font License 1.1", "../assets/firme/OFL_MrsSaintDelafield.txt",
     "Copyright (c) 2011 Alejandro Paul, with Reserved Font Name 'Mrs Saint Delafield'. Used for typed signatures in Sign PDF."),
    ("Homemade Apple font", "Apache-2.0", "../assets/firme/APACHE_HomemadeApple.txt",
     "Copyright (c) 2010 Font Diner, Inc. Used for typed signatures in Sign PDF."),
    ("Feather Icons", "MIT", "feather.txt",
     "Some interface icons are drawn after Feather icons. https://feathericons.com"),
    ("Tabler Icons", "MIT", "tabler.txt",
     "Some interface icons are drawn after Tabler icons. https://tabler.io/icons"),
    ("Argos Translate", "MIT", "argos-translate.txt",
     "Translate PDF uses translation models published by the Argos Translate project "
     "(https://github.com/argosopentech/argos-translate), downloaded on first use from "
     "argos-net.com and run with CTranslate2 and SentencePiece."),
    ("Translation models English-Italian, Italian-English (OPUS-MT, Helsinki-NLP/opus-mt-en-it and "
     "opus-mt-it-en)", "Apache-2.0", None,
     "Models trained by the Language Technology Research Group at the University of Helsinki "
     "(OPUS-MT, https://github.com/Helsinki-NLP/Opus-MT), converted to CTranslate2 format and "
     "downloaded on first use from the app's public GitHub repository. "
     "https://huggingface.co/Helsinki-NLP/opus-mt-en-it - https://huggingface.co/Helsinki-NLP/opus-mt-it-en\n"
     "Credits: Jorg Tiedemann and Santhosh Thottingal, \"OPUS-MT - Building open translation "
     "services for the World\", EAMT 2020. License text: see sentencepiece above (Apache License 2.0)."),
    ("Translation models English-French, French-English, English-Chinese, Chinese-English "
     "(Argos Translate 1.9, based on OPUS-MT)",
     "Creative Commons Attribution 4.0 International (CC BY 4.0)", None,
     "Models trained by the Language Technology Research Group at the University of Helsinki "
     "(OPUS-MT, https://github.com/Helsinki-NLP/Opus-MT).\n"
     "Attribution: Jorg Tiedemann and Santhosh Thottingal, \"OPUS-MT - Building open translation "
     "services for the World\", Proceedings of the 22nd Annual Conference of the European "
     "Association for Machine Translation (EAMT), 2020.\n"
     "License: https://creativecommons.org/licenses/by/4.0/"),
]


def _testo_pacchetto(nome):
    """Testo di tutti i file di licenza contenuti nel pacchetto installato."""
    dist = metadata.distribution(nome)
    testi = []
    for f in sorted(dist.files or [], key=str):
        base = os.path.basename(str(f)).upper()
        if base.startswith(("LICENSE", "LICENCE", "COPYING")) and ".dist-info" in str(f):
            with open(f.locate(), encoding="utf-8", errors="replace") as fh:
                testo = fh.read().strip()
            if testo:
                testi.append(testo)
    return "\n\n".join(testi) or None


def _leggi(nome_file):
    with open(os.path.join(LICENZE, nome_file), encoding="utf-8", errors="replace") as f:
        return f.read()


def _blocco(titolo, licenza, testo, nota=None):
    righe = ["", "-" * 78, titolo, "License: " + licenza]
    if nota:
        righe.append(nota)
    if testo:
        righe += ["", testo.strip()]
    return "\n".join(righe) + "\n"


def genera():
    parti = [INTESTAZIONE, "\n\nPYTHON LIBRARIES\n================\n"]
    mancanti = []
    for nome, licenza, file_testo in LIBRERIE:
        try:
            versione = metadata.version(nome)
        except metadata.PackageNotFoundError:
            mancanti.append(nome)
            continue
        testo = None
        if file_testo and file_testo != "@LICENSE":
            testo = _leggi(file_testo)
        elif file_testo == "@LICENSE":
            testo = "See the GNU Affero General Public License v3.0 in LICENSE."
        else:
            testo = _testo_pacchetto(nome)
        if not testo:
            mancanti.append(nome)
        url = metadata.metadata(nome).get("Home-page") or ""
        for chiave, valore in (metadata.metadata(nome).items()):
            if not url and chiave == "Project-URL":
                url = valore.split(",", 1)[-1].strip()
        parti.append(_blocco(f"{nome} {versione}", licenza, testo, url or None))

    parti.append("\n\nOTHER COMPONENTS\n================\n")
    for titolo, licenza, file_testo, nota in ALTRI:
        if isinstance(file_testo, list):
            testo = "\n\n".join(_leggi(f) for f in file_testo)
        elif file_testo:
            testo = _leggi(file_testo)
        else:
            testo = None
        parti.append(_blocco(titolo, licenza, testo, nota))

    with open(USCITA, "w", encoding="utf-8", newline="\n") as f:
        f.write("".join(parti))
    print("Scritto", USCITA)
    if mancanti:
        print("ATTENZIONE, testo di licenza non trovato per:", ", ".join(mancanti))
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(genera())
