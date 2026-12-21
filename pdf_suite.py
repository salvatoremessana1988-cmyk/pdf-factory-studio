# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
import os
import sys
import queue
import shutil
import threading
import subprocess
import webbrowser
import tkinter as tk
from tkinter import filedialog, messagebox
import customtkinter as ctk
from PIL import Image, ImageDraw, ImageFont

import pdf_engine
import lingua
from lingua import tr

NOME_APP = "PDF Factory Studio"
VERSIONE_APP = "6.7"
AUTORE_APP = "Salvatore Messana"
URL_CODICE_SORGENTE = "https://github.com/salvatoremessana1988-cmyk/pdf-factory-studio"
import pdf_editor
import pdf_organizza
import pdf_traduci
import pdf_office
import pdf_scansiona
import pdf_scansiona_ui
import pdf_firma
import pdf_firma_ui
import lingue_traduzione
import pop_stile as pop

# Configurazione grafica CustomTkinter
ctk.set_appearance_mode("Light")
pop.applica_tema()   # stile grafico "Pop" (v6): colori, caratteri e controlli

# Tavolozza colori (stile Pop, vedi pop_stile.py)
COLOR_PRIMARY = pop.INCHIOSTRO
COLOR_PRIMARY_HOVER = "#333333"
COLOR_BG = pop.SFONDO
COLOR_CARD_BG = pop.CARTA
COLOR_BORDER = pop.INCHIOSTRO
COLOR_TEXT_TITLE = pop.INCHIOSTRO
COLOR_TEXT_MUTED = pop.GRIGIO
COLOR_INFO_BG = "#DDF8F9"
COLOR_INFO_BORDER = pop.INCHIOSTRO
COLOR_INFO_TEXT = pop.INCHIOSTRO

# Icona e colore di ogni strumento (icone disegnate in assets/icone)
ICONE_POP = {
    "pdf_to_word": ("word", pop.BLU),
    "pdf_to_ppt": ("ppt", pop.ARANCIO),
    "pdf_to_excel": ("excel", pop.VERDE),
    "word_to_pdf": ("word2pdf", pop.CIANO),
    "ppt_to_pdf": ("ppt2pdf", pop.CORALLO),
    "excel_to_pdf": ("excel2pdf", pop.LIME),
    "unisci": ("merge", pop.ROSA),
    "organizza": ("organize", pop.VIOLA),
    "dividi": ("split", pop.ARANCIO),
    "comprimi": ("compress", pop.LIME),
    "scansiona": ("scanner", pop.GIALLO),
    "ocr": ("ocr", pop.CIANO),
    "traduci": ("translate", pop.VIOLA),
    "img_to_pdf": ("img2pdf", pop.GIALLO),
    "pdf_to_img": ("pdf2img", pop.VERDE),
    "ruota": ("rotate", pop.CORALLO),
    "modifica": ("edit", pop.LILLA),
    "firma": ("sign", pop.ROSA),
    "sblocca": ("unlock", pop.LIME),
    "proteggi": ("lock", pop.BLU),
}


# =========================================================================
# REGISTRO DEGLI STRUMENTI
# Ogni strumento è descritto una sola volta qui: dashboard, schermata di caricamento,
# sidebar e pulsante d'azione leggono tutti da questa tabella.
# =========================================================================
FILETYPES_PDF = [("File PDF", "*.pdf")]
FILETYPES_IMMAGINI = [("Immagini", "*.png *.jpg *.jpeg *.bmp *.webp *.tif *.tiff *.heic *.heif")]
FILETYPES_POWERPOINT = [("Presentazioni PowerPoint", " ".join("*" + e for e in pdf_office.ESTENSIONI_POWERPOINT))]
FILETYPES_EXCEL = [("Fogli Excel", " ".join("*" + e for e in pdf_office.ESTENSIONI_EXCEL))]
FILETYPES_WORD = [("Documenti Word", " ".join("*" + e for e in pdf_office.ESTENSIONI_WORD))]

STRUMENTI = {
    "pdf_to_word": {
        "nome": "PDF in Word", "badge": "CON OCR AVANZATO", "icona": "📄", "colore": "#E5322D",
        "desc": "Converti i tuoi file PDF in documenti DOCX di WORD modificabili. Riconosce scansioni e tabelle.",
        "titolo": "Convertire PDF in WORD",
        "sottotitolo": "Converti i tuoi file PDF in documenti DOCX modificabili con la tecnologia OCR.",
        "testo_tasto": "Seleziona PDF file", "tipo_file": FILETYPES_PDF, "multiplo": False,
        "nota": "Supporta PDF standard, documenti scansionati, tabelle e moduli 730",
        "titolo_sidebar": "PDF in Word", "testo_azione": "Converti in WORD ➔",
    },
    "pdf_to_ppt": {
        "nome": "PDF in PowerPoint", "badge": "CONVERTI", "icona": "📊", "colore": "#D24726",
        "desc": "Trasforma i tuoi PDF in presentazioni PPTX di POWERPOINT, con il testo modificabile.",
        "titolo": "Convertire PDF in POWERPOINT",
        "sottotitolo": "Trasforma i tuoi file PDF in presentazioni PPTX facili da modificare.",
        "testo_tasto": "Seleziona PDF file", "tipo_file": FILETYPES_PDF, "multiplo": False,
        "nota": "Ogni pagina diventa una diapositiva con il testo modificabile",
        "titolo_sidebar": "PDF in PowerPoint", "testo_azione": "Converti in PPTX ➔",
        "titolo_successo": "Il PDF è stato convertito in PowerPoint!",
    },
    "pdf_to_excel": {
        "nome": "PDF in Excel", "badge": "TABELLE", "icona": "📈", "colore": "#1D6F42",
        "desc": "Estrai le tabelle dei tuoi PDF in fogli EXCEL modificabili, anche dai documenti scansionati.",
        "titolo": "Convertire PDF in EXCEL",
        "sottotitolo": "Estrai i dati dai tuoi PDF e mettili in fogli di calcolo Excel in pochi secondi.",
        "testo_tasto": "Seleziona PDF file", "tipo_file": FILETYPES_PDF, "multiplo": False,
        "nota": "Riconosce le tabelle, i numeri e le pagine scansionate",
        "titolo_sidebar": "PDF in Excel", "testo_azione": "Converti in EXCEL ➔",
        "titolo_successo": "Il PDF è stato convertito in Excel!",
    },
    "word_to_pdf": {
        "nome": "Word in PDF", "badge": "CONVERTI", "icona": "📄", "colore": "#2B579A",
        "desc": "Converti i documenti DOC e DOCX di WORD in PDF facili da leggere e condividere.",
        "titolo": "Convertire WORD in PDF",
        "sottotitolo": "Trasforma i tuoi documenti Word in PDF, con la stessa impaginazione dell'originale.",
        "testo_tasto": "Seleziona file WORD", "tipo_file": FILETYPES_WORD, "multiplo": False,
        "nota": "Usa Microsoft Word se è installato, per un risultato identico",
        "titolo_sidebar": "Word in PDF", "testo_azione": "Converti in PDF ➔",
        "titolo_successo": "Il documento Word è ora un PDF!",
    },
    "ppt_to_pdf": {
        "nome": "PowerPoint in PDF", "badge": "CONVERTI", "icona": "📊", "colore": "#D24726",
        "desc": "Converti le presentazioni PPT e PPTX di POWERPOINT in PDF, una pagina per diapositiva.",
        "titolo": "Convertire POWERPOINT in PDF",
        "sottotitolo": "Trasforma le tue presentazioni PowerPoint in PDF facili da condividere.",
        "testo_tasto": "Seleziona file POWERPOINT", "tipo_file": FILETYPES_POWERPOINT, "multiplo": False,
        "nota": "Usa Microsoft PowerPoint se è installato, per un risultato identico",
        "titolo_sidebar": "PowerPoint in PDF", "testo_azione": "Converti in PDF ➔",
        "titolo_successo": "La presentazione è ora un PDF!",
    },
    "excel_to_pdf": {
        "nome": "Excel in PDF", "badge": "CONVERTI", "icona": "📈", "colore": "#1D6F42",
        "desc": "Converti i fogli di calcolo XLS e XLSX di EXCEL in PDF ordinati e pronti da stampare.",
        "titolo": "Convertire EXCEL in PDF",
        "sottotitolo": "Trasforma i tuoi fogli Excel in PDF, con le colonne adattate alla pagina.",
        "testo_tasto": "Seleziona file EXCEL", "tipo_file": FILETYPES_EXCEL, "multiplo": False,
        "nota": "Usa Microsoft Excel se è installato, per un risultato identico",
        "titolo_sidebar": "Excel in PDF", "testo_azione": "Converti in PDF ➔",
        "titolo_successo": "Il foglio Excel è ora un PDF!",
    },
    "unisci": {
        "nome": "Unisci PDF", "badge": "ORGANIZZA", "icona": "🔗", "colore": "#E53935",
        "desc": "Unisci più file PDF nell'ordine che preferisci in un unico documento compatto.",
        "titolo": "Unire PDF",
        "sottotitolo": "Combina più file PDF nell'ordine che preferisci in un unico documento.",
        "testo_tasto": "Seleziona file PDF", "tipo_file": FILETYPES_PDF, "multiplo": True,
        "nota": "Puoi selezionare più file, aggiungerne altri e cambiarne l'ordine",
        "titolo_sidebar": "Unisci PDF", "testo_azione": "Unisci PDF ➔",
    },
    "organizza": {
        "nome": "Organizza PDF", "badge": "PAGINE", "icona": "📑", "colore": "#6366F1",
        "desc": "Riordina, ruota ed elimina le pagine trascinandole, o aggiungi pagine bianche e altri PDF.",
        "titolo": "Organizza PDF",
        "sottotitolo": "Ordina, aggiungi ed elimina pagine PDF. Trascina e rilascia le miniature delle pagine per ordinarle.",
        "testo_tasto": "Seleziona PDF file", "tipo_file": FILETYPES_PDF, "multiplo": True,
        "nota": "Puoi caricare più PDF e mescolarne le pagine",
        "titolo_sidebar": "Organizza PDF", "testo_azione": "Organizza ➔",
    },
    "dividi": {
        "nome": "Dividi PDF", "badge": "ESTRAI", "icona": "✂", "colore": "#F97316",
        "desc": "Estrai una o più pagine dal tuo PDF oppure separa ogni singola pagina in file autonomi.",
        "titolo": "Dividere PDF",
        "sottotitolo": "Estrai pagine, intervalli specifici o converti ogni pagina in un file separato.",
        "testo_tasto": "Seleziona PDF file", "tipo_file": FILETYPES_PDF, "multiplo": False,
        "nota": "Estrai intervalli personalizzati o separa tutte le pagine in un clic",
        "titolo_sidebar": "Dividi PDF", "testo_azione": "Dividi PDF ➔",
    },
    "comprimi": {
        "nome": "Comprimi PDF", "badge": "OTTIMIZZA", "icona": "📉", "colore": "#10B981",
        "desc": "Riduci le dimensioni del file PDF mantenendo testo selezionabile e qualità visiva.",
        "titolo": "Comprimere PDF",
        "sottotitolo": "Riduci le dimensioni del tuo documento senza comprometterne la leggibilità.",
        "testo_tasto": "Seleziona PDF file", "tipo_file": FILETYPES_PDF, "multiplo": False,
        "nota": "Comprime solo le immagini: il testo resta selezionabile e ricercabile",
        "titolo_sidebar": "Comprimi PDF", "testo_azione": "Comprimi PDF ➔",
    },
    "scansiona": {
        "nome": "Scansiona PDF", "badge": "NOVITÀ", "icona": "📠", "colore": "#F59E0B",
        "desc": "Scansiona i documenti con il telefono o con lo scanner e salvali in un PDF, già ritagliati e dritti.",
        "titolo": "Scansiona PDF",
        "sottotitolo": "Trasforma i fogli di carta in un PDF con il telefono o con lo scanner.",
        "titolo_sidebar": "Scansiona PDF", "testo_azione": "Crea PDF ➔",
        "titolo_successo": "La scansione è ora un PDF!",
    },
    "ocr": {
        "nome": "OCR PDF", "badge": "RICERCABILE", "icona": "🔍", "colore": "#2563EB",
        "desc": "Converti file PDF scansionati in PDF con testo selezionabile e ricercabile.",
        "titolo": "OCR PDF",
        "sottotitolo": "Converti file PDF non selezionabili in PDF selezionabili e con testo ricercabile con grande precisione.",
        "testo_tasto": "Seleziona PDF file", "tipo_file": FILETYPES_PDF, "multiplo": False,
        "nota": "Il PDF resta identico: sotto le pagine viene aggiunto il testo riconosciuto",
        "titolo_sidebar": "OCR PDF", "testo_azione": "OCR PDF ➔",
        "titolo_successo": "Il PDF ora è ricercabile!",
    },
    "traduci": {
        "nome": "Traduci PDF", "badge": "4 LINGUE", "icona": "🌐", "colore": "#7C3AED",
        "desc": "Traduci i tuoi PDF in italiano, inglese, cinese e francese mantenendo impaginazione e grafica.",
        "titolo": "Traduci PDF",
        "sottotitolo": "Traduci il tuo PDF in un'altra lingua mantenendo lo stesso aspetto dell'originale.",
        "testo_tasto": "Seleziona PDF file", "tipo_file": FILETYPES_PDF, "multiplo": False,
        "nota": "Traduzione sul tuo computer, anche per i PDF scansionati",
        "titolo_sidebar": "Traduci PDF", "testo_azione": "Traduci PDF ➔",
        "titolo_successo": "Il PDF è stato tradotto!",
    },
    "img_to_pdf": {
        "nome": "Immagini in PDF", "badge": "CONVERTI", "icona": "🖼", "colore": "#8B5CF6",
        "desc": "Converti immagini JPG, PNG, BMP in un documento PDF con layout e margini personalizzati.",
        "titolo": "Convertire Immagini in PDF",
        "sottotitolo": "Trasforma le tue immagini JPG, PNG, BMP in un documento PDF professionale.",
        "testo_tasto": "Seleziona Immagini", "tipo_file": FILETYPES_IMMAGINI, "multiplo": True,
        "nota": "Le foto del telefono vengono raddrizzate automaticamente",
        "titolo_sidebar": "Immagini in PDF", "testo_azione": "Converti in PDF ➔",
    },
    "pdf_to_img": {
        "nome": "PDF in Immagini", "badge": "ESTRAI", "icona": "📷", "colore": "#06B6D4",
        "desc": "Estrai ogni pagina del documento PDF come immagine ad alta risoluzione (PNG o JPG).",
        "titolo": "Convertire PDF in Immagini",
        "sottotitolo": "Estrai tutte le pagine del tuo PDF in immagini PNG o JPG ad alta risoluzione.",
        "testo_tasto": "Seleziona PDF file", "tipo_file": FILETYPES_PDF, "multiplo": False,
        "nota": "Risoluzione nitida a 150 DPI per stampe o presentazioni",
        "titolo_sidebar": "PDF in JPG/PNG", "testo_azione": "Estrai Immagini ➔",
    },
    "ruota": {
        "nome": "Ruota PDF", "badge": "MODIFICA", "icona": "🔄", "colore": "#F59E0B",
        "desc": "Ruota tutte le pagine o solo quelle che scegli di 90°, 180° o 270°.",
        "titolo": "Ruotare pagine PDF",
        "sottotitolo": "Modifica l'orientamento delle pagine del tuo documento PDF.",
        "testo_tasto": "Seleziona PDF file", "tipo_file": FILETYPES_PDF, "multiplo": False,
        "nota": "Ruota tutto il documento o solo alcune pagine",
        "titolo_sidebar": "Ruota PDF", "testo_azione": "Ruota PDF ➔",
    },
    "modifica": {
        "nome": "Modifica PDF", "badge": "EDITOR", "icona": "✏", "colore": "#DB2777",
        "desc": "Aggiungi testo, immagini, forme e disegni, oppure modifica le scritte già presenti nel PDF.",
        "titolo": "Modificare PDF",
        "sottotitolo": "Aggiungi testo, immagini, forme e disegni al tuo PDF o modifica il testo esistente.",
        "testo_tasto": "Seleziona PDF file", "tipo_file": FILETYPES_PDF, "multiplo": False,
        "nota": "Annota il documento o cambia le scritte già presenti",
        "titolo_sidebar": "Modifica PDF", "testo_azione": "Salva PDF ➔",
    },
    "firma": {
        "nome": "Firma PDF", "badge": "NOVITÀ", "icona": "🖋", "colore": "#DB2777",
        "desc": "Firma i PDF con la tua firma scritta, disegnata o da immagine, e aggiungi iniziali, data e timbro.",
        "titolo": "Firmare PDF",
        "sottotitolo": "Crea la tua firma e mettila dove serve sulle pagine del documento.",
        "testo_tasto": "Seleziona PDF file", "tipo_file": FILETYPES_PDF, "multiplo": False,
        "nota": "La tua firma resta sul tuo computer",
        "titolo_sidebar": "Firma PDF", "testo_azione": "Firma PDF ➔",
        "titolo_successo": "Il PDF è firmato!",
    },
    "sblocca": {
        "nome": "Sblocca PDF", "badge": "SICUREZZA", "icona": "🔓", "colore": "#16A34A",
        "desc": "Rimuovi la password e i blocchi su stampa e copia per usare il PDF come vuoi.",
        "titolo": "Sbloccare PDF",
        "sottotitolo": "Rimuovi la password e i blocchi di sicurezza dal PDF, così puoi usarlo come vuoi.",
        "testo_tasto": "Seleziona PDF file", "tipo_file": FILETYPES_PDF, "multiplo": False,
        "nota": "I blocchi su stampa e copia si tolgono senza password",
        "titolo_sidebar": "Sblocca PDF", "testo_azione": "Sblocca PDF ➔",
        "titolo_successo": "Il PDF ora è sbloccato!",
    },
    "proteggi": {
        "nome": "Proteggi PDF", "badge": "SICUREZZA", "icona": "🔒", "colore": "#DB2777",
        "desc": "Aggiungi una password al PDF e, se vuoi, blocca la stampa e la copia del testo.",
        "titolo": "Proteggere PDF",
        "sottotitolo": "Cripta il tuo PDF con una password, così nessuno può aprirlo senza il tuo permesso.",
        "testo_tasto": "Seleziona PDF file", "tipo_file": FILETYPES_PDF, "multiplo": False,
        "nota": "Crittografia AES a 256 bit",
        "titolo_sidebar": "Proteggi PDF", "testo_azione": "Proteggi PDF ➔",
        "titolo_successo": "Il PDF ora è protetto!",
    },
}

# Nomi dei blocchi restituiti da pdf_engine.info_protezione
NOMI_BLOCCHI = {"stampa": "Blocco della stampa", "copia": "Blocco della copia", "modifica": "Blocco delle modifiche"}


def _riepilogo_sblocca(esito):
    """Frase per la schermata finale di Sblocca PDF."""
    tolte = []
    if esito["password_apertura"]:
        tolte.append(tr("la password di apertura"))
    nomi = {"stampa": tr("il blocco della stampa"), "copia": tr("il blocco della copia"),
            "modifica": tr("il blocco delle modifiche")}
    tolte += [nomi[b] for b in esito["blocchi"]]
    if tolte:
        return tr("Tolte: {elenco}.", elenco=", ".join(tolte)) + "\n" + tr("Il PDF si apre senza password e senza limiti.")
    if esito["cifrato"]:
        return tr("Tolta la crittografia: il PDF si apre senza password e senza limiti.")
    return tr("Il PDF non aveva protezioni: è stata salvata una copia.")

def _riepilogo_traduci(esito):
    """Frase per la schermata finale di Traduci PDF."""
    da = esito.get("rilevata") or esito.get("da")
    nome_a = lingue_traduzione.nome(esito["a"], lingua.LINGUA)
    if da and da != lingue_traduzione.AUTOMATICA and da in lingue_traduzione.CODICI:
        frase = tr("Tradotto da {da} a {a}.", da=lingue_traduzione.nome(da, lingua.LINGUA), a=nome_a)
    else:
        frase = tr("Tradotto in {a}.", a=nome_a)
    pagine = tr("1 pagina") if esito["pagine"] == 1 else tr("{n} pagine", n=esito["pagine"])
    frase += " " + tr("Paragrafi tradotti: {n} ({pagine}).", n=esito["paragrafi"], pagine=pagine)
    if esito.get("ocr"):
        frase += "\n" + tr("Pagine scansionate lette con l'OCR: {n}.", n=esito["ocr"])
    return frase


def _riepilogo_office_in_pdf(esito):
    """Frase per la schermata finale di Word/PowerPoint/Excel in PDF."""
    pagine = tr("1 pagina") if esito["pagine"] == 1 else tr("{n} pagine", n=esito["pagine"])
    if esito["motore"] == "office":
        frase = tr("Convertito con {programma}: {pagine}.", programma=esito["programma"], pagine=pagine)
    elif esito["motore"] == "libreoffice":
        frase = tr("Convertito con LibreOffice: {pagine}.", pagine=pagine)
    else:
        frase = tr("Convertito con il convertitore integrato: {pagine}.", pagine=pagine)
    for avviso in esito.get("avvisi", []):
        frase += "\n" + avviso
    return frase


def _riepilogo_ocr(esito):
    """Frase per la schermata finale dell'OCR."""
    def pagine(n):
        return tr("1 pagina") if n == 1 else tr("{n} pagine", n=n)
    if esito["riconosciute"] == 0:
        if esito["gia_testo"]:
            return tr("Il PDF aveva già il testo selezionabile: non c'era nulla da riconoscere.")
        return tr("Non è stato trovato testo da riconoscere nelle pagine.")
    frase = tr("Testo riconosciuto in {pagine} su {totale} ({parole} parole).",
               pagine=pagine(esito['riconosciute']), totale=esito['pagine'], parole=esito['parole'])
    extra = []
    for chiave, una, tante in (("gia_testo", "1 pagina aveva già il testo", "{n} pagine avevano già il testo"),
                               ("ruotate", "1 pagina girata nel verso giusto", "{n} pagine girate nel verso giusto"),
                               ("raddrizzate", "1 pagina raddrizzata", "{n} pagine raddrizzate")):
        n = esito[chiave]
        if n:
            extra.append(tr(una) if n == 1 else tr(tante, n=n))
    if extra:
        frase += "\n" + "; ".join(extra) + "."
    tasto = "Cmd+F" if sys.platform == "darwin" else "Ctrl+F"
    return frase + "\n" + tr("Ora puoi cercare con {tasto} e selezionare il testo.", tasto=tasto)


def _riepilogo_scansiona(esito):
    """Frase per la schermata finale di Scansiona PDF."""
    frase = tr("1 pagina nel PDF.") if esito["pagine"] == 1 else tr("{n} pagine nel PDF.", n=esito["pagine"])
    if esito["ocr"]:
        frase += "\n" + _riepilogo_ocr(esito["ocr"])
    return frase


def _dimensione_leggibile(byte):
    """1536 -> '1.5 KB', 2_500_000 -> '2.38 MB'."""
    if byte >= 1024 * 1024:
        return f"{byte / (1024 * 1024):.2f} MB"
    return f"{byte / 1024:.1f} KB"


# Strumenti in cui l'ordine dei file conta (si possono spostare le card)
STRUMENTI_ORDINABILI = ("unisci", "img_to_pdf")

# Trascinamento dei file da Esplora File (libreria opzionale tkinterdnd2)
try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    _DND_DISPONIBILE = True
except Exception:
    TkinterDnD = None
    DND_FILES = None
    _DND_DISPONIBILE = False

_BaseApp = ctk.CTk
if _DND_DISPONIBILE:
    class _BaseApp(ctk.CTk, TkinterDnD.DnDWrapper):  # noqa: F811
        def __init__(self, *args, **kwargs):
            super().__init__(*args, **kwargs)
            try:
                self.TkdndVersion = TkinterDnD._require(self)
            except Exception:
                self.TkdndVersion = None



# Font per disegnare le icone degli strumenti (contorno monocromatico delle emoji di Windows)
_ICON_FONT_FILES = [
    r"C:\Windows\Fonts\seguiemj.ttf",   # Segoe UI Emoji
    r"C:\Windows\Fonts\seguisym.ttf",   # Segoe UI Symbol
]
# Su Mac non c'è un font di emoji a contorno: si usano le emoji a colori di Apple
_EMOJI_MAC = "/System/Library/Fonts/Apple Color Emoji.ttc"


def _glifo_emoji_mac(emoji, lato_px):
    """Emoji a colori di Apple (il font esiste solo a 160 px) ridimensionata a lato_px."""
    try:
        font = ImageFont.truetype(_EMOJI_MAC, 160)
        tela = Image.new("RGBA", (220, 220), (0, 0, 0, 0))
        ImageDraw.Draw(tela).text((10, 10), emoji, font=font, embedded_color=True)
        box = tela.getbbox()
        if not box:
            return None
        glifo = tela.crop(box)
        fattore = lato_px / max(glifo.width, glifo.height)
        return glifo.resize((max(1, int(glifo.width * fattore)), max(1, int(glifo.height * fattore))),
                            Image.Resampling.LANCZOS)
    except Exception:
        return None


def crea_icona_strumento(emoji, colore, lato=46, raggio=10, dim_glifo=22, scala=4):
    """
    Disegna l'icona di uno strumento come immagine: riquadro con angoli arrotondati
    (antialias, disegnato 4 volte più grande e poi ridotto) e glifo bianco centrato
    sul suo ingombro reale. Restituisce None se nessun font è disponibile.
    """
    emoji = emoji.replace("\ufe0f", "")
    font = None
    for path in _ICON_FONT_FILES:
        if os.path.exists(path):
            try:
                font = ImageFont.truetype(path, dim_glifo * scala)
                break
            except Exception:
                font = None
    glifo_mac = None
    if font is None:
        if sys.platform == "darwin" and os.path.exists(_EMOJI_MAC):
            glifo_mac = _glifo_emoji_mac(emoji, dim_glifo * scala)
        if glifo_mac is None:
            return None

    big = lato * scala
    img = Image.new("RGBA", (big, big), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle((0, 0, big - 1, big - 1), radius=raggio * scala, fill=colore)

    if glifo_mac is not None:
        img.alpha_composite(glifo_mac, ((big - glifo_mac.width) // 2, (big - glifo_mac.height) // 2))
    else:
        x0, y0, x1, y1 = draw.textbbox((0, 0), emoji, font=font)
        if x1 <= x0 or y1 <= y0:
            return None
        x = (big - (x1 - x0)) / 2 - x0
        y = (big - (y1 - y0)) / 2 - y0
        draw.text((x, y), emoji, font=font, fill="#FFFFFF")

    # Immagine a doppia risoluzione: resta nitida anche con lo zoom di Windows al 150-200%
    hd = img.resize((lato * 2, lato * 2), Image.Resampling.LANCZOS)
    return ctk.CTkImage(light_image=hd, dark_image=hd, size=(lato, lato))


class PDFSuiteApp(pdf_scansiona_ui.ScansionaMixin, _BaseApp):
    def __init__(self):
        super().__init__()
        self.title(NOME_APP + tr(" - Gestione & Conversione PDF con OCR"))
        self.geometry("1100x750")
        self.minsize(980, 680)
        self.configure(fg_color=COLOR_BG)

        # Prova ad applicare l'icona se presente (compatibile con PyInstaller .exe)
        try:
            if getattr(sys, "frozen", False):
                bundle_dir = getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
                ico_path = os.path.join(bundle_dir, "Icona.ico")
                if not os.path.exists(ico_path):
                    ico_path = os.path.join(os.path.dirname(sys.executable), "Icona.ico")
            else:
                ico_path = os.path.join(pdf_engine.APP_DIR, "Icona.ico")

            if os.path.exists(ico_path) and sys.platform == "win32":
                self.iconbitmap(ico_path)   # su Mac l'icona è quella del pacchetto .app
        except Exception:
            pass

        # Stato dell'applicazione
        self.strumento_corrente = None
        self.file_selezionati = []  # Lista di percorsi file selezionati
        self._icone_cache = []      # Immagini delle icone della dashboard
        self.anteprime_cache = {}   # Cache delle immagini di anteprima {path: CTkImage}
        self.opzioni_strumento = {}
        self.risultato_output = None
        self.messaggio_risultato = ""
        self._info_cache = {}           # Info PDF già calcolate {path: dict}
        self._nomi_originali = {}       # {percorso temporaneo sbloccato: percorso originale}
        self._password_file = {}        # {percorso temporaneo sbloccato: password inserita} (solo in memoria)
        self._cartelle_temporanee = []  # Copie sbloccate di PDF con password, da pulire all'uscita
        self._in_elaborazione = False
        self._editor_elementi = []      # modifiche in corso nell'editor (sopravvivono a errori/annullamenti)
        self._editor_file = None
        self._opzioni_da_ripristinare = None    # (strumento, valori) da rimettere nel prossimo pannello
        self._archivio_firme = None     # firme salvate, lette alla prima apertura di "Firma PDF"
        self._org_pagine = []           # pagine di "Organizza PDF" nell'ordine scelto
        self._org_file = []             # file di cui le pagine sono già in _org_pagine
        self._org_cache = {}            # miniature e misure delle pagine {percorso: dict}
        self._annulla_evento = threading.Event()
        self._coda_eventi = queue.Queue()
        self._scan_info = STRUMENTI["scansiona"]
        self._scan_azzera()             # pagine, telefono e scanner di "Scansiona PDF"

        self.protocol("WM_DELETE_WINDOW", self._alla_chiusura)
        pop.attiva_touchpad(self)   # scorrimento a due dita del touchpad (Tk 9)
        self.report_callback_exception = self._errore_interfaccia

        # Container Principale (Navbar in alto + Area Contenuti)
        self.navbar = ctk.CTkFrame(self, fg_color=pop.CARTA, height=64, corner_radius=0, border_width=0)
        self.navbar.pack(fill="x", side="top")
        ctk.CTkFrame(self, fg_color=pop.INCHIOSTRO, height=3, corner_radius=0).pack(fill="x", side="top")
        self.navbar.pack_propagate(False)
        self._costruisci_navbar()

        self.main_container = ctk.CTkFrame(self, fg_color="transparent")
        self.main_container.pack(fill="both", expand=True)

        # Mostra la Dashboard all'avvio
        self.mostra_dashboard()

    def pulisci_schermo(self):
        """Pulisce tutti i widget all'interno dell'area contenuti principale."""
        for widget in self.main_container.winfo_children():
            widget.destroy()
        self._icone_cache = []

    # =========================================================================
    # MODIFICHE NON SALVATE NELL'EDITOR
    # =========================================================================
    def _modifiche_non_salvate(self):
        """Numero di modifiche in corso in "Modifica PDF", "Firma PDF" o "Organizza PDF" (0 se non sono aperti)."""
        if self.strumento_corrente == "organizza" and getattr(self, "_schermata", None) == "workspace":
            return int(self._organizza_modificato())
        if self.strumento_corrente not in ("modifica", "firma") or getattr(self, "_schermata", None) != "workspace":
            return 0
        editor = getattr(self, "editor", None)
        try:
            if editor is None or not editor.winfo_exists():
                return 0
            editor._chiudi_editor_testo()
            return len(editor.esporta_elementi())
        except Exception:
            return 0

    def _conferma_uscita_editor(self, chiusura=False):
        """True se si può lasciare l'editor: chiede conferma quando ci sono modifiche non salvate
        (o pagine scansionate non ancora salvate)."""
        if not self._scan_conferma_uscita(chiusura):
            return False
        if not self._modifiche_non_salvate():
            return True
        domanda = (tr("Hai modifiche non salvate nel PDF. Vuoi chiudere l'app e perderle?") if chiusura
                   else tr("Hai cambiato le pagine e non le hai salvate. Vuoi uscire e perdere le modifiche?")
                   if self.strumento_corrente == "organizza"
                   else tr("Hai modifiche non salvate nel PDF. Vuoi uscire dall'editor e perderle?"))
        if not messagebox.askyesno(tr(STRUMENTI[self.strumento_corrente]["nome"]), domanda, parent=self):
            return False
        self._editor_file, self._editor_elementi = None, []
        return True

    # =========================================================================
    # NAVBAR SUPERIORE (Stile iLovePDF)
    # =========================================================================
    def _costruisci_navbar(self):
        # Logo + Brand
        frame_logo = ctk.CTkFrame(self.navbar, fg_color="transparent", cursor="hand2")
        frame_logo.pack(side="left", padx=22)
        frame_logo.bind("<Button-1>", lambda e: self.mostra_dashboard())

        # Icona dell'app accanto al nome (se il file non c'è, resta solo il nome)
        logo_img = None
        try:
            ico = os.path.join(getattr(sys, "_MEIPASS", pdf_engine.APP_DIR), "Icona.ico")
            if os.path.exists(ico):
                img = Image.open(ico)
                img.size = max(img.info.get("sizes", {img.size}))
                img = img.convert("RGBA")
                logo_img = ctk.CTkImage(light_image=img, dark_image=img, size=(32, 32))
        except Exception:
            logo_img = None
        lbl_logo = ctk.CTkLabel(frame_logo, text="", image=logo_img, width=32)
        if logo_img is None:
            lbl_logo.configure(width=0)
        lbl_logo.pack(side="left", padx=(0, 8))
        lbl_logo.bind("<Button-1>", lambda e: self.mostra_dashboard())

        lbl_brand = ctk.CTkLabel(frame_logo, text="PDF Factory", font=pop.font_titolo(21),
                                 text_color=pop.INCHIOSTRO)
        lbl_brand.pack(side="left")
        lbl_brand.bind("<Button-1>", lambda e: self.mostra_dashboard())

        # Etichetta "Studio": pillola lime con bordo nero
        tag = pop.Pillola(frame_logo, "Studio", colore=pop.LIME, dim_font=12, altezza=24, cursor="hand2")
        tag.pack(side="left", padx=(8, 0))
        tag.bind("<Button-1>", lambda e: self.mostra_dashboard())

        # A destra: Home, menu "Strumenti" e ingranaggio delle impostazioni (lingua)
        stile = dict(fg_color="transparent", text_color=pop.INCHIOSTRO, hover_color=pop.GIALLO,
                     font=pop.font(13, True), height=36, corner_radius=10, compound="left")

        self.btn_impostazioni = ctk.CTkButton(
            self.navbar, text=lingua.LINGUA.upper(), image=pop.icona("gear", 16), width=64,
            border_width=2, border_color=pop.INCHIOSTRO, command=self.apri_impostazioni,
            **dict(stile, height=34))
        self.btn_impostazioni.pack(side="right", padx=(0, 14))

        self.btn_strumenti = ctk.CTkButton(
            self.navbar, text=tr("Strumenti") + "  ▾", image=pop.icona("grid", 16), width=10,
            border_width=2, border_color=pop.INCHIOSTRO, command=self.apri_menu_strumenti,
            **dict(stile, height=34))
        self.btn_strumenti.pack(side="right", padx=(0, 10))

        ctk.CTkButton(self.navbar, text=tr("Home"), image=pop.icona("home", 16), width=10, border_width=0,
                      command=self.mostra_dashboard, **stile).pack(side="right", padx=(0, 8))

    # =========================================================================
    # MENU "STRUMENTI": tutte le funzioni, con in cima quelle usate di recente
    # =========================================================================
    def apri_menu_strumenti(self):
        if self._in_elaborazione:
            return
        menu = getattr(self, "_menu_strumenti", None)
        if menu is not None and menu.winfo_exists():
            self._chiudi_menu_strumenti()
            return
        menu = tk.Toplevel(self)
        menu.overrideredirect(True)
        menu.configure(bg=pop.INCHIOSTRO)
        self._menu_strumenti = menu
        corpo = ctk.CTkFrame(menu, fg_color=pop.CARTA, corner_radius=0)
        corpo.pack(padx=(2, 6), pady=(2, 6))   # bordo nero più spesso a destra e in basso = ombra "Pop"

        def sezione(titolo, ids, primo=False):
            pop.etichetta_sezione(corpo, titolo).pack(anchor="w", padx=14, pady=((12 if primo else 6), 6))
            griglia = ctk.CTkFrame(corpo, fg_color="transparent")
            griglia.pack(fill="x", padx=8, pady=(0, 6))
            for i, tid in enumerate(ids):
                nome_icona, colore = ICONE_POP.get(tid, ("file", pop.GIALLO))
                img = pop.tessera_icona(nome_icona, colore, lato=28, raggio=8, ombra=2, bordo=2)
                self._icone_cache.append(img)
                ctk.CTkButton(griglia, text=tr(STRUMENTI[tid]["nome"]), image=img, compound="left", anchor="w",
                              width=224, height=40, corner_radius=10, fg_color="transparent",
                              hover_color=pop.GIALLO, text_color=pop.INCHIOSTRO, font=pop.font(13, True),
                              command=lambda t=tid: self._scegli_dal_menu(t)
                              ).grid(row=i // 2, column=i % 2, padx=3, pady=2, sticky="w")

        recenti = [t for t in lingua.leggi_valore("recenti", []) if t in STRUMENTI][:4]
        if recenti:
            sezione(tr("USATI DI RECENTE"), recenti, primo=True)
            ctk.CTkFrame(corpo, height=2, fg_color=pop.INCHIOSTRO, corner_radius=0).pack(fill="x", padx=14, pady=4)
        sezione(tr("TUTTI GLI STRUMENTI"), list(STRUMENTI), primo=not recenti)

        menu.update_idletasks()
        b = self.btn_strumenti
        x = min(b.winfo_rootx() + b.winfo_width() - menu.winfo_reqwidth(),
                self.winfo_rootx() + self.winfo_width() - menu.winfo_reqwidth() - 8)
        menu.geometry(f"+{max(self.winfo_rootx(), x)}+{b.winfo_rooty() + b.winfo_height() + 6}")
        menu.bind("<Escape>", lambda e: self._chiudi_menu_strumenti())
        menu.bind("<ButtonPress-1>", self._clic_fuori_menu, add="+")
        self.btn_strumenti.configure(fg_color=pop.GIALLO)
        menu.after(10, lambda: self._prendi_menu(menu))

    def _prendi_menu(self, menu):
        try:
            menu.grab_set()
            menu.focus_set()
        except tk.TclError:
            pass

    def _clic_fuori_menu(self, event):
        m = self._menu_strumenti
        if not (m.winfo_rootx() <= event.x_root <= m.winfo_rootx() + m.winfo_width() and
                m.winfo_rooty() <= event.y_root <= m.winfo_rooty() + m.winfo_height()):
            self._chiudi_menu_strumenti()

    def _chiudi_menu_strumenti(self):
        menu = getattr(self, "_menu_strumenti", None)
        self._menu_strumenti = None
        try:
            menu.grab_release()
            menu.destroy()
        except (tk.TclError, AttributeError):
            pass
        try:
            self.btn_strumenti.configure(fg_color="transparent")
        except tk.TclError:
            pass

    def _scegli_dal_menu(self, tool_id):
        self._chiudi_menu_strumenti()
        self.apri_strumento(tool_id)

    # =========================================================================
    # IMPOSTAZIONI: LINGUA DELL'INTERFACCIA
    # =========================================================================
    def apri_impostazioni(self):
        if self._in_elaborazione:
            return
        dlg = ctk.CTkToplevel(self)
        dlg.title(tr("Impostazioni"))
        x = self.winfo_rootx() + max(0, (self.winfo_width() - 400) // 2)
        y = self.winfo_rooty() + 120
        dlg.geometry(f"400x360+{x}+{y}")
        dlg.resizable(False, False)
        dlg.transient(self)
        dlg.configure(fg_color=pop.CARTA)

        ctk.CTkLabel(dlg, text=tr("Impostazioni"), font=pop.font_titolo(22),
                     text_color=pop.INCHIOSTRO).pack(anchor="w", padx=24, pady=(20, 10))
        pop.etichetta_sezione(dlg, tr("LINGUA")).pack(anchor="w", padx=24, pady=(0, 8))

        riga = ctk.CTkFrame(dlg, fg_color="transparent")
        riga.pack(fill="x", padx=22)

        def scegli(codice):
            dlg.destroy()
            if codice != lingua.LINGUA:
                self.cambia_lingua(codice)

        for codice, nome in lingua.LINGUE.items():
            pop.Pulsante(riga, testo=nome, comando=lambda c=codice: scegli(c),
                         colore=pop.LIME if codice == lingua.LINGUA else pop.CARTA,
                         altezza=48, larghezza=160, dim_font=16, ombra=4, raggio=12).pack(side="left", padx=(0, 12))

        ctk.CTkLabel(dlg, text=tr("La lingua scelta viene ricordata ai prossimi avvii."), font=pop.font(12),
                     text_color=pop.GRIGIO).pack(anchor="w", padx=24, pady=(16, 0))

        # Informazioni sull'app: versione, licenza AGPL e codice sorgente (dalla v6.3.1)
        pop.etichetta_sezione(dlg, tr("INFORMAZIONI")).pack(anchor="w", padx=24, pady=(22, 6))
        ctk.CTkLabel(dlg, text=tr("{nome} versione {versione} · Licenza GNU AGPL v3", nome=NOME_APP,
                                  versione=VERSIONE_APP),
                     font=pop.font(12), text_color=pop.INCHIOSTRO).pack(anchor="w", padx=24)

        def informazioni():
            dlg.destroy()
            self.apri_informazioni()

        pop.Pulsante(dlg, testo=tr("Licenze e codice sorgente"), comando=informazioni, colore=pop.CARTA,
                     altezza=40, dim_font=13, ombra=3, raggio=10).pack(anchor="w", padx=22, pady=(10, 0))

        dlg.after(150, dlg.grab_set)

    # =========================================================================
    # INFORMAZIONI: licenza AGPL, codice sorgente e licenze di terze parti
    # =========================================================================
    @staticmethod
    def _testo_file_app(nome):
        """Legge LICENSE o THIRD_PARTY_LICENSES.txt (accanto al codice o dentro l'exe)."""
        for base in (getattr(sys, "_MEIPASS", None), pdf_engine.APP_DIR,
                     os.path.dirname(os.path.abspath(__file__))):
            if base and os.path.exists(os.path.join(base, nome)):
                with open(os.path.join(base, nome), encoding="utf-8", errors="replace") as f:
                    return f.read()
        return tr("File non trovato: {nome}. Lo trovi nel codice sorgente:", nome=nome) + "\n" + URL_CODICE_SORGENTE

    def apri_informazioni(self):
        if self._in_elaborazione:
            return
        dlg = ctk.CTkToplevel(self)
        dlg.title(tr("Informazioni"))
        larg, alt = 640, 600
        x = self.winfo_rootx() + max(0, (self.winfo_width() - larg) // 2)
        y = self.winfo_rooty() + 60
        dlg.geometry(f"{larg}x{alt}+{x}+{y}")
        dlg.minsize(520, 480)
        dlg.transient(self)
        dlg.configure(fg_color=pop.CARTA)

        testa = ctk.CTkFrame(dlg, fg_color="transparent")
        testa.pack(fill="x", padx=24, pady=(20, 4))
        ctk.CTkLabel(testa, text=NOME_APP, font=pop.font_titolo(24),
                     text_color=pop.INCHIOSTRO).pack(side="left")
        pop.Pillola(testa, "v" + VERSIONE_APP, colore=pop.LIME, dim_font=12, altezza=24).pack(side="left", padx=(10, 0))

        ctk.CTkLabel(dlg, text=f"Copyright © 2026 {AUTORE_APP}", font=pop.font(12, True),
                     text_color=pop.INCHIOSTRO).pack(anchor="w", padx=24, pady=(4, 8))
        ctk.CTkLabel(dlg, text=tr(
            "Questo programma è software libero: puoi ridistribuirlo e/o modificarlo secondo i termini "
            "della GNU Affero General Public License, versione 3 o (a tua scelta) successiva, pubblicata "
            "dalla Free Software Foundation. È distribuito nella speranza che sia utile, ma SENZA ALCUNA "
            "GARANZIA, neppure quella implicita di COMMERCIABILITÀ o IDONEITÀ A UNO SCOPO PARTICOLARE."),
            font=pop.font(12), text_color=pop.INCHIOSTRO, justify="left", anchor="w",
            wraplength=larg - 56).pack(anchor="w", padx=24)

        pop.etichetta_sezione(dlg, tr("CODICE SORGENTE")).pack(anchor="w", padx=24, pady=(14, 4))
        link = ctk.CTkLabel(dlg, text=URL_CODICE_SORGENTE, font=pop.font(12, True), text_color="#1F5FD6",
                            cursor="hand2", anchor="w")
        link.pack(anchor="w", padx=24)
        link.bind("<Button-1>", lambda e: webbrowser.open(URL_CODICE_SORGENTE))

        # Riquadro di testo con la licenza scelta dalle due linguette
        riga = ctk.CTkFrame(dlg, fg_color="transparent")
        riga.pack(fill="x", padx=22, pady=(16, 8))
        cornice = ctk.CTkFrame(dlg, fg_color=pop.CREMA, border_width=2, border_color=pop.INCHIOSTRO,
                               corner_radius=12)
        cornice.pack(fill="both", expand=True, padx=24, pady=(0, 20))
        box = ctk.CTkTextbox(cornice, font=ctk.CTkFont(family="Consolas" if sys.platform == "win32" else "Menlo",
                                                       size=11),
                             fg_color=pop.CREMA, text_color=pop.INCHIOSTRO, wrap="word", corner_radius=10)
        box.pack(fill="both", expand=True, padx=4, pady=4)

        linguette = {}

        def mostra(nome_file):
            box.configure(state="normal")
            box.delete("1.0", "end")
            box.insert("1.0", self._testo_file_app(nome_file))
            box.configure(state="disabled")
            for chiave, puls in linguette.items():
                puls.imposta_colore(pop.LIME if chiave == nome_file else pop.CARTA)

        for nome_file, testo in (("LICENSE", tr("Licenza (GNU AGPL v3)")),
                                 ("THIRD_PARTY_LICENSES.txt", tr("Licenze di terze parti"))):
            linguette[nome_file] = pop.Pulsante(riga, testo=testo, comando=lambda n=nome_file: mostra(n),
                                                colore=pop.CARTA, altezza=40, dim_font=13, ombra=3, raggio=10)
            linguette[nome_file].pack(side="left", padx=(0, 12))
        mostra("LICENSE")

        dlg.bind("<Escape>", lambda e: dlg.destroy())
        dlg.after(150, dlg.grab_set)

    def cambia_lingua(self, codice):
        """Applica subito la nuova lingua: ridisegna barra in alto e schermata attuale."""
        schermata = getattr(self, "_schermata", "dashboard")
        stato_editor = None
        if schermata == "workspace":
            if self.strumento_corrente in ("modifica", "firma"):
                editor = getattr(self, "editor", None)
                if editor is not None and editor.winfo_exists():
                    stato_editor = editor.stato()
            else:
                # le opzioni scelte restano; le voci dei menu a tendina si ritrovano nella lingua nuova
                valori = self._leggi_opzioni_ui()
                tradotte = [n for n, t in self._CAMPI_OPZIONI.get(self.strumento_corrente, ()) if t == "voce"]
                valori.update({n: lingua.originale(valori[n]) for n in tradotte if n in valori})
        lingua.salva_lingua(codice)
        if schermata == "workspace" and stato_editor is None:
            valori.update({n: tr(valori[n]) for n in tradotte if n in valori})
            self._opzioni_da_ripristinare = (self.strumento_corrente, valori)
        pdf_engine.logger.info("Lingua cambiata: %s", lingua.LINGUA)
        self.title(NOME_APP + tr(" - Gestione & Conversione PDF con OCR"))
        for w in self.navbar.winfo_children():
            w.destroy()
        self._costruisci_navbar()
        if schermata == "upload":
            self.mostra_schermata_upload()
        elif schermata == "workspace" and self.file_selezionati:
            self.mostra_schermata_workspace()
            if stato_editor is not None and self._schermata == "workspace":
                self.editor.riprendi(stato_editor)
        elif schermata == "successo" and self.risultato_output:
            self.mostra_schermata_successo()
        else:
            self.mostra_dashboard()

    # =========================================================================
    # 1. DASHBOARD PRINCIPALE
    # =========================================================================
    def mostra_dashboard(self):
        if self._in_elaborazione or not self._conferma_uscita_editor():
            return
        self.pulisci_schermo()
        self._schermata = "dashboard"
        self.file_selezionati = []
        self.anteprime_cache = {}
        self.strumento_corrente = None
        self._reimposta_organizza()
        self._scan_azzera()

        # Tutta la Home è disegnata su un'unica tela: lo scorrimento resta fluido (v6.1.1)
        contenitore = ctk.CTkFrame(self.main_container, fg_color="transparent")
        contenitore.pack(fill="both", expand=True, padx=30, pady=(16, 16))
        schede = []
        for i, tool_id in enumerate(STRUMENTI):
            s = STRUMENTI[tool_id]
            nome_icona, colore = ICONE_POP.get(tool_id, ("file", pop.GIALLO))
            schede.append(dict(icona=nome_icona, colore=colore, badge=tr(s["badge"]), nome=tr(s["nome"]),
                               desc=tr(s["desc"]), colore_pulsante=pop.COLORI_PULSANTE[i % len(pop.COLORI_PULSANTE)],
                               testo_pulsante=tr("Apri Strumento  →"),
                               comando=lambda tid=tool_id: self.apri_strumento(tid)))
        tela = pop.TelaSchede(
            contenitore,
            titolo=tr("Tutti gli strumenti per i tuoi PDF in un unico posto"),
            sottotitolo=tr("Converti con OCR, unisci, dividi, comprimi e trasforma i tuoi documenti con facilità e precisione."),
            schede=schede, sfondo=COLOR_BG)
        barra = ctk.CTkScrollbar(contenitore, command=tela.yview)
        tela.configure(yscrollcommand=barra.set)
        barra.pack(side="right", fill="y")
        tela.pack(side="left", fill="both", expand=True)

    # =========================================================================
    # GESTORE APERTURA STRUMENTO
    # =========================================================================
    def apri_strumento(self, tool_id):
        if self._in_elaborazione or not self._conferma_uscita_editor():
            return
        self.strumento_corrente = tool_id
        recenti = [tool_id] + [t for t in lingua.leggi_valore("recenti", []) if t != tool_id]
        lingua.salva_valore("recenti", recenti[:4])
        self.file_selezionati = []
        self.anteprime_cache = {}
        self._reimposta_organizza()
        self._scan_azzera()
        self.mostra_schermata_upload()

    # =========================================================================
    # 2. SCHERMATA UPLOAD (Tasto Rosso Gigante Stile iLovePDF)
    # =========================================================================
    def mostra_schermata_upload(self):
        if self.strumento_corrente == "scansiona":
            self._scan_mostra_caricamento()
            return
        self.pulisci_schermo()
        self._schermata = "upload"

        info_strumento = STRUMENTI.get(self.strumento_corrente, {
            "titolo": "Strumento PDF",
            "sottotitolo": "Carica i tuoi file per iniziare l'elaborazione.",
            "testo_tasto": "Seleziona file",
            "tipo_file": [("Tutti i file", "*.*")],
            "multiplo": False,
            "nota": ""
        })

        # Barra superiore "Torna al menu"
        bar_top = ctk.CTkFrame(self.main_container, fg_color="transparent")
        bar_top.pack(fill="x", padx=30, pady=(18, 0))

        btn_back = pop.Pulsante(bar_top, testo=tr("←  Torna a tutti gli strumenti"), comando=self.mostra_dashboard,
                                colore=pop.CARTA, altezza=34, dim_font=13, ombra=3, raggio=10)
        btn_back.pack(side="left")

        # Sezione centrale
        center_frame = ctk.CTkFrame(self.main_container, fg_color="transparent")
        center_frame.pack(expand=True, fill="both", padx=40, pady=(0, 30))

        nome_icona, colore = ICONE_POP.get(self.strumento_corrente, ("file", pop.GIALLO))
        img = pop.tessera_icona(nome_icona, colore, lato=64, raggio=18, ombra=4)
        self._icone_cache.append(img)
        ctk.CTkLabel(center_frame, image=img, text="").pack(pady=(4, 10))

        lbl_titolo = ctk.CTkLabel(
            center_frame,
            text=tr(info_strumento["titolo"]),
            font=pop.font_titolo(36),
            text_color=pop.INCHIOSTRO
        )
        lbl_titolo.pack(pady=(0, 6))

        lbl_sottotitolo = ctk.CTkLabel(
            center_frame,
            text=tr(info_strumento["sottotitolo"]),
            font=pop.font(15, True),
            text_color=pop.INCHIOSTRO,
            wraplength=760
        )
        lbl_sottotitolo.pack(pady=(0, 26))

        # Riquadro dove trascinare i file
        cornice = pop.Cornice(center_frame, raggio=26, ombra=8, margine=10, larghezza=600, altezza=290)
        cornice.pack(pady=4)
        dropzone = cornice.interno

        interno = ctk.CTkFrame(dropzone, fg_color="transparent")
        interno.place(relx=0.5, rely=0.5, anchor="center")

        btn_upload = pop.Pulsante(
            interno,
            testo=tr(info_strumento["testo_tasto"]),
            comando=lambda: self.esegui_selezione_file(info_strumento["tipo_file"], info_strumento["multiplo"]),
            colore=pop.LIME,
            altezza=64,
            larghezza=340,
            dim_font=20,
            ombra=5,
            raggio=16,
            icona="upload",
        )
        btn_upload.pack(pady=(0, 12))

        lbl_drag = ctk.CTkLabel(
            interno,
            text=(tr("oppure trascina qui i file da Esplora File") if _DND_DISPONIBILE
                  else tr("clicca per sfogliare i tuoi file dal computer")),
            font=pop.font(14, True),
            text_color=pop.INCHIOSTRO
        )
        lbl_drag.pack(pady=(0, 14))

        if info_strumento["nota"]:
            nota = pop.Pillola(interno, "✦ " + tr(info_strumento['nota']), colore=pop.GIALLO, dim_font=12,
                               altezza=28, padx=14)
            nota.pack()

        # Trascinamento dei file sulla finestra
        self._abilita_trascinamento(interno, info_strumento)
        self._abilita_trascinamento(cornice, info_strumento)

    def esegui_selezione_file(self, filetypes, multiplo=False):
        """Apre il file dialog per selezionare uno o più file."""
        filetypes = [(tr(nome), schema) for nome, schema in filetypes]
        if multiplo:
            percorsi = filedialog.askopenfilenames(title=tr("Seleziona i file"), filetypes=filetypes)
            if percorsi:
                self._aggiungi_file(list(percorsi), multiplo=True)
        else:
            percorso = filedialog.askopenfilename(title=tr("Seleziona il file"), filetypes=filetypes)
            if percorso:
                self._aggiungi_file([percorso], multiplo=False)

    def _aggiungi_file(self, percorsi, multiplo):
        """Aggiunge i file scelti (dal dialog o trascinati), sbloccando i PDF con password."""
        info = STRUMENTI.get(self.strumento_corrente, {})
        estensioni = []
        for _, pattern in info.get("tipo_file", []):
            estensioni += [e.replace("*", "").lower() for e in pattern.split()]

        validi, scartati, rovinati = [], [], []
        for p in percorsi:
            p = os.path.normpath(p)
            if os.path.isfile(p) and (not estensioni or p.lower().endswith(tuple(estensioni))):
                if p.lower().endswith(".pdf") and not pdf_engine.pdf_apribile(p):
                    rovinati.append(os.path.basename(p))
                else:
                    validi.append(p)
            else:
                scartati.append(os.path.basename(p))
        if scartati:
            messagebox.showwarning(
                tr("File ignorati"),
                tr("Questi file non sono adatti a questo strumento e sono stati ignorati:\n\n") + "\n".join(scartati[:10])
            )
        if rovinati:
            messagebox.showwarning(
                tr("File ignorati"),
                tr("Questi file non si possono aprire: sono danneggiati o non sono veri PDF.\n\n") + "\n".join(rovinati[:10])
            )
        if not validi:
            return
        if not multiplo and len(validi) > 1:
            messagebox.showinfo(tr(info.get("nome", "PDF")), tr(
                "Questo strumento lavora su un file alla volta: uso solo '{nome}'.",
                nome=os.path.basename(validi[0])))
            validi = validi[:1]

        pronti = []
        for p in validi:
            if p.lower().endswith(".pdf") and pdf_engine.pdf_needs_password(p):
                sbloccato = self._sblocca_pdf(p)
                if not sbloccato:
                    continue
                p = sbloccato
            pronti.append(p)
        if not pronti:
            return

        if multiplo:
            gia_presenti = {self._nome_originale(f) for f in self.file_selezionati}
            for p in pronti:
                if self._nome_originale(p) not in gia_presenti:
                    self.file_selezionati.append(p)
        else:
            self.file_selezionati = [pronti[0]]
        self.mostra_schermata_workspace()

    def _nome_originale(self, percorso):
        return self._nomi_originali.get(percorso, percorso)

    def _sblocca_pdf(self, percorso):
        """Chiede la password di un PDF protetto e ne crea una copia temporanea sbloccata."""
        nome = os.path.basename(percorso)
        messaggio = tr("'{nome}' è protetto da password.\nInserisci la password per usarlo:", nome=nome)
        while True:
            password = self._chiedi_password(messaggio)
            if password is None:
                return None
            try:
                sbloccato = pdf_engine.decrypt_pdf_to_temp(percorso, password)
            except pdf_engine.PdfSuiteError:
                messaggio = tr("Password errata per '{nome}'. Riprova:", nome=nome)
                continue
            except Exception as e:
                pdf_engine.logger.exception("Sblocco PDF non riuscito: %s", percorso)
                messagebox.showerror(tr("Errore"), tr("Impossibile aprire '{nome}':", nome=nome) + f"\n{e}")
                return None
            self._cartelle_temporanee.append(os.path.dirname(sbloccato))
            self._nomi_originali[sbloccato] = percorso
            self._password_file[sbloccato] = password
            return sbloccato

    def _chiedi_password(self, messaggio):
        """Finestra modale con campo password nascosto. Restituisce None se annullata."""
        dlg = ctk.CTkToplevel(self)
        dlg.title(tr("PDF protetto"))
        dlg.geometry("400x210")
        dlg.resizable(False, False)
        dlg.transient(self)
        dlg.configure(fg_color=COLOR_CARD_BG)
        risultato = {"pwd": None}

        ctk.CTkLabel(dlg, text=messaggio, font=pop.font(13),
                     text_color=COLOR_TEXT_TITLE, wraplength=350, justify="left").pack(padx=20, pady=(20, 10), anchor="w")
        entry = ctk.CTkEntry(dlg, show="•", height=36)
        entry.pack(fill="x", padx=20)

        def conferma(event=None):
            risultato["pwd"] = entry.get()
            dlg.destroy()

        frame_btn = ctk.CTkFrame(dlg, fg_color="transparent")
        frame_btn.pack(fill="x", padx=20, pady=18)
        ctk.CTkButton(frame_btn, text=tr("Annulla"), fg_color=pop.CARTA, hover_color=pop.CREMA, border_width=2,
                      text_color=COLOR_TEXT_TITLE, width=110, command=dlg.destroy).pack(side="right")
        ctk.CTkButton(frame_btn, text=tr("Sblocca"), fg_color=pop.LIME, hover_color=pop.LIME_SCURO, border_width=2,
                      width=110, command=conferma).pack(side="right", padx=(0, 8))
        entry.bind("<Return>", conferma)
        dlg.after(150, lambda: (dlg.grab_set(), entry.focus_set()))
        self.wait_window(dlg)
        return risultato["pwd"]

    def _abilita_trascinamento(self, widget, info_strumento):
        """Permette di trascinare i file da Esplora File sul riquadro (se tkinterdnd2 è installato)."""
        if not _DND_DISPONIBILE or not getattr(self, "TkdndVersion", None):
            return

        def al_rilascio(event):
            try:
                percorsi = list(self.tk.splitlist(event.data))
            except Exception:
                percorsi = []
            if percorsi:
                self._aggiungi_file(percorsi, multiplo=info_strumento.get("multiplo", False))
            return event.action

        for w in (widget, *widget.winfo_children()):
            try:
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>", al_rilascio)
            except Exception:
                pass

    # =========================================================================
    # 3. SCHERMATA WORKSPACE: ANTEPRIMA FILE + SIDEBAR OPZIONI (Stile iLovePDF)
    # =========================================================================
    def mostra_schermata_workspace(self):
        if self.strumento_corrente == "scansiona":
            self._scan_mostra_pagine()
            return
        if (getattr(self, "_schermata", None) == "workspace" and self._opzioni_da_ripristinare is None
                and self.file_selezionati and STRUMENTI[self.strumento_corrente]["multiplo"]):
            self._opzioni_da_ripristinare = (self.strumento_corrente, self._leggi_opzioni_ui())
        self.pulisci_schermo()
        self._schermata = "workspace"

        if not self.file_selezionati:
            self.mostra_schermata_upload()
            return

        if self.strumento_corrente in ("modifica", "firma"):
            self._mostra_editor()
            return

        # Layout a 2 colonne: sinistra = anteprime dei file, destra = pannello opzioni
        self.main_container.grid_columnconfigure(0, weight=1)
        self.main_container.grid_columnconfigure(1, weight=0)
        self.main_container.grid_rowconfigure(0, weight=1)

        # Area sinistra (griglia delle anteprime)
        area_sinistra = ctk.CTkFrame(self.main_container, fg_color="transparent")
        area_sinistra.grid(row=0, column=0, sticky="nsew", padx=(25, 15), pady=18)

        # Barra superiore dell'area sinistra
        top_bar = ctk.CTkFrame(area_sinistra, fg_color="transparent")
        top_bar.pack(fill="x", pady=(0, 15))

        btn_back = pop.Pulsante(top_bar, testo=tr("←  Cambia file"), comando=self._cambia_file,
                                colore=pop.CARTA, altezza=34, dim_font=13, ombra=3, raggio=10)
        btn_back.pack(side="left")

        # Tasto per aggiungere altri file se lo strumento lo supporta
        if self.strumento_corrente in ["unisci", "img_to_pdf", "organizza"]:
            btn_add_more = pop.Pulsante(
                top_bar,
                testo=tr("+  Aggiungi altri file"),
                comando=lambda: self.esegui_selezione_file(
                    STRUMENTI[self.strumento_corrente]["tipo_file"],
                    multiplo=True
                ),
                colore=pop.GIALLO, altezza=34, dim_font=13, ombra=3, raggio=10,
            )
            btn_add_more.pack(side="right")

        if self.strumento_corrente == "organizza":
            if not self._sincronizza_organizza():
                self.mostra_schermata_upload()
                return
            self.organizzatore = pdf_organizza.OrganizzatorePDF(
                area_sinistra, self._org_pagine, self.file_selezionati, self._org_cache,
                on_cambio=self._aggiorna_conteggio_organizza)
            self.organizzatore.pack(fill="both", expand=True)
        else:
            # Contenitore scorrevole delle schede dei file caricati
            cards_scroll = ctk.CTkScrollableFrame(area_sinistra, fg_color="transparent")
            cards_scroll.pack(fill="both", expand=True)
            self._renderizza_cards_file(cards_scroll)
        self._abilita_trascinamento(area_sinistra, STRUMENTI.get(self.strumento_corrente, {}))

        # Area destra: pannello opzioni bianco con bordo nero a sinistra
        colonna = ctk.CTkFrame(self.main_container, fg_color=pop.INCHIOSTRO, width=352, corner_radius=0)
        colonna.grid(row=0, column=1, sticky="nsew")
        colonna.grid_propagate(False)
        colonna.pack_propagate(False)
        sidebar = ctk.CTkFrame(colonna, fg_color=pop.CARTA, corner_radius=0)
        sidebar.pack(fill="both", expand=True, padx=(3, 0))

        self._costruisci_sidebar_opzioni(sidebar)

    def _renderizza_cards_file(self, parent):
        """Disegna le schede di ogni file caricato con l'anteprima della prima pagina."""
        grid_container = ctk.CTkFrame(parent, fg_color="transparent")
        grid_container.pack(fill="both", expand=True)

        cols = 3 if len(self.file_selezionati) > 2 else 2
        for c in range(cols):
            grid_container.grid_columnconfigure(c, weight=1)

        colori_testata = [pop.VIOLA, pop.CIANO, pop.ROSA, pop.GIALLO, pop.LIME, pop.ARANCIO]
        for idx, file_path in enumerate(self.file_selezionati):
            r = idx // cols
            c = idx % cols

            nome = os.path.basename(self._nome_originale(file_path))
            try:
                dim_testo = _dimensione_leggibile(os.path.getsize(file_path))
            except OSError:
                dim_testo = tr("File non trovato")

            cornice = pop.Cornice(grid_container, raggio=16, ombra=5, margine=6)
            cornice.grid(row=r, column=c, padx=12, pady=12, sticky="n")
            card = cornice.interno

            # Testata colorata: numero d'ordine + frecce + elimina
            colore_testata = colori_testata[idx % len(colori_testata)]
            header_card = ctk.CTkFrame(card, fg_color=colore_testata, height=34, corner_radius=10,
                                       border_width=2, border_color=pop.INCHIOSTRO)
            header_card.pack(fill="x", padx=2, pady=(2, 4))
            header_card.pack_propagate(False)

            lbl_num = ctk.CTkLabel(header_card, text=f"#{idx + 1}", font=pop.font(12, True),
                                   text_color=pop.INCHIOSTRO)
            lbl_num.pack(side="left", padx=(10, 0))

            # Frecce per cambiare l'ordine (solo dove l'ordine conta)
            if self.strumento_corrente in STRUMENTI_ORDINABILI and len(self.file_selezionati) > 1:
                for testo, delta, attivo in (("◀", -1, idx > 0), ("▶", 1, idx < len(self.file_selezionati) - 1)):
                    btn_sposta = ctk.CTkButton(
                        header_card,
                        text=testo,
                        width=24,
                        height=24,
                        fg_color="transparent",
                        hover_color=pop.scurisci(colore_testata),
                        text_color=pop.INCHIOSTRO if attivo else pop.scurisci(colore_testata, 0.75),
                        border_width=0,
                        font=ctk.CTkFont(size=11, weight="bold"),
                        corner_radius=12,
                        state="normal" if attivo else "disabled",
                        command=lambda i=idx, d=delta: self.sposta_file(i, d)
                    )
                    btn_sposta.pack(side="left", padx=(4, 0), pady=3)

            btn_del = ctk.CTkButton(
                header_card,
                text="✕",
                width=24,
                height=24,
                fg_color="transparent",
                hover_color=pop.scurisci(colore_testata),
                text_color=pop.INCHIOSTRO,
                border_width=0,
                font=ctk.CTkFont(size=12, weight="bold"),
                corner_radius=12,
                command=lambda fp=file_path: self.rimuovi_file(fp)
            )
            btn_del.pack(side="right", padx=(0, 6), pady=3)

            # Anteprima reale
            box_anteprima = ctk.CTkFrame(card, fg_color=pop.SFONDO, corner_radius=10, width=196, height=176)
            box_anteprima.pack(pady=4)
            box_anteprima.pack_propagate(False)

            ctk_thumb = self._ottieni_anteprima(file_path)
            if ctk_thumb:
                lbl_img = ctk.CTkLabel(box_anteprima, image=ctk_thumb, text="")
                lbl_img.place(relx=0.5, rely=0.5, anchor="center")
            else:
                nome_icona = {"powerpoint": "ppt", "excel": "excel", "word": "word"}.get(
                    pdf_office.tipo_documento(file_path), "file")
                lbl_icona = ctk.CTkLabel(box_anteprima, image=pop.icona(nome_icona, 64), text="")
                lbl_icona.place(relx=0.5, rely=0.5, anchor="center")

            # Nome file (accorciato se lungo)
            nome_display = nome if len(nome) <= 24 else nome[:21] + "..."
            lbl_nome = ctk.CTkLabel(card, text=nome_display, font=pop.font(13, True), text_color=pop.INCHIOSTRO)
            lbl_nome.pack(padx=8, pady=(8, 0))

            # Dettagli (dimensione + pagine se PDF)
            dettagli_str = f"{dim_testo}"
            if file_path.lower().endswith(".pdf") and os.path.isfile(file_path):
                info = self._info_pdf(file_path)
                pagine = info.get("pages", 1)
                is_scanned = info.get("is_scanned", False)
                scan_badge = " [" + tr("Scansione") + "]" if is_scanned else ""
                dettagli_str = tr("{n} pag.", n=pagine) + f"{scan_badge} • {dim_testo}"

            lbl_dim = ctk.CTkLabel(card, text=dettagli_str, font=pop.font(11), text_color=pop.GRIGIO)
            lbl_dim.pack(pady=(0, 6))

    def _ottieni_anteprima(self, file_path):
        """Genera e memorizza in cache la miniatura CTkImage di un file."""
        if file_path in self.anteprime_cache:
            return self.anteprime_cache[file_path]

        try:
            if file_path.lower().endswith(".pdf"):
                pil_img = pdf_engine.generate_thumbnail(file_path, max_size=(150, 160))
            elif pdf_office.tipo_documento(file_path):
                pil_img = pdf_office.miniatura_documento(file_path, max_size=(150, 160))
            else:
                pil_img = pdf_engine.generate_image_thumbnail(file_path, max_size=(150, 160))

            if pil_img:
                ctk_thumb = ctk.CTkImage(light_image=pil_img, dark_image=pil_img, size=pil_img.size)
                self.anteprime_cache[file_path] = ctk_thumb
                return ctk_thumb
        except Exception:
            pass
        return None

    # =========================================================================
    # EDITOR "MODIFICA PDF"
    # =========================================================================
    def _mostra_editor(self):
        file_path = self.file_selezionati[0]
        firma = self.strumento_corrente == "firma"
        if self._editor_file != file_path:
            # Nuovo file: si riparte senza modifiche
            self._editor_file = file_path
            self._editor_elementi = []

        def salva(elementi):
            if not elementi:
                if firma:
                    messagebox.showinfo(tr("Firma PDF"), tr("Metti almeno un campo sulla pagina, per esempio la tua firma."))
                else:
                    messagebox.showinfo(tr("Modifica PDF"), tr("Non hai ancora fatto modifiche da salvare."))
                return
            self._editor_elementi = elementi
            self.avvia_elaborazione()

        def cambio(elementi):
            self._editor_elementi = elementi

        def indietro():
            self._editor_file = None
            self._editor_elementi = []
            self.mostra_schermata_upload()

        try:
            opzioni = dict(elementi=self._editor_elementi, on_salva=salva, on_indietro=indietro, on_cambio=cambio,
                           nome_visualizzato=os.path.basename(self._nome_originale(file_path)))
            if firma:
                if self._archivio_firme is None:
                    self._archivio_firme = pdf_firma.ArchivioFirme()
                self.editor = pdf_firma_ui.EditorFirma(self.main_container, file_path, self._archivio_firme, **opzioni)
            else:
                self.editor = pdf_editor.EditorPDF(self.main_container, file_path, **opzioni)
        except Exception as e:
            pdf_engine.logger.exception("Apertura editor non riuscita")
            messagebox.showerror(tr(STRUMENTI[self.strumento_corrente]["nome"]), tr("Impossibile aprire il PDF nell'editor:") + f"\n{e}")
            self.mostra_schermata_upload()
            return
        self.editor.pack(fill="both", expand=True)

    # =========================================================================
    # "ORGANIZZA PDF": stato delle pagine
    # =========================================================================
    def _organizza_modificato(self):
        """Vero se le pagine non sono più quelle dei file, tutte e nel loro ordine."""
        originali = [(f, n) for f in self._org_file for n in range(len(self._org_cache.get(f, {}).get("misure", ())))]
        return originali != [(p.get("file"), p.get("pagina")) for p in self._org_pagine] or \
            any(p.get("rotazione") for p in self._org_pagine)

    def _cambia_file(self):
        """"Cambia file": si ricomincia da capo, senza i file scelti prima."""
        if self.strumento_corrente == "organizza" and self._organizza_modificato() and not messagebox.askyesno(
                tr("Organizza PDF"), tr("Le modifiche alle pagine andranno perse. Vuoi cambiare file?"), parent=self):
            return
        self.file_selezionati = []
        self._reimposta_organizza()
        self.mostra_schermata_upload()

    def _reimposta_organizza(self):
        self._org_pagine = []
        self._org_file = []
        self._org_cache = {}

    def _sincronizza_organizza(self):
        """Aggiunge le pagine dei file nuovi e toglie quelle dei file rimossi. False se non resta nulla."""
        for f in [f for f in self._org_file if f not in self.file_selezionati]:
            self._org_pagine[:] = [p for p in self._org_pagine if p.get("file") != f]
            self._org_file.remove(f)
        for f in list(self.file_selezionati):
            if f in self._org_file:
                continue
            try:
                nuove = pdf_organizza.pagine_del_file(f)
            except Exception as e:
                pdf_engine.logger.exception("Apertura per Organizza non riuscita: %s", f)
                messagebox.showerror(tr("Organizza PDF"), tr("Impossibile aprire '{nome}':", nome=os.path.basename(self._nome_originale(f))) + f"\n{e}")
                self.file_selezionati.remove(f)
                continue
            self._org_pagine.extend(nuove)
            self._org_file.append(f)
        return bool(self.file_selezionati)

    def _aggiorna_conteggio_organizza(self):
        lbl = getattr(self, "lbl_org_conteggio", None)
        if lbl is not None and lbl.winfo_exists():
            n = len(self._org_pagine)
            lbl.configure(text=tr("1 pagina nel nuovo PDF") if n == 1 else tr("{n} pagine nel nuovo PDF", n=n))

    def _ripristina_organizza(self):
        """Torna all'ordine originale: tutte le pagine di tutti i file, senza rotazioni."""
        self._org_pagine[:] = []
        for f in self._org_file:
            self._org_pagine.extend(pdf_organizza.pagine_del_file(f))
        self.organizzatore.ridisegna()
        self._aggiorna_conteggio_organizza()

    def _info_pdf(self, file_path):
        """Info del PDF calcolate una sola volta (evita blocchi a ogni ridisegno)."""
        if file_path not in self._info_cache:
            self._info_cache[file_path] = pdf_engine.get_pdf_info(file_path)
        return self._info_cache[file_path]

    def sposta_file(self, indice, delta):
        """Sposta un file a sinistra (-1) o a destra (+1) nell'ordine di elaborazione."""
        nuovo = indice + delta
        if 0 <= indice < len(self.file_selezionati) and 0 <= nuovo < len(self.file_selezionati):
            f = self.file_selezionati
            f[indice], f[nuovo] = f[nuovo], f[indice]
            self.mostra_schermata_workspace()

    def rimuovi_file(self, file_path):
        """Rimuove un file dalla lista di quelli selezionati."""
        if file_path in self.file_selezionati:
            self.file_selezionati.remove(file_path)
        if not self.file_selezionati:
            self.mostra_schermata_upload()
        else:
            self.mostra_schermata_workspace()

    # =========================================================================
    # SIDEBAR OPZIONI & TASTO AZIONE (Personalizzata per ogni strumento)
    # =========================================================================
    def _costruisci_sidebar_opzioni(self, sidebar):
        # Titolo del pannello
        lbl_titolo_sb = ctk.CTkLabel(
            sidebar,
            text=self._ottieni_titolo_sidebar(),
            font=pop.font_titolo(24),
            text_color=pop.INCHIOSTRO
        )
        lbl_titolo_sb.pack(pady=(22, 12), padx=22, anchor="w")

        # Contenitore delle opzioni specifiche per lo strumento
        frame_options = ctk.CTkFrame(sidebar, fg_color="transparent")
        frame_options.pack(fill="both", expand=True, padx=22)

        # Pulsante azione in fondo al pannello (creato prima, così resta sempre visibile)
        testo_azione = tr(STRUMENTI.get(self.strumento_corrente, {}).get("testo_azione", "Elabora ➔"))
        testo_azione = testo_azione.replace("➔", "→")
        btn_azione = pop.Pulsante(
            sidebar,
            testo=testo_azione,
            comando=self.avvia_elaborazione,
            colore=pop.LIME,
            altezza=58,
            larghezza=300,
            dim_font=18,
            ombra=5,
            raggio=16,
        )
        btn_azione.pack(side="bottom", fill="x", padx=(22, 17), pady=(14, 20), before=frame_options)

        # Opzioni specifiche
        if self.strumento_corrente == "pdf_to_word":
            self._opzioni_pdf_to_word(frame_options)
        elif self.strumento_corrente == "dividi":
            self._opzioni_dividi(frame_options)
        elif self.strumento_corrente == "comprimi":
            self._opzioni_comprimi(frame_options)
        elif self.strumento_corrente == "img_to_pdf":
            self._opzioni_img_to_pdf(frame_options)
        elif self.strumento_corrente == "pdf_to_img":
            self._opzioni_pdf_to_img(frame_options)
        elif self.strumento_corrente == "ruota":
            self._opzioni_ruota(frame_options)
        elif self.strumento_corrente == "organizza":
            self._opzioni_organizza(frame_options)
        elif self.strumento_corrente == "scansiona":
            self._opzioni_scansiona(frame_options)
        elif self.strumento_corrente == "ocr":
            self._opzioni_ocr(frame_options)
        elif self.strumento_corrente == "traduci":
            self._opzioni_traduci(frame_options)
        elif self.strumento_corrente == "sblocca":
            self._opzioni_sblocca(frame_options)
        elif self.strumento_corrente == "proteggi":
            self._opzioni_proteggi(frame_options)
        elif self.strumento_corrente == "pdf_to_ppt":
            self._opzioni_pdf_to_ppt(frame_options)
        elif self.strumento_corrente == "pdf_to_excel":
            self._opzioni_pdf_to_excel(frame_options)
        elif self.strumento_corrente in ("word_to_pdf", "ppt_to_pdf", "excel_to_pdf"):
            self._opzioni_office_in_pdf(frame_options)
        else:
            self._opzioni_unisci(frame_options)

        # Dopo un errore o un annullamento si ritrovano le opzioni scelte prima
        salvate = getattr(self, "_opzioni_da_ripristinare", None)
        self._opzioni_da_ripristinare = None
        if salvate and salvate[0] == self.strumento_corrente:
            try:
                self._imposta_opzioni_ui(salvate[1])
            except Exception:
                pdf_engine.logger.warning("Opzioni non ripristinate", exc_info=True)

    # Campi delle opzioni di ogni strumento: (attributo del widget o variabile, tipo).
    # "voce" è un menu a tendina con le voci tradotte.
    _CAMPI_OPZIONI = {
        "pdf_to_word": (("var_word_mode", "var"), ("cb_word_lang", "voce")),
        "dividi": (("var_split_mode", "var"), ("entry_start", "entry"), ("entry_end", "entry"),
                   ("entry_pages_custom", "entry")),
        "comprimi": (("var_comp_level", "var"),),
        "img_to_pdf": (("var_img_formato", "voce"), ("var_img_orient", "voce"), ("var_img_margine", "voce")),
        "pdf_to_img": (("var_img_format", "var"),),
        "pdf_to_excel": (("var_excel_fogli", "var"),),
        "ruota": (("var_rotate_angle", "var"), ("entry_rotate_pages", "entry")),
        "proteggi": (("entry_pwd", "entry"), ("entry_pwd2", "entry"), ("var_blocca_stampa", "var"),
                     ("var_blocca_copia", "var")),
    }

    def _leggi_opzioni_ui(self):
        """Valori attuali delle opzioni dello strumento (per ripristinarli dopo un errore)."""
        valori = {}
        for nome, tipo in self._CAMPI_OPZIONI.get(self.strumento_corrente, ()):
            w = getattr(self, nome, None)
            if w is not None:
                try:
                    valori[nome] = w.get()
                except Exception:
                    pass
        return valori

    def _imposta_opzioni_ui(self, valori):
        for nome, tipo in self._CAMPI_OPZIONI.get(self.strumento_corrente, ()):
            if nome not in valori or getattr(self, nome, None) is None:
                continue
            w, v = getattr(self, nome), valori[nome]
            if tipo == "entry":
                if w.get() != v:          # (un campo vuoto mostra il suo testo d'esempio: si lascia così)
                    w.delete(0, "end")
                    if v:
                        w.insert(0, v)
            else:
                w.set(v)

    def _ottieni_titolo_sidebar(self):
        return tr(STRUMENTI.get(self.strumento_corrente, {}).get("titolo_sidebar", "Opzioni"))

    # --- OPZIONI SPECIFICHE PER STRUMENTO ---

    def _opzioni_pdf_to_word(self, parent):
        # Modalità Conversione (Auto vs Modulo Fedele vs OCR vs Standard)
        lbl_mod = pop.etichetta_sezione(parent, tr("MODALITÀ DI CONVERSIONE"))
        lbl_mod.pack(anchor="w", pady=(0, 6))

        self.var_word_mode = tk.StringVar(value="auto")

        rb_auto = ctk.CTkRadioButton(
            parent, 
            text=tr("Rilevamento Automatico (Consigliato)"), 
            variable=self.var_word_mode, 
            value="auto",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color=COLOR_TEXT_TITLE
        )
        rb_auto.pack(anchor="w", pady=4)

        rb_fidelity = ctk.CTkRadioButton(
            parent, 
            text=tr("Fedele 100% (Modelli 730, Moduli & Fatture)"), 
            variable=self.var_word_mode, 
            value="high_fidelity",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color=COLOR_TEXT_TITLE
        )
        rb_fidelity.pack(anchor="w", pady=4)

        rb_ocr = ctk.CTkRadioButton(
            parent, 
            text=tr("OCR (Per Scansioni & Foto)"), 
            variable=self.var_word_mode, 
            value="ocr",
            font=ctk.CTkFont(size=12),
            text_color="#111111"
        )
        rb_ocr.pack(anchor="w", pady=4)

        rb_std = ctk.CTkRadioButton(
            parent, 
            text=tr("Standard (Testo continuo & Paragrafi)"), 
            variable=self.var_word_mode, 
            value="standard",
            font=ctk.CTkFont(size=12),
            text_color="#111111"
        )
        rb_std.pack(anchor="w", pady=4)

        # Selezione Lingua OCR
        lbl_lang = pop.etichetta_sezione(parent, tr("LINGUA DOCUMENTO (OCR)"))
        lbl_lang.pack(anchor="w", pady=(15, 6))

        self.cb_word_lang = ctk.CTkComboBox(
            parent,
            values=[tr("Italiano (ita)"), tr("Inglese (eng)"), tr("Spagnolo (spa)"), tr("Francese (fra)"), tr("Tedesco (deu)")],
            font=ctk.CTkFont(size=12),
            height=36,
            corner_radius=8,
            border_color="#111111",
            state="readonly"
        )
        self.cb_word_lang.set(tr("Italiano (ita)") if lingua.LINGUA == "it" else tr("Inglese (eng)"))
        self.cb_word_lang.pack(fill="x", pady=2)

        # Box Informativo OCR (Stile iLovePDF)
        box_info = ctk.CTkFrame(parent, fg_color=COLOR_INFO_BG, border_color=COLOR_INFO_BORDER, border_width=2, corner_radius=12)
        box_info.pack(fill="x", pady=(18, 10))

        lbl_info = ctk.CTkLabel(
            box_info, 
            text=tr("La modalità 'Fedele 100%' garantisce che moduli fiscali (come il 730), formulari, tabelle e layout complessi mantengano esattamente l'aspetto grafico originale con testo 100% selezionabile e modificabile in Word."),
            font=pop.font(11),
            text_color=COLOR_INFO_TEXT,
            justify="left",
            wraplength=265
        )
        lbl_info.pack(padx=12, pady=12)

    def _pannello_scorrevole(self, parent):
        """Contenitore per pannelli lunghi: la barra di scorrimento compare solo se la finestra è troppo bassa."""
        pannello = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        pannello.pack(fill="both", expand=True)
        tela, barra = pannello._parent_canvas, pannello._scrollbar
        tela.configure(yscrollincrement=12)
        barra.grid_remove()

        def controlla(event=None):
            serve = pannello.winfo_reqheight() > tela.winfo_height() > 1
            if serve != bool(barra.winfo_manager()):
                if serve:
                    barra.grid()
                else:
                    barra.grid_remove()
                    tela.yview_moveto(0)
        pannello.bind("<Configure>", controlla, add="+")
        tela.bind("<Configure>", controlla, add="+")
        return pannello

    def _box_informativo(self, parent, testo, colore=COLOR_INFO_BG, pady=(0, 12)):
        box = ctk.CTkFrame(parent, fg_color=colore, border_color=COLOR_INFO_BORDER, border_width=2, corner_radius=12)
        box.pack(fill="x", pady=pady)
        ctk.CTkLabel(box, text=testo, font=pop.font(11), text_color=COLOR_INFO_TEXT, justify="left",
                     wraplength=265).pack(padx=12, pady=12, anchor="w")
        return box

    def _opzioni_pdf_to_ppt(self, parent):
        self._box_informativo(parent, tr(
            "Ogni pagina del PDF diventa una diapositiva. Grafica e immagini restano identiche "
            "all'originale e il testo va in caselle che puoi modificare in PowerPoint."))
        self._box_informativo(parent, tr(
            "Le pagine scansionate diventano diapositive con l'immagine della pagina: per rendere il "
            "testo modificabile usa prima \"OCR PDF\"."), colore=pop.CREMA)

    def _opzioni_pdf_to_excel(self, parent):
        pop.etichetta_sezione(parent, tr("FOGLI DI EXCEL")).pack(anchor="w", pady=(0, 6))
        self.var_excel_fogli = tk.StringVar(value=lingua.leggi_valore("excel_fogli", "pagina"))
        ctk.CTkRadioButton(parent, text=tr("Un foglio per ogni pagina"), variable=self.var_excel_fogli,
                           value="pagina", font=pop.font(12, True), text_color=COLOR_TEXT_TITLE).pack(anchor="w", pady=4)
        ctk.CTkRadioButton(parent, text=tr("Tutto in un solo foglio"), variable=self.var_excel_fogli,
                           value="unico", font=pop.font(12, True), text_color=COLOR_TEXT_TITLE).pack(anchor="w", pady=4)
        self._box_informativo(parent, tr(
            "Le tabelle vengono riconosciute e i numeri diventano veri numeri di Excel (puoi fare somme "
            "e calcoli). Le pagine scansionate vengono lette con l'OCR."), pady=(16, 10))

    def _opzioni_office_in_pdf(self, parent):
        file_path = self.file_selezionati[0]
        motore, programma = pdf_office.motore_per(file_path)
        pop.etichetta_sezione(parent, tr("CONVERSIONE")).pack(anchor="w", pady=(0, 6))
        if motore == "office":
            testo = tr("Verrà usato {programma}, installato su questo computer: il PDF sarà identico "
                       "all'originale.", programma=programma)
            colore = "#E4FBD0"
        elif motore == "libreoffice":
            testo = tr("Verrà usato LibreOffice, installato su questo computer: ottima fedeltà all'originale.")
            colore = "#E4FBD0"
        elif motore == "interno":
            testo = tr("Verrà usato il convertitore integrato: testo, immagini, tabelle e forme. "
                       "Per un risultato identico al 100% installa Microsoft Office o LibreOffice (gratuito).")
            colore = COLOR_INFO_BG
        else:
            testo = tr("Per i file {estensione} serve Microsoft Office o LibreOffice (gratuito) installato sul "
                       "computer. In alternativa salva il file in un formato recente (.docx, .pptx o .xlsx).",
                       estensione=os.path.splitext(file_path)[1].lower())
            colore = "#FFE0DE"
        self._box_informativo(parent, testo, colore=colore)
        if self.strumento_corrente == "excel_to_pdf" and motore == "interno":
            self._box_informativo(parent, tr("Ogni foglio va su pagine A4, rimpicciolito quanto basta perché "
                                             "tutte le colonne stiano nella larghezza."), colore=pop.CREMA)

    def _opzioni_unisci(self, parent):
        lbl_info = ctk.CTkLabel(
            parent, 
            text=tr("{n} file PDF pronti per essere uniti.", n=len(self.file_selezionati))
            if len(self.file_selezionati) != 1 else tr("1 file PDF pronto. Aggiungine almeno un altro."),
            font=pop.font(13, True),
            text_color=COLOR_TEXT_TITLE
        )
        lbl_info.pack(anchor="w", pady=(10, 5))

        box_info = ctk.CTkFrame(parent, fg_color=pop.CREMA, border_color=pop.INCHIOSTRO, border_width=2, corner_radius=12)
        box_info.pack(fill="x", pady=10)
        lbl_sub = ctk.CTkLabel(
            box_info, 
            text=tr("I documenti verranno unificati nell'ordine visualizzato a sinistra. Usa le frecce ◀ ▶ sulle schede per cambiarlo."),
            font=ctk.CTkFont(size=11),
            text_color=COLOR_TEXT_MUTED,
            justify="left",
            wraplength=260
        )
        lbl_sub.pack(padx=12, pady=12)

    def _opzioni_dividi(self, parent):
        lbl_mod = pop.etichetta_sezione(parent, tr("MODALITÀ DI DIVISIONE"))
        lbl_mod.pack(anchor="w", pady=(0, 6))

        self.var_split_mode = tk.StringVar(value="range")

        rb_range = ctk.CTkRadioButton(parent, text=tr("Estrai Intervallo (Da... A...)"), variable=self.var_split_mode, value="range")
        rb_range.pack(anchor="w", pady=4)

        frame_da_a = ctk.CTkFrame(parent, fg_color="transparent")
        frame_da_a.pack(fill="x", pady=(2, 10))

        ctk.CTkLabel(frame_da_a, text=tr("Da pag:")).pack(side="left", padx=(0, 4))
        self.entry_start = ctk.CTkEntry(frame_da_a, width=50)
        self.entry_start.insert(0, "1")
        self.entry_start.pack(side="left", padx=4)

        info = self._info_pdf(self.file_selezionati[0])
        max_p = str(info.get("pages", 1))

        ctk.CTkLabel(frame_da_a, text=tr("A pag:")).pack(side="left", padx=(8, 4))
        self.entry_end = ctk.CTkEntry(frame_da_a, width=50)
        self.entry_end.insert(0, max_p)
        self.entry_end.pack(side="left", padx=4)

        rb_custom = ctk.CTkRadioButton(parent, text=tr("Pagine Specifiche (es: 1, 3, 5-8)"), variable=self.var_split_mode, value="custom")
        rb_custom.pack(anchor="w", pady=4)

        self.entry_pages_custom = ctk.CTkEntry(parent, placeholder_text=tr("Es: 1, 3, 5-7"))
        self.entry_pages_custom.pack(fill="x", pady=(2, 10))

        # Scrivere in un campo sceglie anche la sua modalità
        def scegli(modo):
            return lambda e: self.var_split_mode.set(modo) if e.char or e.num == 1 else None
        for campo, modo in ((self.entry_start, "range"), (self.entry_end, "range"), (self.entry_pages_custom, "custom")):
            campo.bind("<Button-1>", scegli(modo))
            campo.bind("<KeyRelease>", scegli(modo))

        rb_all = ctk.CTkRadioButton(parent, text=tr("Separa tutte le pagine in file singoli"), variable=self.var_split_mode, value="all")
        rb_all.pack(anchor="w", pady=4)

    def _opzioni_comprimi(self, parent):
        lbl_mod = pop.etichetta_sezione(parent, tr("LIVELLO DI COMPRESSIONE"))
        lbl_mod.pack(anchor="w", pady=(0, 8))

        self.var_comp_level = tk.StringVar(value="recommended")

        rb_rec = ctk.CTkRadioButton(
            parent, 
            text=tr("Compressione Raccomandata\n(Ottimo bilanciamento qualità/peso)"), 
            variable=self.var_comp_level, 
            value="recommended"
        )
        rb_rec.pack(anchor="w", pady=6)

        rb_ext = ctk.CTkRadioButton(
            parent, 
            text=tr("Compressione Estrema\n(Minimo peso, qualità ridotta)"), 
            variable=self.var_comp_level, 
            value="extreme"
        )
        rb_ext.pack(anchor="w", pady=6)

        rb_low = ctk.CTkRadioButton(
            parent, 
            text=tr("Compressione Bassa\n(Massima qualità, meno compressione)"), 
            variable=self.var_comp_level, 
            value="low"
        )
        rb_low.pack(anchor="w", pady=6)

    def _opzioni_img_to_pdf(self, parent):
        def titolo(testo, primo=False):
            pop.etichetta_sezione(parent, testo).pack(anchor="w", pady=((0 if primo else 12), 6))

        titolo(tr("FORMATO PAGINA"), primo=True)
        self.var_img_formato = tk.StringVar(value="A4")
        ctk.CTkComboBox(parent, values=["A4", tr("Lettera"), tr("Adatta all'immagine")],
                        variable=self.var_img_formato, state="readonly").pack(fill="x")

        titolo(tr("ORIENTAMENTO PAGINA"))
        self.var_img_orient = tk.StringVar(value=tr("Automatico (auto)"))
        ctk.CTkComboBox(parent, values=[tr("Automatico (auto)"), tr("Verticale (portrait)"), tr("Orizzontale (landscape)")],
                        variable=self.var_img_orient, state="readonly").pack(fill="x")

        titolo(tr("MARGINE"))
        self.var_img_margine = tk.StringVar(value=tr("Nessun margine"))
        ctk.CTkComboBox(parent, values=[tr("Nessun margine"), tr("Piccolo (5 mm)"), tr("Grande (15 mm)")],
                        variable=self.var_img_margine, state="readonly").pack(fill="x")

        lbl_info = ctk.CTkLabel(
            parent,
            text=tr("Le immagini verranno convertite nell'ordine mostrato a sinistra (usa ◀ ▶ per cambiarlo). "
                 "Le foto del telefono vengono raddrizzate automaticamente."),
            font=ctk.CTkFont(size=11),
            text_color=COLOR_TEXT_MUTED,
            justify="left",
            wraplength=280
        )
        lbl_info.pack(anchor="w", pady=(15, 0))

    def _opzioni_pdf_to_img(self, parent):
        lbl_fmt = pop.etichetta_sezione(parent, tr("FORMATO IMMAGINI"))
        lbl_fmt.pack(anchor="w", pady=(0, 6))

        self.var_img_format = tk.StringVar(value="PNG")
        rb_png = ctk.CTkRadioButton(parent, text=tr("PNG (Trasparenza e massima nitidezza)"), variable=self.var_img_format, value="PNG")
        rb_png.pack(anchor="w", pady=4)

        rb_jpg = ctk.CTkRadioButton(parent, text=tr("JPG (File più leggeri)"), variable=self.var_img_format, value="JPG")
        rb_jpg.pack(anchor="w", pady=4)

    def _opzioni_organizza(self, parent):
        box_info = ctk.CTkFrame(parent, fg_color=COLOR_INFO_BG, border_color=COLOR_INFO_BORDER, border_width=2, corner_radius=12)
        box_info.pack(fill="x", pady=(0, 16))
        ctk.CTkLabel(
            box_info,
            text=tr("Trascina le pagine per cambiarne l'ordine. Passa sopra una pagina per ruotarla o "
                 "eliminarla; clicca il + tra due pagine per inserire una pagina bianca."),
            font=pop.font(12), text_color=COLOR_INFO_TEXT,
            wraplength=262, justify="left"
        ).pack(padx=12, pady=10, anchor="w")

        pop.etichetta_sezione(parent, tr("FILE")).pack(anchor="w", pady=(0, 6))
        elenco = ctk.CTkScrollableFrame(parent, fg_color="transparent", height=150) if len(self.file_selezionati) > 4 \
            else ctk.CTkFrame(parent, fg_color="transparent")
        elenco.pack(fill="x")
        for idx, f in enumerate(self.file_selezionati):
            riga = ctk.CTkFrame(elenco, fg_color=pop.CREMA, corner_radius=12, border_width=2, border_color=pop.INCHIOSTRO)
            riga.pack(fill="x", pady=3)
            ctk.CTkLabel(riga, text=pdf_organizza.lettera_file(idx), width=24, height=24, corner_radius=12,
                         fg_color=pdf_organizza.colore_file(idx), text_color="#FFFFFF",
                         font=pop.font(11, True)).pack(side="left", padx=(8, 8), pady=7)
            nome = os.path.basename(self._nome_originale(f))
            nome = nome if len(nome) <= 24 else nome[:21] + "..."
            pagine = len(self._org_cache.get(f, {}).get("misure") or []) or self._info_pdf(f).get("pages", 0)
            ctk.CTkLabel(riga, text=nome, font=pop.font(12, True),
                         text_color=COLOR_TEXT_TITLE, anchor="w").pack(side="left")
            ctk.CTkButton(riga, text="✕", width=24, height=24, fg_color="transparent", hover_color="#FFD6F0",
                          text_color="#E5484D", font=ctk.CTkFont(size=12, weight="bold"), corner_radius=12,
                          command=lambda fp=f: self.rimuovi_file(fp)).pack(side="right", padx=(0, 6))
            ctk.CTkLabel(riga, text=tr("{n} pag.", n=pagine), font=pop.font(11),
                         text_color=COLOR_TEXT_MUTED).pack(side="right", padx=(0, 4))

        self.lbl_org_conteggio = ctk.CTkLabel(parent, text="", font=pop.font(13, True),
                                              text_color=COLOR_TEXT_TITLE)
        self.lbl_org_conteggio.pack(anchor="w", pady=(14, 8))
        self._aggiorna_conteggio_organizza()

        stile = dict(fg_color=pop.CARTA, hover_color=pop.GIALLO, text_color=pop.INCHIOSTRO, border_width=2,
                     border_color=pop.INCHIOSTRO, height=38, corner_radius=12,
                     font=pop.font(13, True))
        ctk.CTkButton(parent, text=tr("↻   Ruota tutte le pagine"),
                      command=lambda: self.organizzatore.ruota_tutte(), **stile).pack(fill="x", pady=(0, 8))
        ctk.CTkButton(parent, text=tr("⟲   Ripristina tutto"), command=self._ripristina_organizza, **stile).pack(fill="x")

    def _opzioni_ocr(self, parent):
        """Pannello opzioni come iLovePDF: Migliora l'OCR, Colore di output, Lingue del documento."""
        if not hasattr(self, "_ocr_lingue"):
            self._ocr_lingue = ["ita" if lingua.LINGUA == "it" else "eng"]
            self.var_ocr_ruota = tk.BooleanVar(value=True)
            self.var_ocr_raddrizza = tk.BooleanVar(value=True)
            self.var_ocr_colore = tk.StringVar(value="Originale")
        try:
            self._ocr_installate = pdf_engine.lingue_ocr_installate()
        except Exception:
            self._ocr_installate = set()

        contenitore = ctk.CTkScrollableFrame(parent, fg_color="transparent", width=280)
        contenitore.pack(fill="both", expand=True)
        contenitore._parent_canvas.configure(yscrollincrement=12)
        parent = contenitore

        def titolo(testo, primo=False):
            pop.etichetta_sezione(parent, testo).pack(anchor="w", pady=((0 if primo else 16), 6))

        # --- Migliora l'OCR ---
        titolo(tr("MIGLIORA L'OCR"), primo=True)
        for var, nome, descr in (
                (self.var_ocr_ruota, tr("Rotazione automatica"), tr("Rileva e corregge l'orientamento delle pagine.")),
                (self.var_ocr_raddrizza, tr("Raddrizzamento"), tr("Raddrizza le scansioni inclinate."))):
            riga = ctk.CTkFrame(parent, fg_color=pop.CREMA, corner_radius=14, border_width=2, border_color=pop.INCHIOSTRO)
            riga.pack(fill="x", pady=3)
            testi = ctk.CTkFrame(riga, fg_color="transparent")
            testi.pack(side="left", fill="x", expand=True, padx=(12, 4), pady=8)
            ctk.CTkLabel(testi, text=nome, font=pop.font(13, True),
                         text_color=COLOR_TEXT_TITLE, anchor="w").pack(anchor="w")
            ctk.CTkLabel(testi, text=descr, font=pop.font(11),
                         text_color=COLOR_TEXT_MUTED, anchor="w", justify="left", wraplength=175).pack(anchor="w")
            ctk.CTkSwitch(riga, text="", variable=var, onvalue=True, offvalue=False, width=48, switch_width=42, switch_height=22,
                          progress_color=pop.LIME, button_color=pop.INCHIOSTRO, button_hover_color="#333333",
                          fg_color="#E9E4D4", border_width=2, border_color=pop.INCHIOSTRO).pack(side="right", padx=(0, 8))

        # --- Colore di output ---
        titolo(tr("COLORE DI OUTPUT"))
        griglia = ctk.CTkFrame(parent, fg_color="transparent")
        griglia.pack(fill="x")
        griglia.grid_columnconfigure((0, 1, 2), weight=1, uniform="col")
        self._ocr_tessere = {}
        for col, (nome, campioni) in enumerate((("Originale", ("#E5322D", "#2563EB", "#F59E0B")),
                                                 ("Bianco e nero", ("#111827", "#FFFFFF", "#111827")),
                                                 ("Scala di grigi", ("#374151", "#9CA3AF", "#E5E7EB")))):
            tessera = ctk.CTkFrame(griglia, fg_color="#FFFFFF", corner_radius=12, border_width=2,
                                   border_color=COLOR_BORDER, cursor="hand2", height=74)
            tessera.grid(row=0, column=col, padx=3, sticky="nsew")
            strisce = ctk.CTkFrame(tessera, fg_color="transparent")
            strisce.pack(pady=(10, 4))
            for c in campioni:
                ctk.CTkFrame(strisce, width=14, height=22, corner_radius=3, fg_color=c, border_width=1,
                             border_color="#111111").pack(side="left", padx=1)
            etichetta = ctk.CTkLabel(tessera, text=tr(nome), font=pop.font(11, True),
                                     text_color=COLOR_TEXT_TITLE)
            etichetta.pack(pady=(0, 8))
            for w in (tessera, strisce, etichetta, *strisce.winfo_children()):
                w.bind("<Button-1>", lambda e, n=nome: self._ocr_scegli_colore(n))
            self._ocr_tessere[nome] = tessera
        self._ocr_scegli_colore(self.var_ocr_colore.get())
        ctk.CTkLabel(parent, text=tr("Bianco e nero e grigi valgono per le pagine scansionate e rendono il file più leggero."),
                     font=pop.font(11), text_color=COLOR_TEXT_MUTED,
                     wraplength=260, justify="left").pack(anchor="w", pady=(6, 0))

        # --- Lingue del documento ---
        titolo(tr("LINGUE DEL DOCUMENTO"))
        self._ocr_box_scelte = ctk.CTkFrame(parent, fg_color="transparent")
        self._ocr_box_scelte.pack(fill="x")
        self.entry_ocr_cerca = ctk.CTkEntry(parent, placeholder_text=tr("🔎  Cerca lingua"), height=34,
                                            corner_radius=10, border_width=2, border_color="#111111")
        self.entry_ocr_cerca.pack(fill="x", pady=(8, 6))
        self.entry_ocr_cerca.bind("<KeyRelease>", lambda e: self._ocr_aggiorna_elenco())
        self._ocr_elenco = ctk.CTkFrame(parent, fg_color="#FFFFFF", corner_radius=12, border_width=2,
                                        border_color=COLOR_BORDER)
        self._ocr_elenco.pack(fill="x")
        ctk.CTkLabel(parent, text=tr("⬇ = lingua scaricata da Internet al primo utilizzo (pochi MB)."),
                     font=pop.font(11), text_color=COLOR_TEXT_MUTED,
                     wraplength=260, justify="left").pack(anchor="w", pady=(6, 4))
        self._ocr_aggiorna_scelte()
        self._ocr_aggiorna_elenco()

    def _ocr_scegli_colore(self, nome):
        self.var_ocr_colore.set(nome)
        for n, tessera in self._ocr_tessere.items():
            scelta = n == nome
            tessera.configure(border_color=pop.INCHIOSTRO, border_width=3 if scelta else 2,
                              fg_color=pop.GIALLO if scelta else pop.CARTA)

    def _ocr_aggiorna_scelte(self):
        """Etichette delle lingue scelte (come i 'chip' di iLovePDF), con la x per toglierle."""
        for w in self._ocr_box_scelte.winfo_children():
            w.destroy()
        riga = None
        for i, codice in enumerate(self._ocr_lingue):
            if i % 2 == 0:
                riga = ctk.CTkFrame(self._ocr_box_scelte, fg_color="transparent")
                riga.pack(fill="x", pady=2)
            chip = ctk.CTkFrame(riga, fg_color=pop.ROSA, corner_radius=10, border_width=2, border_color=pop.INCHIOSTRO)
            chip.pack(side="left", padx=(0, 6))
            ctk.CTkLabel(chip, text=tr(pdf_engine.NOMI_LINGUE_OCR.get(codice, codice)),
                         font=pop.font(12, True),
                         text_color="#111111", height=20).pack(side="left", padx=(10, 2 if len(self._ocr_lingue) > 1 else 10), pady=5)
            if len(self._ocr_lingue) > 1:
                ctk.CTkButton(chip, text="✕", width=20, height=20, corner_radius=10, fg_color="transparent",
                              hover_color="#FF8FD8", text_color="#111111", font=ctk.CTkFont(size=11, weight="bold"),
                              command=lambda c=codice: self._ocr_cambia_lingua(c, False)).pack(side="left", padx=(0, 4))

    def _ocr_aggiorna_elenco(self):
        """Elenco delle lingue con casella di spunta, filtrato dalla ricerca (massimo 8 righe visibili)."""
        for w in self._ocr_elenco.winfo_children():
            w.destroy()
        filtro = self.entry_ocr_cerca.get().strip().lower() if hasattr(self, "entry_ocr_cerca") else ""
        voci = [(c, tr(n)) for c, n in pdf_engine.LINGUE_OCR]
        voci = [(c, n) for c, n in voci if filtro in n.lower() or filtro == c]
        if not filtro:
            # prima le lingue scelte, poi quelle già presenti, poi le altre
            voci.sort(key=lambda v: (v[0] not in self._ocr_lingue, v[0] not in self._ocr_installate))
        if not voci:
            ctk.CTkLabel(self._ocr_elenco, text=tr("Nessuna lingua trovata"), font=pop.font(12),
                         text_color=COLOR_TEXT_MUTED).pack(padx=12, pady=10, anchor="w")
            return
        if len(voci) > 6:
            lista = ctk.CTkScrollableFrame(self._ocr_elenco, fg_color="transparent", height=6 * 30)
            lista._parent_canvas.configure(yscrollincrement=10)
        else:
            lista = ctk.CTkFrame(self._ocr_elenco, fg_color="transparent")
        lista.pack(fill="x", padx=2, pady=2)
        for codice, nome in voci:
            var = tk.BooleanVar(value=codice in self._ocr_lingue)
            testo = nome if codice in self._ocr_installate else f"{nome}  ⬇"
            ctk.CTkCheckBox(lista, text=testo, variable=var, checkbox_width=18, checkbox_height=18,
                            border_width=2, corner_radius=4, fg_color=pop.LIME, hover_color=pop.LIME_SCURO, checkmark_color=pop.INCHIOSTRO,
                            font=pop.font(12), text_color=COLOR_TEXT_TITLE,
                            command=lambda c=codice, v=var: self._ocr_cambia_lingua(c, v.get())
                            ).pack(anchor="w", padx=8, pady=4)

    def _ocr_cambia_lingua(self, codice, attiva):
        if attiva and codice not in self._ocr_lingue:
            self._ocr_lingue.append(codice)
        elif not attiva and codice in self._ocr_lingue:
            if len(self._ocr_lingue) == 1:
                messagebox.showinfo(tr("OCR PDF"), tr("Serve almeno una lingua del documento."))
            else:
                self._ocr_lingue.remove(codice)
        self._ocr_aggiorna_scelte()
        self._ocr_aggiorna_elenco()

    # --- TRADUCI PDF ---
    def _opzioni_traduci(self, parent):
        """Pannello come iLovePDF: nota informativa, lingua Da / A con scambio, layout del PDF."""
        if not hasattr(self, "_trad_da"):
            da = lingua.leggi_valore("traduci_da", lingue_traduzione.AUTOMATICA)
            a = lingua.leggi_valore("traduci_a", "it" if lingua.LINGUA == "it" else "en")
            self._trad_da = da if da == lingue_traduzione.AUTOMATICA or da in lingue_traduzione.CODICI else "auto"
            self._trad_a = a if a in lingue_traduzione.CODICI else "it"
            layout = lingua.leggi_valore("traduci_layout", "mantieni")
            self.var_trad_layout = tk.StringVar(value=layout if layout in ("mantieni", "solo_testo") else "mantieni")

        parent = self._pannello_scorrevole(parent)
        box = ctk.CTkFrame(parent, fg_color=COLOR_INFO_BG, border_color=COLOR_INFO_BORDER, border_width=2,
                           corner_radius=12)
        box.pack(fill="x", pady=(0, 12))
        ctk.CTkLabel(box, text="ⓘ", font=pop.font(15, True), text_color=pop.INCHIOSTRO).pack(
            side="left", anchor="n", padx=(10, 0), pady=8)
        ctk.CTkLabel(box, text=tr("La precisione della traduzione aumenta selezionando correttamente la lingua del documento."),
                     font=pop.font(12, True), text_color=COLOR_INFO_TEXT, justify="left",
                     wraplength=228).pack(side="left", padx=(6, 10), pady=10, anchor="w")

        self._trad_pulsanti = {}
        for chiave, titolo, colore in (("da", tr("Da:"), pop.CREMA), ("a", tr("A:"), "#EFE6FF")):
            riquadro = ctk.CTkFrame(parent, fg_color=colore, corner_radius=14, border_width=2,
                                    border_color=pop.INCHIOSTRO)
            riquadro.pack(fill="x")
            ctk.CTkLabel(riquadro, text=titolo, font=pop.font(13, True), text_color=pop.INCHIOSTRO,
                         anchor="w").pack(anchor="w", padx=12, pady=(8, 4))
            pulsante = ctk.CTkButton(riquadro, text="", anchor="w", height=40, corner_radius=10,
                                     fg_color=pop.CARTA, hover_color=pop.GIALLO, text_color=pop.INCHIOSTRO,
                                     border_width=2, border_color=pop.INCHIOSTRO, font=pop.font(14, True),
                                     command=lambda k=chiave: self._trad_apri_elenco(k))
            pulsante.pack(fill="x", padx=10, pady=(0, 10))
            self._trad_pulsanti[chiave] = pulsante
            if chiave == "da":
                # pulsante tondo per scambiare le due lingue
                riga = ctk.CTkFrame(parent, fg_color="transparent", height=44)
                riga.pack(fill="x")
                ctk.CTkButton(riga, text="⇅", width=38, height=38, corner_radius=19, fg_color=pop.GIALLO,
                              hover_color=pop.GIALLO_SCURO, text_color=pop.INCHIOSTRO, border_width=2,
                              border_color=pop.INCHIOSTRO, font=ctk.CTkFont(size=18, weight="bold"),
                              command=self._trad_scambia).place(relx=0.5, rely=0.5, anchor="center")
        self._trad_aggiorna_pulsanti()

        pop.etichetta_sezione(parent, tr("LAYOUT DEL PDF DI OUTPUT")).pack(anchor="w", pady=(16, 6))
        griglia = ctk.CTkFrame(parent, fg_color="transparent")
        griglia.pack(fill="x")
        griglia.grid_columnconfigure((0, 1), weight=1, uniform="col")
        self._trad_tessere = {}
        for col, (valore, nome, descr) in enumerate((
                ("mantieni", tr("Mantieni layout"), tr("Stesso aspetto, con immagini e grafica")),
                ("solo_testo", tr("Solo testo"), tr("Solo il testo tradotto, facile da copiare")))):
            tessera = ctk.CTkFrame(griglia, fg_color=pop.CARTA, corner_radius=12, border_width=2,
                                   border_color=pop.INCHIOSTRO, cursor="hand2")
            tessera.grid(row=0, column=col, padx=3, sticky="nsew")
            img = self._trad_miniatura_layout(valore)
            disegno = ctk.CTkLabel(tessera, image=img, text="")
            disegno.pack(pady=(10, 4))
            titolo = ctk.CTkLabel(tessera, text=nome, font=pop.font(12, True), text_color=COLOR_TEXT_TITLE)
            titolo.pack()
            sotto = ctk.CTkLabel(tessera, text=descr, font=pop.font(10), text_color=COLOR_TEXT_MUTED,
                                 wraplength=120, justify="center")
            sotto.pack(padx=6, pady=(0, 8))
            for w in (tessera, disegno, titolo, sotto):
                w.bind("<Button-1>", lambda e, v=valore: self._trad_scegli_layout(v))
            self._trad_tessere[valore] = tessera
        self._trad_scegli_layout(self.var_trad_layout.get())

        servizio = tr("La traduzione avviene sul tuo computer: il documento non viene inviato a nessuno. "
                      "Ogni lingua si scarica una sola volta, al primo uso.")
        ctk.CTkLabel(parent, text=servizio, font=pop.font(11), text_color=COLOR_TEXT_MUTED,
                     wraplength=270, justify="left").pack(anchor="w", pady=(10, 0))

    def _trad_miniatura_layout(self, tipo):
        """Disegnino della pagina: con riquadri colorati (mantieni) o con sole righe (solo testo)."""
        s = 3
        L, A = 46 * s, 56 * s
        img = Image.new("RGBA", (L + 3 * s, A + 3 * s), (0, 0, 0, 0))
        d = ImageDraw.Draw(img)
        d.rounded_rectangle((3 * s, 3 * s, L + 3 * s - 1, A + 3 * s - 1), radius=5 * s, fill=pop.INCHIOSTRO)
        d.rounded_rectangle((0, 0, L - 1, A - 1), radius=5 * s, fill="#FFFFFF", outline=pop.INCHIOSTRO, width=2 * s)
        if tipo == "mantieni":
            d.rectangle((7 * s, 7 * s, 39 * s, 13 * s), fill=pop.VIOLA)
            d.rectangle((7 * s, 17 * s, 22 * s, 31 * s), fill=pop.CIANO, outline=pop.INCHIOSTRO, width=s)
            for y in (18, 23, 28):
                d.rounded_rectangle((25 * s, y * s, 39 * s, (y + 2) * s), radius=s, fill=pop.INCHIOSTRO)
            for y in (36, 41, 46):
                d.rounded_rectangle((7 * s, y * s, 39 * s, (y + 2) * s), radius=s, fill=pop.INCHIOSTRO)
        else:
            d.rounded_rectangle((7 * s, 8 * s, 30 * s, 11 * s), radius=s, fill=pop.INCHIOSTRO)
            for y in (17, 22, 27, 32, 37, 42, 47):
                fine = 32 if y in (27, 47) else 39
                d.rounded_rectangle((7 * s, y * s, fine * s, (y + 2) * s), radius=s, fill="#6B6B6B")
        img = img.resize(((L + 3 * s) // s, (A + 3 * s) // s), Image.LANCZOS)
        foto = ctk.CTkImage(light_image=img, dark_image=img, size=img.size)
        self._icone_cache.append(foto)
        return foto

    def _trad_scegli_layout(self, valore):
        self.var_trad_layout.set(valore)
        for v, tessera in self._trad_tessere.items():
            scelta = v == valore
            tessera.configure(border_width=3 if scelta else 2, fg_color=pop.GIALLO if scelta else pop.CARTA)

    def _trad_aggiorna_pulsanti(self):
        for chiave, codice in (("da", self._trad_da), ("a", self._trad_a)):
            testo = lingue_traduzione.nome(codice, lingua.LINGUA)
            if codice == lingue_traduzione.AUTOMATICA:
                testo = "✨ " + testo
            self._trad_pulsanti[chiave].configure(text=f"  {testo}")

    def _trad_scambia(self):
        if self._trad_da == lingue_traduzione.AUTOMATICA:
            nuovo_a = "en" if self._trad_a != "en" else "it"
            self._trad_da, self._trad_a = self._trad_a, nuovo_a
        else:
            self._trad_da, self._trad_a = self._trad_a, self._trad_da
        self._trad_aggiorna_pulsanti()

    def _trad_imposta(self, chiave, codice):
        if chiave == "da":
            if codice == self._trad_a and codice != lingue_traduzione.AUTOMATICA:
                self._trad_scambia()
                return
            self._trad_da = codice
        else:
            if codice == self._trad_da:
                self._trad_scambia()
                return
            self._trad_a = codice
        self._trad_aggiorna_pulsanti()

    def _trad_apri_elenco(self, chiave):
        """Elenco delle lingue in un riquadro Pop sotto il pulsante (come il menu Strumenti)."""
        self._trad_chiudi_elenco()
        pulsante = self._trad_pulsanti[chiave]
        menu = tk.Toplevel(self)
        menu.overrideredirect(True)
        menu.configure(bg=pop.INCHIOSTRO)
        self._trad_menu = menu
        corpo = ctk.CTkFrame(menu, fg_color=pop.CARTA, corner_radius=0)
        corpo.pack(padx=(2, 6), pady=(2, 6))
        scala = ctk.ScalingTracker.get_widget_scaling(pulsante) or 1
        larghezza = max(int(pulsante.winfo_width() / scala), 240)
        voci = lingue_traduzione.elenco(lingua.LINGUA)
        if chiave == "da":
            voci = [(lingue_traduzione.AUTOMATICA, "✨ " + lingue_traduzione.nome("auto", lingua.LINGUA))] + voci
        attuale = self._trad_da if chiave == "da" else self._trad_a
        lista = ctk.CTkFrame(corpo, fg_color="transparent", width=larghezza - 12)
        lista.pack(padx=6, pady=6)

        def scegli(codice):
            self._trad_chiudi_elenco()
            self._trad_imposta(chiave, codice)

        for codice, nome in voci:
            scelta = codice == attuale
            ctk.CTkButton(lista, text=("✓  " if scelta else "     ") + nome, anchor="w", height=34,
                          width=larghezza - 12, corner_radius=8, fg_color=pop.LIME if scelta else "transparent",
                          hover_color=pop.GIALLO, text_color=pop.INCHIOSTRO,
                          font=pop.font(14, scelta), command=lambda c=codice: scegli(c)
                          ).pack(fill="x", pady=1)
        menu.update_idletasks()
        x = pulsante.winfo_rootx()
        y = pulsante.winfo_rooty() + pulsante.winfo_height() + 4
        schermo_basso = self.winfo_rooty() + self.winfo_height()
        if y + menu.winfo_reqheight() > schermo_basso:
            y = max(self.winfo_rooty(), pulsante.winfo_rooty() - menu.winfo_reqheight() - 4)
        menu.geometry(f"+{x}+{y}")
        menu.bind("<Escape>", lambda e: self._trad_chiudi_elenco())
        menu.bind("<ButtonPress-1>", self._trad_clic_fuori, add="+")
        menu.after(10, lambda: self._prendi_menu(menu))

    def _trad_clic_fuori(self, event):
        m = getattr(self, "_trad_menu", None)
        if m is None:
            return
        if not (m.winfo_rootx() <= event.x_root <= m.winfo_rootx() + m.winfo_width() and
                m.winfo_rooty() <= event.y_root <= m.winfo_rooty() + m.winfo_height()):
            self._trad_chiudi_elenco()

    def _trad_chiudi_elenco(self):
        menu = getattr(self, "_trad_menu", None)
        self._trad_menu = None
        if menu is not None:
            try:
                menu.grab_release()
                menu.destroy()
            except tk.TclError:
                pass

    # --- SBLOCCA PDF e PROTEGGI PDF ---
    def _protezione_file(self, file_path):
        """Protezioni del file come l'utente l'ha scelto (prima che l'app lo aprisse con la password)."""
        chiave = ("protezione", file_path)
        if chiave not in self._info_cache:
            originale = self._nome_originale(file_path)
            try:
                if os.path.exists(originale):
                    info = pdf_engine.info_protezione(originale, self._password_file.get(file_path))
                else:
                    info = pdf_engine.info_protezione(file_path)
            except Exception:
                pdf_engine.logger.exception("Lettura protezioni non riuscita: %s", originale)
                info = {"password_apertura": False, "cifrato": False, "blocchi": []}
            self._info_cache[chiave] = info
        return self._info_cache[chiave]

    def _riga_opzione(self, parent, nome, descr, destra=None):
        """Riga crema con nome, descrizione e un controllo a destra (stile delle opzioni OCR)."""
        riga = ctk.CTkFrame(parent, fg_color=pop.CREMA, corner_radius=14, border_width=2, border_color=pop.INCHIOSTRO)
        riga.pack(fill="x", pady=3)
        testi = ctk.CTkFrame(riga, fg_color="transparent")
        testi.pack(side="left", fill="x", expand=True, padx=(12, 4), pady=8)
        ctk.CTkLabel(testi, text=nome, font=pop.font(13, True),
                     text_color=COLOR_TEXT_TITLE, anchor="w").pack(anchor="w")
        if descr:
            ctk.CTkLabel(testi, text=descr, font=pop.font(11), text_color=COLOR_TEXT_MUTED,
                         anchor="w", justify="left", wraplength=175).pack(anchor="w")
        return riga

    def _opzioni_sblocca(self, parent):
        info = self._protezione_file(self.file_selezionati[0])
        pop.etichetta_sezione(parent, tr("PROTEZIONI TROVATE")).pack(anchor="w", pady=(0, 6))
        righe = [("password", tr("Password di apertura"), info["password_apertura"],
                  tr("L'hai inserita all'apertura del file."))]
        righe += [(chiave, tr(nome), chiave in info["blocchi"], "") for chiave, nome in NOMI_BLOCCHI.items()]
        for chiave, nome, attiva, descr in righe:
            riga = self._riga_opzione(parent, nome, descr if attiva else "")
            if attiva:
                pop.Pillola(riga, tr("DA TOGLIERE"), colore=pop.GIALLO, dim_font=10, altezza=24,
                            padx=10).pack(side="right", padx=(0, 10))
            else:
                ctk.CTkLabel(riga, text=tr("No"), font=pop.font(12, True),
                             text_color=COLOR_TEXT_MUTED).pack(side="right", padx=(0, 14))

        protetto = info["password_apertura"] or info["blocchi"] or info["cifrato"]
        box = ctk.CTkFrame(parent, fg_color=COLOR_INFO_BG if protetto else pop.CREMA, border_color=COLOR_INFO_BORDER,
                           border_width=2, corner_radius=12)
        box.pack(fill="x", pady=(14, 0))
        testo = (tr("Il nuovo PDF si aprirà senza password e senza limiti. Il file originale resta com'è.")
                 if protetto else tr("Questo PDF non ha protezioni: non c'è niente da sbloccare."))
        ctk.CTkLabel(box, text=testo, font=pop.font(12, True), text_color=COLOR_INFO_TEXT,
                     justify="left", wraplength=262).pack(padx=12, pady=12, anchor="w")

    def _opzioni_proteggi(self, parent):
        pop.etichetta_sezione(parent, tr("PASSWORD")).pack(anchor="w", pady=(0, 6))
        stile = dict(show="•", height=38, corner_radius=10, border_width=2, border_color=pop.INCHIOSTRO,
                     font=pop.font(14))
        self.entry_pwd = ctk.CTkEntry(parent, placeholder_text=tr("Scrivi la password"), **stile)
        self.entry_pwd.pack(fill="x", pady=(0, 6))
        self.entry_pwd2 = ctk.CTkEntry(parent, placeholder_text=tr("Ripeti la password"), **stile)
        self.entry_pwd2.pack(fill="x")
        for entry in (self.entry_pwd, self.entry_pwd2):
            entry.bind("<Return>", lambda e: self.avvia_elaborazione())

        self.var_mostra_pwd = tk.BooleanVar(value=False)

        def mostra():
            carattere = "" if self.var_mostra_pwd.get() else "•"
            for entry in (self.entry_pwd, self.entry_pwd2):
                entry.configure(show=carattere)
        ctk.CTkCheckBox(parent, text=tr("Mostra password"), variable=self.var_mostra_pwd, command=mostra,
                        checkbox_width=18, checkbox_height=18, font=pop.font(12, True)).pack(anchor="w", pady=(8, 0))

        pop.etichetta_sezione(parent, tr("LIMITI (FACOLTATIVI)")).pack(anchor="w", pady=(16, 6))
        self.var_blocca_stampa = tk.BooleanVar(value=False)
        self.var_blocca_copia = tk.BooleanVar(value=False)
        for var, nome, descr in (
                (self.var_blocca_stampa, tr("Blocca la stampa"), tr("Il PDF si potrà leggere ma non stampare.")),
                (self.var_blocca_copia, tr("Blocca la copia del testo"), tr("Il testo non si potrà selezionare e copiare."))):
            riga = self._riga_opzione(parent, nome, descr)
            ctk.CTkSwitch(riga, text="", variable=var, onvalue=True, offvalue=False, width=48, switch_width=42, switch_height=22,
                          progress_color=pop.LIME, button_color=pop.INCHIOSTRO, button_hover_color="#333333",
                          fg_color="#E9E4D4", border_width=2, border_color=pop.INCHIOSTRO).pack(side="right", padx=(0, 8))

        box = ctk.CTkFrame(parent, fg_color="#FFF1B8", border_color=pop.INCHIOSTRO, border_width=2, corner_radius=12)
        box.pack(fill="x", pady=(14, 0))
        ctk.CTkLabel(box, text=tr("Conserva la password: se la dimentichi, nessuno potrà più aprire il PDF."),
                     font=pop.font(12, True), text_color=pop.INCHIOSTRO, justify="left",
                     wraplength=262).pack(padx=12, pady=10, anchor="w")
        self.after(200, lambda: self.entry_pwd.winfo_exists() and self.entry_pwd.focus_set())

    def _opzioni_ruota(self, parent):
        lbl_ang = pop.etichetta_sezione(parent, tr("ANGOLO DI ROTAZIONE"))
        lbl_ang.pack(anchor="w", pady=(0, 6))

        self.var_rotate_angle = tk.IntVar(value=90)
        rb_90 = ctk.CTkRadioButton(parent, text=tr("Ruota 90° in senso orario"), variable=self.var_rotate_angle, value=90)
        rb_90.pack(anchor="w", pady=4)

        rb_180 = ctk.CTkRadioButton(parent, text=tr("Capovolgi 180°"), variable=self.var_rotate_angle, value=180)
        rb_180.pack(anchor="w", pady=4)

        rb_270 = ctk.CTkRadioButton(parent, text=tr("Ruota 270° (90° antiorario)"), variable=self.var_rotate_angle, value=270)
        rb_270.pack(anchor="w", pady=4)

        lbl_pag = pop.etichetta_sezione(parent, tr("PAGINE DA RUOTARE"))
        lbl_pag.pack(anchor="w", pady=(16, 6))
        self.entry_rotate_pages = ctk.CTkEntry(parent, placeholder_text=tr("Vuoto = tutte (es: 1, 3, 5-8)"))
        self.entry_rotate_pages.pack(fill="x", pady=(0, 4))

    # =========================================================================
    # 4. AVVIO ELABORAZIONE, SALVATAGGIO & INTERFACCIA DI CARICAMENTO
    # =========================================================================
    def avvia_elaborazione(self):
        """Raccoglie i parametri, richiede la destinazione e avvia l'elaborazione."""
        if self._in_elaborazione or not self.file_selezionati:
            return
        if self.strumento_corrente == "unisci" and len(self.file_selezionati) < 2:
            messagebox.showinfo(tr("Unisci PDF"), tr("Aggiungi almeno un altro PDF da unire."))
            return
        if self.strumento_corrente == "scansiona":
            self._scan_ferma_telefono()      # da qui in poi le pagine non cambiano più
            self._scan_leggi_eventi()
        mancanti = [os.path.basename(self._nome_originale(f)) for f in self.file_selezionati if not os.path.isfile(f)]
        if mancanti:
            messagebox.showwarning(tr("File non trovato"), tr(
                "Questi file non ci sono più: sono stati spostati o eliminati.\n\n") + "\n".join(mancanti[:10]))
            return
        file_input = self._nome_originale(self.file_selezionati[0])
        base_name = os.path.splitext(os.path.basename(file_input))[0]

        # 1. Raccogli TUTTI i parametri della UI prima di distruggere i widget
        params = {}
        try:
            if self.strumento_corrente == "pdf_to_word":
                params["mode"] = self.var_word_mode.get()
                lang_raw = self.cb_word_lang.get()
                params["lang"] = lang_raw.split("(")[-1].replace(")", "").strip()
            elif self.strumento_corrente == "dividi":
                params["mode"] = self.var_split_mode.get()
                if params["mode"] == "range":
                    params["start"] = self.entry_start.get().strip()
                    params["end"] = self.entry_end.get().strip()
                elif params["mode"] == "custom":
                    params["custom_text"] = self.entry_pages_custom.get().strip()
            elif self.strumento_corrente == "comprimi":
                params["level"] = self.var_comp_level.get()
            elif self.strumento_corrente == "ocr":
                params["lingue"] = list(self._ocr_lingue)
                params["rotazione_auto"] = bool(self.var_ocr_ruota.get())
                params["raddrizza"] = bool(self.var_ocr_raddrizza.get())
                params["colore"] = {"Bianco e nero": "bn", "Scala di grigi": "grigi"}.get(
                    self.var_ocr_colore.get(), "originale")
            elif self.strumento_corrente == "scansiona":
                params = self._scan_parametri()
            elif self.strumento_corrente == "traduci":
                params["da"] = self._trad_da
                params["a"] = self._trad_a
                params["layout"] = self.var_trad_layout.get()
                lingua.salva_valore("traduci_da", self._trad_da)
                lingua.salva_valore("traduci_a", self._trad_a)
                lingua.salva_valore("traduci_layout", params["layout"])
            elif self.strumento_corrente == "img_to_pdf":
                params["orient"] = lingua.originale(self.var_img_orient.get())
                formato = lingua.originale(self.var_img_formato.get())
                params["page_size"] = "adatta" if formato.startswith("Adatta") else formato
                margine = lingua.originale(self.var_img_margine.get())
                params["margin"] = 5 if margine.startswith("Piccolo") else (15 if margine.startswith("Grande") else 0)
            elif self.strumento_corrente == "pdf_to_img":
                params["format"] = self.var_img_format.get().lower()
            elif self.strumento_corrente == "pdf_to_excel":
                params["un_foglio_per_pagina"] = self.var_excel_fogli.get() != "unico"
                lingua.salva_valore("excel_fogli", self.var_excel_fogli.get())
            elif self.strumento_corrente in ("word_to_pdf", "ppt_to_pdf", "excel_to_pdf"):
                if pdf_office.motore_per(self.file_selezionati[0])[0] is None:
                    messagebox.showinfo(tr(STRUMENTI[self.strumento_corrente]["nome"]), tr(
                        "Per i file {estensione} serve Microsoft Office o LibreOffice (gratuito) installato sul "
                        "computer. In alternativa salva il file in un formato recente (.docx, .pptx o .xlsx).",
                        estensione=os.path.splitext(self.file_selezionati[0])[1].lower()))
                    return
            elif self.strumento_corrente == "ruota":
                params["angle"] = self.var_rotate_angle.get()
                params["pages"] = self.entry_rotate_pages.get().strip()
            elif self.strumento_corrente in ("modifica", "firma"):
                params["elementi"] = list(self._editor_elementi)
            elif self.strumento_corrente == "sblocca":
                params["protezione"] = self._protezione_file(self.file_selezionati[0])
            elif self.strumento_corrente == "proteggi":
                password = self.entry_pwd.get()
                if not password:
                    messagebox.showinfo(tr("Proteggi PDF"), tr("Scrivi una password."))
                    self.entry_pwd.focus_set()
                    return
                if len(password) > pdf_engine.MAX_PASSWORD:
                    messagebox.showinfo(tr("Proteggi PDF"), tr("La password può avere al massimo 40 caratteri."))
                    self.entry_pwd.focus_set()
                    return
                if password != self.entry_pwd2.get():
                    messagebox.showinfo(tr("Proteggi PDF"), tr("Le due password non coincidono. Riscrivile."))
                    self.entry_pwd2.focus_set()
                    return
                params["password"] = password
                params["blocca_stampa"] = bool(self.var_blocca_stampa.get())
                params["blocca_copia"] = bool(self.var_blocca_copia.get())
            elif self.strumento_corrente == "organizza":
                if not self._org_pagine:
                    messagebox.showinfo(tr("Organizza PDF"), tr("Non è rimasta nessuna pagina: aggiungi un file o ripristina."))
                    return
                if all(p.get("bianca") for p in self._org_pagine):
                    messagebox.showinfo(tr("Organizza PDF"), tr("Il documento conterrebbe solo pagine bianche."))
                    return
                params["pagine"] = [dict(p) for p in self._org_pagine]
        except Exception as e:
            messagebox.showerror(tr("Errore parametri"), tr("Verifica i valori inseriti:") + f"\n{e}")
            return

        opzioni_ui = (self.strumento_corrente, self._leggi_opzioni_ui())

        # 2. Determina nome e percorso di destinazione
        if self.strumento_corrente == "pdf_to_word":
            output_path = filedialog.asksaveasfilename(
                title=tr("Salva file Word modificabile"),
                initialfile=f"{base_name}.docx",
                defaultextension=".docx",
                filetypes=[(tr("Documento Word"), "*.docx")]
            )
        elif self.strumento_corrente == "unisci":
            output_path = filedialog.asksaveasfilename(
                title=tr("Salva file PDF unito"),
                initialfile=tr("documento_unito") + ".pdf",
                defaultextension=".pdf",
                filetypes=[(tr("File PDF"), "*.pdf")]
            )
        elif self.strumento_corrente == "dividi":
            if params.get("mode") == "all":
                output_path = filedialog.askdirectory(title=tr("Seleziona cartella dove salvare le pagine"))
            else:
                output_path = filedialog.asksaveasfilename(
                    title=tr("Salva PDF estratto"),
                    initialfile=f"{base_name}_{tr('estratto')}.pdf",
                    defaultextension=".pdf",
                    filetypes=[(tr("File PDF"), "*.pdf")]
                )
        elif self.strumento_corrente == "comprimi":
            output_path = filedialog.asksaveasfilename(
                title=tr("Salva PDF compresso"),
                initialfile=f"{base_name}_{tr('compresso')}.pdf",
                defaultextension=".pdf",
                filetypes=[(tr("File PDF"), "*.pdf")]
            )
        elif self.strumento_corrente == "ocr":
            output_path = filedialog.asksaveasfilename(
                title=tr("Salva PDF ricercabile"),
                initialfile=f"{base_name}_ocr.pdf",
                defaultextension=".pdf",
                filetypes=[(tr("File PDF"), "*.pdf")]
            )
        elif self.strumento_corrente == "scansiona":
            output_path = filedialog.asksaveasfilename(
                title=tr("Salva PDF"),
                initialfile=self._scan_nome_file(),
                defaultextension=".pdf",
                filetypes=[(tr("File PDF"), "*.pdf")]
            )
        elif self.strumento_corrente == "traduci":
            suffisso = params["a"].lower().replace("-", "_")
            output_path = filedialog.asksaveasfilename(
                title=tr("Salva PDF tradotto"),
                initialfile=f"{base_name}_{suffisso}.pdf",
                defaultextension=".pdf",
                filetypes=[(tr("File PDF"), "*.pdf")]
            )
        elif self.strumento_corrente == "img_to_pdf":
            output_path = filedialog.asksaveasfilename(
                title=tr("Salva PDF"),
                initialfile=tr("immagini_unite") + ".pdf",
                defaultextension=".pdf",
                filetypes=[(tr("File PDF"), "*.pdf")]
            )
        elif self.strumento_corrente == "pdf_to_img":
            output_path = filedialog.askdirectory(title=tr("Seleziona cartella dove salvare le immagini estratte"))
        elif self.strumento_corrente == "pdf_to_ppt":
            output_path = filedialog.asksaveasfilename(
                title=tr("Salva presentazione PowerPoint"),
                initialfile=f"{base_name}.pptx",
                defaultextension=".pptx",
                filetypes=[(tr("Presentazione PowerPoint"), "*.pptx")]
            )
        elif self.strumento_corrente == "pdf_to_excel":
            output_path = filedialog.asksaveasfilename(
                title=tr("Salva foglio Excel"),
                initialfile=f"{base_name}.xlsx",
                defaultextension=".xlsx",
                filetypes=[(tr("Foglio Excel"), "*.xlsx")]
            )
        elif self.strumento_corrente in ("word_to_pdf", "ppt_to_pdf", "excel_to_pdf"):
            output_path = filedialog.asksaveasfilename(
                title=tr("Salva PDF"),
                initialfile=f"{base_name}.pdf",
                defaultextension=".pdf",
                filetypes=[(tr("File PDF"), "*.pdf")]
            )
        elif self.strumento_corrente == "ruota":
            output_path = filedialog.asksaveasfilename(
                title=tr("Salva PDF ruotato"),
                initialfile=f"{base_name}_{tr('ruotato')}.pdf",
                defaultextension=".pdf",
                filetypes=[(tr("File PDF"), "*.pdf")]
            )
        elif self.strumento_corrente == "organizza":
            output_path = filedialog.asksaveasfilename(
                title=tr("Salva PDF organizzato"),
                initialfile=f"{base_name}_{tr('organizzato')}.pdf",
                defaultextension=".pdf",
                filetypes=[(tr("File PDF"), "*.pdf")]
            )
        elif self.strumento_corrente == "modifica":
            output_path = filedialog.asksaveasfilename(
                title=tr("Salva PDF modificato"),
                initialfile=f"{base_name}_{tr('modificato')}.pdf",
                defaultextension=".pdf",
                filetypes=[(tr("File PDF"), "*.pdf")]
            )
        elif self.strumento_corrente == "firma":
            output_path = filedialog.asksaveasfilename(
                title=tr("Salva PDF firmato"),
                initialfile=f"{base_name}_{tr('firmato')}.pdf",
                defaultextension=".pdf",
                filetypes=[(tr("File PDF"), "*.pdf")]
            )
        elif self.strumento_corrente == "sblocca":
            output_path = filedialog.asksaveasfilename(
                title=tr("Salva PDF sbloccato"),
                initialfile=f"{base_name}_{tr('sbloccato')}.pdf",
                defaultextension=".pdf",
                filetypes=[(tr("File PDF"), "*.pdf")]
            )
        elif self.strumento_corrente == "proteggi":
            output_path = filedialog.asksaveasfilename(
                title=tr("Salva PDF protetto"),
                initialfile=f"{base_name}_{tr('protetto')}.pdf",
                defaultextension=".pdf",
                filetypes=[(tr("File PDF"), "*.pdf")]
            )
        else:
            output_path = None

        if not output_path:
            return
        if os.path.isdir(output_path):
            estensione = "pdf" if self.strumento_corrente == "dividi" else params["format"]
            try:
                presenti = pdf_engine.file_gia_presenti(self.file_selezionati[0], output_path, estensione)
            except Exception:
                presenti = []          # il PDF non si apre: lo dirà l'elaborazione
            if presenti and not messagebox.askyesno(tr(STRUMENTI[self.strumento_corrente]["nome"]), (
                    tr("Nella cartella c'è già '{nome}'. Vuoi sostituirlo?", nome=presenti[0]) if len(presenti) == 1 else
                    tr("Nella cartella ci sono già {n} file con lo stesso nome, per esempio '{nome}'. Vuoi sostituirli?",
                       n=len(presenti), nome=presenti[0])), icon="warning", parent=self):
                return

        # 3. Mostra la Schermata di Caricamento (Interfaccia di Elaborazione)
        self._in_elaborazione = True
        self._opzioni_ui = opzioni_ui
        self._annulla_evento.clear()
        self._output_esisteva = os.path.exists(output_path)
        self.mostra_schermata_caricamento()

        # 4. Avvia il worker in un thread separato. Il thread non tocca mai l'interfaccia:
        #    comunica solo tramite la coda, che il thread principale legge ogni 100 ms.
        self._worker = threading.Thread(
            target=self._worker_elaborazione,
            args=(self.strumento_corrente, list(self.file_selezionati), output_path, params),
            daemon=True
        )
        self._worker.start()
        self.after(100, self._leggi_coda_eventi)

    # =========================================================================
    # SCHERMATA INTERFACCIA DI CARICAMENTO (Stile iLovePDF Loading)
    # =========================================================================
    def mostra_schermata_caricamento(self):
        self.pulisci_schermo()
        self._schermata = "caricamento"

        cornice = pop.Cornice(self.main_container, raggio=24, ombra=8, margine=10, larghezza=560, altezza=350)
        cornice.place(relx=0.5, rely=0.5, anchor="center")
        center_card = cornice.interno

        # Icona
        img = pop.tessera_icona("clock", pop.GIALLO, lato=64, raggio=18, ombra=4)
        self._icone_cache.append(img)
        lbl_anim = ctk.CTkLabel(center_card, image=img, text="")
        lbl_anim.pack(pady=(26, 12))

        # Titolo operazione
        lbl_titolo = ctk.CTkLabel(
            center_card,
            text=tr("Elaborazione in corso..."),
            font=pop.font_titolo(24),
            text_color=pop.INCHIOSTRO
        )
        lbl_titolo.pack(pady=(0, 6))

        # Testo di stato dinamico
        self.lbl_stato_progresso = ctk.CTkLabel(
            center_card,
            text=tr("Preparazione del documento..."),
            font=pop.font(13, True),
            text_color=pop.GRIGIO
        )
        self.lbl_stato_progresso.pack(pady=(0, 16))

        # Barra di avanzamento
        self.progress_bar = ctk.CTkProgressBar(
            center_card,
            width=420,
            height=20,
            progress_color=pop.LIME,
            fg_color=pop.CARTA,
            border_width=2,
            border_color=pop.INCHIOSTRO,
            corner_radius=10
        )
        self.progress_bar.pack(pady=5)
        self.progress_bar.set(0.1)

        # Percentuale
        self.lbl_percentuale = ctk.CTkLabel(
            center_card,
            text="10%",
            font=pop.font(15, True),
            text_color=pop.INCHIOSTRO
        )
        self.lbl_percentuale.pack(pady=(4, 0))

        self.btn_annulla = pop.Pulsante(center_card, testo=tr("Annulla"), comando=self.annulla_elaborazione,
                                        colore=pop.CARTA, altezza=36, larghezza=140, dim_font=13, ombra=3,
                                        raggio=10)
        self.btn_annulla.pack(pady=(10, 0))

    def _callback_progresso(self, percentuale, messaggio):
        """Chiamato dal thread di lavoro: niente interfaccia qui, solo la coda.
        Se l'utente ha premuto Annulla, interrompe l'elaborazione."""
        if self._annulla_evento.is_set():
            raise pdf_engine.OperazioneAnnullata()
        self._coda_eventi.put(("progresso", percentuale, messaggio))

    def _aggiorna_progresso_ui(self, percentuale, messaggio):
        try:
            self.progress_bar.set(max(0.0, min(1.0, percentuale)))
            self.lbl_percentuale.configure(text=f"{int(percentuale * 100)}%")
            self.lbl_stato_progresso.configure(text=messaggio)
        except Exception:
            pass

    def _leggi_coda_eventi(self):
        """Gira nel thread principale: applica all'interfaccia ciò che il worker ha messo in coda."""
        try:
            while True:
                evento = self._coda_eventi.get_nowait()
                tipo = evento[0]
                if tipo == "progresso":
                    self._aggiorna_progresso_ui(evento[1], evento[2])
                elif tipo == "fatto":
                    self._in_elaborazione = False
                    if self.strumento_corrente in ("modifica", "firma"):
                        self._editor_file, self._editor_elementi = None, []
                    elif self.strumento_corrente == "scansiona":
                        self._scan_azzera()
                    self.risultato_output, self.messaggio_risultato = evento[1], evento[2]
                    self.after(200, self.mostra_schermata_successo)
                    return
                elif tipo == "annullato":
                    self._in_elaborazione = False
                    self._rimuovi_output_parziale(evento[1])
                    self._opzioni_da_ripristinare = getattr(self, "_opzioni_ui", None)
                    self.mostra_schermata_workspace()
                    return
                elif tipo == "errore":
                    self._in_elaborazione = False
                    self._rimuovi_output_parziale(evento[1])
                    self._opzioni_da_ripristinare = getattr(self, "_opzioni_ui", None)
                    self._gestisci_errore(evento[2])
                    return
        except queue.Empty:
            pass
        self.after(100, self._leggi_coda_eventi)

    def annulla_elaborazione(self):
        if self._in_elaborazione:
            self._annulla_evento.set()
            try:
                self.btn_annulla.configure(state="disabled", text=tr("Annullamento..."))
                self.lbl_stato_progresso.configure(text=tr("Annullamento in corso..."))
            except Exception:
                pass

    def _rimuovi_output_parziale(self, output_path):
        """Dopo un errore o un annullamento elimina il file incompleto (mai un file che esisteva già)."""
        try:
            if output_path and os.path.isfile(output_path) and not self._output_esisteva:
                os.remove(output_path)
        except Exception:
            pdf_engine.logger.warning("Impossibile eliminare il file parziale %s", output_path)

    # =========================================================================
    # THREAD WORKER DI ELABORAZIONE (non tocca mai l'interfaccia)
    # =========================================================================
    def _worker_elaborazione(self, tool, files, output_path, params):
        cb = self._callback_progresso
        messaggio = ""
        try:
            pdf_engine.logger.info("Avvio %s su %d file -> %s", tool, len(files), output_path)

            if tool == "pdf_to_word":
                pdf_engine.convert_pdf_to_word(files[0], output_path, mode=params.get("mode", "auto"),
                                               lang=params.get("lang", "ita"), progress_callback=cb)

            elif tool == "unisci":
                pdf_engine.merge_pdfs(files, output_path, progress_callback=cb)

            elif tool == "dividi":
                mode = params.get("mode", "range")
                if mode == "range":
                    data = (params.get("start", ""), params.get("end", ""))
                elif mode == "custom":
                    data = params.get("custom_text", "")
                else:
                    data = None
                pdf_engine.split_pdf(files[0], mode, data, output_path, progress_callback=cb)

            elif tool == "comprimi":
                esito = pdf_engine.compress_pdf(files[0], output_path, level=params.get("level", "recommended"),
                                                progress_callback=cb)
                if esito["prima"] - esito["dopo"] >= esito["prima"] * 0.01:
                    messaggio = tr("Da {prima} a {dopo}", prima=_dimensione_leggibile(esito['prima']),
                                  dopo=_dimensione_leggibile(esito['dopo'])) + f" (-{esito['risparmio_percento']:.0f}%)"
                else:
                    messaggio = tr("Il file era già ottimizzato: non è stato possibile ridurlo ulteriormente.")

            elif tool == "ocr":
                esito = pdf_engine.ocr_pdf(files[0], output_path, lingue=params.get("lingue", ["ita"]),
                                           rotazione_auto=params.get("rotazione_auto", True),
                                           raddrizza=params.get("raddrizza", True),
                                           colore=params.get("colore", "originale"), progress_callback=cb)
                messaggio = _riepilogo_ocr(esito)

            elif tool == "scansiona":
                esito = pdf_scansiona.crea_pdf(params["pagine"], output_path, ritaglio=params["ritaglio"],
                                               raddrizza=params["raddrizza"], colore=params["colore"],
                                               lingue_ocr=params["lingue_ocr"], progress_callback=cb)
                messaggio = _riepilogo_scansiona(esito)

            elif tool == "traduci":
                esito = pdf_traduci.translate_pdf(files[0], output_path, da=params.get("da", "auto"),
                                                  a=params.get("a", "it"), layout=params.get("layout", "mantieni"),
                                                  progress_callback=cb)
                messaggio = _riepilogo_traduci(esito)

            elif tool == "img_to_pdf":
                ori = params.get("orient", "auto")
                ori_code = "portrait" if "portrait" in ori else ("landscape" if "landscape" in ori else "auto")
                pdf_engine.images_to_pdf(files, output_path, orientation=ori_code,
                                         margin=params.get("margin", 0), page_size=params.get("page_size", "A4"),
                                         progress_callback=cb)

            elif tool == "pdf_to_ppt":
                esito = pdf_office.pdf_to_pptx(files[0], output_path, progress_callback=cb)
                messaggio = (tr("1 diapositiva creata.") if esito["pagine"] == 1
                             else tr("{n} diapositive create.", n=esito["pagine"]))
                if esito["caselle"]:
                    messaggio += " " + tr("Il testo si può modificare in PowerPoint.")

            elif tool == "pdf_to_excel":
                esito = pdf_office.pdf_to_excel(files[0], output_path,
                                                un_foglio_per_pagina=params.get("un_foglio_per_pagina", True),
                                                progress_callback=cb)
                messaggio = tr("Celle compilate: {n}.", n=esito["celle"])
                if esito.get("ocr"):
                    messaggio += "\n" + tr("Pagine scansionate lette con l'OCR: {n}.", n=esito["ocr"])

            elif tool in ("word_to_pdf", "ppt_to_pdf", "excel_to_pdf"):
                esito = pdf_office.office_to_pdf(files[0], output_path, progress_callback=cb)
                messaggio = _riepilogo_office_in_pdf(esito)

            elif tool == "pdf_to_img":
                pdf_engine.pdf_to_images(files[0], output_path, img_format=params.get("format", "png"),
                                         progress_callback=cb)

            elif tool in ("modifica", "firma"):
                pdf_engine.apply_edits(files[0], output_path, params.get("elementi", []), progress_callback=cb)

            elif tool == "sblocca":
                pdf_engine.unlock_pdf(files[0], output_path, progress_callback=cb)
                messaggio = _riepilogo_sblocca(params.get("protezione") or pdf_engine.info_protezione(files[0]))

            elif tool == "proteggi":
                pdf_engine.protect_pdf(files[0], output_path, params["password"],
                                       blocca_stampa=params.get("blocca_stampa", False),
                                       blocca_copia=params.get("blocca_copia", False), progress_callback=cb)
                messaggio = tr("Per aprirlo servirà la password che hai scelto.")
                bloccati = [tr(n) for k, n in (("blocca_stampa", "la stampa"), ("blocca_copia", "la copia del testo"))
                            if params.get(k)]
                if bloccati:
                    messaggio += "\n" + tr("Bloccati anche: {elenco}.", elenco=", ".join(bloccati))

            elif tool == "organizza":
                pdf_engine.organize_pdf(params.get("pagine", []), output_path, progress_callback=cb)

            elif tool == "ruota":
                pdf_engine.rotate_pdf(files[0], output_path, angle=params.get("angle", 90),
                                      pages=params.get("pages") or None, progress_callback=cb)

            pdf_engine.logger.info("Completato %s", tool)
            self._coda_eventi.put(("fatto", output_path, messaggio))

        except pdf_engine.OperazioneAnnullata:
            pdf_engine.logger.info("Annullato dall'utente: %s", tool)
            self._coda_eventi.put(("annullato", output_path))
        except pdf_engine.PdfSuiteError as e:
            pdf_engine.logger.warning("Errore %s: %s", tool, e)
            self._coda_eventi.put(("errore", output_path, str(e)))
        except PermissionError as e:
            pdf_engine.logger.exception("Permesso negato durante %s", tool)
            self._coda_eventi.put(("errore", output_path,
                                   tr("Impossibile scrivere il file: forse è aperto in un altro programma "
                                      "(Word, Acrobat...). Chiudilo e riprova.") + f"\n\n{e.filename or ''}"))
        except Exception as e:
            pdf_engine.logger.exception("Errore imprevisto durante %s", tool)
            self._coda_eventi.put(("errore", output_path,
                                   tr("Si è verificato un errore imprevisto:") + f"\n{e}\n\n"
                                   + tr("I dettagli sono nel file di log:") + f"\n{pdf_engine.LOG_PATH}"))

    def _gestisci_errore(self, errore):
        messagebox.showerror(tr("Errore durante l'elaborazione"), errore)
        self.mostra_schermata_workspace()

    def _errore_interfaccia(self, exc, val, tb):
        """Errori non gestiti dell'interfaccia: finiscono nel log invece di sparire."""
        pdf_engine.logger.error("Errore interfaccia", exc_info=(exc, val, tb))
        messagebox.showerror(tr("Errore"), tr("Si è verificato un errore imprevisto:") + f"\n{val}\n\n"
                                       + tr("Dettagli nel log:") + f"\n{pdf_engine.LOG_PATH}")

    def _alla_chiusura(self):
        """Chiusura finestra: chiede conferma se c'è un'elaborazione in corso o ci sono modifiche
        non salvate nell'editor, e pulisce i file temporanei."""
        if not self._in_elaborazione and not self._conferma_uscita_editor(chiusura=True):
            return
        if self._in_elaborazione:
            if not messagebox.askyesno(tr("Elaborazione in corso"),
                                       tr("C'è un'elaborazione in corso. Vuoi interromperla e chiudere?")):
                return
            self._annulla_evento.set()
            worker = getattr(self, "_worker", None)
            if worker is not None:
                worker.join(timeout=5)
            # Il worker non può più consegnare: togli subito il file incompleto
            try:
                evento = None
                while True:
                    evento = self._coda_eventi.get_nowait()
                    if evento[0] in ("annullato", "errore"):
                        self._rimuovi_output_parziale(evento[1])
            except queue.Empty:
                pass
        self._scan_azzera()
        if self._archivio_firme is not None:
            self._archivio_firme.chiudi()
        for cartella in self._cartelle_temporanee:
            shutil.rmtree(cartella, ignore_errors=True)
        self.destroy()

    # =========================================================================
    # 5. SCHERMATA DI SUCCESSO & DOWNLOAD (Stile iLovePDF)
    # =========================================================================
    def mostra_schermata_successo(self):
        self.pulisci_schermo()
        self._schermata = "successo"

        cornice = pop.Cornice(self.main_container, raggio=24, ombra=8, margine=10, larghezza=640, altezza=500)
        cornice.place(relx=0.5, rely=0.5, anchor="center")
        center_card = cornice.interno

        # Spunta grande
        img = pop.tessera_icona("check", pop.LIME, lato=70, raggio=35, ombra=4)
        self._icone_cache.append(img)
        lbl_check = ctk.CTkLabel(center_card, image=img, text="")
        lbl_check.pack(pady=(24, 10))

        lbl_titolo = ctk.CTkLabel(
            center_card,
            text=tr(STRUMENTI.get(self.strumento_corrente, {}).get("titolo_successo", "Documento elaborato con successo!")),
            font=pop.font_titolo(24),
            text_color=pop.INCHIOSTRO,
            wraplength=560
        )
        lbl_titolo.pack(pady=(0, 6))

        # Percorso del file salvato
        percorso_display = self.risultato_output if len(self.risultato_output) <= 55 else "..." + self.risultato_output[-52:]
        lbl_percorso = ctk.CTkLabel(
            center_card,
            text=tr("Salvato in: {percorso}", percorso=percorso_display),
            font=pop.font(12),
            text_color=pop.GRIGIO
        )
        lbl_percorso.pack(pady=(0, 8 if self.messaggio_risultato else 20))

        if self.messaggio_risultato:
            box = ctk.CTkFrame(center_card, fg_color="#E4FBD0", corner_radius=12, border_width=2,
                               border_color=pop.INCHIOSTRO)
            box.pack(pady=(0, 14), padx=30)
            lbl_extra = ctk.CTkLabel(
                box,
                text=self.messaggio_risultato,
                font=pop.font(13, True),
                text_color=pop.INCHIOSTRO,
                wraplength=520
            )
            lbl_extra.pack(padx=14, pady=8)

        # Pulsante principale: "Apri documento" (o la cartella, se i file creati sono più di uno)
        cartella = os.path.isdir(self.risultato_output)
        btn_apri_file = pop.Pulsante(center_card, testo=tr("Apri cartella  →") if cartella else tr("Apri Documento  →"),
                                     comando=self.apri_file_risultato,
                                     colore=pop.LIME, altezza=54, larghezza=330, dim_font=17, ombra=5, raggio=14)
        btn_apri_file.pack(pady=6)

        # Pulsante secondario: "Mostra nella cartella"
        btn_apri_cartella = pop.Pulsante(center_card, testo=tr("Mostra nella cartella"), comando=self.apri_cartella_risultato,
                                         colore=pop.GIALLO, altezza=44, larghezza=330, dim_font=14, ombra=4,
                                         raggio=12, icona="folder")
        if not cartella:
            btn_apri_cartella.pack(pady=6)

        # Torna al menu principale
        btn_home = ctk.CTkButton(
            center_card,
            text=tr("←  Elabora un altro documento"),
            font=pop.font(13, True),
            fg_color="transparent",
            hover_color=pop.SFONDO,
            text_color=pop.INCHIOSTRO,
            border_width=0,
            command=self.mostra_dashboard
        )
        btn_home.pack(pady=(10, 0))

    def apri_file_risultato(self):
        """Apre il file salvato con il programma predefinito (Word, Acrobat, Anteprima...)."""
        if self.risultato_output and os.path.exists(self.risultato_output):
            try:
                if sys.platform == "win32":
                    os.startfile(self.risultato_output)
                elif sys.platform == "darwin":
                    subprocess.Popen(["open", self.risultato_output])
                else:
                    subprocess.Popen(["xdg-open", self.risultato_output])
            except Exception as e:
                messagebox.showerror(tr("Errore"), tr("Impossibile aprire il file:") + f" {e}")

    def apri_cartella_risultato(self):
        """Apre la cartella (Esplora File o Finder) evidenziando il file creato."""
        if self.risultato_output and os.path.exists(self.risultato_output):
            percorso = os.path.abspath(self.risultato_output)
            try:
                if sys.platform == "win32":
                    if os.path.isdir(percorso):
                        os.startfile(percorso)
                    else:
                        subprocess.Popen(f'explorer /select,"{percorso}"')
                elif sys.platform == "darwin":
                    subprocess.Popen(["open", percorso] if os.path.isdir(percorso) else ["open", "-R", percorso])
                else:
                    subprocess.Popen(["xdg-open", percorso if os.path.isdir(percorso) else os.path.dirname(percorso)])
            except Exception as e:
                messagebox.showerror(tr("Errore"), tr("Impossibile aprire la cartella:") + f" {e}")

if __name__ == "__main__":
    pdf_engine.setup_logging()
    try:
        tolte = pdf_engine.pulisci_temporanei_orfani()
        if tolte:
            pdf_engine.logger.info("Tolte %d cartelle temporanee rimaste da avvii precedenti", tolte)
    except Exception:
        pdf_engine.logger.warning("Pulizia dei file temporanei non riuscita", exc_info=True)
    lingua.inizializza()
    pdf_engine.logger.info("Avvio %s (lingua %s)", NOME_APP, lingua.LINGUA)
    app = PDFSuiteApp()
    app.mainloop()
