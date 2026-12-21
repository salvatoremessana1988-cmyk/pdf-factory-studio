# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
"""
Editor "Modifica PDF".

Due modalità:
  - Aggiungi:        testo, immagini, disegno a mano libera, evidenziatore, forme, riquadri bianchi
  - Modifica testo:  si clicca su una scritta del PDF e la si riscrive al suo posto

Gli elementi sono dizionari con coordinate in punti PDF (1/72 di pollice) riferite alla pagina
come la si vede; il salvataggio è fatto da pdf_engine.apply_edits. Per il testo l'anteprima usa
le stesse misure del motore (pdf_engine.righe_testo / metriche_testo), così ciò che si vede è ciò
che viene salvato.
"""
import copy
import itertools
import math
import os
import threading
import tkinter as tk
from tkinter import colorchooser, filedialog, font as tkfont, messagebox

import customtkinter as ctk
import pymupdf
from PIL import Image, ImageDraw, ImageOps, ImageTk

import pdf_engine
import pop_stile as pop
from lingua import tr

# Colori dello stile "Pop" (v6)
COLOR_PRIMARY = pop.INCHIOSTRO
COLOR_PRIMARY_HOVER = "#333333"
COLOR_BG = pop.SFONDO           # sfondo dell'area della pagina
COLOR_CARD_BG = pop.CARTA
COLOR_BORDER = pop.INCHIOSTRO
COLOR_TEXT_TITLE = pop.INCHIOSTRO
COLOR_TEXT_MUTED = pop.GRIGIO
COLOR_SELEZIONE = "#7B4DFF"     # viola acceso per selezione e maniglie
COLOR_BARRA_SCURA = pop.INCHIOSTRO
COLOR_HOVER = pop.CREMA
COLOR_ATTIVO = pop.LIME

MARGINE = 28                    # spazio in pixel attorno alla pagina
SPAZIO_SOTTO = 90               # spazio sotto la pagina, per la barra scura
PX_PER_PT = 96.0 / 72.0         # zoom 100% = dimensione reale a 96 DPI
LATO_MANIGLIA = 8
FASCIA_BORDO = 8                # pixel attorno al testo in scrittura da cui lo si trascina

SUGGERIMENTI = {
    "seleziona": "Clicca un elemento per selezionarlo. Trascinalo per spostarlo, usa i quadratini viola per "
                 "ridimensionarlo. Clicca di nuovo su un testo selezionato per riscriverlo.",
    "testo": "Clicca sulla pagina per scrivere, oppure trascina per disegnare il riquadro del testo.",
    "rettangolo": "Trascina sulla pagina per disegnare un rettangolo.",
    "ellisse": "Trascina sulla pagina per disegnare un cerchio o un'ellisse.",
    "linea": "Trascina sulla pagina per disegnare una linea.",
    "freccia": "Trascina sulla pagina per disegnare una freccia.",
    "disegno": "Tieni premuto il mouse e disegna a mano libera.",
    "evidenzia": "Passa sopra il testo tenendo premuto per evidenziarlo.",
    "cancella": "Trascina per coprire una zona con un riquadro bianco.",
    "modifica_testo": "Clicca su una scritta del PDF per cambiarla. I riquadri lilla sono il testo modificabile.",
}
FORME = [("rettangolo", "▭   Rettangolo"), ("ellisse", "◯   Cerchio / ellisse"), ("linea", "╱   Linea"),
         ("freccia", "➜   Freccia"), ("cancella", "⬜   Copri con bianco")]
MATITE = [("disegno", "✎   Matita"), ("evidenzia", "▌   Evidenziatore")]
NOMI_TIPO = {"testo": "Testo", "sostituisci": "Testo modificato", "immagine": "Immagine",
             "rettangolo": "Rettangolo", "ellisse": "Cerchio", "linea": "Linea", "freccia": "Freccia",
             "disegno": "Disegno", "evidenzia": "Evidenziatore", "cancella": "Riquadro bianco"}
ICONE_TIPO = {"testo": "A", "sostituisci": "A", "immagine": "🖼", "rettangolo": "▭", "ellisse": "◯",
              "linea": "╱", "freccia": "➜", "disegno": "✎", "evidenzia": "▌", "cancella": "⬜"}

FONT_BASE = ["Arial", "Times New Roman", "Courier New"]
TAVOLOZZA = [
    [None, "#FFFFFF", "#000000", "#374151", "#9CA3AF", "#E5E7EB"],
    ["#E5322D", "#EC4899", "#9333EA", "#2563EB", "#06B6D4", "#16A34A"],
    ["#FACC15", "#F97316", "#92400E", "#FFFF00", "#84CC16", "#0EA5E9"],
]
TIPI_TESTO = ("testo", "sostituisci")
TIPI_PUNTI = ("linea", "freccia", "disegno", "evidenzia")


def _nome_visibile(font):
    """Accetta anche i vecchi nomi interni ("Helvetica"...) e restituisce il nome mostrato."""
    return pdf_engine.NOMI_FONT_BASE.get(font, font or "Arial")


def _mescola_con_bianco(colore, opacita):
    """Tk non ha la trasparenza: per l'anteprima di un testo semitrasparente si schiarisce il colore."""
    if opacita >= 0.99 or not colore:
        return colore
    h = colore.lstrip("#")
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    return "#%02X%02X%02X" % tuple(int(v * opacita + 255 * (1 - opacita)) for v in (r, g, b))


class Suggerimento:
    """Piccolo fumetto che compare sotto un pulsante quando ci si passa sopra."""

    def __init__(self, widget, testo):
        self.widget, self.testo, self.finestra, self._timer = widget, testo, None, None
        widget.bind("<Enter>", self._programma, add="+")
        widget.bind("<Leave>", self._nascondi, add="+")
        widget.bind("<ButtonPress>", self._nascondi, add="+")

    def _programma(self, _=None):
        self._timer = self.widget.after(450, self._mostra)

    def _mostra(self):
        self._timer = None
        if self.finestra or not self.widget.winfo_ismapped():
            return
        x = self.widget.winfo_rootx() + self.widget.winfo_width() // 2
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
        self.finestra = tw = tk.Toplevel(self.widget)
        tw.overrideredirect(True)
        tk.Label(tw, text=self.testo, bg=pop.INCHIOSTRO, fg="#FFFFFF", font=(pop.FONT_TESTO, 9), padx=8, pady=4).pack()
        tw.update_idletasks()
        tw.geometry(f"+{x - tw.winfo_width() // 2}+{y}")

    def _nascondi(self, _=None):
        if self._timer:
            self.widget.after_cancel(self._timer)
            self._timer = None
        if self.finestra:
            self.finestra.destroy()
            self.finestra = None


class TavolozzaColori(tk.Toplevel):
    """Riquadro con la griglia dei colori, che si apre sotto un pulsante."""

    def __init__(self, master, widget, attuale, con_trasparente, al_colore):
        super().__init__(master)
        self.overrideredirect(True)
        self.configure(bg=pop.INCHIOSTRO)
        self.al_colore = al_colore
        corpo = tk.Frame(self, bg="#FFFFFF", padx=10, pady=10)
        corpo.pack(padx=1, pady=1)
        for r, riga in enumerate(TAVOLOZZA):
            for c, colore in enumerate(riga):
                cv = tk.Canvas(corpo, width=28, height=28, bg="#FFFFFF", highlightthickness=0, cursor="hand2")
                cv.grid(row=r, column=c, padx=4, pady=4)
                selezionato = (colore or None) == (attuale or None)
                if colore is None:
                    if not con_trasparente:
                        cv.configure(cursor="arrow")
                        continue
                    for i in range(4):
                        for j in range(4):
                            cv.create_rectangle(4 + i * 5, 4 + j * 5, 9 + i * 5, 9 + j * 5, outline="",
                                                fill="#D1D5DB" if (i + j) % 2 else "#FFFFFF")
                    cv.create_rectangle(4, 4, 24, 24, outline="#D1D5DB")
                else:
                    cv.create_rectangle(4, 4, 24, 24, fill=colore,
                                        outline="#D1D5DB" if colore.upper() == "#FFFFFF" else colore)
                bordo = cv.create_rectangle(1, 1, 27, 27, outline=COLOR_SELEZIONE if selezionato else "", width=2)
                cv.bind("<Enter>", lambda e, cv=cv, b=bordo: cv.itemconfigure(b, outline=COLOR_SELEZIONE))
                cv.bind("<Leave>", lambda e, cv=cv, b=bordo, s=selezionato:
                        cv.itemconfigure(b, outline=COLOR_SELEZIONE if s else ""))
                cv.bind("<ButtonRelease-1>", lambda e, col=colore: self._scegli(col))
        altro = tk.Label(corpo, text=tr("Altro colore…"), bg="#FFFFFF", fg=pop.INCHIOSTRO, cursor="hand2",
                         font=(pop.FONT_TESTO, 9, "underline"))
        altro.grid(row=len(TAVOLOZZA), column=0, columnspan=6, sticky="w", padx=4, pady=(6, 0))
        altro.bind("<ButtonRelease-1>", lambda e: self._altro(attuale))

        self.update_idletasks()
        self.geometry(f"+{widget.winfo_rootx()}+{widget.winfo_rooty() + widget.winfo_height() + 4}")
        self.bind("<Escape>", lambda e: self.chiudi())
        self.bind("<ButtonPress-1>", self._clic, add="+")
        self.after(10, self._prendi)

    def _prendi(self):
        try:
            self.grab_set()
            self.focus_set()
        except tk.TclError:
            pass

    def _clic(self, event):
        x, y = event.x_root, event.y_root
        if not (self.winfo_rootx() <= x <= self.winfo_rootx() + self.winfo_width() and
                self.winfo_rooty() <= y <= self.winfo_rooty() + self.winfo_height()):
            self.chiudi()

    def _scegli(self, colore):
        self.chiudi()
        self.al_colore(colore)

    def _altro(self, attuale):
        self.chiudi()
        scelto = colorchooser.askcolor(color=attuale or "#000000", title=tr("Scegli un colore"))
        if scelto and scelto[1]:
            self.al_colore(scelto[1].upper())

    def chiudi(self):
        try:
            self.grab_release()
            self.destroy()
        except tk.TclError:
            pass


class EditorPDF(ctk.CTkFrame):
    def __init__(self, master, pdf_path, elementi=None, on_salva=None, on_indietro=None,
                 on_cambio=None, nome_visualizzato=None):
        super().__init__(master, fg_color=COLOR_BG, corner_radius=0)
        self.pdf_path = pdf_path
        self.on_salva = on_salva
        self.on_indietro = on_indietro
        self.on_cambio = on_cambio
        self.nome_visualizzato = nome_visualizzato or os.path.basename(pdf_path)

        self.doc = pymupdf.open(pdf_path)
        self.pagina = 0
        self.zoom = None                       # calcolato al primo disegno (adatta alla larghezza)
        self.ox = self.oy = MARGINE            # posizione della pagina nel canvas
        self._contatore_id = itertools.count(1)
        self.elementi = []
        for el in copy.deepcopy(elementi or []):
            el["id"] = next(self._contatore_id)
            self.elementi.append(el)
        self.selezionato = None
        self.modalita = "aggiungi"             # "aggiungi" oppure "modifica" (testo esistente)
        self.strumento = "seleziona"
        self._storia, self._futuro = [], []
        self._righe_cache = {}
        self._riga_sotto_mouse = None

        # Stile corrente (applicato ai nuovi elementi e a quello selezionato)
        self.colore = "#000000"
        self.riempimento = None
        self.allinea = "sinistra"
        self.var_font = tk.StringVar(value="Arial")
        self.var_size = tk.StringVar(value="14")
        self.var_spessore = tk.StringVar(value="2")
        self._misure_valide = {"size": "14", "spessore": "2"}     # ultimi valori buoni dei due campi
        self.var_opacita = tk.StringVar(value="100%")
        self.var_pagina = tk.StringVar(value="1")
        self.grassetto = self.corsivo = self.sottolineato = False

        self._immagini_tk = {}        # riferimenti alle PhotoImage (altrimenti Tk le libera)
        self._cache_sorgenti = {}     # immagini PIL già caricate {percorso: Image}
        self._cache_pagine = {}       # anteprime delle pagine {chiave: PhotoImage}
        self._cache_font_tk = {}
        self._miniature = []
        self._trascina = None         # trascinamento in corso sul canvas
        self._trascina_lista = None   # trascinamento in corso nel pannello degli elementi
        self._editor_testo = None     # (widget Text, id elemento) mentre si scrive
        self._righe_lista = {}
        self._finestra_win = self.tk.call("tk", "windowingsystem") == "win32"
        self._mac = self.tk.call("tk", "windowingsystem") == "aqua"

        self._costruisci_barra()
        self._costruisci_proprieta()
        self._costruisci_corpo()
        self._aggiorna_barra()
        self._aggiorna_lista()
        self.bind("<Destroy>", self._alla_distruzione, add="+")
        self.after(50, self._primo_disegno)
        self._font_trovati = None
        threading.Thread(target=self._carica_font, daemon=True).start()
        self.after(300, self._attendi_font)

    # ================================================================== COSTRUZIONE INTERFACCIA
    def _pulsante_strumento(self, parent, icona, testo, comando, freccia=False, suggerimento=None):
        b = ctk.CTkButton(parent, text=f"{icona}  {testo}" + ("  ▾" if freccia else ""), height=40,
                          width=10, corner_radius=10, fg_color="transparent", hover_color=COLOR_HOVER,
                          border_width=0, border_color=pop.INCHIOSTRO, text_color=pop.INCHIOSTRO,
                          font=ctk.CTkFont(family=pop.FONT_TESTO, size=14, weight="bold"),
                          command=comando)
        if suggerimento:
            Suggerimento(b, suggerimento)
        return b

    def _icona(self, parent, testo, comando, larghezza=36, size=16, famiglia="Segoe UI Symbol", suggerimento=None,
               **font_extra):
        b = ctk.CTkButton(parent, text=testo, width=larghezza, height=34, corner_radius=6,
                          fg_color="transparent", hover_color=COLOR_HOVER, text_color=pop.INCHIOSTRO,
                          border_width=0, border_color=pop.INCHIOSTRO, font=ctk.CTkFont(family=famiglia, size=size, **font_extra), command=comando)
        if suggerimento:
            Suggerimento(b, suggerimento)
        return b

    def _separatore(self, parent, altezza=28):
        ctk.CTkFrame(parent, width=2, height=altezza, fg_color=COLOR_BORDER).pack(side="left", padx=10)

    def _costruisci_barra(self):
        barra = ctk.CTkFrame(self, fg_color=COLOR_CARD_BG, corner_radius=0)
        barra.pack(fill="x", side="top")
        ctk.CTkFrame(self, fg_color=COLOR_BORDER, height=2, corner_radius=0).pack(fill="x", side="top")
        riga = ctk.CTkFrame(barra, fg_color="transparent")
        riga.pack(fill="x", padx=12, pady=8)

        ctk.CTkButton(riga, text=tr("← Cambia file"), width=110, height=36, fg_color="transparent",
                      text_color=pop.INCHIOSTRO, hover_color=pop.GIALLO, border_width=2, border_color=pop.INCHIOSTRO,
                      corner_radius=10, font=ctk.CTkFont(family=pop.FONT_TESTO, size=13, weight="bold"),
                      command=self._indietro).pack(side="left")
        self._separatore(riga)

        # Interruttore delle due modalità: una "pillola" con due metà
        pillola = ctk.CTkFrame(riga, fg_color="#FFFFFF", corner_radius=21, border_width=2,
                               border_color=COLOR_TEXT_TITLE)
        pillola.pack(side="left")
        self._btn_modalita = {}
        for valore, testo, spiega in (
                ("aggiungi", tr("＋  Aggiungi"), tr("Aggiungi testo, immagini, disegni e forme sopra il PDF")),
                ("modifica", tr("✎  Modifica testo"), tr("Cambia le scritte già presenti nel PDF"))):
            b = ctk.CTkButton(pillola, text=testo, height=32, width=10, corner_radius=16,
                              font=ctk.CTkFont(family=pop.FONT_TESTO, size=13, weight="bold"),
                              command=lambda v=valore: self.cambia_modalita(v))
            # i due bottoni non devono coprire gli angoli tondi della cornice
            b.pack(side="left", padx=(7, 3) if valore == "aggiungi" else (3, 7), pady=4)
            Suggerimento(b, spiega)
            self._btn_modalita[valore] = b
        self._separatore(riga)

        self._pulsanti_strumento = {
            "seleziona": self._pulsante_strumento(riga, "✋", tr("Sposta"), lambda: self.scegli_strumento("seleziona"),
                                                  suggerimento=tr("Seleziona, sposta e ridimensiona gli elementi")),
            "testo": self._pulsante_strumento(riga, "T", tr("Testo"), lambda: self.scegli_strumento("testo"),
                                              suggerimento=tr("Aggiungi un testo")),
            "immagine": self._pulsante_strumento(riga, "🖼", tr("Immagine"), lambda: self.scegli_strumento("immagine"),
                                                 suggerimento=tr("Inserisci un'immagine (PNG, JPG…)")),
            "matita": self._pulsante_strumento(riga, "✎", tr("Disegna"), self._menu_matite, freccia=True,
                                               suggerimento=tr("Matita ed evidenziatore")),
            "forme": self._pulsante_strumento(riga, "◩", tr("Forme"), self._menu_forme, freccia=True,
                                              suggerimento=tr("Rettangoli, cerchi, linee, frecce, riquadro bianco")),
        }
        for b in self._pulsanti_strumento.values():
            b.pack(side="left", padx=2)

        self._icona(riga, "↷", self.ripeti, size=18, suggerimento=tr("Ripeti (Ctrl+Y)")).pack(side="right", padx=2)
        self._icona(riga, "↶", self.annulla, size=18, suggerimento=tr("Annulla (Ctrl+Z)")).pack(side="right", padx=2)

    def _costruisci_proprieta(self):
        prop = ctk.CTkFrame(self, fg_color=COLOR_CARD_BG, corner_radius=0)
        prop.pack(fill="x", side="top")
        ctk.CTkFrame(self, fg_color=COLOR_BORDER, height=2, corner_radius=0).pack(fill="x", side="top")
        riga = ctk.CTkFrame(prop, fg_color="transparent")
        riga.pack(fill="x", padx=(178, 16), pady=7)

        ctk.CTkLabel(riga, text="T", font=ctk.CTkFont(family=pop.FONT_TESTO, size=16, weight="bold"),
                     text_color=pop.INCHIOSTRO).pack(side="left", padx=(0, 6))
        self.cb_font = ctk.CTkComboBox(riga, values=FONT_BASE, width=170, height=32, state="readonly",
                                       variable=self.var_font, command=lambda _: self._stile_cambiato(("font",)))
        self.cb_font.pack(side="left")
        ctk.CTkLabel(riga, text="ᴛT", font=ctk.CTkFont(family=pop.FONT_TESTO, size=15, weight="bold"),
                     text_color=pop.INCHIOSTRO).pack(side="left", padx=(12, 6))
        cb_size = ctk.CTkComboBox(riga, values=["8", "9", "10", "11", "12", "14", "16", "18", "24", "36", "48", "72"],
                                  width=72, height=32, variable=self.var_size,
                                  command=lambda _: self._stile_cambiato(("size",)))
        cb_size.pack(side="left")
        for evento in ("<Return>", "<FocusOut>"):
            cb_size.bind(evento, lambda e: self._conferma_misure())
        self._separatore(riga)

        self.btn_b = self._icona(riga, "B", lambda: self._commuta("grassetto"), famiglia=pop.FONT_TESTO, size=16,
                                 weight="bold", suggerimento=tr("Grassetto"))
        self.btn_i = self._icona(riga, "I", lambda: self._commuta("corsivo"), famiglia="Times New Roman", size=18,
                                 slant="italic", suggerimento=tr("Corsivo"))
        self.btn_u = self._icona(riga, "U", lambda: self._commuta("sottolineato"), famiglia=pop.FONT_TESTO, size=16,
                                 underline=True, suggerimento=tr("Sottolineato"))
        for b in (self.btn_b, self.btn_i, self.btn_u):
            b.pack(side="left", padx=1)
        self._separatore(riga)

        # Colore del testo / delle linee: "A" con la barretta del colore sotto
        box = ctk.CTkFrame(riga, fg_color="transparent")
        box.pack(side="left")
        self.btn_colore = self._icona(box, "A ▾", lambda: self._apri_tavolozza("colore"), larghezza=50,
                                      famiglia=pop.FONT_TESTO, size=15, weight="bold", suggerimento=tr("Colore"))
        self.btn_colore.pack()
        self.barra_colore = ctk.CTkFrame(box, width=20, height=4, corner_radius=1, fg_color=self.colore)
        self.barra_colore.place(relx=0.36, rely=1.0, anchor="s", y=-3)
        # Colore di riempimento
        box2 = ctk.CTkFrame(riga, fg_color="transparent")
        box2.pack(side="left", padx=(4, 0))
        self.btn_riempimento = self._icona(box2, "◧ ▾", lambda: self._apri_tavolozza("riempimento"), larghezza=50,
                                           size=16, suggerimento=tr("Colore di riempimento / sfondo del testo"))
        self.btn_riempimento.pack()
        self.barra_riempimento = ctk.CTkFrame(box2, width=20, height=4, corner_radius=1, fg_color="#E5E7EB")
        self.barra_riempimento.place(relx=0.36, rely=1.0, anchor="s", y=-3)
        self._separatore(riga)

        self.btn_allinea = self._icona(riga, "☰ ▾", self._menu_allinea, larghezza=50, size=15,
                                       suggerimento=tr("Allineamento del testo"))
        self.btn_allinea.pack(side="left")
        self._separatore(riga)

        ctk.CTkLabel(riga, text="◫", font=ctk.CTkFont(family="Segoe UI Symbol", size=16),
                     text_color=pop.INCHIOSTRO).pack(side="left", padx=(0, 6))
        ctk.CTkComboBox(riga, values=["100%", "75%", "50%", "25%"], width=82, height=32, state="readonly",
                        variable=self.var_opacita,
                        command=lambda _: self._stile_cambiato(("opacita",))).pack(side="left")
        ctk.CTkLabel(riga, text=tr("Spessore"), font=ctk.CTkFont(family=pop.FONT_TESTO, size=12),
                     text_color=COLOR_TEXT_MUTED).pack(side="left", padx=(12, 6))
        cb_spessore = ctk.CTkComboBox(riga, values=["1", "2", "3", "5", "8", "12", "20"], width=62, height=32,
                                      variable=self.var_spessore,
                                      command=lambda _: self._stile_cambiato(("spessore",)))
        cb_spessore.pack(side="left")
        for evento in ("<Return>", "<FocusOut>"):
            cb_spessore.bind(evento, lambda e: self._conferma_misure())
        self._separatore(riga)
        self._icona(riga, "🗑", self.elimina_selezionato, larghezza=40, size=17,
                    suggerimento=tr("Elimina l'elemento selezionato (Canc)")).pack(side="left")

    def _costruisci_corpo(self):
        corpo = ctk.CTkFrame(self, fg_color="transparent", corner_radius=0)
        corpo.pack(fill="both", expand=True)

        # ---- miniature a sinistra
        self.frame_miniature = ctk.CTkScrollableFrame(corpo, width=140, fg_color=COLOR_CARD_BG, corner_radius=0)
        self.frame_miniature.pack(side="left", fill="y")

        # ---- pannello a destra con l'elenco delle modifiche
        destra = ctk.CTkFrame(corpo, width=330, fg_color=COLOR_CARD_BG, corner_radius=0)
        destra.pack(side="right", fill="y")
        destra.pack_propagate(False)
        ctk.CTkFrame(corpo, width=1, fg_color=COLOR_BORDER, corner_radius=0).pack(side="right", fill="y")
        self._costruisci_pannello(destra)

        # ---- pagina al centro
        area = tk.Frame(corpo, bg=COLOR_BG)
        area.pack(side="left", fill="both", expand=True)
        self.area = area
        self.canvas = tk.Canvas(area, bg=COLOR_BG, highlightthickness=0, cursor="arrow")
        sb_y = ctk.CTkScrollbar(area, orientation="vertical", command=self.canvas.yview)
        sb_x = ctk.CTkScrollbar(area, orientation="horizontal", command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        sb_y.pack(side="right", fill="y")
        sb_x.pack(side="bottom", fill="x")
        self.canvas.pack(side="left", fill="both", expand=True)

        # Riga informativa in alto (suggerimento dello strumento o avvisi)
        self.banner = ctk.CTkFrame(area, fg_color=pop.CIANO, corner_radius=10, border_width=2,
                                   border_color=pop.INCHIOSTRO, bg_color=COLOR_BG)
        self.lbl_suggerimento = ctk.CTkLabel(self.banner, text="", font=ctk.CTkFont(family=pop.FONT_TESTO, size=12),
                                             text_color=pop.INCHIOSTRO, wraplength=640, justify="left")
        self.lbl_suggerimento.pack(padx=12, pady=4)
        self.banner.place(relx=0.5, y=8, anchor="n")

        def adatta_banner(event):
            spazio = int(event.width / ctk.ScalingTracker.get_widget_scaling(self)) - 60
            self.lbl_suggerimento.configure(wraplength=max(200, min(640, spazio)))

        self._costruisci_barra_pagine(area)

        c = self.canvas
        c.bind("<ButtonPress-1>", self._mouse_premuto)
        c.bind("<B1-Motion>", self._mouse_trascinato)
        c.bind("<ButtonRelease-1>", self._mouse_rilasciato)
        c.bind("<Double-Button-1>", self._doppio_clic)
        c.bind("<Motion>", self._mouse_mosso)
        c.bind("<Leave>", lambda e: self._imposta_riga_sotto(None))
        c.bind("<MouseWheel>", self._rotella)
        c.bind("<Button-4>", lambda e: self._scorri(-1, e))
        c.bind("<Button-5>", lambda e: self._scorri(1, e))
        c.bind("<Configure>", lambda e: self.ridisegna() if self.zoom else None)
        c.bind("<Configure>", adatta_banner, add="+")

        top = self.winfo_toplevel()
        self._tasti = []
        scorciatoie = []
        if self.tk.call("tk", "windowingsystem") == "aqua":
            # Su Mac: Cmd+Z / Cmd+Shift+Z / Cmd+Y, e il tasto "delete" è BackSpace
            scorciatoie = [("<Command-z>", self._tasto_annulla), ("<Command-Z>", self._tasto_ripeti),
                           ("<Command-y>", self._tasto_ripeti), ("<BackSpace>", self._tasto_elimina)]
        for seq, fn in scorciatoie + [("<Delete>", self._tasto_elimina), ("<Control-z>", self._tasto_annulla),
                        ("<Control-y>", self._tasto_ripeti), ("<Escape>", self._tasto_esc),
                        ("<Left>", lambda e: self._tasto_freccia(e, -1, 0)),
                        ("<Right>", lambda e: self._tasto_freccia(e, 1, 0)),
                        ("<Up>", lambda e: self._tasto_freccia(e, 0, -1)),
                        ("<Down>", lambda e: self._tasto_freccia(e, 0, 1))]:
            self._tasti.append((seq, top.bind(seq, fn, add="+")))

    def _costruisci_barra_pagine(self, area):
        """Barra scura in basso: pagina su/giù, numero di pagina, zoom."""
        barra = ctk.CTkFrame(area, fg_color=COLOR_BARRA_SCURA, corner_radius=14, bg_color=COLOR_BG,
                             border_width=2, border_color=pop.INCHIOSTRO)
        barra.place(relx=0.5, rely=1.0, y=-26, anchor="s")
        self.barra_pagine = barra

        def bottone(testo, comando, suggerimento=None, size=16):
            b = ctk.CTkButton(barra, text=testo, width=34, height=34, corner_radius=6,
                              fg_color="transparent", hover_color="#3A3A3A", text_color=pop.LIME, border_width=0,
                              font=ctk.CTkFont(family="Segoe UI Symbol", size=size), command=comando)
            if suggerimento:
                Suggerimento(b, suggerimento)
            return b

        bottone("⌃", lambda: self.vai_a_pagina(self.pagina - 1), tr("Pagina precedente")).pack(
            side="left", padx=(8, 0), pady=6)
        bottone("⌄", lambda: self.vai_a_pagina(self.pagina + 1), tr("Pagina successiva")).pack(side="left", padx=(0, 6))
        entry = ctk.CTkEntry(barra, width=46, height=30, textvariable=self.var_pagina, justify="center",
                             fg_color=pop.LIME, border_width=0, text_color=pop.INCHIOSTRO,
                             font=ctk.CTkFont(family=pop.FONT_TESTO, size=14))
        entry.pack(side="left")
        entry.bind("<Return>", self._pagina_da_entry)
        ctk.CTkLabel(barra, text=f"/ {len(self.doc)}", text_color="#FFFFFF",
                     font=ctk.CTkFont(family=pop.FONT_TESTO, size=14)).pack(side="left", padx=(8, 4))
        ctk.CTkFrame(barra, width=1, height=26, fg_color="#555555").pack(side="left", padx=8)
        bottone("⊖", lambda: self._cambia_zoom(1 / 1.2), tr("Riduci")).pack(side="left")
        bottone("⊕", lambda: self._cambia_zoom(1.2), tr("Ingrandisci")).pack(side="left")
        self.lbl_zoom = ctk.CTkLabel(barra, text="100%", width=64, height=30, corner_radius=8, fg_color=pop.LIME,
                                     text_color=pop.INCHIOSTRO, font=ctk.CTkFont(family=pop.FONT_TESTO, size=14))
        self.lbl_zoom.pack(side="left", padx=6)
        bottone("⇔", self.adatta_larghezza, tr("Adatta alla larghezza")).pack(side="left")
        bottone("⛶", self.adatta_pagina, tr("Pagina intera")).pack(side="left", padx=(0, 8))

    def _costruisci_pannello(self, destra):
        ctk.CTkLabel(destra, text=tr("Modifica PDF"), font=pop.font_titolo(22),
                     text_color=COLOR_TEXT_TITLE).pack(pady=(18, 12))
        ctk.CTkFrame(destra, height=2, fg_color=COLOR_BORDER, corner_radius=0).pack(fill="x")

        info = ctk.CTkFrame(destra, fg_color=pop.GIALLO, corner_radius=10, border_width=2, border_color=pop.INCHIOSTRO)
        info.pack(fill="x", padx=16, pady=(16, 6))
        ctk.CTkLabel(info, text=tr("ⓘ  Trascina  ⠿  per portare un elemento avanti o indietro "
                                "(in alto = in primo piano)."),
                     font=ctk.CTkFont(family=pop.FONT_TESTO, size=12), text_color=pop.INCHIOSTRO, wraplength=270,
                     justify="left").pack(padx=10, pady=8, anchor="w")

        rimuovi = ctk.CTkLabel(destra, text=tr("Rimuovi tutto"), text_color=pop.ROSSO, cursor="hand2",
                               font=ctk.CTkFont(family=pop.FONT_TESTO, size=13, weight="bold", underline=True))
        rimuovi.pack(anchor="e", padx=18, pady=(4, 0))
        rimuovi.bind("<Button-1>", lambda e: self.rimuovi_tutto())

        self.btn_salva = pop.Pulsante(destra, tr("Salva modifiche  →"), self._salva, colore=pop.LIME,
                                      altezza=58, dim_font=19, raggio=14, ombra=5, titolo=True)
        self.btn_salva.pack(side="bottom", fill="x", padx=16, pady=16)
        self.lista = ctk.CTkScrollableFrame(destra, fg_color=COLOR_CARD_BG, corner_radius=0)
        self.lista.pack(fill="both", expand=True, padx=8, pady=(4, 0))

    def _alla_distruzione(self, event):
        if event.widget is not self:
            return
        top = self.winfo_toplevel()
        for seq, funcid in self._tasti:
            try:
                top.unbind(seq, funcid)
            except Exception:
                pass
        try:
            self.doc.close()
        except Exception:
            pass

    def _primo_disegno(self):
        self._carica_miniature()
        self.adatta_larghezza()

    def _carica_font(self):
        """Elenco dei font installati (in un thread: la prima volta può richiedere un secondo)."""
        try:
            self._font_trovati = pdf_engine.font_disponibili()
        except Exception:
            self._font_trovati = list(FONT_BASE)

    def _attendi_font(self):
        # Tk va usato solo dal thread principale: qui si controlla se il thread ha finito
        try:
            if self._font_trovati is None:
                self.after(300, self._attendi_font)
            else:
                self._aggiorna_font(self._font_trovati)
        except tk.TclError:
            pass   # editor già chiuso

    def _aggiorna_font(self, nomi):
        try:
            if not self.winfo_exists():
                return
        except tk.TclError:
            return
        self.cb_font.configure(values=list(dict.fromkeys(nomi + [self.var_font.get()])))
        self._righe_cache.clear()   # ora i font del PDF si riconoscono meglio
        self.ridisegna()

    # ---- menu a tendina
    def _mostra_menu(self, voci, widget):
        menu = tk.Menu(self, tearoff=0, font=(pop.FONT_TESTO, 11))
        for etichetta, comando in voci:
            menu.add_command(label=etichetta, command=comando)
        try:
            menu.tk_popup(widget.winfo_rootx(), widget.winfo_rooty() + widget.winfo_height())
        finally:
            menu.grab_release()

    def _menu_forme(self):
        self._mostra_menu([(tr(t), lambda s=s: self.scegli_strumento(s)) for s, t in FORME],
                          self._pulsanti_strumento["forme"])

    def _menu_matite(self):
        self._mostra_menu([(tr(t), lambda s=s: self.scegli_strumento(s)) for s, t in MATITE],
                          self._pulsanti_strumento["matita"])

    def _menu_allinea(self):
        self._mostra_menu([(tr("⯇   A sinistra"), lambda: self._imposta_allinea("sinistra")),
                           (tr("≡   Al centro"), lambda: self._imposta_allinea("centro")),
                           (tr("⯈   A destra"), lambda: self._imposta_allinea("destra"))], self.btn_allinea)

    def _apri_tavolozza(self, quale):
        attuale = self.colore if quale == "colore" else self.riempimento
        widget = self.btn_colore if quale == "colore" else self.btn_riempimento
        self._tavolozza = TavolozzaColori(self.winfo_toplevel(), widget, attuale, quale == "riempimento",
                                          lambda c: self._imposta_colore(quale, c))

    # ================================================================== PAGINE, MINIATURE, ZOOM
    def _carica_miniature(self, da=0):
        """Crea le miniature a blocchi, così anche i PDF lunghi non bloccano la finestra."""
        fine = min(da + 8, len(self.doc))
        for pno in range(da, fine):
            page = self.doc[pno]
            # misure in pixel veri dello schermo: con lo zoom di Windows al 125% la cornice veniva tagliata a destra
            dpi = ctk.ScalingTracker.get_widget_scaling(self)
            scala = round(112 * dpi) / max(page.rect.width, 1)
            pix = page.get_pixmap(matrix=pymupdf.Matrix(scala, scala), alpha=False)
            img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            foto = ImageTk.PhotoImage(img, master=self)
            cella = ctk.CTkFrame(self.frame_miniature, fg_color="transparent", corner_radius=0)
            cella.pack(pady=(10, 0))
            cornice = tk.Frame(cella, bg=COLOR_SELEZIONE if pno == self.pagina else pop.INCHIOSTRO)
            cornice.pack()
            lbl = tk.Label(cornice, image=foto, bd=0, highlightthickness=0, cursor="hand2")
            lbl.pack(padx=round(2 * dpi), pady=round(2 * dpi))
            num = ctk.CTkLabel(cella, text=str(pno + 1), font=ctk.CTkFont(family=pop.FONT_TESTO, size=12),
                               text_color=COLOR_TEXT_MUTED, height=20)
            num.pack()
            for w in (cella, cornice, lbl, num):
                w.bind("<Button-1>", lambda e, p=pno: self.vai_a_pagina(p))
            self._miniature.append((cornice, foto))
            if pno == self.pagina:
                self._miniatura_evidenziata = pno
        if fine < len(self.doc):
            self.after(30, lambda: self._carica_miniature(fine))

    def _evidenzia_miniatura(self):
        """Colora solo la miniatura della pagina attuale (e rimette nera la precedente):
        ricolorarle tutte rallentava molto i PDF lunghi."""
        vecchia = getattr(self, "_miniatura_evidenziata", None)
        if vecchia == self.pagina:
            return
        for i, colore in ((vecchia, pop.INCHIOSTRO), (self.pagina, COLOR_SELEZIONE)):
            if i is not None and 0 <= i < len(self._miniature):
                self._miniature[i][0].configure(bg=colore)
        self._miniatura_evidenziata = self.pagina if self.pagina < len(self._miniature) else None

    def vai_a_pagina(self, pno):
        self._chiudi_editor_testo(ridisegna=False)
        self.pagina = max(0, min(pno, len(self.doc) - 1))
        self.var_pagina.set(str(self.pagina + 1))
        self.selezionato = None
        self._riga_sotto_mouse = None
        self._evidenzia_miniatura()
        self.ridisegna()
        self.canvas.yview_moveto(0)
        self._aggiorna_suggerimento()
        self._aggiorna_lista_selezione()

    def _pagina_da_entry(self, _=None):
        try:
            self.vai_a_pagina(int(self.var_pagina.get()) - 1)
        except ValueError:
            self.var_pagina.set(str(self.pagina + 1))
        self.canvas.focus_set()

    def _imposta_zoom(self, zoom):
        self._chiudi_editor_testo(ridisegna=False)
        self.zoom = max(0.25, min(4.0, zoom))
        self.ridisegna()
        self._aggiorna_suggerimento()

    def _cambia_zoom(self, fattore):
        self._imposta_zoom((self.zoom or 1) * fattore)

    def adatta_larghezza(self):
        larghezza = max(self.canvas.winfo_width(), 300)
        r = self.doc[self.pagina].rect
        self._imposta_zoom(min(2.0, (larghezza - 2 * MARGINE) / (r.width * PX_PER_PT)))

    def adatta_pagina(self):
        r = self.doc[self.pagina].rect
        w = max(self.canvas.winfo_width(), 300) - 2 * MARGINE
        h = max(self.canvas.winfo_height(), 300) - MARGINE - SPAZIO_SOTTO
        self._imposta_zoom(min(w / (r.width * PX_PER_PT), h / (r.height * PX_PER_PT)))

    def _rotella(self, event):
        if event.state & 0x0004 or (self._mac and event.state & 0x0008):  # Ctrl (o Cmd) + rotella = zoom
            self._cambia_zoom(1.1 if event.delta > 0 else 1 / 1.1)
        elif self._mac:
            # su Mac delta è già in "scatti" (spesso 1-3), su Windows in multipli di 120
            self.canvas.yview_scroll(-event.delta, "units")
        else:
            # anche i piccoli passi del touchpad (delta non multipli di 120): uno scatto = 30% della vista
            pop.scorri_canvas(self.canvas, pop.pixel_rotella(event, self.canvas.winfo_height() * 0.3))

    def _scorri(self, direzione, event):
        if event.state & 0x0004:
            self._cambia_zoom(1 / 1.1 if direzione > 0 else 1.1)
        else:
            self.canvas.yview_scroll(direzione * 3, "units")

    # ================================================================== COORDINATE
    @property
    def ppp(self):
        """Pixel per punto PDF allo zoom corrente."""
        return (self.zoom or 1) * PX_PER_PT

    def a_pixel(self, x, y):
        return self.ox + x * self.ppp, self.oy + y * self.ppp

    def a_punti(self, event, limita=True):
        cx, cy = self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)
        x, y = (cx - self.ox) / self.ppp, (cy - self.oy) / self.ppp
        if not limita:
            return x, y
        r = self.doc[self.pagina].rect
        return max(0, min(x, r.width)), max(0, min(y, r.height))

    def _dentro_pagina(self, event):
        x, y = self.a_punti(event, limita=False)
        r = self.doc[self.pagina].rect
        return 0 <= x <= r.width and 0 <= y <= r.height

    # ================================================================== DISEGNO
    def _anteprima_pagina(self):
        """Immagine della pagina; se ci sono testi modificati il testo originale viene tolto davvero
        (come farà il salvataggio), così l'anteprima mostra il risultato finale."""
        da_togliere = [el for el in self.elementi if el["tipo"] == "sostituisci" and el["page"] == self.pagina]
        chiave = (self.pagina, round(self.ppp, 4),
                  tuple(sorted(tuple(round(v, 2) for v in pdf_engine.area_da_togliere(el)) for el in da_togliere)))
        if chiave not in self._cache_pagine:
            if len(self._cache_pagine) > 6:
                self._cache_pagine.clear()
            matrice = pymupdf.Matrix(self.ppp, self.ppp)
            if da_togliere:
                tmp = pymupdf.open()
                tmp.insert_pdf(self.doc, from_page=self.pagina, to_page=self.pagina)
                page = tmp[0]
                for el in da_togliere:
                    r = pdf_engine.area_da_togliere(el) * page.derotation_matrix
                    r.normalize()
                    page.add_redact_annot(r, fill=False)
                page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE,
                                      graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                                      text=pymupdf.PDF_REDACT_TEXT_REMOVE)
                pix = page.get_pixmap(matrix=matrice, alpha=False)
                tmp.close()
            else:
                pix = self.doc[self.pagina].get_pixmap(matrix=matrice, alpha=False)
            img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            self._cache_pagine[chiave] = ImageTk.PhotoImage(img)
        return self._cache_pagine[chiave]

    def ridisegna(self):
        if not self.zoom:
            return
        c = self.canvas
        for tag in ("pagina", "elemento", "selezione", "righe"):
            c.delete(tag)
        foto = self._anteprima_pagina()
        w, h = foto.width(), foto.height()
        larghezza_canvas = max(c.winfo_width(), 1)
        self.ox = max(MARGINE, (larghezza_canvas - w) / 2)
        self.oy = MARGINE + 34
        c.create_rectangle(self.ox + 6, self.oy + 6, self.ox + w + 6, self.oy + h + 6, fill=pop.INCHIOSTRO, outline="",
                           tags="pagina")
        c.create_image(self.ox, self.oy, image=foto, anchor="nw", tags="pagina")
        c.create_rectangle(self.ox - 1, self.oy - 1, self.ox + w, self.oy + h, outline=pop.INCHIOSTRO, width=2,
                           tags="pagina")
        c.configure(scrollregion=(0, 0, max(larghezza_canvas, w + 2 * MARGINE), self.oy + h + SPAZIO_SOTTO))
        c.tag_lower("pagina")
        self.lbl_zoom.configure(text=f"{int(round(self.zoom * 100))}%")
        in_scrittura = self._editor_testo[1] if self._editor_testo else None
        for el in self.elementi:
            if el["page"] == self.pagina and el["id"] != in_scrittura:
                self._disegna_elemento(el)
        self._disegna_righe()
        self._disegna_selezione()
        c.tag_raise("editor_testo")
        if self._editor_testo and self._editor_testo[0] is not None:
            self._posiziona_editor()

    def _font_tk(self, el, scala=None):
        px = max(1, int(round(float(el.get("size", 14)) * (scala or self.ppp))))
        chiave = (_nome_visibile(el.get("font")), px, bool(el.get("grassetto")), bool(el.get("corsivo")),
                  bool(el.get("sottolineato")))
        if chiave not in self._cache_font_tk:
            self._cache_font_tk[chiave] = tkfont.Font(
                family=chiave[0], size=-px, weight="bold" if chiave[2] else "normal",
                slant="italic" if chiave[3] else "roman", underline=chiave[4])
        return self._cache_font_tk[chiave]

    def _disegna_testo(self, el, tag):
        c = self.canvas
        size = float(el.get("size", 14))
        ascent, interlinea = pdf_engine.metriche_testo(el)
        righe = pdf_engine.righe_testo(el)
        larghezze = [pdf_engine.larghezza_testo(el, r) for r in righe]
        blocco, altezza = pdf_engine.ingombro_testo(el)
        blocco = max([blocco] + larghezze)
        opacita = float(el.get("opacita", 1.0))
        if el.get("sfondo"):
            x0, y0 = self.a_pixel(el["x"] - 1, el["y"])
            x1, y1 = self.a_pixel(el["x"] + blocco + 1, el["y"] + altezza)
            c.create_rectangle(x0, y0, x1, y1, fill=_mescola_con_bianco(el["sfondo"], opacita), outline="", tags=tag)
        f = self._font_tk(el)
        asc_tk = f.metrics("ascent")
        allinea = {"centro": 0.5, "destra": 1.0}.get(el.get("allinea"), 0.0)
        colore = _mescola_con_bianco(el.get("colore", "#000000"), opacita)
        for n, (riga, larg) in enumerate(zip(righe, larghezze)):
            if not riga:
                continue
            x = el["x"] + (blocco - larg) * allinea
            base = el["y"] + ascent * size + n * interlinea * size
            px, py = self.a_pixel(x, base)
            c.create_text(px, py - asc_tk, text=riga, anchor="nw", fill=colore, font=f, tags=tag)

    def _disegna_elemento(self, el):
        c, tag = self.canvas, ("elemento", f"el{el['id']}")
        tipo = el["tipo"]
        sp = max(1, float(el.get("spessore", 2)) * self.ppp)
        colore = el.get("colore", "#000000")
        opacita = float(el.get("opacita", 1.0))
        if tipo in TIPI_TESTO:
            self._disegna_testo(el, tag)
        elif tipo == "immagine":
            x, y = self.a_pixel(el["x"], el["y"])
            w, h = max(1, int(el["w"] * self.ppp)), max(1, int(el["h"] * self.ppp))
            sorgente = self._immagine_sorgente(el["percorso"])
            if sorgente is not None:
                img = sorgente.resize((w, h), Image.Resampling.LANCZOS)
                if opacita < 1:
                    img.putalpha(img.getchannel("A").point(lambda a: int(a * opacita)))
                self._immagini_tk[el["id"]] = ImageTk.PhotoImage(img)
                c.create_image(x, y, image=self._immagini_tk[el["id"]], anchor="nw", tags=tag)
            else:
                c.create_rectangle(x, y, x + w, y + h, outline="#EF4444", dash=(4, 2), tags=tag)
        elif tipo == "cancella":
            x0, y0 = self.a_pixel(el["x"], el["y"])
            x1, y1 = self.a_pixel(el["x"] + el["w"], el["y"] + el["h"])
            c.create_rectangle(x0, y0, x1, y1, fill="#FFFFFF", outline="", tags=tag)
        elif tipo == "evidenzia" or opacita < 0.99:
            # Trasparenza vera (Tk non la supporta): si disegna su un'immagine RGBA
            self._disegna_trasparente(el, tag)
        elif tipo in ("rettangolo", "ellisse"):
            x0, y0 = self.a_pixel(el["x"], el["y"])
            x1, y1 = self.a_pixel(el["x"] + el["w"], el["y"] + el["h"])
            crea = c.create_oval if tipo == "ellisse" else c.create_rectangle
            crea(x0, y0, x1, y1, outline=colore, width=sp, fill=el.get("riempimento") or "", tags=tag)
        elif tipo in TIPI_PUNTI:
            coords = [v for x, y in el.get("punti", []) for v in self.a_pixel(x, y)]
            if len(coords) < 4:
                return
            opzioni = dict(fill=colore, width=sp, capstyle="round", joinstyle="round", tags=tag)
            if tipo == "freccia":
                opzioni["arrow"] = "last"
                opzioni["arrowshape"] = (max(8, sp * 4), max(8, sp * 4), max(3, sp * 2))
            if tipo == "disegno":
                opzioni["smooth"] = True
            c.create_line(*coords, **opzioni)

    def _disegna_trasparente(self, el, tag):
        x0, y0, x1, y1 = self._bbox_pixel(el)
        sp = max(1, float(el.get("spessore", 2)) * self.ppp)
        pad = int(sp * 3 + 4)
        w, h = int(x1 - x0) + 2 * pad, int(y1 - y0) + 2 * pad
        if w <= 0 or h <= 0 or w * h > 25_000_000:
            return
        opacita = min(float(el.get("opacita", 1.0)), 0.35) if el["tipo"] == "evidenzia" else float(el.get("opacita", 1.0))
        a = int(255 * opacita)

        def rgba(hex_color):
            hc = hex_color.lstrip("#")
            return tuple(int(hc[i:i + 2], 16) for i in (0, 2, 4)) + (a,)

        img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        d = ImageDraw.Draw(img)
        ox, oy = x0 - pad, y0 - pad
        colore = rgba(el.get("colore", "#000000"))
        if el["tipo"] in TIPI_PUNTI:
            pts = [(px - ox, py - oy) for px, py in (self.a_pixel(*p) for p in el["punti"])]
            d.line(pts, fill=colore, width=int(round(sp)), joint="curve")
            r = sp / 2
            for px, py in (pts[0], pts[-1]):
                d.ellipse((px - r, py - r, px + r, py + r), fill=colore)
            if el["tipo"] == "freccia":
                (ax, ay), (bx, by) = pts[0], pts[-1]
                ang = math.atan2(by - ay, bx - ax)
                lung = max(8, sp * 4)
                p1 = (bx - lung * math.cos(ang - 0.49), by - lung * math.sin(ang - 0.49))
                p2 = (bx - lung * math.cos(ang + 0.49), by - lung * math.sin(ang + 0.49))
                d.line([p1, (bx, by), p2], fill=colore, width=int(round(sp)))
        else:
            box = (pad, pad, w - pad, h - pad)
            riemp = rgba(el["riempimento"]) if el.get("riempimento") else None
            forma = d.ellipse if el["tipo"] == "ellisse" else d.rectangle
            forma(box, fill=riemp, outline=colore, width=int(round(sp)))
        chiave = f"trasp{el['id']}"
        self._immagini_tk[chiave] = ImageTk.PhotoImage(img)
        self.canvas.create_image(ox, oy, image=self._immagini_tk[chiave], anchor="nw", tags=tag)

    def _immagine_sorgente(self, percorso):
        if percorso not in self._cache_sorgenti:
            try:
                img = pdf_engine.a_8_bit(ImageOps.exif_transpose(Image.open(percorso)))
                self._cache_sorgenti[percorso] = img.convert("RGBA")
            except Exception:
                self._cache_sorgenti[percorso] = None
        return self._cache_sorgenti[percorso]

    # ---- selezione con le 8 maniglie
    def _maniglie(self, el):
        """Posizioni (in pixel) delle maniglie dell'elemento: {nome: (x, y)}."""
        if el["tipo"] in ("linea", "freccia"):
            (ax, ay), (bx, by) = self.a_pixel(*el["punti"][0]), self.a_pixel(*el["punti"][-1])
            return {"p0": (ax, ay), "p1": (bx, by)}
        x0, y0, x1, y1 = self._riquadro_selezione(el)
        xm, ym = (x0 + x1) / 2, (y0 + y1) / 2
        return {"nw": (x0, y0), "n": (xm, y0), "ne": (x1, y0), "e": (x1, ym),
                "se": (x1, y1), "s": (xm, y1), "sw": (x0, y1), "w": (x0, ym)}

    def _riquadro_selezione(self, el):
        x0, y0, x1, y1 = self._bbox_pixel(el)
        pad = 4 if el["tipo"] in TIPI_TESTO else 2
        return x0 - pad, y0 - pad, x1 + pad, y1 + pad

    def _disegna_selezione(self):
        c = self.canvas
        c.delete("selezione")
        el = self._elemento(self.selezionato)
        if not el or el["page"] != self.pagina:
            return
        if el["tipo"] not in ("linea", "freccia"):
            x0, y0, x1, y1 = self._riquadro_selezione(el)
            c.create_rectangle(x0, y0, x1, y1, outline=COLOR_SELEZIONE, width=1, tags="selezione")
        m = LATO_MANIGLIA / 2
        for x, y in self._maniglie(el).values():
            c.create_rectangle(x - m, y - m, x + m, y + m, fill=COLOR_SELEZIONE, outline="#FFFFFF", tags="selezione")

    def _maniglia_in(self, event):
        el = self._elemento(self.selezionato)
        if not el or el["page"] != self.pagina:
            return None
        cx, cy = self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)
        for nome, (x, y) in self._maniglie(el).items():
            if abs(cx - x) <= LATO_MANIGLIA and abs(cy - y) <= LATO_MANIGLIA:
                return nome
        return None

    def _sul_bordo_editor(self, event):
        """Vero se il mouse è sulla cornice attorno al testo che si sta scrivendo (per trascinarlo)."""
        if not self._editor_testo:
            return False
        el = self._elemento(self._editor_testo[1])
        if not el:
            return False
        x0, y0, x1, y1 = self._riquadro_selezione(el)
        cx, cy = self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)
        esterno = x0 - FASCIA_BORDO <= cx <= x1 + FASCIA_BORDO and y0 - FASCIA_BORDO <= cy <= y1 + FASCIA_BORDO
        interno = x0 + 2 <= cx <= x1 - 2 and y0 + 2 <= cy <= y1 - 2
        return esterno and not interno

    # ---- modalità Modifica testo: righe di testo originali
    def _righe_pagina(self):
        if self.pagina not in self._righe_cache:
            try:
                self._righe_cache[self.pagina] = pdf_engine.righe_di_testo(self.doc, self.pagina)
            except Exception:
                pdf_engine.logger.exception("Lettura del testo della pagina non riuscita")
                self._righe_cache[self.pagina] = []
        sostituite = {tuple(el["orig_bbox"]) for el in self.elementi
                      if el["tipo"] == "sostituisci" and el["page"] == self.pagina}
        return [r for r in self._righe_cache[self.pagina] if tuple(r["bbox"]) not in sostituite]

    def _disegna_righe(self):
        self.canvas.delete("righe")
        if self.modalita != "modifica":
            return
        for r in self._righe_pagina():
            x0, y0 = self.a_pixel(r["bbox"][0], r["bbox"][1])
            x1, y1 = self.a_pixel(r["bbox"][2], r["bbox"][3])
            sotto = self._riga_sotto_mouse is not None and tuple(r["bbox"]) == tuple(self._riga_sotto_mouse["bbox"])
            if sotto:
                self.canvas.create_rectangle(x0 - 3, y0 - 2, x1 + 3, y1 + 2, outline=COLOR_SELEZIONE, width=2,
                                             tags="righe")
            else:
                self.canvas.create_rectangle(x0 - 2, y0 - 1, x1 + 2, y1 + 1, outline="#C9B5FF", width=1,
                                             tags="righe")
        self.canvas.tag_raise("selezione")

    def _riga_in(self, x, y):
        for r in self._righe_pagina():
            x0, y0, x1, y1 = r["bbox"]
            if x0 - 2 <= x <= x1 + 2 and y0 - 1 <= y <= y1 + 1:
                return r
        return None

    def _imposta_riga_sotto(self, riga):
        vecchia = self._riga_sotto_mouse
        if (riga is None) == (vecchia is None) and (riga is None or riga["bbox"] == vecchia["bbox"]):
            return
        self._riga_sotto_mouse = riga
        self._disegna_righe()

    # ================================================================== GEOMETRIA
    def _elemento(self, el_id):
        for el in self.elementi:
            if el["id"] == el_id:
                return el
        return None

    def _bbox_punti(self, el):
        """Ingombro dell'elemento in punti PDF: (x0, y0, x1, y1)."""
        if el["tipo"] in TIPI_PUNTI:
            xs = [p[0] for p in el["punti"]]
            ys = [p[1] for p in el["punti"]]
            pad = float(el.get("spessore", 2)) / 2
            return min(xs) - pad, min(ys) - pad, max(xs) + pad, max(ys) + pad
        if el["tipo"] in TIPI_TESTO:
            w, h = pdf_engine.ingombro_testo(el)
            return el["x"], el["y"], el["x"] + w, el["y"] + h
        return el["x"], el["y"], el["x"] + el.get("w", 0), el["y"] + el.get("h", 0)

    def _bbox_pixel(self, el):
        x0, y0, x1, y1 = self._bbox_punti(el)
        a = self.a_pixel(x0, y0)
        b = self.a_pixel(x1, y1)
        return a[0], a[1], b[0], b[1]

    def _elemento_in(self, x, y, solo_testo=False):
        """L'elemento più in alto sotto il punto (in punti PDF) nella pagina corrente."""
        tolleranza = 4 / self.ppp
        for el in reversed(self.elementi):
            if el["page"] != self.pagina or (solo_testo and el["tipo"] not in TIPI_TESTO):
                continue
            if el["tipo"] in ("linea", "freccia"):
                if self._distanza_segmento(x, y, el["punti"][0], el["punti"][-1]) <= tolleranza + float(
                        el.get("spessore", 2)):
                    return el
                continue
            x0, y0, x1, y1 = self._bbox_punti(el)
            if x0 - tolleranza <= x <= x1 + tolleranza and y0 - tolleranza <= y <= y1 + tolleranza:
                return el
        return None

    @staticmethod
    def _distanza_segmento(x, y, a, b):
        (ax, ay), (bx, by) = a, b
        dx, dy = bx - ax, by - ay
        if dx == dy == 0:
            return math.hypot(x - ax, y - ay)
        t = max(0, min(1, ((x - ax) * dx + (y - ay) * dy) / (dx * dx + dy * dy)))
        return math.hypot(x - (ax + t * dx), y - (ay + t * dy))

    @staticmethod
    def _sposta(el, dx, dy):
        if el["tipo"] in TIPI_PUNTI:
            el["punti"] = [(x + dx, y + dy) for x, y in el["punti"]]
        else:
            el["x"] += dx
            el["y"] += dy

    # ================================================================== STORIA (annulla / ripeti)
    def _salva_storia(self):
        self._storia.append(copy.deepcopy(self.elementi))
        if len(self._storia) > 100:
            self._storia.pop(0)
        self._futuro.clear()

    def _storia_da(self, prima):
        """Un passo di Annulla che riporta a 'prima', solo se da allora è cambiato qualcosa."""
        if self.elementi != prima:
            self._storia.append(prima)
            if len(self._storia) > 100:
                self._storia.pop(0)
            self._futuro.clear()

    def stato(self):
        """Tutto quello che serve a un nuovo editor per continuare da qui (al cambio di lingua)."""
        self._chiudi_editor_testo(ridisegna=False)
        return {"elementi": copy.deepcopy(self.elementi), "storia": self._storia, "futuro": self._futuro,
                "pagina": self.pagina, "modalita": self.modalita, "prossimo": next(self._contatore_id)}

    def riprendi(self, stato):
        self.elementi = stato["elementi"]
        self._storia, self._futuro = stato["storia"], stato["futuro"]
        self._contatore_id = itertools.count(stato["prossimo"])
        self.pagina = min(stato["pagina"], len(self.doc) - 1)
        self.var_pagina.set(str(self.pagina + 1))
        if stato["modalita"] != self.modalita:
            self._imposta_modalita(stato["modalita"])
        self._aggiorna_lista()

    def annulla(self):
        self._chiudi_editor_testo(ridisegna=False)
        if self._storia:
            self._futuro.append(copy.deepcopy(self.elementi))
            self.elementi = self._storia.pop()
            if not self._elemento(self.selezionato):
                self.selezionato = None
            self._notifica()
        self.ridisegna()

    def ripeti(self):
        self._chiudi_editor_testo(ridisegna=False)
        if self._futuro:
            self._storia.append(copy.deepcopy(self.elementi))
            self.elementi = self._futuro.pop()
            if not self._elemento(self.selezionato):
                self.selezionato = None
            self._notifica()
        self.ridisegna()

    def _notifica(self):
        self._aggiorna_lista()
        if self.on_cambio:
            self.on_cambio(self.esporta_elementi())

    def esporta_elementi(self):
        """Elementi pronti per pdf_engine.apply_edits (senza i dati interni dell'editor)."""
        risultato = []
        for el in self.elementi:
            if el["tipo"] == "testo" and not el.get("testo", "").strip():
                continue
            if el["tipo"] == "sostituisci" and self._invariato(el):
                continue
            risultato.append({k: v for k, v in el.items() if k not in ("id", "font_pdf", "esatto", "_orig")})
        return risultato

    @staticmethod
    def _invariato(el):
        """Vero se una scritta originale è stata aperta ma non cambiata (allora non si tocca)."""
        orig = el.get("_orig")
        if not orig:
            return False
        chiavi = ("testo", "x", "y", "font", "size", "colore", "grassetto", "corsivo", "sottolineato",
                  "allinea", "opacita", "sfondo", "w", "a_capo", "h_min")
        return all(el.get(k) == orig.get(k) for k in chiavi)

    # ================================================================== PANNELLO DEGLI ELEMENTI
    def _descrizione(self, el):
        if el["tipo"] in TIPI_TESTO:
            testo = " ".join(el.get("testo", "").split()) or tr("(vuoto)")
            return testo if len(testo) <= 22 else testo[:21] + "…"
        if el["tipo"] == "immagine":
            nome = os.path.basename(el.get("percorso", ""))
            return nome if len(nome) <= 22 else nome[:21] + "…"
        return tr(NOMI_TIPO.get(el["tipo"], el["tipo"]))

    def _aggiorna_lista(self):
        for w in self.lista.winfo_children():
            w.destroy()
        self._righe_lista = {}
        pagine = sorted({el["page"] for el in self.elementi})
        if not pagine:
            ctk.CTkLabel(self.lista, text=tr("Nessuna modifica per ora.\n\nScegli uno strumento in alto e clicca "
                                          "sulla pagina, oppure passa a «Modifica testo» per cambiare le "
                                          "scritte del PDF."),
                         font=ctk.CTkFont(family=pop.FONT_TESTO, size=13), text_color=COLOR_TEXT_MUTED,
                         wraplength=260, justify="left").pack(padx=10, pady=20, anchor="w")
            return
        for pno in pagine:
            ctk.CTkLabel(self.lista, text=tr("Pagina {n}", n=pno + 1),
                         font=ctk.CTkFont(family=pop.FONT_TESTO, size=16, weight="bold"),
                         text_color=COLOR_TEXT_TITLE).pack(anchor="w", padx=8, pady=(12, 4))
            ctk.CTkFrame(self.lista, height=1, fg_color=COLOR_BORDER).pack(fill="x", padx=8, pady=(0, 8))
            for el in reversed([e for e in self.elementi if e["page"] == pno]):
                self._riga_lista(el)
        self._aggiorna_lista_selezione()

    def _riga_lista(self, el):
        riga = ctk.CTkFrame(self.lista, fg_color=pop.CREMA, corner_radius=10, border_width=2, border_color=pop.INCHIOSTRO)
        riga.pack(fill="x", padx=8, pady=3)
        maniglia = ctk.CTkLabel(riga, text="⠿", width=22, cursor="fleur", text_color=pop.INCHIOSTRO,
                                font=ctk.CTkFont(family="Segoe UI Symbol", size=16))
        maniglia.pack(side="left", padx=(6, 2), pady=8)
        icona = ctk.CTkLabel(riga, text=ICONE_TIPO.get(el["tipo"], "•"), width=30, height=30, corner_radius=4,
                             fg_color="#FFFFFF", text_color=pop.INCHIOSTRO, border_width=2, border_color=pop.INCHIOSTRO,
                             font=ctk.CTkFont(family="Segoe UI Symbol", size=15))
        icona.pack(side="left", padx=4)
        testo = ctk.CTkLabel(riga, text=self._descrizione(el), anchor="w", text_color=pop.INCHIOSTRO, width=150,
                             font=ctk.CTkFont(family=pop.FONT_TESTO, size=13))
        testo.pack(side="left", fill="x", expand=True, padx=6)
        elimina = ctk.CTkButton(riga, text="🗑", width=28, height=28, fg_color="transparent", hover_color=pop.GIALLO, border_width=0,
                                text_color=pop.ROSSO, font=ctk.CTkFont(family="Segoe UI Symbol", size=14),
                                command=lambda i=el["id"]: self.elimina(i))
        elimina.pack(side="right", padx=(0, 6))
        modifica = ctk.CTkButton(riga, text="✎", width=28, height=28, fg_color="transparent", hover_color=pop.GIALLO, border_width=0,
                                 text_color=pop.INCHIOSTRO, font=ctk.CTkFont(family="Segoe UI Symbol", size=14),
                                 command=lambda i=el["id"]: self.seleziona(i, scrivi=True))
        modifica.pack(side="right")
        Suggerimento(modifica, tr("Modifica"))
        Suggerimento(elimina, tr("Elimina"))
        for w in (riga, icona, testo):
            w.bind("<Button-1>", lambda e, i=el["id"]: self.seleziona(i))
        maniglia.bind("<ButtonPress-1>", lambda e, i=el["id"]: self._lista_inizia(i))
        maniglia.bind("<B1-Motion>", self._lista_trascina)
        maniglia.bind("<ButtonRelease-1>", self._lista_rilascia)
        self._righe_lista[el["id"]] = (riga, testo)

    def _aggiorna_lista_selezione(self):
        for el_id, (riga, _) in self._righe_lista.items():
            try:
                riga.configure(fg_color=pop.LIME if el_id == self.selezionato else pop.CREMA)
            except tk.TclError:
                pass

    def _lista_inizia(self, el_id):
        self._trascina_lista = {"id": el_id, "destinazione": None}

    def _riga_lista_sotto(self, y_root, pagina):
        for el_id, (riga, _) in self._righe_lista.items():
            el = self._elemento(el_id)
            if el and el["page"] == pagina and riga.winfo_rooty() <= y_root <= riga.winfo_rooty() + riga.winfo_height():
                return el_id
        return None

    def _lista_trascina(self, event):
        t = self._trascina_lista
        if not t:
            return
        el = self._elemento(t["id"])
        dest = self._riga_lista_sotto(event.y_root, el["page"]) if el else None
        t["destinazione"] = dest
        for el_id, (riga, _) in self._righe_lista.items():
            riga.configure(fg_color=pop.LIME if el_id == t["id"] else (pop.GIALLO if el_id == dest else pop.CREMA))

    def _lista_rilascia(self, event):
        t, self._trascina_lista = self._trascina_lista, None
        if not t or not t["destinazione"] or t["destinazione"] == t["id"]:
            self._aggiorna_lista_selezione()
            return
        self.sposta_in_lista(t["id"], t["destinazione"])

    def sposta_in_lista(self, el_id, dest_id):
        """Porta l'elemento el_id al posto di dest_id nell'ordine di sovrapposizione."""
        el, dest = self._elemento(el_id), self._elemento(dest_id)
        if not el or not dest or el["page"] != dest["page"] or el is dest:
            return
        self._salva_storia()
        posti = [i for i, e in enumerate(self.elementi) if e["page"] == el["page"]]
        ordine = [self.elementi[i] for i in posti]              # dal fondo al primo piano
        sopra = ordine.index(el) < ordine.index(dest)
        ordine.remove(el)
        ordine.insert(ordine.index(dest) + (1 if sopra else 0), el)
        for i, e in zip(posti, ordine):
            self.elementi[i] = e
        self.selezionato = el["id"]
        self._notifica()
        self.ridisegna()

    def seleziona(self, el_id, scrivi=False):
        self._chiudi_editor_testo(ridisegna=False)
        el = self._elemento(el_id)
        if not el:
            return
        if el["page"] != self.pagina:
            self.vai_a_pagina(el["page"])
        if el["tipo"] == "sostituisci" and self.modalita != "modifica":
            self._imposta_modalita("modifica")
        self.selezionato = el_id
        self._carica_stile_da(el)
        self.ridisegna()
        self._aggiorna_lista_selezione()
        if scrivi and el["tipo"] in TIPI_TESTO:
            self._apri_editor_testo(el)

    def elimina(self, el_id):
        self._chiudi_editor_testo(ridisegna=False)
        el = self._elemento(el_id)
        if el is None:
            return
        self._salva_storia()
        self.elementi.remove(el)
        if self.selezionato == el_id:
            self.selezionato = None
        self._notifica()
        self.ridisegna()

    def rimuovi_tutto(self, chiedi=True):
        self._chiudi_editor_testo(ridisegna=False)
        if not self.elementi:
            return
        if chiedi and not messagebox.askyesno(tr("Modifica PDF"), tr("Vuoi togliere tutte le modifiche fatte?"),
                                              parent=self.winfo_toplevel()):
            return
        self._salva_storia()
        self.elementi = []
        self.selezionato = None
        self._notifica()
        self.ridisegna()

    # ================================================================== MODALITÀ, STRUMENTI E STILE
    def cambia_modalita(self, valore):
        self._chiudi_editor_testo(ridisegna=False)
        self._imposta_modalita(valore)
        self.selezionato = None
        self.ridisegna()
        self._aggiorna_lista_selezione()

    def _imposta_modalita(self, valore):
        self.modalita = "modifica" if valore == "modifica" else "aggiungi"
        self.strumento = "modifica_testo" if self.modalita == "modifica" else "seleziona"
        self._riga_sotto_mouse = None
        self._aggiorna_barra()

    def scegli_strumento(self, sid):
        self._chiudi_editor_testo(ridisegna=False)
        self.modalita = "aggiungi"
        if sid == "immagine":
            self.strumento = "seleziona"
            self._aggiorna_barra()
            self.ridisegna()
            self._inserisci_immagine()
            return
        self.strumento = sid
        if sid != "seleziona":
            self.selezionato = None
        self._aggiorna_barra()
        self.ridisegna()
        self._aggiorna_lista_selezione()

    def _aggiorna_barra(self):
        for valore, b in self._btn_modalita.items():
            attivo = valore == self.modalita
            b.configure(fg_color=COLOR_TEXT_TITLE if attivo else "#FFFFFF",
                        hover_color="#333333" if attivo else COLOR_HOVER,
                        text_color="#FFFFFF" if attivo else COLOR_TEXT_TITLE)
        gruppo = None
        if self.modalita == "aggiungi":
            gruppo = {"seleziona": "seleziona", "testo": "testo", "disegno": "matita", "evidenzia": "matita",
                      **{s: "forme" for s, _ in FORME}}.get(self.strumento)
        for nome, b in self._pulsanti_strumento.items():
            attivo = nome == gruppo
            b.configure(fg_color=COLOR_ATTIVO if attivo else "transparent",
                        border_width=2 if attivo else 0,
                        text_color=pop.INCHIOSTRO if (attivo or self.modalita == "aggiungi") else pop.GRIGIO_CHIARO)
        for b, attivo in ((self.btn_b, self.grassetto), (self.btn_i, self.corsivo), (self.btn_u, self.sottolineato)):
            b.configure(fg_color=COLOR_ATTIVO if attivo else "transparent", border_width=2 if attivo else 0)
        self.barra_colore.configure(fg_color=self.colore)
        self.barra_riempimento.configure(fg_color=self.riempimento or "#E5E7EB")
        self.btn_allinea.configure(text={"centro": "≡ ▾", "destra": "⯈ ▾"}.get(self.allinea, "☰ ▾"))
        self._aggiorna_suggerimento()
        cursore = {"seleziona": "arrow", "testo": "xterm", "modifica_testo": "arrow"}.get(self.strumento, "crosshair")
        self.canvas.configure(cursor=cursore)

    def _aggiorna_suggerimento(self, avviso=None):
        testo = avviso or tr(SUGGERIMENTI.get(self.strumento, ""))
        if not avviso and self.modalita == "modifica" and self.zoom and not self._righe_pagina() and not any(
                el["tipo"] == "sostituisci" and el["page"] == self.pagina for el in self.elementi):
            avviso = testo = (tr("⚠  Questa pagina non contiene testo modificabile (probabilmente è una scansione "
                              "o un'immagine). Puoi però aggiungere un testo nuovo con «Aggiungi»."))
        self.lbl_suggerimento.configure(text=testo, text_color=pop.INCHIOSTRO)
        self.banner.configure(fg_color=pop.ARANCIO if avviso else pop.CIANO, border_color=pop.INCHIOSTRO)

    def _imposta_colore(self, quale, colore):
        if quale == "colore":
            self.colore = colore or "#000000"
        else:
            self.riempimento = colore
        self._aggiorna_barra()
        self._stile_cambiato((quale,))

    def _imposta_allinea(self, valore):
        self.allinea = valore
        self._aggiorna_barra()
        self._stile_cambiato(("allinea",))

    def _commuta(self, attributo):
        setattr(self, attributo, not getattr(self, attributo))
        self._aggiorna_barra()
        self._stile_cambiato((attributo,))

    def _conferma_misure(self):
        """Applica la misura del testo e lo spessore scritti a mano. Un valore senza senso torna quello di prima."""
        for campo, var, minimo, massimo in (("size", self.var_size, 4, 300), ("spessore", self.var_spessore, 0.5, 100)):
            prima = self._misure_valide[campo]
            if var.get() == prima:
                continue
            valore = f"{self._numero(var.get(), float(prima), minimo, massimo):g}"
            var.set(valore)
            self._misure_valide[campo] = valore
            if float(valore) != float(prima):
                self._stile_cambiato((campo,))

    @staticmethod
    def _numero(valore, predefinito, minimo=0.5, massimo=500):
        try:
            v = float(str(valore).replace(",", ".").replace("%", ""))
            return max(minimo, min(massimo, v))
        except Exception:
            return predefinito

    def _stile_corrente(self):
        return {
            "colore": self.colore,
            "riempimento": self.riempimento,
            "spessore": self._numero(self.var_spessore.get(), 2),
            "font": self.var_font.get() or "Arial",
            "size": self._numero(self.var_size.get(), 14, 4, 300),
            "grassetto": self.grassetto,
            "corsivo": self.corsivo,
            "sottolineato": self.sottolineato,
            "allinea": self.allinea,
            "opacita": self._numero(self.var_opacita.get(), 100, 5, 100) / 100.0,
        }

    def _stile_cambiato(self, campi):
        """Applica lo stile scelto all'elemento selezionato (o al testo che si sta scrivendo)."""
        for campo, var in (("size", self.var_size), ("spessore", self.var_spessore)):
            if campo in campi and self._numero(var.get(), -1.0) >= 0:
                self._misure_valide[campo] = var.get()      # valore scelto dall'elenco
        self._conferma_misure()                             # e quello scritto a mano, se c'è
        stile = self._stile_corrente()
        if self._editor_testo is not None:
            el = self._elemento(self._editor_testo[1])
            if el:
                self._applica_stile(el, stile, campi)
                self._configura_editor(el)
                self._posiziona_editor()
                self._editor_testo[0].focus_set()
            return
        el = self._elemento(self.selezionato)
        if not el:
            return
        prima = copy.deepcopy(self.elementi)
        self._applica_stile(el, stile, campi)
        if self.elementi != prima:
            self._storia.append(prima)
            self._futuro.clear()
            self._notifica()
            self.ridisegna()

    @staticmethod
    def _applica_stile(el, stile, campi):
        if el["tipo"] in TIPI_TESTO:
            chiavi = ["colore", "font", "size", "grassetto", "corsivo", "sottolineato", "allinea", "opacita"]
            if "riempimento" in campi:
                el["sfondo"] = stile["riempimento"]
            if "font" in campi and stile["font"] != el.get("font"):
                # con un altro font le misure prese dal PDF originale non valgono più
                base = el.get("y", 0) + pdf_engine.metriche_testo(el)[0] * float(el.get("size", 14))
                el.pop("ascent", None)
                el.pop("interlinea", None)
                el["font"] = stile["font"]
                el["y"] = base - pdf_engine.metriche_testo(el)[0] * float(el.get("size", 14))
        elif el["tipo"] in ("rettangolo", "ellisse"):
            chiavi = ["colore", "riempimento", "spessore", "opacita"]
        elif el["tipo"] in TIPI_PUNTI:
            chiavi = ["colore", "spessore", "opacita"]
        elif el["tipo"] == "immagine":
            chiavi = ["opacita"]
        else:
            chiavi = []
        for k in chiavi:
            if k in campi:
                el[k] = stile[k]

    def _carica_stile_da(self, el):
        """Quando si seleziona un elemento, la barra mostra il suo stile."""
        if "colore" in el:
            self.colore = el["colore"]
        if el["tipo"] in ("rettangolo", "ellisse"):
            self.riempimento = el.get("riempimento")
        if el["tipo"] in TIPI_TESTO:
            self.riempimento = el.get("sfondo")
            nome = _nome_visibile(el.get("font"))
            valori = list(self.cb_font.cget("values"))
            if nome not in valori:
                self.cb_font.configure(values=valori + [nome])
            self.var_font.set(nome)
            self.var_size.set(f"{float(el.get('size', 14)):g}")
            self.grassetto = bool(el.get("grassetto"))
            self.corsivo = bool(el.get("corsivo"))
            self.sottolineato = bool(el.get("sottolineato"))
            self.allinea = el.get("allinea", "sinistra")
        if "spessore" in el:
            self.var_spessore.set(f"{float(el['spessore']):g}")
        self.var_opacita.set(f"{int(round(float(el.get('opacita', 1.0)) * 100))}%")
        self._misure_valide = {"size": self.var_size.get(), "spessore": self.var_spessore.get()}
        self._aggiorna_barra()

    # ================================================================== IMMAGINI
    def _inserisci_immagine(self):
        percorso = filedialog.askopenfilename(
            parent=self.winfo_toplevel(), title=tr("Scegli un'immagine"),
            filetypes=[(tr("Immagini"), "*.png *.jpg *.jpeg *.bmp *.webp *.gif *.tif *.tiff *.heic *.heif")])
        if percorso:
            self.aggiungi_immagine(percorso)

    def aggiungi_immagine(self, percorso):
        img = self._immagine_sorgente(percorso)
        if img is None:
            messagebox.showerror(tr("Immagine"), tr("Impossibile leggere questa immagine."), parent=self.winfo_toplevel())
            return None
        pagina = self.doc[self.pagina].rect
        w = min(200.0, pagina.width * 0.4)
        h = w * img.height / max(img.width, 1)
        x = (pagina.width - w) / 2
        cy = (self.canvas.canvasy(self.canvas.winfo_height() / 2) - self.oy) / self.ppp
        y = max(0, min(cy - h / 2, pagina.height - h))
        self._salva_storia()
        el = {"id": next(self._contatore_id), "tipo": "immagine", "page": self.pagina,
              "x": x, "y": y, "w": w, "h": h, "percorso": percorso, "opacita": 1.0}
        self.elementi.append(el)
        self.selezionato = el["id"]
        self.strumento = "seleziona"
        self._aggiorna_barra()
        self._notifica()
        self.ridisegna()
        return el

    # ================================================================== TESTO
    def _configura_editor(self, el):
        box = self._editor_testo[0]
        f = self._font_tk(el)
        _, interlinea = pdf_engine.metriche_testo(el)
        extra = max(0, int(round(interlinea * float(el.get("size", 14)) * self.ppp - f.metrics("linespace"))))
        box.configure(font=f, fg=el.get("colore", "#000000"), insertbackground=el.get("colore", "#000000"),
                      wrap="word" if el.get("a_capo") else "none", spacing3=extra,
                      bg=el.get("sfondo") or "#FFFFFF")
        box.tag_configure("tutto", justify={"centro": "center", "destra": "right"}.get(el.get("allinea"), "left"))
        box.tag_add("tutto", "1.0", "end")

    def _posiziona_editor(self):
        """Mette il campo di scrittura esattamente sopra il testo e aggiorna la cornice con le maniglie."""
        if not self._editor_testo or self._editor_testo[0] is None:
            return
        box, el_id = self._editor_testo
        el = self._elemento(el_id)
        if not el:
            return
        el["testo"] = box.get("1.0", "end-1c")
        box.tag_add("tutto", "1.0", "end")
        size = float(el.get("size", 14))
        ascent, interlinea = pdf_engine.metriche_testo(el)
        f = self._font_tk(el)
        x0, _, x1, y1 = self._bbox_pixel(el)
        _, base = self.a_pixel(0, el["y"] + ascent * size)
        top = base - f.metrics("ascent")
        larghezza = x1 - x0
        if not el.get("a_capo"):
            larghezza = max(larghezza, max(f.measure(r) for r in el["testo"].split("\n")) + f.measure("M"))
        larghezza = max(larghezza, f.measure("M") * 2)
        altezza = max(y1 - top, f.metrics("linespace"))
        try:
            n = box.count("1.0", "end", "displaylines")
            n = n[0] if isinstance(n, tuple) else n
            altezza = max(altezza, (n or 1) * interlinea * size * self.ppp)
        except Exception:
            pass
        self.canvas.coords("editor_finestra", x0, top)
        self.canvas.itemconfigure("editor_finestra", width=int(larghezza) + 2, height=int(altezza) + 2)
        self._disegna_selezione()

    def _apri_editor_testo(self, el, prima=None):
        """Si scrive nell'elemento. 'prima' sono gli elementi a cui torna Annulla: quelli di adesso,
        oppure quelli di prima che il testo nuovo venisse aggiunto."""
        self._chiudi_editor_testo(ridisegna=False)
        el = self._elemento(el["id"])
        if el is None:
            return
        self._prima_di_scrivere = copy.deepcopy(self.elementi) if prima is None else prima
        self.selezionato = el["id"]
        self._editor_testo = (None, el["id"])
        self.ridisegna()   # nasconde il testo disegnato: ora lo mostra il campo di scrittura
        box = tk.Text(self.canvas, bd=0, relief="flat", highlightthickness=0, undo=True, padx=0, pady=0,
                      width=1, height=1, cursor="xterm")
        box.insert("1.0", el.get("testo", ""))
        self._editor_testo = (box, el["id"])
        self._configura_editor(el)
        self.canvas.create_window(0, 0, window=box, anchor="nw", tags=("editor_testo", "editor_finestra"))
        self._posiziona_editor()
        box.bind("<KeyRelease>", lambda e: (self._posiziona_editor(), self._aggiorna_descrizione(el["id"])))
        box.bind("<Escape>", lambda e: (self._chiudi_editor_testo(), "break")[1])
        box.bind("<Control-Return>", lambda e: (self._chiudi_editor_testo(), "break")[1])
        box.focus_set()
        box.mark_set("insert", "end-1c")
        self._aggiorna_lista_selezione()

    def _aggiorna_descrizione(self, el_id):
        voce, el = self._righe_lista.get(el_id), self._elemento(el_id)
        if voce is not None and el is not None:
            voce[1].configure(text=self._descrizione(el))

    def _chiudi_editor_testo(self, ridisegna=True):
        """Conferma il testo scritto. Un testo nuovo vuoto, o una scritta originale lasciata uguale,
        vengono tolti (la pagina resta com'era)."""
        if self._editor_testo is None:
            return
        box, el_id = self._editor_testo
        self._editor_testo = None
        if box is None:
            return
        testo = box.get("1.0", "end-1c")
        box.destroy()
        self.canvas.delete("editor_testo")
        el = self._elemento(el_id)
        if el is not None:
            el["testo"] = testo
            if (el["tipo"] == "testo" and not testo.strip()) or (el["tipo"] == "sostituisci" and self._invariato(el)):
                self.elementi.remove(el)
                if self.selezionato == el_id:
                    self.selezionato = None
            self._storia_da(self._prima_di_scrivere)
            self._notifica()
        if ridisegna:
            self.ridisegna()

    def _nuovo_testo(self, x, y, w=None, h=None):
        self._chiudi_editor_testo(ridisegna=False)
        stile = self._stile_corrente()
        prima = copy.deepcopy(self.elementi)
        el = {"id": next(self._contatore_id), "tipo": "testo", "page": self.pagina, "x": x, "y": y, "testo": "",
              **{k: stile[k] for k in ("font", "size", "colore", "grassetto", "corsivo", "sottolineato",
                                       "allinea", "opacita")}}
        if stile["riempimento"]:
            el["sfondo"] = stile["riempimento"]
        if w:
            el.update({"w": w, "a_capo": True, "h_min": h or 0})
        else:
            el["w_min"] = 60.0
        self.elementi.append(el)
        self.selezionato = el["id"]
        # Dopo aver scritto si torna alla "manina", così il testo si può subito spostare o ridimensionare
        self.strumento = "seleziona"
        self._aggiorna_barra()
        self._apri_editor_testo(el, prima)
        return el

    def _nuovo_sostituisci(self, riga):
        """Trasforma una riga di testo del PDF in un elemento modificabile."""
        self._chiudi_editor_testo(ridisegna=False)
        prima = copy.deepcopy(self.elementi)
        size = float(riga["size"])
        el = {"id": next(self._contatore_id), "tipo": "sostituisci", "page": self.pagina,
              "orig_bbox": list(riga["bbox"]), "orig_base": riga["origine_y"], "orig_size": size,
              "x": riga["bbox"][0], "y": riga["origine_y"] - riga["ascent"] * size,
              "ascent": riga["ascent"], "interlinea": riga["interlinea"],
              "testo": riga["testo"], "font": riga["font"], "size": size, "colore": riga["colore"],
              "grassetto": riga["grassetto"], "corsivo": riga["corsivo"], "sottolineato": False,
              "allinea": "sinistra", "opacita": 1.0, "font_pdf": riga["font_pdf"], "esatto": riga["esatto"],
              "w_min": riga["bbox"][2] - riga["bbox"][0]}
        el["_orig"] = {k: v for k, v in el.items() if k != "_orig"}
        self.elementi.append(el)
        self.selezionato = el["id"]
        self._riga_sotto_mouse = None
        self._carica_stile_da(el)
        self._aggiorna_lista()
        self._apri_editor_testo(el, prima)
        if not riga["esatto"]:
            self._aggiorna_suggerimento(
                tr("⚠  Il font originale «{originale}» non è installato su questo computer: "
                   "il testo modificato userà {simile}, il più simile.", originale=riga['font_pdf'], simile=riga['font']))
        return el

    # ================================================================== MOUSE
    def _cursore(self, nome):
        mappa_win = {"nw": "size_nw_se", "se": "size_nw_se", "ne": "size_ne_sw", "sw": "size_ne_sw"}
        mappa_x11 = {"nw": "top_left_corner", "se": "bottom_right_corner", "ne": "top_right_corner",
                     "sw": "bottom_left_corner"}
        comuni = {"n": "sb_v_double_arrow", "s": "sb_v_double_arrow", "e": "sb_h_double_arrow",
                  "w": "sb_h_double_arrow", "p0": "crosshair", "p1": "crosshair"}
        cursore = {**comuni, **(mappa_win if self._finestra_win else mappa_x11)}.get(nome, nome)
        try:
            self.canvas.configure(cursor=cursore)
        except tk.TclError:
            self.canvas.configure(cursor="fleur")

    def _mouse_mosso(self, event):
        if self._trascina:
            return
        maniglia = self._maniglia_in(event)
        if maniglia:
            return self._cursore(maniglia)
        if self._sul_bordo_editor(event):
            return self._cursore("fleur")
        x, y = self.a_punti(event)
        if self.strumento == "modifica_testo":
            if self._elemento_in(x, y, solo_testo=True) is not None:
                self._imposta_riga_sotto(None)
                return self._cursore("fleur")
            riga = self._riga_in(x, y)
            self._imposta_riga_sotto(riga)
            return self._cursore("xterm" if riga else "arrow")
        if self.strumento in ("seleziona", "testo"):
            el = self._elemento_in(x, y)
            if el is not None and (self.strumento == "seleziona" or el["tipo"] in TIPI_TESTO):
                return self._cursore("fleur")
            return self._cursore("arrow" if self.strumento == "seleziona" else "xterm")

    def _inizia_trascinamento(self, event, x, y, solo_testo=False):
        """Selezione / spostamento / ridimensionamento. Restituisce True se ha preso un elemento."""
        maniglia = self._maniglia_in(event)
        if maniglia:
            el = self._elemento(self.selezionato)
            self._trascina = {"modo": "ridimensiona", "maniglia": maniglia, "el": el, "originale": copy.deepcopy(el),
                              "bbox": self._bbox_punti(el), "prima": copy.deepcopy(self.elementi), "mosso": False}
            return True
        el = self._elemento_in(x, y, solo_testo=solo_testo)
        if el is None:
            return False
        gia_selezionato = self.selezionato == el["id"]
        self.selezionato = el["id"]
        self._carica_stile_da(el)
        self._trascina = {"modo": "sposta", "el": el, "inizio": (x, y), "ultimo": (x, y), "mosso": False,
                          "prima": copy.deepcopy(self.elementi), "gia_selezionato": gia_selezionato}
        self._disegna_selezione()
        self._aggiorna_lista_selezione()
        return True

    def _mouse_premuto(self, event):
        self._trascina = None
        self._conferma_misure()          # prima che il clic scelga un altro elemento
        x, y = self.a_punti(event)
        if self._editor_testo is not None and self._editor_testo[0] is not None:
            # Mentre si scrive: le maniglie ridimensionano, la cornice sposta, un clic fuori conferma
            el = self._elemento(self._editor_testo[1])
            if el is not None and (self._maniglia_in(event) or self._sul_bordo_editor(event)):
                if not self._inizia_trascinamento(event, x, y) or not self._maniglia_in(event):
                    self._trascina = {"modo": "sposta", "el": el, "inizio": (x, y), "ultimo": (x, y), "mosso": False,
                                      "prima": copy.deepcopy(self.elementi), "gia_selezionato": False}
                self._trascina["scrivendo"] = True
                return
            self._chiudi_editor_testo()
            if self.strumento == "testo":
                return
        self.canvas.focus_set()

        if self.strumento == "modifica_testo":
            if self._inizia_trascinamento(event, x, y, solo_testo=True):
                return
            riga = self._riga_in(x, y)
            if riga is not None:
                self._nuovo_sostituisci(riga)
            else:
                self.selezionato = None
                self._disegna_selezione()
                self._aggiorna_lista_selezione()
            return

        if self.strumento == "seleziona":
            if not self._inizia_trascinamento(event, x, y):
                self.selezionato = None
                self._disegna_selezione()
                self._aggiorna_lista_selezione()
            return

        if self.strumento == "testo":
            if self._maniglia_in(event) or (self._elemento_in(x, y, solo_testo=True) is not None):
                self._inizia_trascinamento(event, x, y, solo_testo=True)
                return
            if self._dentro_pagina(event):
                self._trascina = {"modo": "nuovo_testo", "inizio": (x, y), "fine": (x, y)}
            return

        if not self._dentro_pagina(event):
            return
        stile = self._stile_corrente()
        el = {"id": next(self._contatore_id), "tipo": self.strumento, "page": self.pagina,
              "colore": stile["colore"], "spessore": stile["spessore"], "opacita": stile["opacita"]}
        if self.strumento in TIPI_PUNTI:
            el["punti"] = [(x, y), (x, y)]
            if self.strumento == "evidenzia":
                el["colore"] = stile["colore"] if stile["colore"] not in ("#000000", "#FFFFFF") else "#FFFF00"
                el["spessore"] = max(stile["spessore"], 12)
        else:
            el.update({"x": x, "y": y, "w": 0, "h": 0})
            if self.strumento in ("rettangolo", "ellisse"):
                el["riempimento"] = stile["riempimento"]
        self._trascina = {"modo": "crea", "el": el, "inizio": (x, y), "prima": copy.deepcopy(self.elementi)}
        self.elementi.append(el)

    def _mouse_trascinato(self, event):
        t = self._trascina
        if not t:
            return
        x, y = self.a_punti(event)
        if t["modo"] == "nuovo_testo":
            t["fine"] = (x, y)
            self.canvas.delete("anteprima")
            (ax, ay), (bx, by) = self.a_pixel(*t["inizio"]), self.a_pixel(x, y)
            self.canvas.create_rectangle(ax, ay, bx, by, outline=COLOR_SELEZIONE, dash=(4, 3), tags="anteprima")
            return
        el = t["el"]
        if t["modo"] == "sposta":
            if not t["mosso"] and math.hypot(x - t["inizio"][0], y - t["inizio"][1]) * self.ppp < 3:
                return
            dx, dy = x - t["ultimo"][0], y - t["ultimo"][1]
            self._sposta(el, dx, dy)
            t["ultimo"] = (x, y)
            t["mosso"] = True
        elif t["modo"] == "ridimensiona":
            self._ridimensiona(t, x, y)
            t["mosso"] = True
        elif t["modo"] == "crea":
            x0, y0 = t["inizio"]
            if el["tipo"] in ("linea", "freccia"):
                el["punti"] = [(x0, y0), (x, y)]
            elif el["tipo"] in ("disegno", "evidenzia"):
                ultimo = el["punti"][-1]
                if abs(x - ultimo[0]) + abs(y - ultimo[1]) > 1.5 / self.ppp:
                    el["punti"].append((x, y))
            else:
                el["x"], el["y"] = min(x0, x), min(y0, y)
                el["w"], el["h"] = abs(x - x0), abs(y - y0)
        if t.get("scrivendo") and self._editor_testo and self._editor_testo[0] is not None:
            self._configura_editor(el)
        self.ridisegna()

    def _ridimensiona(self, t, x, y):
        el, orig, nome = t["el"], t["originale"], t["maniglia"]
        if nome in ("p0", "p1"):
            punti = list(el["punti"])
            punti[0 if nome == "p0" else -1] = (x, y)
            el["punti"] = punti
            return
        bx0, by0, bx1, by1 = t["bbox"]
        minimo = 8.0
        x0, y0, x1, y1 = bx0, by0, bx1, by1
        if "w" in nome:
            x0 = min(x, bx1 - minimo)
        if "e" in nome:
            x1 = max(x, bx0 + minimo)
        if "n" in nome:
            y0 = min(y, by1 - minimo)
        if "s" in nome:
            y1 = max(y, by0 + minimo)
        if el["tipo"] == "immagine" and len(nome) == 2:
            # dagli angoli le immagini mantengono le proporzioni
            fattore = max((x1 - x0) / max(bx1 - bx0, 1), (y1 - y0) / max(by1 - by0, 1))
            w, h = (bx1 - bx0) * fattore, (by1 - by0) * fattore
            x0 = bx1 - w if "w" in nome else bx0
            y0 = by1 - h if "n" in nome else by0
            x1, y1 = x0 + w, y0 + h
        if el["tipo"] in TIPI_TESTO:
            # Il riquadro del testo cambia misura e il testo va a capo dentro di esso
            el["x"] = x0
            el["w"], el["a_capo"] = x1 - x0, True
            el.pop("w_min", None)
            if "n" in nome:
                el["y"] = y0
            if "n" in nome or "s" in nome:
                el["h_min"] = y1 - y0
        elif el["tipo"] in TIPI_PUNTI:
            sx, sy = (x1 - x0) / max(bx1 - bx0, 1e-6), (y1 - y0) / max(by1 - by0, 1e-6)
            el["punti"] = [(x0 + (px - bx0) * sx, y0 + (py - by0) * sy) for px, py in orig["punti"]]
        else:
            el["x"], el["y"], el["w"], el["h"] = x0, y0, x1 - x0, y1 - y0

    def _mouse_rilasciato(self, event):
        t, self._trascina = self._trascina, None
        self.canvas.delete("anteprima")
        if not t:
            return
        if t["modo"] == "nuovo_testo":
            (ax, ay), (bx, by) = t["inizio"], t["fine"]
            if abs(bx - ax) * self.ppp > 12 and abs(by - ay) * self.ppp > 8:
                self._nuovo_testo(min(ax, bx), min(ay, by), abs(bx - ax), abs(by - ay))
            else:
                size = self._stile_corrente()["size"]
                self._nuovo_testo(ax, max(0, ay - size * 0.6))
            return
        el = t["el"]
        scrivendo = t.get("scrivendo") and self._editor_testo and self._editor_testo[0] is not None
        if t["modo"] == "crea":
            x0, y0, x1, y1 = self._bbox_punti(el)
            troppo_piccolo = (x1 - x0) < 3 and (y1 - y0) < 3
            pochi_punti = el["tipo"] in ("disegno", "evidenzia") and len(el["punti"]) < 3
            if (troppo_piccolo and el["tipo"] not in ("disegno", "evidenzia")) or pochi_punti:
                self.elementi.remove(el)
                self.ridisegna()
                return
            self._storia.append(t["prima"])
            self._futuro.clear()
            if el["tipo"] not in ("disegno", "evidenzia"):
                # forma finita: resta selezionata e si torna alla manina per spostarla o ridimensionarla
                self.selezionato = el["id"]
                self.strumento = "seleziona"
                self._aggiorna_barra()
        elif not t["mosso"]:
            # semplice clic: su un testo già selezionato si comincia a scrivere
            if t.get("gia_selezionato") and el["tipo"] in TIPI_TESTO and not scrivendo:
                self._apri_editor_testo(el)
            elif scrivendo:
                self._editor_testo[0].focus_set()
            return
        elif not scrivendo:            # mentre si scrive lo spostamento fa parte della stessa modifica
            self._storia.append(t["prima"])
            self._futuro.clear()
        self._notifica()
        self.ridisegna()
        if scrivendo:
            self._editor_testo[0].focus_set()

    def _doppio_clic(self, event):
        if self._editor_testo is not None:
            return
        x, y = self.a_punti(event)
        el = self._elemento_in(x, y, solo_testo=True)
        if el:
            self.seleziona(el["id"], scrivi=True)

    # ================================================================== TASTIERA E AZIONI
    def _tastiera_libera(self, event):
        """Vero se il tasto non è destinato a un campo di testo e l'editor è visibile."""
        return (self._editor_testo is None and self.winfo_ismapped()
                and not isinstance(event.widget, (tk.Entry, tk.Text)))

    def _tasto_elimina(self, event):
        if self._tastiera_libera(event):
            self.elimina_selezionato()

    def _tasto_annulla(self, event):
        if self._tastiera_libera(event):
            self.annulla()

    def _tasto_ripeti(self, event):
        if self._tastiera_libera(event):
            self.ripeti()

    def _tasto_freccia(self, event, dx, dy):
        el = self._elemento(self.selezionato)
        if not el or not self._tastiera_libera(event):
            return
        passo = 10 if event.state & 0x0001 else 1
        self._salva_storia()
        self._sposta(el, dx * passo, dy * passo)
        self._notifica()
        self.ridisegna()

    def _tasto_esc(self, event):
        if not self.winfo_ismapped():
            return
        if self._editor_testo is not None:
            self._chiudi_editor_testo()
        else:
            self.selezionato = None
            self._disegna_selezione()
            self._aggiorna_lista_selezione()

    def elimina_selezionato(self):
        self._chiudi_editor_testo(ridisegna=False)
        if self.selezionato is not None:
            self.elimina(self.selezionato)

    def _salva(self):
        self._chiudi_editor_testo()
        if self.on_salva:
            self.on_salva(self.esporta_elementi())

    def _indietro(self):
        self._chiudi_editor_testo()
        if self.esporta_elementi() and not messagebox.askyesno(
                tr("Modifica PDF"), tr("Le modifiche non salvate andranno perse. Vuoi cambiare file?"),
                parent=self.winfo_toplevel()):
            return
        if self.on_indietro:
            self.on_indietro()
