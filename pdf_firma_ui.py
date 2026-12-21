# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
"""
Schermate di "Firma PDF" (v6.6); il motore è in pdf_firma.py.

  - FinestraFirma: crea firma, iniziali e timbro (scritti, disegnati o da immagine);
  - EditorFirma: le pagine con i campi da trascinare. Riusa l'editor di "Modifica PDF"
    (disegno, trascinamento, annulla/ripeti, zoom, scrittura dei testi) con un altro pannello.
"""
import copy
import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk
from PIL import Image, ImageDraw, ImageOps, ImageTk

import pdf_editor
import pdf_engine
import pdf_firma
import pop_stile as pop
from lingua import tr

try:
    from tkinterdnd2 import DND_FILES
except Exception:
    DND_FILES = None

# Campi da mettere sulla pagina: (codice, nome, icona o lettere, colore)
CAMPI = [
    ("firma", "Firma", "sign", pop.LILLA),
    ("iniziali", "Iniziali", None, pop.CIANO),
    ("data", "Data", "calendar", pop.GIALLO),
    ("nome", "Nome", "Aa", pop.VERDE),
    ("testo", "Testo", "T", pop.BLU),
    ("timbro", "Timbro", "stamp", pop.ARANCIO),
]
ICONE_CAMPI = ("sign", "calendar", "stamp")
NOMI_TIPI = {"firma": "Firma", "iniziali": "Iniziali", "timbro": "Timbro"}
TITOLI_MODIFICA = {"firma": "Modifica la firma", "iniziali": "Modifica le iniziali", "timbro": "Modifica il timbro"}
INVITI = {"firma": "＋  Crea la tua firma", "iniziali": "＋  Crea le tue iniziali", "timbro": "＋  Aggiungi il tuo timbro"}
MODI = [("scrivi", "Scrivi", "edit"), ("disegna", "Disegna", "sign"), ("immagine", "Immagine", "upload")]
FILETYPES_FIRMA = "*.png *.jpg *.jpeg *.bmp *.webp *.gif *.tif *.tiff *.heic *.heif"
SPESSORE_PENNA = 3.2


def _adatta(img, larg, alt):
    """Copia dell'immagine che sta in larg x alt pixel."""
    k = min(larg / img.width, alt / img.height)
    return img.resize((max(1, round(img.width * k)), max(1, round(img.height * k))), Image.Resampling.LANCZOS)


def _foto_ctk(img, larg, alt):
    """CTkImage che sta in larg x alt, nitida anche con lo zoom di Windows."""
    img = _adatta(img, larg * 2, alt * 2)
    return ctk.CTkImage(light_image=img, dark_image=img, size=(img.width / 2, img.height / 2))


def _foto_vuota():
    return _foto_ctk(Image.new("RGBA", (2, 2), (0, 0, 0, 0)), 1, 1)


def _apri_firma(percorso):
    with Image.open(percorso) as img:
        return img.convert("RGBA")


# =========================================================================
# FINESTRA "LA TUA FIRMA"
# =========================================================================
class FinestraFirma(ctk.CTkToplevel):
    LARG, ALT = 740, 290        # riquadro centrale

    def __init__(self, app, archivio, tipo="firma", al_termine=None, modifica=None):
        """modifica: voce dell'archivio da riaprire com'era; senza, si crea una firma nuova."""
        super().__init__(app)
        self.modifica = modifica
        self.voce = None                   # ciò che è stato salvato
        self.come_nuova = modifica is None
        titolo = tr(TITOLI_MODIFICA[tipo]) if modifica else tr("La tua firma")
        self.title(titolo)
        try:
            if sys.platform == "win32":            # stessa icona dell'app
                self.iconbitmap(os.path.join(getattr(sys, "_MEIPASS", pdf_engine.APP_DIR), "Icona.ico"))
        except tk.TclError:
            pass
        self.configure(fg_color=pop.CARTA)
        self.resizable(False, False)
        self.transient(app)
        self.archivio, self._al_termine = archivio, al_termine
        self._s = pop._scala(app)
        self.tipo = tipo
        self.stato = {t: {"modo": "immagine" if t == "timbro" else "scrivi", "stile": pdf_firma.STILI[0][0],
                          "tratti": [], "sorgente": None, "togli": True, "colore": pdf_firma.COLORI[0],
                          "colore_foto": False} for t in pdf_firma.TIPI}     # colore_foto: False = colori originali
        self._toccati = set()
        self._viste = {tipo}               # schede aperte
        self._timer = None
        self._foto = {}
        self._celle = {}

        self.var_nome = tk.StringVar()     # una firma nuova parte vuota
        self.var_iniziali = tk.StringVar()
        # Con la prima firma si creano anche le iniziali; poi ognuna si cambia per conto suo
        self._con_iniziali = not modifica and not archivio.elenco("iniziali")
        self._iniziali_auto = True         # seguono il nome finché non si scrivono a mano
        self._da_programma = False
        self.var_ricorda = tk.BooleanVar(value=modifica["ricorda"] if modifica else archivio.ricorda)
        if modifica:
            self._riapri(modifica)

        ctk.CTkLabel(self, text=titolo, font=pop.font_titolo(24), text_color=pop.INCHIOSTRO).pack(
            anchor="w", padx=24, pady=(16, 6))
        self.var_nome.trace_add("write", lambda *_: self._nome_cambiato())
        self.var_iniziali.trace_add("write", lambda *_: self._iniziali_cambiate())
        self._entry = None
        self._costruisci_scelte()
        self.corpo = ctk.CTkFrame(self, fg_color="transparent", width=self.LARG, height=self.ALT)
        self.corpo.pack(padx=24)
        self.corpo.pack_propagate(False)
        self.corpo.grid_propagate(False)
        self._costruisci_fondo()

        self._mostra()
        self.bind("<Escape>", lambda e: self.destroy())
        self.bind("<Return>", lambda e: self.applica())
        self.update_idletasks()
        x = app.winfo_rootx() + (app.winfo_width() - self.winfo_reqwidth()) // 2
        y = app.winfo_rooty() + max(0, (app.winfo_height() - self.winfo_reqheight()) // 2)
        tk.Toplevel.geometry(self, f"+{max(0, x)}+{max(0, y)}")
        self.after(150, self._prendi)

    def _riapri(self, voce):
        """Rimette la finestra com'era quando la firma è stata fatta."""
        st, r = self.st, voce.get("ricetta")
        if r is None:                      # fatta prima che si ricordasse come: si parte dall'immagine
            st.update(modo="immagine", sorgente=self.archivio.sorgente(voce))
            st["togli"] = st["sorgente"].getchannel("A").getextrema()[0] < 128
            return
        st["modo"] = r["modo"]
        if r.get("colore"):
            st.update(colore=r["colore"], colore_foto=r["modo"] == "immagine")
        if r["modo"] == "scrivi":
            st["stile"] = r["stile"]
            (self.var_iniziali if self.tipo == "iniziali" else self.var_nome).set(r["testo"])
        elif r["modo"] == "disegna":
            st["tratti"] = [[(x * self._s, y * self._s) for x, y in t] for t in r["tratti"]]
        else:
            st.update(sorgente=self.archivio.sorgente(voce), togli=bool(r.get("togli", True)))

    def _ricetta(self, tipo):
        """Come è fatta la firma (per poterla riaprire) e l'immagine di partenza, se c'è."""
        st = self.stato[tipo]
        r = {"modo": st["modo"], "colore": st["colore"]}
        if st["modo"] == "scrivi":
            return dict(r, testo=self._testo(tipo), stile=st["stile"]), None
        if st["modo"] == "disegna":        # misure senza lo zoom di Windows, che può cambiare
            return dict(r, tratti=[[(round(x / self._s, 1), round(y / self._s, 1)) for x, y in t] for t in st["tratti"]]), None
        return dict(r, colore=st["colore"] if st["colore_foto"] else None, togli=st["togli"]), st["sorgente"]

    def _prendi(self):
        try:
            self.grab_set()
            self.lift()
            (self._entry or self).focus_set()
        except tk.TclError:
            pass

    def _campi_testo(self):
        """Il testo da scrivere con i sei stili: c'è solo quello che cambia il risultato."""
        riga = ctk.CTkFrame(self.corpo, fg_color="transparent")
        riga.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 7))
        riga.grid_columnconfigure(0, weight=1)
        campi = [(tr("Nome e cognome"), self.var_nome, 560), (tr("Iniziali"), self.var_iniziali, 150)]
        if self.tipo == "iniziali":
            campi = campi[1:]
        elif not self._con_iniziali:
            campi = campi[:1]
        for c, (testo, var, larg) in enumerate(campi):
            sinistra = 14 if c else 0
            ctk.CTkLabel(riga, text=testo, font=pop.font(13, True), height=22).grid(row=0, column=c, sticky="w",
                                                                                 padx=(sinistra, 0))
            e = ctk.CTkEntry(riga, textvariable=var, width=larg, height=38, font=pop.font(14))
            e.grid(row=1, column=c, sticky="ew", padx=(sinistra, 0))
            if c == 0:
                self._entry = e

    def _costruisci_scelte(self):
        riga = ctk.CTkFrame(self, fg_color="transparent", height=12)
        riga.pack(fill="x", padx=24, pady=(0, 0) if self.modifica else (2, 8))
        self._btn_tipi = {}
        for t in () if self.modifica else pdf_firma.TIPI:      # si modifica una cosa alla volta
            b = ctk.CTkButton(riga, text=tr(NOMI_TIPI[t]), width=10, height=30, corner_radius=15, border_width=2,
                              border_color=pop.INCHIOSTRO, font=pop.font(13, True), command=lambda t=t: self._scegli_tipo(t))
            b.pack(side="left", padx=(0, 8))
            self._btn_tipi[t] = b
        riga = ctk.CTkFrame(self, fg_color="transparent")
        riga.pack(fill="x", padx=24, pady=(0, 8))
        self._btn_modi = {}
        for i, (m, testo, ico) in enumerate(MODI):
            riga.grid_columnconfigure(i, weight=1, uniform="modi")
            b = ctk.CTkButton(riga, text=tr(testo), image=pop.icona(ico, 18), compound="left", height=38, corner_radius=11,
                              border_width=2, border_color=pop.INCHIOSTRO, text_color=pop.INCHIOSTRO,
                              font=pop.font(14, True), command=lambda m=m: self._scegli_modo(m))
            b.grid(row=0, column=i, sticky="ew", padx=(10 if i else 0, 0))
            self._btn_modi[m] = b

    def _costruisci_fondo(self):
        fondo = ctk.CTkFrame(self, fg_color="transparent")
        fondo.pack(fill="x", padx=24, pady=(12, 18))
        if self.modifica:
            azioni = ctk.CTkFrame(self, fg_color="transparent")
            azioni.pack(fill="x", padx=24, pady=(0, 18))
            fondo.pack_configure(pady=(12, 10))
            pop.Pulsante(azioni, testo=tr("Salva modifiche"), comando=self.applica, colore=pop.LIME, altezza=44, larghezza=210,
                         dim_font=16, ombra=4, raggio=12, titolo=True).pack(side="right")
            pop.Pulsante(azioni, testo=tr("Salva come nuova") if self.tipo != "timbro" else tr("Salva come nuovo"),
                         comando=lambda: self.applica(come_nuova=True), colore=pop.CARTA, altezza=44, larghezza=200,
                         dim_font=14, ombra=4, raggio=12).pack(side="right", padx=(0, 12))
        else:
            pop.Pulsante(fondo, testo=tr("Applica"), comando=self.applica, colore=pop.LIME, altezza=44, larghezza=140,
                         dim_font=16, ombra=4, raggio=12, titolo=True).pack(side="right")
        ctk.CTkLabel(fondo, text=tr("Colore"), font=pop.font(13, True)).pack(side="left", padx=(0, 8))
        self._btn_originale = ctk.CTkButton(fondo, text=tr("Originale"), width=10, height=28, corner_radius=14,
                                            border_width=2, border_color=pop.INCHIOSTRO, text_color=pop.INCHIOSTRO,
                                            font=pop.font(12, True), command=lambda: self._scegli_colore(None))
        lato = round(32 * self._s)
        ultimo = len(pdf_firma.COLORI) - 1
        self._colori = tk.Canvas(fondo, width=lato * (ultimo + 1), height=lato, bg=pop.CARTA, highlightthickness=0,
                                 cursor="hand2")
        self._colori.pack(side="left")
        self._colori.bind("<ButtonRelease-1>", lambda e: self._scegli_colore(
            pdf_firma.COLORI[max(0, min(ultimo, int(e.x // lato)))]))
        ctk.CTkSwitch(fondo, text=tr("Ricorda su questo computer"), variable=self.var_ricorda, onvalue=True,
                      offvalue=False, font=pop.font(13, True)).pack(side="left", padx=(18, 0))

    # ---------------------------------------------------------------- scelte
    @property
    def st(self):
        return self.stato[self.tipo]

    @property
    def colore(self):
        return self.st["colore"]

    @property
    def _colore_foto(self):
        return self.st["colore_foto"]

    def _imposta(self, **valori):
        """Cambia la scheda aperta. Le iniziali seguono la firma finché non si apre la loro scheda."""
        self.st.update(valori)
        self._toccati.add(self.tipo)
        if self.tipo == "firma" and "iniziali" not in self._viste:
            self.stato["iniziali"].update(valori)

    def _nome_cambiato(self):
        if self._iniziali_auto:
            self._da_programma = True
            self.var_iniziali.set(pdf_firma.iniziali_da_nome(self.var_nome.get()))
            self._da_programma = False
        self._toccati.add("firma")
        self._testo_cambiato()

    def _iniziali_cambiate(self):
        if not self._da_programma:
            self._iniziali_auto = False
            self._toccati.add("iniziali")
            self._testo_cambiato()

    def _testo_cambiato(self):
        if self._timer:
            self.after_cancel(self._timer)
        self._timer = self.after(150, self._aggiorna_stili)

    def _scegli_tipo(self, tipo):
        self.tipo = tipo
        self._viste.add(tipo)
        self._mostra()

    def _scegli_modo(self, modo):
        if self.st["modo"] != modo:
            self.st["modo"] = modo
            self._toccati.add(self.tipo)
        self._mostra()

    def _scegli_colore(self, colore):
        if self.st["modo"] != "immagine":
            self._imposta(colore=colore)
        else:
            self.st.update(colore=colore or self.colore, colore_foto=colore is not None)
            self._toccati.add(self.tipo)
        self._mostra()

    def _scegli_stile(self, stile):
        self._imposta(stile=stile)
        self._aggiorna_stili()

    # ---------------------------------------------------------------- disegno della finestra
    def _mostra(self):
        for t, b in self._btn_tipi.items():
            scelto = t == self.tipo
            b.configure(fg_color=pop.INCHIOSTRO if scelto else pop.CARTA, text_color="#FFFFFF" if scelto else pop.INCHIOSTRO,
                        hover_color="#333333" if scelto else pop.CREMA)
        for m, b in self._btn_modi.items():
            scelto = m == self.st["modo"]
            b.configure(fg_color=pop.LIME if scelto else pop.CARTA, hover_color=pop.LIME_SCURO if scelto else pop.CREMA,
                        state="disabled" if self.tipo == "timbro" and m != "immagine" else "normal")
        self._disegna_colori()
        self._celle = {}
        self._entry = None
        for w in self.corpo.winfo_children():
            w.destroy()
        for c in (0, 1):
            self.corpo.grid_columnconfigure(c, weight=1, uniform="meta")
        for r in range(4):                 # scrivi: il testo e tre righe di stili; immagine: una riga sola
            self.corpo.grid_rowconfigure(r, weight=int((r > 0) == (self.st["modo"] == "scrivi")))
        {"scrivi": self._corpo_scrivi, "disegna": self._corpo_disegna, "immagine": self._corpo_immagine}[self.st["modo"]]()

    def _disegna_colori(self):
        foto = self.st["modo"] == "immagine"
        if foto:
            self._btn_originale.configure(fg_color=pop.CARTA if self._colore_foto else pop.LIME, hover_color=pop.LIME_SCURO)
            self._btn_originale.pack(side="left", padx=(0, 4), before=self._colori)
        else:
            self._btn_originale.pack_forget()
        lato, quanti = round(32 * self._s), len(pdf_firma.COLORI)
        u = lato * 4
        img = Image.new("RGB", (u * quanti, u), pop.CARTA)
        d = ImageDraw.Draw(img)

        def cerchio(i, bordo, colore):
            d.ellipse((i * u + u * bordo, u * bordo, (i + 1) * u - u * bordo, u - u * bordo), fill=colore)

        for i, colore in enumerate(pdf_firma.COLORI):
            if colore == self.colore and (self._colore_foto or not foto):
                cerchio(i, .02, pop.INCHIOSTRO)
                cerchio(i, .09, pop.CARTA)
            cerchio(i, .17, colore)
        self._foto["colori"] = ImageTk.PhotoImage(img.resize((lato * quanti, lato), Image.Resampling.LANCZOS))
        self._colori.delete("all")
        self._colori.create_image(0, 0, image=self._foto["colori"], anchor="nw")

    # --- scrivi
    def _corpo_scrivi(self):
        self._campi_testo()
        for i, (stile, *_) in enumerate(pdf_firma.STILI):
            cella = ctk.CTkFrame(self.corpo, corner_radius=11, border_width=2, border_color=pop.INCHIOSTRO)
            cella.grid(row=1 + i // 2, column=i % 2, sticky="nsew", padx=(5, 0) if i % 2 else (0, 5), pady=3)
            cella.pack_propagate(False)
            pallino = ctk.CTkLabel(cella, text="", width=26, font=ctk.CTkFont(family="Segoe UI Symbol", size=20))
            pallino.pack(side="left", padx=(12, 6))
            firma = ctk.CTkLabel(cella, text="", anchor="w")
            firma.pack(side="left", fill="both", expand=True, padx=(0, 10), pady=5)
            for w in (cella, pallino, firma):
                w.configure(cursor="hand2")
                w.bind("<Button-1>", lambda e, s=stile: self._scegli_stile(s))
            self._celle[stile] = (cella, pallino, firma)
        self._aggiorna_stili()
        self._entry.focus_set()

    def _testo(self, tipo=None):
        return (self.var_iniziali if (tipo or self.tipo) == "iniziali" else self.var_nome).get().strip()

    def _aggiorna_stili(self):
        self._timer = None
        testo = self._testo()
        for stile, (cella, pallino, firma) in self._celle.items():
            scelto = stile == self.st["stile"]
            fondo = pop.LIME if scelto else pop.CREMA
            cella.configure(fg_color=fondo)
            pallino.configure(text="◉" if scelto else "○", text_color=pop.INCHIOSTRO, fg_color=fondo)
            try:
                img = pdf_firma.firma_scritta(testo or (tr("Firma") if self.tipo == "firma" else "AB"), stile, self.colore if testo else pop.GRIGIO_CHIARO, px=110)
                foto, scritta = _foto_ctk(img, 270, 48), ""
            except pdf_engine.PdfSuiteError:
                foto, scritta = _foto_vuota(), tr("Non adatto a questo nome")
            firma.configure(image=foto, text=scritta, font=pop.font(12), text_color=pop.GRIGIO, fg_color=fondo)
            self._foto[stile] = foto

    # --- disegna
    def _corpo_disegna(self):
        cornice = ctk.CTkFrame(self.corpo, fg_color=pop.CREMA, corner_radius=12, border_width=2, border_color=pop.INCHIOSTRO)
        cornice.pack(fill="both", expand=True)
        self.tela = t = tk.Canvas(cornice, bg=pop.CREMA, highlightthickness=0, cursor="pencil")
        t.pack(fill="both", expand=True, padx=8, pady=8)
        ctk.CTkButton(cornice, text=tr("Cancella"), width=10, height=30, corner_radius=10, border_width=2,
                      fg_color=pop.CARTA, hover_color=pop.GIALLO, border_color=pop.INCHIOSTRO, text_color=pop.INCHIOSTRO,
                      font=pop.font(12, True), command=self._cancella_disegno).place(relx=1.0, x=-12, y=12, anchor="ne")
        t.bind("<ButtonPress-1>", self._penna_giu)
        t.bind("<B1-Motion>", self._penna_muovi)
        t.bind("<Configure>", lambda e: self._disegna_tratti())

    def _disegna_tratti(self):
        t = self.tela
        t.delete("all")
        h, w = t.winfo_height(), t.winfo_width()
        t.create_line(w * .08, h * .78, w * .92, h * .78, fill="#D8CFB4", width=2, dash=(6, 5))
        t.create_text(8, h - 6, anchor="sw", fill=pop.GRIGIO, font=(pop.FONT_TESTO, -round(12 * self._s)),
                      text=tr("Firma qui con il mouse, il touchpad o la penna"))
        for tratto in self.st["tratti"]:
            self._linea(tratto)

    def _linea(self, punti):
        sp = SPESSORE_PENNA * self._s
        if len(punti) == 1:
            x, y = punti[0]
            self.tela.create_oval(x - sp / 2, y - sp / 2, x + sp / 2, y + sp / 2, fill=self.colore, outline="")
        else:
            self.tela.create_line(*[v for p in punti for v in p], fill=self.colore, width=sp, capstyle="round",
                                  joinstyle="round")

    def _penna_giu(self, e):
        self.focus_set()
        self._toccati.add(self.tipo)
        self.st["tratti"].append([(e.x, e.y)])
        self._linea([(e.x, e.y)])

    def _penna_muovi(self, e):
        if not self.st["tratti"]:
            return
        tratto = self.st["tratti"][-1]
        x = max(0, min(e.x, self.tela.winfo_width()))
        y = max(0, min(e.y, self.tela.winfo_height()))
        if abs(x - tratto[-1][0]) + abs(y - tratto[-1][1]) < 2:
            return
        tratto.append((x, y))
        self._linea(tratto[-2:])

    def _cancella_disegno(self):
        self.st["tratti"] = []
        self._disegna_tratti()

    # --- immagine
    def _corpo_immagine(self):
        sx = ctk.CTkFrame(self.corpo, fg_color=pop.CREMA, corner_radius=12, border_width=2, border_color=pop.INCHIOSTRO)
        sx.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        centro = ctk.CTkFrame(sx, fg_color="transparent")
        centro.place(relx=0.5, rely=0.5, anchor="center")
        pop.Pulsante(centro, testo=tr("Scegli immagine"), comando=self._scegli_immagine, colore=pop.LIME, altezza=42,
                     dim_font=14, ombra=4, icona="upload").pack()
        ctk.CTkLabel(centro, text=(tr("oppure trascina qui l'immagine del timbro") if self.tipo == "timbro"
                                   else tr("oppure trascina qui la foto della firma su un foglio")),
                     font=pop.font(12), text_color=pop.GRIGIO, wraplength=250).pack(pady=(10, 0))
        if DND_FILES:
            for w in (sx, centro, *centro.winfo_children()):
                try:
                    w.drop_target_register(DND_FILES)
                    w.dnd_bind("<<Drop>>", self._immagine_lasciata)
                except Exception:
                    break
        dx = ctk.CTkFrame(self.corpo, fg_color=pop.CARTA, corner_radius=12, border_width=2, border_color=pop.INCHIOSTRO)
        dx.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        ctk.CTkLabel(dx, text=tr("Risultato"), font=pop.font(13, True), height=22).pack(anchor="w", padx=14, pady=(8, 2))
        self._lbl_risultato = ctk.CTkLabel(dx, text="")
        self._lbl_risultato.pack(padx=14)
        self._var_togli = tk.BooleanVar(value=self.st["togli"])
        ctk.CTkSwitch(dx, text=tr("Togli lo sfondo bianco"), variable=self._var_togli, font=pop.font(13, True),
                      command=self._cambia_togli).pack(anchor="w", padx=14, pady=(8, 8))
        self._aggiorna_risultato()

    def _scegli_immagine(self):
        percorso = filedialog.askopenfilename(parent=self, title=tr("Scegli un'immagine"),
                                              filetypes=[(tr("Immagini"), FILETYPES_FIRMA)])
        if percorso:
            self.carica_immagine(percorso)

    def _immagine_lasciata(self, event):
        percorsi = list(self.tk.splitlist(event.data))
        if percorsi:
            self.after(10, lambda: self.carica_immagine(percorsi[0]))
        return event.action

    def carica_immagine(self, percorso):
        try:
            with Image.open(percorso) as img:
                sorgente = ImageOps.exif_transpose(img).convert("RGBA")
        except Exception:
            messagebox.showerror(tr("Immagine"), tr("Impossibile leggere questa immagine."), parent=self)
            return
        self.st["sorgente"] = sorgente
        self._toccati.add(self.tipo)
        self._aggiorna_risultato()

    def _cambia_togli(self):
        self.st["togli"] = bool(self._var_togli.get())
        self._toccati.add(self.tipo)
        self._aggiorna_risultato()

    def _aggiorna_risultato(self):
        larg, alt, q = 330, 128, 14
        fondo = Image.new("RGB", (larg * 2, alt * 2), "#FFFFFF")
        d = ImageDraw.Draw(fondo)
        for x in range(0, larg * 2, q):            # scacchiera: si vede che lo sfondo è trasparente
            for y in range(0, alt * 2, q):
                if (x // q + y // q) % 2:
                    d.rectangle((x, y, x + q - 1, y + q - 1), fill="#ECECEC")
        testo = ""
        if self.st["sorgente"] is not None:
            try:
                img = _adatta(self._crea(self.tipo), larg * 2 - 30, alt * 2 - 30)
                fondo.paste(img, ((fondo.width - img.width) // 2, (fondo.height - img.height) // 2), img)
            except pdf_engine.PdfSuiteError as e:
                testo = str(e)
        self._foto["risultato"] = ctk.CTkImage(light_image=fondo, dark_image=fondo, size=(larg, alt))
        self._lbl_risultato.configure(image=self._foto["risultato"], text=testo, font=pop.font(12, True), wraplength=290,
                                      text_color=pop.ROSSO, compound="center")

    # ---------------------------------------------------------------- risultato
    def _pronto(self, tipo):
        st = self.stato[tipo]
        return {"scrivi": bool(self._testo(tipo)), "disegna": bool(st["tratti"]),
                "immagine": st["sorgente"] is not None}[st["modo"]]

    def _crea(self, tipo):
        st = self.stato[tipo]
        if st["modo"] == "scrivi":
            return pdf_firma.firma_scritta(self._testo(tipo), st["stile"], st["colore"])
        if st["modo"] == "disegna":
            return pdf_firma.firma_disegnata(st["tratti"], st["colore"], SPESSORE_PENNA * self._s)
        if st["sorgente"] is None:
            raise pdf_engine.PdfSuiteError(tr("Scegli l'immagine da usare."))
        return pdf_firma.firma_da_immagine(st["sorgente"], st["togli"], st["colore"] if st["colore_foto"] else None)

    def _da_creare(self, tipo):
        if tipo == self.tipo:
            return True
        if self.modifica:
            return False
        return tipo in self._toccati or (tipo == "iniziali" and self.tipo == "firma" and self._con_iniziali)

    def applica(self, come_nuova=False):
        """Crea le immagini (la firma, e le iniziali se mancano) e le mette nell'archivio."""
        create = {}
        for tipo in pdf_firma.TIPI:
            if not self._da_creare(tipo) or (tipo != self.tipo and not self._pronto(tipo)):
                continue
            try:
                create[tipo] = self._crea(tipo)
            except pdf_engine.PdfSuiteError as e:
                if tipo == self.tipo:
                    messagebox.showinfo(tr("La tua firma"), str(e), parent=self)
                    return
        if come_nuova or not self.modifica:
            quante = len(self.archivio.elenco(self.tipo))
            if quante >= pdf_firma.MAX_SALVATE[self.tipo] and not messagebox.askyesno(
                    self.title(), tr("Ne hai già {n} salvate: la più vecchia verrà tolta. Vuoi continuare?", n=quante),
                    parent=self):
                return
        ricorda = bool(self.var_ricorda.get())
        try:
            self.archivio.ricorda = ricorda
            self.come_nuova = come_nuova or not self.modifica
            for tipo, img in create.items():
                ricetta, sorgente = self._ricetta(tipo)
                if self.come_nuova:
                    voce = self.archivio.aggiungi(tipo, img, ricorda, ricetta, sorgente)
                else:
                    voce = self.archivio.modifica(self.modifica["id"], img, ricorda, ricetta, sorgente)
                if tipo == self.tipo:
                    self.voce = voce
        except OSError as e:
            pdf_engine.logger.exception("Firma non salvata")
            messagebox.showerror(tr("La tua firma"), tr("Non è stato possibile salvare la firma:") + f"\n{e}", parent=self)
            return
        self.destroy()
        if self._al_termine:
            self._al_termine()


# =========================================================================
# PAGINE CON I CAMPI
# =========================================================================
class EditorFirma(pdf_editor.EditorPDF):
    def __init__(self, master, pdf_path, archivio, **kwargs):
        self.archivio = archivio
        self._campi = {}
        self._presa = None               # campo del pannello che si sta trascinando
        self._fantasma = None
        self._barra_campo = None
        self._barra_chiave = None
        self._badge = {}
        self._foto_pannello = []
        self._colonne_campi = 0
        self._tipo_pannello = "firma"    # cosa mostra il riquadro in alto: firma, iniziali o timbro
        self._avvisato_digitale = False
        super().__init__(master, pdf_path, **kwargs)

    # ---------------------------------------------------------------- costruzione
    def _costruisci_barra(self):
        barra = ctk.CTkFrame(self, fg_color=pop.CARTA, corner_radius=0)
        barra.pack(fill="x", side="top")
        ctk.CTkFrame(self, fg_color=pop.INCHIOSTRO, height=2, corner_radius=0).pack(fill="x", side="top")
        riga = ctk.CTkFrame(barra, fg_color="transparent")
        riga.pack(fill="x", padx=12, pady=8)
        ctk.CTkButton(riga, text=tr("← Cambia file"), width=110, height=36, fg_color="transparent",
                      text_color=pop.INCHIOSTRO, hover_color=pop.GIALLO, border_width=2, border_color=pop.INCHIOSTRO,
                      corner_radius=10, font=pop.font(13, True), command=self._indietro).pack(side="left")
        self._icona(riga, "↷", self.ripeti, size=18, suggerimento=tr("Ripeti (Ctrl+Y)")).pack(side="right", padx=2)
        self._icona(riga, "↶", self.annulla, size=18, suggerimento=tr("Annulla (Ctrl+Z)")).pack(side="right", padx=2)
        self._aiuto = ctk.CTkLabel(riga, text="", height=34, corner_radius=10, fg_color=pop.CIANO, font=pop.font(13),
                                   text_color=pop.INCHIOSTRO)
        self._aiuto.pack(side="left", padx=14)

    def _costruisci_proprieta(self):
        pass

    def _costruisci_corpo(self):
        super()._costruisci_corpo()
        self.banner.place_forget()        # i suggerimenti stanno nella barra in alto

    def _costruisci_pannello(self, destra):
        ctk.CTkLabel(destra, text=tr("Firma PDF"), font=pop.font_titolo(22), text_color=pop.INCHIOSTRO, height=30).pack(
            anchor="w", padx=20, pady=(12, 6))
        self.btn_salva = pop.Pulsante(destra, tr("Firma PDF  →"), self._salva, colore=pop.LIME, altezza=54, dim_font=19,
                                      raggio=14, ombra=5, titolo=True)
        self.btn_salva.pack(side="bottom", fill="x", padx=(20, 15), pady=(8, 14))
        riga = ctk.CTkFrame(destra, fg_color="transparent")
        riga.pack(fill="x", padx=20, pady=(0, 6))
        self._btn_pannello = {}
        for t in pdf_firma.TIPI:
            self._btn_pannello[t] = b = ctk.CTkButton(
                riga, text=tr(NOMI_TIPI[t]), width=10, height=26, corner_radius=13, border_width=2,
                border_color=pop.INCHIOSTRO, font=pop.font(12, True), command=lambda t=t: self._mostra_tipo(t))
            b.pack(side="left", padx=(0, 6))
        riquadro = ctk.CTkFrame(destra, fg_color=pop.CREMA, corner_radius=12, border_width=2, border_color=pop.INCHIOSTRO,
                                height=80, cursor="hand2")
        riquadro.pack(fill="x", padx=20)
        riquadro.pack_propagate(False)
        self._lbl_firma = ctk.CTkLabel(riquadro, text="", font=pop.font(14, True), text_color=pop.INCHIOSTRO, cursor="hand2")
        self._lbl_firma.pack(side="left", fill="both", expand=True, padx=(8, 4), pady=6)
        self._btn_modifica = ctk.CTkButton(riquadro, text="", image=pop.icona("edit", 16), width=32, height=32, corner_radius=8,
                                           border_width=2, border_color=pop.INCHIOSTRO, fg_color=pop.GIALLO,
                                           hover_color=pop.LIME, command=lambda: self._modifica_salvata(
                                               self.archivio.attiva(self._tipo_pannello)["id"]))
        pdf_editor.Suggerimento(self._btn_modifica, tr("Modifica"))
        for w in (riquadro, self._lbl_firma):
            w.bind("<ButtonPress-1>", lambda e: self._campo_giu(e, self._tipo_pannello))
            w.bind("<B1-Motion>", self._campo_muovi)
            w.bind("<ButtonRelease-1>", self._campo_su)
        pdf_editor.Suggerimento(self._lbl_firma, tr("Clicca o trascina per metterla sulla pagina"))
        self._riga_salvate = ctk.CTkFrame(destra, fg_color="transparent", height=44)
        self._riga_salvate.pack(fill="x", padx=20, pady=(6, 0))

        pop.etichetta_sezione(destra, tr("CAMPI DA AGGIUNGERE")).pack(anchor="w", padx=20, pady=(8, 4))
        self._griglia = ctk.CTkFrame(destra, fg_color="transparent")
        self._griglia.pack(fill="x", padx=20)
        for campo in CAMPI:
            self._crea_campo(*campo)
        destra.bind("<Configure>", lambda e: self._disponi_campi(e.height), add="+")
        self._disponi_campi(0)
        self._aggiorna_firme()

    def _crea_campo(self, codice, nome, segno, colore):
        riga = ctk.CTkFrame(self._griglia, fg_color=pop.CREMA, corner_radius=11, border_width=2, border_color=pop.INCHIOSTRO,
                            height=42, cursor="hand2")
        riga.pack_propagate(False)
        con_icona = segno in ICONE_CAMPI
        quadro = ctk.CTkLabel(riga, text="" if con_icona else (segno or ""), width=30, height=30, corner_radius=8,
                              fg_color=colore, text_color=pop.INCHIOSTRO, font=pop.font(13, True),
                              image=pop.icona(segno, 18) if con_icona else None)
        quadro.pack(side="left", padx=(7, 8), pady=5)
        piu = ctk.CTkLabel(riga, text="", image=pop.icona("plus", 13), width=16)
        piu.pack(side="right", padx=(2, 9))
        conto = ctk.CTkLabel(riga, text="", font=pop.font(12), text_color=pop.GRIGIO, width=12)
        conto.pack(side="right")
        testo = ctk.CTkLabel(riga, text=tr(nome), font=pop.font(13, True), text_color=pop.INCHIOSTRO, anchor="w")
        testo.pack(side="left", fill="x", expand=True)
        self._campi[codice] = (riga, quadro, conto, testo)
        for w in (riga, quadro, testo, piu, conto):
            w.bind("<ButtonPress-1>", lambda e, c=codice: self._campo_giu(e, c))
            w.bind("<B1-Motion>", self._campo_muovi)
            w.bind("<ButtonRelease-1>", self._campo_su)
            w.bind("<Enter>", lambda e, r=riga: r.configure(fg_color=pop.GIALLO), add="+")
            w.bind("<Leave>", lambda e, r=riga: r.configure(fg_color=pop.CREMA), add="+")

    def _disponi_campi(self, altezza):
        """Una colonna, oppure due quando la finestra è bassa."""
        colonne = 2 if altezza and altezza / pop._scala(self) < 600 else 1
        if colonne == self._colonne_campi:
            return
        self._colonne_campi = colonne
        self._griglia.grid_columnconfigure(0, weight=1, uniform="campi")
        self._griglia.grid_columnconfigure(1, weight=colonne - 1, uniform="campi" if colonne == 2 else "")
        for i, (riga, quadro, _conto, testo) in enumerate(self._campi.values()):
            testo.configure(font=pop.font(13 if colonne == 1 else 12, True))
            quadro.pack_configure(padx=(7, 8) if colonne == 1 else (5, 4))
            margine = 0 if colonne == 1 else ((3, 0) if i % 2 else (0, 3))
            riga.grid(row=i // colonne, column=i % colonne, sticky="ew", pady=2, padx=margine)

    # ---------------------------------------------------------------- firma attiva e firme salvate
    def _foto_firma(self, voce, larg, alt):
        foto = _foto_ctk(_apri_firma(self.archivio.percorso(voce)), larg, alt)
        self._foto_pannello.append(foto)
        return foto

    def _aggiorna_firme(self):
        vecchie, self._foto_pannello = self._foto_pannello, []     # libere solo dopo il cambio delle etichette
        tipo = self._tipo_pannello
        for t, b in self._btn_pannello.items():
            scelto = t == tipo
            b.configure(fg_color=pop.INCHIOSTRO if scelto else pop.CARTA, text_color="#FFFFFF" if scelto else pop.INCHIOSTRO,
                        hover_color="#333333" if scelto else pop.GIALLO)
        attiva = self.archivio.attiva(tipo)
        if attiva:
            self._lbl_firma.configure(image=self._foto_firma(attiva, 215, 62), text="")
            self._btn_modifica.pack(side="right", padx=(0, 9))
        else:
            self._foto_pannello.append(_foto_vuota())
            self._lbl_firma.configure(image=self._foto_pannello[-1], text=tr(INVITI[tipo]))
            self._btn_modifica.pack_forget()
        for w in self._riga_salvate.winfo_children():
            w.destroy()
        for voce in self.archivio.elenco(tipo):
            scelta = attiva and voce["id"] == attiva["id"]
            cella = ctk.CTkFrame(self._riga_salvate, width=56, height=38, corner_radius=9, border_width=2,
                                 border_color=pop.INCHIOSTRO, fg_color=pop.LIME if scelta else pop.CARTA, cursor="hand2")
            cella.pack(side="left", padx=(0, 4))
            cella.pack_propagate(False)
            matita = ctk.CTkLabel(cella, text="", image=pop.icona("edit", 11), width=13, cursor="hand2")
            matita.pack(side="right", padx=(0, 5), pady=4)
            matita.bind("<Button-1>", lambda e, i=voce["id"]: self.after(10, lambda: self._modifica_salvata(i)))
            pdf_editor.Suggerimento(matita, tr("Modifica"))
            lbl = ctk.CTkLabel(cella, text="", image=self._foto_firma(voce, 30, 24), cursor="hand2")
            lbl.pack(expand=True)
            for w in (cella, lbl):
                w.bind("<Button-1>", lambda e, i=voce["id"]: self._usa_salvata(i))
                w.bind("<Button-3>", lambda e, i=voce["id"]: self._menu_salvata(e, i))
            pdf_editor.Suggerimento(lbl, tr("Metti sulla pagina (tasto destro per eliminare)"))
        nuova = ctk.CTkButton(self._riga_salvate, text="", image=pop.icona("plus", 15), width=38, height=38, corner_radius=9,
                              border_width=2, border_color=pop.INCHIOSTRO, fg_color=pop.CARTA, hover_color=pop.GIALLO,
                              command=lambda: self._nuova_firma(self._tipo_pannello))
        nuova.pack(side="left")
        pdf_editor.Suggerimento(nuova, tr("Crea da zero"))
        self._campi["iniziali"][1].configure(text=(self.archivio.iniziali or "AB")[:3])
        del vecchie

    def _usa_salvata(self, id_):
        self.archivio.scegli(id_)
        self.metti(self._tipo_pannello)
        self.after(10, self._aggiorna_firme)

    def _menu_salvata(self, event, id_):
        menu = tk.Menu(self, tearoff=0, font=(pop.FONT_TESTO, 11))
        menu.add_command(label=tr("Modifica"), command=lambda: self._modifica_salvata(id_))
        menu.add_command(label=tr("Elimina"), command=lambda: self._elimina_salvata(id_))
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _elimina_salvata(self, id_):
        if messagebox.askyesno(tr("Firma PDF"), tr("Vuoi eliminarla da questo computer?"),
                               parent=self.winfo_toplevel()):
            self.archivio.togli(id_)
            self._aggiorna_firme()

    def _mostra_tipo(self, tipo):
        self._tipo_pannello = tipo
        self._aggiorna_firme()

    def apri_finestra(self, tipo, poi=None, modifica=None):
        """Apre "La tua firma"; poi() si chiama dopo aver salvato, con il risultato in self.finestra."""
        self._chiudi_editor_testo()

        def fatto():
            if not self.winfo_exists():
                return
            self._mostra_tipo(self.finestra.tipo)
            if poi:
                poi()
        self.finestra = FinestraFirma(self.winfo_toplevel(), self.archivio, tipo, fatto, modifica)

    def _nuova_firma(self, tipo="firma", centro=None):
        """Crea una firma (o iniziali, o timbro) e la mette subito sulla pagina."""
        self.apri_finestra(tipo, lambda: self.metti(self.finestra.tipo, centro))

    def _modifica_salvata(self, id_):
        """Riapre una firma salvata com'era. Le modifiche valgono anche dove è già sulle pagine."""
        voce = self.archivio.voce(id_)

        def fatto():
            if self.finestra.come_nuova:
                self.metti(voce["tipo"])
            else:
                self._sostituisci([e for e in self.elementi if e.get("voce") == id_])
        self.apri_finestra(voce["tipo"], fatto, voce)

    # ---------------------------------------------------------------- mettere i campi
    def _campo_giu(self, event, codice):
        self._presa = {"campo": codice, "x": event.x_root, "y": event.y_root, "mosso": False}

    def _campo_muovi(self, event):
        p = self._presa
        if not p:
            return
        if not p["mosso"]:
            if abs(event.x_root - p["x"]) + abs(event.y_root - p["y"]) < 8:
                return
            p["mosso"] = True
            nome, colore = next((n, c) for k, n, _, c in CAMPI if k == p["campo"])
            self._fantasma = tk.Toplevel(self)
            self._fantasma.overrideredirect(True)
            try:
                self._fantasma.attributes("-topmost", True, "-alpha", 0.85)
            except tk.TclError:
                pass
            tk.Label(self._fantasma, text=tr(nome), bg=colore, fg=pop.INCHIOSTRO, font=(pop.FONT_TESTO, 12, "bold"), padx=14,
                     pady=6, highlightthickness=2, highlightbackground=pop.INCHIOSTRO).pack()
        self._fantasma.geometry(f"+{event.x_root + 8}+{event.y_root + 8}")

    def _campo_su(self, event):
        p, self._presa = self._presa, None
        if self._fantasma is not None:
            self._fantasma.destroy()
            self._fantasma = None
        if not p:
            return
        if not p["mosso"]:
            self.metti(p["campo"])
            return
        c = self.canvas
        cx, cy = event.x_root - c.winfo_rootx(), event.y_root - c.winfo_rooty()
        if not (0 <= cx <= c.winfo_width() and 0 <= cy <= c.winfo_height()):
            return
        x, y = (c.canvasx(cx) - self.ox) / self.ppp, (c.canvasy(cy) - self.oy) / self.ppp
        r = self.doc[self.pagina].rect
        if 0 <= x <= r.width and 0 <= y <= r.height:
            self.metti(p["campo"], (x, y))

    def _aggiorna_font(self, nomi):
        """Qui non c'è il menu dei font: l'elenco dell'editor non serve."""

    def metti(self, campo, centro=None):
        """Aggiunge il campo alla pagina: dove è stato lasciato, oppure al centro della parte visibile."""
        self._chiudi_editor_testo()
        if campo in pdf_firma.TIPI:
            voce = self.archivio.attiva(campo)
            if not voce:
                self._nuova_firma(campo, centro)
                return None
            percorso = self.archivio.percorso(voce)
            w, h = self._misura(percorso, campo)
            el = {"tipo": "immagine", "w": w, "h": h, "percorso": percorso, "opacita": 1.0, "voce": voce["id"]}
        else:
            testo = {"data": pdf_firma.data_di_oggi(), "nome": self.archivio.nome, "testo": ""}[campo]
            el = {"tipo": "testo", "x": 0, "y": 0, "testo": testo, "font": "Arial", "size": 12.0, "colore": "#000000",
                  "grassetto": False, "corsivo": False, "sottolineato": False, "allinea": "sinistra", "opacita": 1.0}
            if not testo:
                el["w_min"] = 60.0
            w, h = pdf_engine.ingombro_testo(el)
        r = self.doc[self.pagina].rect
        if centro:
            cx, cy = centro
        else:
            c = self.canvas
            cx = max(0, min((c.canvasx(c.winfo_width() / 2) - self.ox) / self.ppp, r.width))
            cy = max(0, min((c.canvasy(c.winfo_height() / 2) - self.oy) / self.ppp, r.height))
            # più campi messi con un clic: uno sotto l'altro, non sovrapposti
            occupati = [self._bbox_punti(e) for e in self.elementi if e["page"] == self.pagina]
            inizio = cy
            while cy + h / 2 < r.height:
                sotto = [b[3] for b in occupati if b[0] < cx + w / 2 and b[2] > cx - w / 2
                         and b[1] < cy + h / 2 and b[3] > cy - h / 2]
                if not sotto:
                    break
                cy = max(sotto) + h / 2 + 4
            else:
                cy = inizio                # pagina piena sotto: pazienza, si sposta a mano
        el.update(id=next(self._contatore_id), page=self.pagina, campo=campo, **self._dentro(r, cx, cy, w, h))
        prima = copy.deepcopy(self.elementi)
        self.elementi.append(el)
        self.selezionato = el["id"]
        self._notifica()
        self.ridisegna()
        self.canvas.focus_set()
        if el["tipo"] == "testo" and not el["testo"]:
            self._apri_editor_testo(el, prima)
        else:
            self._storia_da(prima)
        return el

    @staticmethod
    def _dentro(r, cx, cy, w, h):
        """Angolo in alto a sinistra di un riquadro centrato in (cx, cy), senza uscire dalla pagina."""
        return {"x": max(0, min(cx - w / 2, r.width - w)), "y": max(0, min(cy - h / 2, r.height - h))}

    def _centro(self, el):
        x0, y0, x1, y1 = self._bbox_punti(el)
        return (x0 + x1) / 2, (y0 + y1) / 2

    def _misura(self, percorso, campo):
        """Misura iniziale in punti: la firma è larga al massimo 6 cm, le iniziali sono più piccole."""
        img = self._immagine_sorgente(percorso)
        rapporto = img.width / max(img.height, 1) if img else 3
        larg, alt = {"firma": (170, 62), "iniziali": (70, 34), "timbro": (130, 110)}[campo]
        larg = min(larg, self.doc[self.pagina].rect.width * 0.5)
        return (larg, larg / rapporto) if larg / rapporto <= alt else (alt * rapporto, alt)

    # ---------------------------------------------------------------- ripetizione su tutte le pagine
    def _ripetuto(self, el):
        g = el.get("gruppo")
        return bool(g) and len({e["page"] for e in self.elementi if e.get("gruppo") == g}) >= len(self.doc)

    def ripeti_su_tutte(self, el_id):
        el = self._elemento(el_id)
        if not el:
            return
        self._salva_storia()
        el["gruppo"] = el.get("gruppo") or f"g{pdf_firma.uuid.uuid4().hex[:8]}"
        gia = {e["page"] for e in self.elementi if e.get("gruppo") == el["gruppo"]}
        x0, y0, x1, y1 = self._bbox_punti(el)
        cx, cy = self._centro(el)
        r0 = self.doc[el["page"]].rect
        for pno in range(len(self.doc)):
            if pno in gia:
                continue
            r = self.doc[pno].rect
            nuovo = copy.deepcopy(el)
            # stesso punto della pagina, anche se le pagine hanno misure diverse
            nuovo.update(id=next(self._contatore_id), page=pno,
                         **self._dentro(r, cx / r0.width * r.width, cy / r0.height * r.height, x1 - x0, y1 - y0))
            self.elementi.append(nuovo)
        self._notifica()
        self.ridisegna()

    def solo_qui(self, el_id):
        el = self._elemento(el_id)
        if not el or not el.get("gruppo"):
            return
        self._salva_storia()
        g = el["gruppo"]
        self.elementi = [e for e in self.elementi if e is el or e.get("gruppo") != g]
        el.pop("gruppo")
        self._notifica()
        self.ridisegna()

    def modifica_elemento(self, el_id):
        """Modifica la firma selezionata. "Salva modifiche" la aggiorna ovunque sia stata messa,
        "Salva come nuova" mette quella nuova solo qui (e nelle sue copie sulle altre pagine)."""
        el = self._elemento(el_id)
        voce = self.archivio.voce(el.get("voce")) if el else None
        if not voce:
            return

        def fatto():
            attuale = self._elemento(el_id)
            if not attuale:
                return
            g = attuale.get("gruppo")
            self._sostituisci([e for e in self.elementi if e is attuale or (g and e.get("gruppo") == g)
                               or (not self.finestra.come_nuova and e.get("voce") == voce["id"])])
        self.apri_finestra(voce["tipo"], fatto, voce)

    def _sostituisci(self, elementi):
        """Mette la firma appena salvata al posto di quella degli elementi: stesso punto, stessa area."""
        voce = self.finestra.voce
        percorso = self.archivio.percorso(voce)
        img = self._immagine_sorgente(percorso)
        if not elementi or img is None:
            return
        self._salva_storia()
        for e in elementi:
            cx, cy = self._centro(e)
            r = self.doc[e["page"]].rect
            h = (e["w"] * e["h"] * img.height / img.width) ** 0.5
            w = h * img.width / img.height
            k = min(1, r.width / w, r.height / h)
            e.update(percorso=percorso, voce=voce["id"], w=w * k, h=h * k, **self._dentro(r, cx, cy, w * k, h * k))
        self._notifica()
        self.ridisegna()

    def _cambia_testo(self, el_id, colore=None, passo=0):
        el = self._elemento(el_id)
        if not el:
            return
        self._salva_storia()
        if colore:
            el["colore"] = colore
        if passo:
            el["size"] = max(6.0, min(72.0, float(el["size"]) + passo))
        self._notifica()
        self.ridisegna()

    # ---------------------------------------------------------------- selezione, maniglie, barra del campo
    def _maniglie(self, el):
        """Solo i quattro angoli: i campi si ingrandiscono sempre in proporzione."""
        return {k: v for k, v in super()._maniglie(el).items() if len(k) == 2}

    def _ridimensiona(self, t, x, y):
        el = t["el"]
        if el["tipo"] != "testo":
            return super()._ridimensiona(t, x, y)
        bx0, by0, bx1, by1 = t["bbox"]
        nome = t["maniglia"]
        w = (bx1 - x) if "w" in nome else (x - bx0)
        h = (by1 - y) if "n" in nome else (y - by0)
        k = max(w / max(bx1 - bx0, 1), h / max(by1 - by0, 1))
        el["size"] = round(max(6.0, min(72.0, float(t["originale"]["size"]) * k)), 1)
        el.pop("w_min", None)
        nw, nh = pdf_engine.ingombro_testo(el)
        el["x"] = bx1 - nw if "w" in nome else bx0
        el["y"] = by1 - nh if "n" in nome else by0

    def _disegna_elemento(self, el):
        super()._disegna_elemento(el)
        if el["id"] != self.selezionato:
            self.canvas.create_rectangle(*self._riquadro_selezione(el), outline=pdf_editor.COLOR_SELEZIONE, dash=(4, 3),
                                         tags=("elemento", f"el{el['id']}"))

    def _disegna_selezione(self):
        super()._disegna_selezione()
        el = self._elemento(self.selezionato)
        in_moto = self._trascina and self._trascina.get("mosso")
        if not el or el["page"] != self.pagina or self._editor_testo or in_moto:
            return
        barra = self._barra_per(el)
        barra.update_idletasks()
        larg, alt = barra.winfo_reqwidth(), barra.winfo_reqheight()
        x0, y0, x1, y1 = self._riquadro_selezione(el)
        c = self.canvas
        sinistra, destra = c.canvasx(0) + 4, c.canvasx(c.winfo_width()) - 4
        x = max(sinistra, min((x0 + x1) / 2 - larg / 2, destra - larg))
        y = y1 + 12
        fondo = c.canvasy(c.winfo_height()) - 70 * pop._scala(self)       # sopra la barra delle pagine
        if y + alt > fondo and y0 - 12 - alt > c.canvasy(0):
            y = y0 - 12 - alt
        c.create_window(x, y, window=barra, anchor="nw", tags="selezione")

    def _barra_per(self, el):
        """Piccola barra sotto il campo selezionato: cambia, ripeti su tutte le pagine, elimina."""
        ripetuto = self._ripetuto(el)
        chiave = (el["id"], el["tipo"], el.get("colore"), ripetuto)
        if self._barra_campo is not None and self._barra_chiave == chiave:
            return self._barra_campo
        if self._barra_campo is not None:
            self.after(50, self._barra_campo.destroy)       # può essere stata premuta proprio adesso
        self._barra_chiave = chiave
        self._barra_campo = b = ctk.CTkFrame(self.canvas, fg_color=pop.CARTA, corner_radius=0, border_width=2,
                                             border_color=pop.INCHIOSTRO)
        i = el["id"]

        def voce(testo, ico, comando, spiega=None):
            w = ctk.CTkButton(b, text=testo, image=pop.icona(ico, 15) if ico else None, width=10, height=30, corner_radius=7,
                              fg_color="transparent", hover_color=pop.GIALLO, border_width=0, text_color=pop.INCHIOSTRO,
                              font=pop.font(12, True), command=comando)
            w.pack(side="left", padx=3, pady=4)
            if spiega:
                pdf_editor.Suggerimento(w, spiega)

        if el["tipo"] == "immagine":
            voce(tr("Modifica"), "edit", lambda: self.modifica_elemento(i))
        else:
            voce("A−", None, lambda: self._cambia_testo(i, passo=-1), tr("Più piccolo"))
            voce("A+", None, lambda: self._cambia_testo(i, passo=1), tr("Più grande"))
            for colore in ["#000000"] + pdf_firma.COLORI[1:]:
                ctk.CTkButton(b, text="", width=20, height=20, corner_radius=10, fg_color=colore, hover_color=colore,
                              border_width=3 if el.get("colore") == colore else 0, border_color=pop.LIME,
                              command=lambda k=colore: self._cambia_testo(i, colore=k)).pack(side="left", padx=2)
            voce(tr("Scrivi"), "edit", lambda: self.seleziona(i, scrivi=True))
        if len(self.doc) > 1:
            if ripetuto:
                voce(tr("Solo qui"), "file", lambda: self.solo_qui(i), tr("Togli le copie dalle altre pagine"))
            else:
                voce(tr("Su tutte le pagine"), "organize", lambda: self.ripeti_su_tutte(i))
        voce("", "x", lambda: self.elimina(i), tr("Elimina (Canc)"))
        return b

    # ---------------------------------------------------------------- parti dell'editor che qui cambiano
    def _aggiorna_barra(self):
        self.canvas.configure(cursor="arrow")
        self._aggiorna_suggerimento()

    def _aggiorna_suggerimento(self, avviso=None):
        self._aiuto.configure(text="  " + (tr("Trascina i campi per spostarli, usa gli angoli per ingrandirli.") if self.elementi
                                           else tr("Clicca un campo a destra o trascinalo sulla pagina.")) + "  ")

    def _aggiorna_lista(self):
        self._righe_lista = {}
        for codice, (_, _, conto, _) in self._campi.items():
            n = sum(1 for e in self.elementi if e.get("campo") == codice)
            conto.configure(text=str(n) if n else "")
        self._aggiorna_suggerimento()
        self._aggiorna_badge()

    def _aggiorna_lista_selezione(self):
        pass

    def _carica_stile_da(self, el):
        pass

    def _carica_miniature(self, da=0):
        super()._carica_miniature(da)
        self._aggiorna_badge()

    def _aggiorna_badge(self):
        """Sulle miniature, quanti campi ci sono in ogni pagina."""
        conti = {}
        for e in self.elementi:
            conti[e["page"]] = conti.get(e["page"], 0) + 1
        for pno, (cornice, _) in enumerate(self._miniature):
            n, b = conti.get(pno, 0), self._badge.get(pno)
            if n:
                if b is None:
                    b = self._badge[pno] = ctk.CTkLabel(cornice, width=20, height=20, corner_radius=6, fg_color=pop.LILLA,
                                                        text_color=pop.INCHIOSTRO, font=pop.font(11, True), text="")
                b.configure(text=str(n))
                b.place(relx=1.0, rely=1.0, x=-6, y=-6, anchor="se")
            elif b is not None:
                b.place_forget()

    def _primo_disegno(self):
        super()._primo_disegno()
        if not self.archivio.attiva("firma") and not self.elementi:
            self.after(200, lambda: self.winfo_exists() and self._nuova_firma())

    def _doppio_clic(self, event):
        if self._editor_testo is not None:
            return
        el = self._elemento_in(*self.a_punti(event))
        if el and el["tipo"] == "immagine":
            self._trascina = None
            self.modifica_elemento(el["id"])
        else:
            super()._doppio_clic(event)

    def _salva(self):
        self._chiudi_editor_testo()
        elementi = self.esporta_elementi()
        if elementi and not any(e.get("campo") in pdf_firma.TIPI for e in self.elementi):
            if not messagebox.askyesno(tr("Firma PDF"), tr("Non hai messo la firma sulla pagina. Vuoi salvare lo stesso?"),
                                       parent=self.winfo_toplevel()):
                return
        if elementi and not self._avvisato_digitale and pdf_firma.ha_firma_digitale(self.pdf_path):
            if not messagebox.askyesno(tr("Firma PDF"), tr(
                    "Questo PDF contiene già una firma digitale: nella copia che salvi non risulterà più valida. "
                    "L'originale non viene toccato.\n\nVuoi continuare?"), parent=self.winfo_toplevel()):
                return
            self._avvisato_digitale = True
        if self.on_salva:
            self.on_salva(elementi)

    def _indietro(self):
        self._chiudi_editor_testo()
        if self.esporta_elementi() and not messagebox.askyesno(
                tr("Firma PDF"), tr("I campi aggiunti andranno persi. Vuoi cambiare file?"), parent=self.winfo_toplevel()):
            return
        if self.on_indietro:
            self.on_indietro()
