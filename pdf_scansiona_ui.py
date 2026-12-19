# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
"""
Schermate di "Scansiona PDF" (v6.5); il motore è in pdf_scansiona.py.

  - GrigliaScansioni: le pagine da trascinare, ruotare, ritagliare ed eliminare (come Organizza PDF);
  - FinestraRitaglio: i 4 angoli del foglio da spostare a mano quando il ritaglio automatico non basta;
  - ScansionaMixin: le schermate dentro l'app (scelta tra telefono e scanner, QR, pagine, opzioni).

Scanner e telefono lavorano in altri thread: parlano con l'interfaccia solo attraverso una coda.
"""
import datetime
import queue
import shutil
import tempfile
import threading
import tkinter as tk
from tkinter import messagebox

import customtkinter as ctk
from PIL import Image, ImageTk

import lingua
import pdf_engine
import pdf_organizza
import pdf_scansiona
import pop_stile as pop
from lingua import tr

LATO_BASE = 900          # misura ridotta delle foto usata per le anteprime
RISOLUZIONI = ("150 DPI", "200 DPI", "300 DPI", "600 DPI")


def prepara_base(dati):
    """Foto ridotta di una pagina, letta una volta sola."""
    if dati.get("base") is None:
        dati["base"] = pdf_scansiona.carica_immagine(dati["file"], LATO_BASE)
    return dati["base"]


def angoli_automatici(dati):
    if "auto" not in dati:
        dati["auto"] = pdf_scansiona.trova_foglio(prepara_base(dati))
    return dati["auto"]


# =========================================================================
# PAGINE SCANSIONATE: GRIGLIA CON ANTEPRIMA DEL RISULTATO
# =========================================================================
class GrigliaScansioni(pdf_organizza.OrganizzatorePDF):
    """Come la griglia di Organizza PDF, ma le pagine sono foto: la miniatura mostra già il foglio
    ritagliato, raddrizzato e del colore scelto. 'opzioni()' -> (ritaglio, raddrizza, colore)."""

    def __init__(self, master, pagine, cache, opzioni, on_cambio=None, on_ritaglia=None):
        self.opzioni = opzioni
        self.on_ritaglia = on_ritaglia
        self._lavori = queue.Queue()
        self._voluta = {}          # id -> aspetto richiesto (angoli, rotazione, ritaglio, raddrizza, colore)
        self._foto_pronte = {}     # id -> (aspetto, PhotoImage)
        self._in_ascolto = False
        super().__init__(master, pagine, [], cache, on_cambio=on_cambio)
        self.bind("<Destroy>", lambda e: self._lavori.put(None) if e.widget is self else None, add="+")

    # ---- anteprime preparate in un thread
    def _carica_miniature(self):
        threading.Thread(target=self._prepara_anteprime, daemon=True).start()
        self.aggiorna()

    def aggiorna(self):
        """Rifà le anteprime che non corrispondono più alle opzioni (o che mancano ancora)."""
        ritaglio, raddrizza, colore = self.opzioni()
        for voce in self.pagine:
            dati = self.cache.setdefault(voce["id"], {"file": voce["file"], "dpi": voce.get("dpi")})
            aspetto = (voce.get("angoli"), voce.get("rotazione", 0), ritaglio, raddrizza, colore)
            if self._voluta.get(voce["id"], dati.get("aspetto")) != aspetto:
                self._voluta[voce["id"]] = aspetto
                self._lavori.put(voce["id"])
        self._ascolta()

    def _ascolta(self):
        if not self._in_ascolto:
            self._in_ascolto = True
            self.after(60, self._leggi_coda)

    def _prepara_anteprime(self):
        while True:
            id_ = self._lavori.get()
            if id_ is None:
                return
            dati, aspetto = self.cache.get(id_), self._voluta.get(id_)
            if not dati or dati.get("aspetto") == aspetto:
                continue
            angoli, rotazione, ritaglio, raddrizza, colore = aspetto
            try:
                base = prepara_base(dati)
                auto = angoli_automatici(dati) if ritaglio and not angoli else None
                mini = pdf_scansiona.elabora(base, {"angoli": angoli, "rotazione": rotazione, "dpi": dati["dpi"]},
                                             auto, raddrizza, colore)
                mini = mini.convert("L" if mini.mode == "1" else mini.mode)
                mini.thumbnail(pdf_organizza.LATO_MINI, Image.Resampling.LANCZOS)
            except Exception:
                pdf_engine.logger.exception("Anteprima della scansione non riuscita")
                mini = None
            self._coda.put((id_, aspetto, mini))

    def _leggi_coda(self):
        self._in_ascolto = False
        if not self.winfo_exists():
            return
        arrivate = False
        while True:
            try:
                id_, aspetto, mini = self._coda.get_nowait()
            except queue.Empty:
                break
            if id_ in self.cache:
                self.cache[id_].update(mini=mini, aspetto=aspetto)
                arrivate = True
        if arrivate:
            self.ridisegna()
        if any(self.cache.get(v["id"], {}).get("aspetto") != self._voluta[v["id"]]
               for v in self.pagine if v["id"] in self._voluta):
            self._ascolta()

    def _foto_pagina(self, voce):
        dati = self.cache.get(voce["id"], {})
        if dati.get("mini") is None:
            return None
        pronta = self._foto_pronte.get(voce["id"])
        if pronta is None or pronta[0] != dati["aspetto"]:
            pronta = (dati["aspetto"], ImageTk.PhotoImage(dati["mini"]))
            self._foto_pronte[voce["id"]] = pronta
        return pronta[1]

    def misure_visibili(self, voce):
        return pdf_engine.A4_PT

    # ---- azioni
    def _spazio_in(self, x, y):
        return None                       # qui non si inseriscono pagine bianche

    def _pulsanti_azione(self, voce):
        return [("ritaglia", "⛶"), ("ruota", "↻"), ("elimina", "✕")]

    def _esegui_azione(self, tipo, id_):
        if tipo == "ritaglia":
            if self.on_ritaglia:
                self.on_ritaglia(self._voce(id_))
        else:
            super()._esegui_azione(tipo, id_)

    def ruota(self, id_, gradi=90):
        super().ruota(id_, gradi)
        self.aggiorna()


# =========================================================================
# RITAGLIO A MANO
# =========================================================================
class FinestraRitaglio(ctk.CTkToplevel):
    """La foto intera con i 4 angoli del foglio da trascinare. al_termine(angoli) riceve None
    quando si torna al ritaglio automatico."""

    LATO = 500

    def __init__(self, app, voce, dati, al_termine):
        super().__init__(app)
        self.title(tr("Ritaglia la pagina"))
        self.configure(fg_color=pop.SFONDO)
        self.resizable(False, False)
        self.transient(app)
        self._al_termine = al_termine
        self._dati = dati
        self._automatico = voce.get("angoli") is None
        self._preso = None

        ctk.CTkLabel(self, text=tr("Trascina i quattro angoli sui bordi del foglio."), font=pop.font(14, True),
                     text_color=pop.INCHIOSTRO).pack(padx=24, pady=(18, 10))
        img = prepara_base(dati).copy()
        s = pop._scala(app)
        lato = round(self.LATO * s)
        img.thumbnail((lato, lato), Image.Resampling.LANCZOS)
        self._larg, self._alt = img.size
        self._foto = ImageTk.PhotoImage(img)
        self._m = m = round(16 * s)        # margine: gli angoli ai bordi della foto si prendono comunque
        self._r = round(11 * s)
        self.tela = tk.Canvas(self, width=self._larg + 2 * m, height=self._alt + 2 * m, bg=pop.SFONDO,
                              highlightthickness=0, cursor="hand2")
        self.tela.pack(padx=24)
        self.tela.create_image(m, m, image=self._foto, anchor="nw")
        self.tela.create_rectangle(m, m, m + self._larg, m + self._alt, outline=pop.INCHIOSTRO, width=2)
        self._angoli = [list(p) for p in (voce.get("angoli") or angoli_automatici(dati) or pdf_scansiona.INTERA)]
        self._disegna()
        self.tela.bind("<ButtonPress-1>", self._premi)
        self.tela.bind("<B1-Motion>", self._muovi)
        self.tela.bind("<ButtonRelease-1>", lambda e: setattr(self, "_preso", None))

        riga = ctk.CTkFrame(self, fg_color="transparent")
        riga.pack(fill="x", padx=24, pady=(12, 20))
        stile = dict(altezza=38, dim_font=13, ombra=3, raggio=10)
        pop.Pulsante(riga, testo=tr("Automatico"), comando=self._torna_automatico, colore=pop.CARTA,
                     **stile).pack(side="left")
        pop.Pulsante(riga, testo=tr("Foto intera"), comando=lambda: self._imposta(pdf_scansiona.INTERA),
                     colore=pop.CARTA, **stile).pack(side="left", padx=8)
        pop.Pulsante(riga, testo=tr("Applica"), comando=self._applica, colore=pop.LIME, **stile).pack(side="right")
        self.bind("<Escape>", lambda e: self.destroy())
        self.bind("<Return>", lambda e: self._applica())
        self.update_idletasks()
        x = app.winfo_rootx() + (app.winfo_width() - self.winfo_reqwidth()) // 2
        y = app.winfo_rooty() + max(0, (app.winfo_height() - self.winfo_reqheight()) // 2)
        tk.Toplevel.geometry(self, f"+{max(0, x)}+{max(0, y)}")
        self.after(150, self._prendi)

    def _prendi(self):
        try:
            self.grab_set()
            self.focus_set()
        except tk.TclError:
            pass

    def _punto(self, i):
        x, y = self._angoli[i]
        return self._m + x * self._larg, self._m + y * self._alt

    def _disegna(self):
        t = self.tela
        t.delete("quad")
        punti = [self._punto(i) for i in range(4)]
        coordinate = [v for p in punti for v in p]
        t.create_polygon(*coordinate, fill="", outline=pop.INCHIOSTRO, width=6, tags="quad")
        t.create_polygon(*coordinate, fill="", outline=pop.LIME, width=3, tags="quad")
        for x, y in punti:
            t.create_oval(x - self._r, y - self._r, x + self._r, y + self._r, fill=pop.LIME, outline=pop.INCHIOSTRO,
                          width=3, tags="quad")

    def _premi(self, e):
        distanze = [(e.x - x) ** 2 + (e.y - y) ** 2 for x, y in (self._punto(i) for i in range(4))]
        vicino = min(range(4), key=distanze.__getitem__)
        self._preso = vicino if distanze[vicino] <= (self._r * 3) ** 2 else None

    def _muovi(self, e):
        if self._preso is None:
            return
        self._angoli[self._preso] = [min(1.0, max(0.0, (e.x - self._m) / self._larg)),
                                     min(1.0, max(0.0, (e.y - self._m) / self._alt))]
        self._automatico = False
        self._disegna()

    def _imposta(self, angoli, automatico=False):
        self._angoli = [list(p) for p in angoli]
        self._automatico = automatico
        self._disegna()

    def _torna_automatico(self):
        self._imposta(angoli_automatici(self._dati) or pdf_scansiona.INTERA, automatico=True)

    def _applica(self):
        angoli = None
        if not self._automatico:
            angoli = tuple(pdf_scansiona._ordina_angoli([tuple(p) for p in self._angoli]))
            if not pdf_scansiona.ritaglio_possibile(angoli):
                messagebox.showinfo(tr("Ritaglia la pagina"), tr("Il ritaglio è troppo piccolo: allarga gli angoli."),
                                    parent=self)
                return
        self.destroy()
        self._al_termine(angoli)


# =========================================================================
# SCHERMATE DENTRO L'APP
# =========================================================================
class ScansionaMixin:
    """Metodi di PDFSuiteApp per lo strumento "scansiona"."""

    # ---------------------------------------------------------------- stato
    def _scan_azzera(self):
        """Ferma telefono e scanner e butta le pagine (le foto temporanee si cancellano)."""
        self._scan_ferma_telefono()
        if getattr(self, "_scan_annulla", None) is not None:
            self._scan_annulla.set()
        cartella = getattr(self, "_scan_cartella", None)
        if cartella:
            shutil.rmtree(cartella, ignore_errors=True)     # (resta comunque tra quelle da pulire all'uscita)
        self._scan_cartella = None
        self._scan_pagine = []
        self._scan_cache = {}
        self._scan_coda = queue.Queue()     # coda nuova: gli eventi rimasti in quella vecchia si perdono
        self._scan_annulla = None
        self._scan_in_corso = False
        self._scan_vista = "sorgenti"
        self._scan_collegato = False
        self._scan_scanner = None           # None = ricerca non ancora finita
        self._scan_ricerca = False

    def _scan_prepara_cartella(self):
        if not self._scan_cartella:
            self._scan_cartella = tempfile.mkdtemp(prefix="pdfsuite_")
            pdf_engine._segna_proprietario(self._scan_cartella)
            self._cartelle_temporanee.append(self._scan_cartella)
        return self._scan_cartella

    def _scan_ferma_telefono(self):
        server, self._scan_server = getattr(self, "_scan_server", None), None
        if server is not None:
            server.ferma()

    def _scan_conferma_uscita(self, chiusura=False):
        """Chiede conferma prima di perdere le pagine scansionate e non ancora salvate."""
        if (self.strumento_corrente != "scansiona" or not self._scan_pagine
                or getattr(self, "_schermata", None) not in ("upload", "workspace")):
            return True
        domanda = (tr("Hai pagine scansionate non salvate. Vuoi chiudere l'app e perderle?") if chiusura
                   else tr("Hai pagine scansionate non salvate. Vuoi uscire e perderle?"))
        return messagebox.askyesno(tr("Scansiona PDF"), domanda, parent=self)

    def _scan_aggiungi(self, percorso, dpi=None):
        self._scan_pagine.append({"id": pdf_organizza.nuovo_id(), "file": percorso, "rotazione": 0, "dpi": dpi,
                                  "angoli": None})
        self._scan_aggiorna_file()

    def _scan_aggiorna_file(self):
        self.file_selezionati = [v["file"] for v in self._scan_pagine]

    # ---------------------------------------------------------------- eventi da scanner e telefono
    def _scan_ascolta(self):
        if not getattr(self, "_scan_in_ascolto", False):
            self._scan_in_ascolto = True
            self.after(120, self._scan_giro)

    def _scan_giro(self):
        self._scan_in_ascolto = False
        if self.strumento_corrente != "scansiona":
            return
        self._scan_leggi_eventi()
        if self._scan_server is not None or self._scan_in_corso or self._scan_ricerca:
            self._scan_ascolta()

    def _scan_leggi_eventi(self):
        nuove, rifai, errore = False, False, None
        while True:
            try:
                evento = self._scan_coda.get_nowait()
            except queue.Empty:
                break
            tipo = evento[0]
            if tipo == "pagina":
                self._scan_aggiungi(evento[1], evento[2])
                nuove = True
            elif tipo == "collegato":
                self._scan_collegato = nuove = True
            elif tipo == "scanner":
                self._scan_ricerca, self._scan_scanner, rifai = False, evento[1], True
            elif tipo == "fine":
                self._scan_in_corso, self._scan_annulla, rifai = False, None, True
                errore = evento[1]
        schermata = getattr(self, "_schermata", None)
        if schermata == "workspace" and nuove:
            self.griglia_scansioni.aggiorna()
            self.griglia_scansioni.ridisegna()
            self._scan_aggiorna_conteggio()
        elif schermata == "upload" and rifai and self._scan_vista == "sorgenti":
            self._scan_mostra_sorgenti()
        elif schermata == "upload" and (nuove or rifai):
            self._scan_aggiorna_stato()
        if errore:
            messagebox.showwarning(tr("Scansiona PDF"), errore, parent=self)

    # ---------------------------------------------------------------- schermata 1: telefono o scanner
    def _scan_testata(self, titolo, sottotitolo, al_ritorno, testo_ritorno):
        self.pulisci_schermo()
        self._schermata = "upload"
        barra = ctk.CTkFrame(self.main_container, fg_color="transparent")
        barra.pack(fill="x", padx=30, pady=(18, 0))
        pop.Pulsante(barra, testo=testo_ritorno, comando=al_ritorno, colore=pop.CARTA, altezza=34, dim_font=13,
                     ombra=3, raggio=10).pack(side="left")
        # A destra, sempre allo stesso posto: quante pagine ci sono e il pulsante per andare avanti
        self._scan_avanti = ctk.CTkFrame(barra, fg_color="transparent", width=10, height=10)
        self._scan_avanti.pack(side="right")
        self._scan_mostrate = 0
        centro = ctk.CTkFrame(self.main_container, fg_color="transparent")
        centro.pack(expand=True, fill="both", padx=40, pady=(0, 24))
        ctk.CTkLabel(centro, text=titolo, font=pop.font_titolo(34), text_color=pop.INCHIOSTRO).pack(pady=(4, 4))
        ctk.CTkLabel(centro, text=sottotitolo, font=pop.font(15, True), text_color=pop.INCHIOSTRO,
                     wraplength=780).pack(pady=(0, 18))
        return centro

    def _scan_mostra_caricamento(self):
        if self._scan_vista == "telefono" and self._scan_server is not None:
            self._scan_mostra_qr()
        else:
            self._scan_vista = "sorgenti"
            self._scan_mostra_sorgenti()

    def _scan_mostra_sorgenti(self):
        info = self._scan_info
        centro = self._scan_testata(tr(info["titolo"]), tr(info["sottotitolo"]), self.mostra_dashboard,
                                    tr("←  Torna a tutti gli strumenti"))
        riga = ctk.CTkFrame(centro, fg_color="transparent")
        riga.pack()

        def scheda(icona, colore, titolo, testo):
            cornice = pop.Cornice(riga, raggio=24, ombra=7, margine=16, larghezza=430, altezza=410)
            cornice.pack(side="left", padx=12)
            c = cornice.interno
            img = pop.tessera_icona(icona, colore, lato=60, raggio=17, ombra=4)
            self._icone_cache.append(img)
            ctk.CTkLabel(c, image=img, text="").pack(pady=(10, 8))
            ctk.CTkLabel(c, text=titolo, font=pop.font_titolo(22), text_color=pop.INCHIOSTRO).pack()
            ctk.CTkLabel(c, text=testo, font=pop.font(13), text_color=pop.GRIGIO, wraplength=350).pack(pady=(4, 0))
            return c

        # --- Telefono
        c = scheda("phone", pop.ROSA, tr("Con il telefono"),
                   tr("Inquadra un QR e fotografa i fogli: le foto arrivano qui da sole, senza passare da Internet."))
        pop.Pulsante(c, testo=tr("Mostra il QR"), comando=self._scan_usa_telefono, colore=pop.LIME, altezza=56,
                     larghezza=300, dim_font=18, ombra=5, raggio=14).pack(side="bottom", pady=(0, 18))
        pop.Pillola(c, "✦ " + tr("Non serve installare nulla"), colore=pop.GIALLO, dim_font=12, altezza=28,
                    padx=14).pack(expand=True)

        # --- Scanner (solo Windows)
        if pdf_scansiona.SCANNER_DISPONIBILE:
            c = scheda("scanner", pop.CIANO, tr("Con lo scanner"),
                       tr("Usa lo scanner o la stampante multifunzione collegata al computer."))
            self._scan_comandi_scanner(c)
            if self._scan_scanner is None:
                self._scan_cerca_scanner()
        self._scan_aggiorna_stato()

    def _scan_comandi_scanner(self, c):
        grande = dict(altezza=56, larghezza=300, dim_font=18, ombra=5, raggio=14)
        if self._scan_in_corso:
            pop.Pulsante(c, testo=tr("Annulla"), comando=self._scan_interrompi, colore=pop.CARTA,
                         **grande).pack(side="bottom", pady=(0, 18))
            barra = ctk.CTkProgressBar(c, width=290, height=18, mode="indeterminate", progress_color=pop.LIME,
                                       fg_color=pop.CARTA, border_width=2, border_color=pop.INCHIOSTRO, corner_radius=9)
            self._scan_lbl_scanner = ctk.CTkLabel(c, text=tr("Scansione in corso..."), font=pop.font(15, True),
                                                  text_color=pop.INCHIOSTRO)
            self._scan_lbl_scanner.pack(pady=(26, 8))
            barra.pack()
            barra.start()
            return
        if not self._scan_scanner:
            if self._scan_scanner is None:
                testo = tr("Cerco gli scanner collegati...")
            else:
                testo = tr("Nessuno scanner trovato. Accendilo, collegalo al computer e cerca di nuovo.")
                pop.Pulsante(c, testo=tr("Cerca di nuovo"), comando=self._scan_ricomincia_ricerca, colore=pop.GIALLO,
                             **grande).pack(side="bottom", pady=(0, 18))
            ctk.CTkLabel(c, text=testo, font=pop.font(14, True), text_color=pop.INCHIOSTRO,
                         wraplength=330).pack(expand=True)
            return

        pop.Pulsante(c, testo=tr("Scansiona ancora") if self._scan_pagine else tr("Scansiona"),
                     comando=self._scan_avvia_scanner, colore=pop.LIME, **grande).pack(side="bottom", pady=(0, 18))
        comandi = ctk.CTkFrame(c, fg_color="transparent")
        comandi.pack(expand=True)
        nomi = [s["nome"] for s in self._scan_scanner]
        if len(set(nomi)) < len(nomi):
            nomi = [f"{i + 1}. {n}" for i, n in enumerate(nomi)]
        self._scan_nomi = nomi
        scelto = getattr(self, "_scan_nome_scelto", None)
        self.cb_scan_scanner = ctk.CTkComboBox(comandi, values=nomi, width=350, state="readonly",
                                               command=lambda _: self._scan_aggiorna_fonti())
        self.cb_scan_scanner.set(scelto if scelto in nomi else nomi[0])
        self.cb_scan_scanner.pack(pady=(0, 8))
        riga = ctk.CTkFrame(comandi, fg_color="transparent")
        riga.pack()
        self.cb_scan_fonte = ctk.CTkComboBox(riga, width=202, state="readonly")
        self.cb_scan_fonte.pack(side="left", padx=(0, 8))
        self.cb_scan_dpi = ctk.CTkComboBox(riga, values=list(RISOLUZIONI), width=140, state="readonly")
        dpi = lingua.leggi_valore("scansiona_dpi", "300 DPI")
        self.cb_scan_dpi.set(dpi if dpi in RISOLUZIONI else "300 DPI")
        self.cb_scan_dpi.pack(side="left")
        self._scan_aggiorna_fonti()

    def _scan_scanner_scelto(self):
        return self._scan_scanner[self._scan_nomi.index(self.cb_scan_scanner.get())]

    def _scan_aggiorna_fonti(self):
        scanner = self._scan_scanner_scelto()
        piano, alimentatore = tr("Piano in vetro"), tr("Alimentatore fogli")
        voci = ([piano] if scanner["piano"] else []) + ([alimentatore] if scanner["alimentatore"] else [])
        preferita = alimentatore if getattr(self, "_scan_alimentatore", False) else piano
        self.cb_scan_fonte.configure(values=voci)
        self.cb_scan_fonte.set(preferita if preferita in voci else voci[0])

    def _scan_ricomincia_ricerca(self):
        self._scan_scanner = None
        self._scan_mostra_sorgenti()

    def _scan_cerca_scanner(self):
        if self._scan_ricerca:
            return
        self._scan_ricerca = True
        coda = self._scan_coda

        def lavoro():
            try:
                trovati = pdf_scansiona.elenca_scanner()
            except Exception:
                pdf_engine.logger.exception("Ricerca degli scanner non riuscita")
                trovati = []
            coda.put(("scanner", trovati))
        threading.Thread(target=lavoro, daemon=True).start()
        self._scan_ascolta()

    def _scan_avvia_scanner(self):
        if self._scan_in_corso:
            return
        scanner = self._scan_scanner_scelto()
        self._scan_nome_scelto = self.cb_scan_scanner.get()
        self._scan_alimentatore = alimentatore = self.cb_scan_fonte.get() == tr("Alimentatore fogli")
        lingua.salva_valore("scansiona_dpi", self.cb_scan_dpi.get())
        dpi = int(self.cb_scan_dpi.get().split()[0])
        self._scan_in_corso = True
        annulla = self._scan_annulla = threading.Event()
        coda, cartella = self._scan_coda, self._scan_prepara_cartella()

        def lavoro():
            errore = None
            try:
                pdf_scansiona.scansiona(scanner["id"], cartella, dpi=dpi, alimentatore=alimentatore, annulla=annulla,
                                        su_pagina=lambda percorso, d: coda.put(("pagina", percorso, d)))
            except pdf_engine.OperazioneAnnullata:
                pass
            except pdf_engine.PdfSuiteError as e:
                errore = str(e)
            except Exception as e:
                pdf_engine.logger.exception("Scansione non riuscita")
                errore = tr("Si è verificato un errore imprevisto:") + f"\n{e}"
            coda.put(("fine", errore))
        threading.Thread(target=lavoro, daemon=True).start()
        self._scan_mostra_sorgenti()
        self._scan_ascolta()

    def _scan_interrompi(self):
        if self._scan_annulla is not None:
            self._scan_annulla.set()
            self._scan_lbl_scanner.configure(text=tr("Annullamento in corso..."))

    def _scan_aggiorna_stato(self):
        """Conteggio delle pagine e pulsante "Continua" in alto a destra; stato del telefono sotto il QR."""
        n = len(self._scan_pagine)
        if n != self._scan_mostrate:
            self._scan_mostrate = n
            for w in self._scan_avanti.winfo_children():
                w.destroy()
            pop.Pulsante(self._scan_avanti, testo=tr("Continua  →"), comando=self.mostra_schermata_workspace,
                         colore=pop.LIME, altezza=34, dim_font=13, ombra=3, raggio=10).pack(side="right")
            pop.Pillola(self._scan_avanti, tr("1 pagina pronta") if n == 1 else tr("{n} pagine pronte", n=n),
                        colore=pop.GIALLO, dim_font=13, altezza=30, padx=14).pack(side="right", padx=(0, 12))
        etichetta = getattr(self, "_scan_lbl_telefono", None)
        if self._scan_vista == "telefono" and etichetta is not None and etichetta.winfo_exists():
            ricevute = self._scan_server.ricevute if self._scan_server else 0
            if ricevute:
                testo = tr("1 foto ricevuta") if ricevute == 1 else tr("{n} foto ricevute", n=ricevute)
            elif self._scan_collegato:
                testo = tr("Telefono collegato: scatta la prima foto")
            else:
                testo = tr("In attesa del telefono...")
            etichetta.configure(text=testo)
            self._scan_box_telefono.configure(fg_color="#E4FBD0" if ricevute or self._scan_collegato else pop.CREMA)

    # ---------------------------------------------------------------- schermata 2: QR per il telefono
    def _scan_usa_telefono(self):
        if self._scan_server is None:
            coda = self._scan_coda
            try:
                self._scan_server = pdf_scansiona.ServerTelefono(
                    self._scan_prepara_cartella(), su_foto=lambda percorso: coda.put(("pagina", percorso, None)),
                    su_collegato=lambda: coda.put(("collegato",)))
            except pdf_engine.PdfSuiteError as e:
                messagebox.showwarning(tr("Scansiona PDF"), str(e), parent=self)
                return
            self._scan_collegato = False
        self._scan_vista = "telefono"
        self._scan_mostra_qr()
        self._scan_ascolta()

    def _scan_torna_sorgenti(self):
        self._scan_vista = "sorgenti"
        self._scan_mostra_sorgenti()

    def _scan_mostra_qr(self):
        centro = self._scan_testata(tr("Scansiona con il telefono"),
                                    tr("Telefono e computer devono essere sulla stessa rete Wi-Fi."),
                                    self._scan_torna_sorgenti, tr("←  Indietro"))
        cornice = pop.Cornice(centro, raggio=24, ombra=8, margine=18, larghezza=860, altezza=400)
        cornice.pack()
        c = cornice.interno

        qr = pdf_scansiona.qr_pil(self._scan_server.url, round(290 * pop._scala(self)))
        self._scan_foto_qr = ImageTk.PhotoImage(qr)
        tk.Label(c, image=self._scan_foto_qr, bd=0, highlightthickness=3, highlightbackground=pop.INCHIOSTRO,
                 bg="#FFFFFF").pack(side="left", padx=(16, 30))

        destra = ctk.CTkFrame(c, fg_color="transparent")
        destra.pack(side="left", fill="both", expand=True, padx=(0, 10), pady=4)
        self._scan_box_telefono = ctk.CTkFrame(destra, fg_color=pop.CREMA, corner_radius=12, border_width=2,
                                               border_color=pop.INCHIOSTRO)
        self._scan_box_telefono.pack(side="bottom", fill="x")
        self._scan_lbl_telefono = ctk.CTkLabel(self._scan_box_telefono, text="", font=pop.font(15, True),
                                               text_color=pop.INCHIOSTRO)
        self._scan_lbl_telefono.pack(padx=14, pady=9)
        ctk.CTkLabel(destra, text=tr("Se il computer chiede il permesso di usare la rete, premi Consenti."),
                     font=pop.font(12), text_color=pop.GRIGIO, wraplength=410, justify="left"
                     ).pack(side="bottom", anchor="w", pady=(0, 10))
        for n, (titolo, testo, colore) in enumerate((
                (tr("Inquadra il QR"), tr("Apri la fotocamera del telefono e tocca il link che compare."), pop.GIALLO),
                (tr("Fotografa i fogli"), tr("Uno alla volta, su un piano più scuro della carta."), pop.ROSA),
                (tr("Premi Continua qui sul PC"), tr("Le pagine arrivano da sole, già ritagliate."), pop.CIANO)), 1):
            riga = ctk.CTkFrame(destra, fg_color="transparent")
            riga.pack(anchor="w", pady=(0, 14))
            pop.Pillola(riga, str(n), colore=colore, dim_font=16, altezza=34, padx=12).pack(side="left", padx=(0, 12))
            testi = ctk.CTkFrame(riga, fg_color="transparent")
            testi.pack(side="left")
            ctk.CTkLabel(testi, text=titolo, font=pop.font(16, True), text_color=pop.INCHIOSTRO, height=20
                         ).pack(anchor="w")
            ctk.CTkLabel(testi, text=testo, font=pop.font(13), text_color=pop.GRIGIO, wraplength=360, justify="left"
                         ).pack(anchor="w")
        self._scan_aggiorna_stato()

    # ---------------------------------------------------------------- schermata 3: pagine e opzioni
    def _scan_opzioni(self):
        return bool(self.var_scan_ritaglio.get()), bool(self.var_scan_raddrizza.get()), self._scan_colore

    def _scan_prepara_variabili(self):
        if not hasattr(self, "var_scan_ritaglio"):
            self.var_scan_ritaglio = tk.BooleanVar(value=True)
            self.var_scan_raddrizza = tk.BooleanVar(value=True)
            self.var_scan_ocr = tk.BooleanVar(value=False)
            self._scan_colore = "originale"
            self._scan_colore_scelto = False
            self._scan_lingua_ocr = "ita" if lingua.LINGUA == "it" else "eng"
        if not self._scan_colore_scelto:          # finché non si sceglie: Magico per le foto, Originale per lo scanner
            self._scan_colore = "magico" if any(not v.get("dpi") for v in self._scan_pagine) else "originale"

    def _scan_mostra_pagine(self):
        if not self._scan_pagine:
            self._scan_mostra_caricamento()
            return
        self.pulisci_schermo()
        self._schermata = "workspace"
        self._scan_prepara_variabili()
        self.main_container.grid_columnconfigure(0, weight=1)
        self.main_container.grid_columnconfigure(1, weight=0)
        self.main_container.grid_rowconfigure(0, weight=1)
        area = ctk.CTkFrame(self.main_container, fg_color="transparent")
        area.grid(row=0, column=0, sticky="nsew", padx=(25, 15), pady=18)
        barra = ctk.CTkFrame(area, fg_color="transparent")
        barra.pack(fill="x", pady=(0, 15))
        pop.Pulsante(barra, testo=tr("←  Torna a tutti gli strumenti"), comando=self.mostra_dashboard, colore=pop.CARTA,
                     altezza=34, dim_font=13, ombra=3, raggio=10).pack(side="left")
        pop.Pulsante(barra, testo=tr("+  Aggiungi altre pagine"), comando=self.mostra_schermata_upload,
                     colore=pop.GIALLO, altezza=34, dim_font=13, ombra=3, raggio=10).pack(side="right")
        self.griglia_scansioni = GrigliaScansioni(area, self._scan_pagine, self._scan_cache, self._scan_opzioni,
                                                  on_cambio=self._scan_pagine_cambiate, on_ritaglia=self._scan_ritaglia)
        self.griglia_scansioni.pack(fill="both", expand=True)

        colonna = ctk.CTkFrame(self.main_container, fg_color=pop.INCHIOSTRO, width=352, corner_radius=0)
        colonna.grid(row=0, column=1, sticky="nsew")
        colonna.grid_propagate(False)
        colonna.pack_propagate(False)
        sidebar = ctk.CTkFrame(colonna, fg_color=pop.CARTA, corner_radius=0)
        sidebar.pack(fill="both", expand=True, padx=(3, 0))
        self._costruisci_sidebar_opzioni(sidebar)

    def _scan_pagine_cambiate(self):
        self._scan_aggiorna_file()
        if self._scan_pagine:
            self._scan_aggiorna_conteggio()
        else:
            self.after(10, self.mostra_schermata_upload)

    def _scan_aggiorna_conteggio(self):
        lbl = getattr(self, "lbl_scan_conteggio", None)
        if lbl is not None and lbl.winfo_exists():
            n = len(self._scan_pagine)
            lbl.configure(text=tr("1 pagina nel nuovo PDF") if n == 1 else tr("{n} pagine nel nuovo PDF", n=n))

    def _scan_ritaglia(self, voce):
        def fatto(angoli):
            voce["angoli"] = angoli
            self.griglia_scansioni.aggiorna()
        try:
            FinestraRitaglio(self, voce, self._scan_cache[voce["id"]], fatto)
        except Exception as e:
            pdf_engine.logger.exception("Ritaglio a mano non riuscito")
            messagebox.showerror(tr("Scansiona PDF"), tr("Si è verificato un errore imprevisto:") + f"\n{e}", parent=self)

    def _opzioni_scansiona(self, parent):
        self.lbl_scan_conteggio = ctk.CTkLabel(parent, text="", font=pop.font(13, True), text_color=pop.INCHIOSTRO)
        self.lbl_scan_conteggio.pack(side="bottom", anchor="w", pady=(8, 0))
        self._scan_aggiorna_conteggio()
        contenitore = ctk.CTkScrollableFrame(parent, fg_color="transparent", width=280)
        contenitore.pack(fill="both", expand=True)
        contenitore._parent_canvas.configure(yscrollincrement=12)
        parent = contenitore

        def interruttore(var, nome, descr, comando):
            riga = ctk.CTkFrame(parent, fg_color=pop.CREMA, corner_radius=14, border_width=2, border_color=pop.INCHIOSTRO)
            riga.pack(fill="x", pady=3)
            testi = ctk.CTkFrame(riga, fg_color="transparent")
            testi.pack(side="left", fill="x", expand=True, padx=(12, 4), pady=8)
            ctk.CTkLabel(testi, text=nome, font=pop.font(13, True), text_color=pop.INCHIOSTRO, anchor="w").pack(anchor="w")
            ctk.CTkLabel(testi, text=descr, font=pop.font(11), text_color=pop.GRIGIO, anchor="w", justify="left",
                         wraplength=175).pack(anchor="w")
            ctk.CTkSwitch(riga, text="", variable=var, onvalue=True, offvalue=False, width=48, switch_width=42,
                          switch_height=22, progress_color=pop.LIME, button_color=pop.INCHIOSTRO,
                          button_hover_color="#333333", fg_color="#E9E4D4", border_width=2,
                          border_color=pop.INCHIOSTRO, command=comando).pack(side="right", padx=(0, 8))

        def rifai():
            self.griglia_scansioni.aggiorna()

        pop.etichetta_sezione(parent, tr("FOGLIO")).pack(anchor="w", pady=(0, 6))
        interruttore(self.var_scan_ritaglio, tr("Ritaglio automatico"), tr("Trova il foglio e toglie lo sfondo."), rifai)
        interruttore(self.var_scan_raddrizza, tr("Raddrizzamento"), tr("Raddrizza le scansioni inclinate."), rifai)

        pop.etichetta_sezione(parent, tr("COLORE DI OUTPUT")).pack(anchor="w", pady=(14, 6))
        griglia = ctk.CTkFrame(parent, fg_color="transparent")
        griglia.pack(fill="x")
        griglia.grid_columnconfigure(tuple(range(6)), weight=1, uniform="col")
        tessere = {}

        def scegli(codice, a_mano=True):
            self._scan_colore = codice
            self._scan_colore_scelto = self._scan_colore_scelto or a_mano
            for c, t in tessere.items():
                t.configure(border_width=3 if c == codice else 2, fg_color=pop.GIALLO if c == codice else pop.CARTA)
            rifai()

        for i, (codice, nome, campioni) in enumerate((
                ("magico", tr("Magico"), ("#FF2D2D", "#FFFFFF", "#0A5CFF")),
                ("schiarisci", tr("Schiarisci"), ("#D9C9A3", "#EFE8D6", "#FFFFFF")),
                ("originale", tr("Originale"), ("#E5322D", "#2563EB", "#F59E0B")),
                ("bn", tr("Bianco e nero"), ("#111827", "#FFFFFF", "#111827")),
                ("grigi", tr("Scala di grigi"), ("#374151", "#9CA3AF", "#E5E7EB")))):
            tessera = ctk.CTkFrame(griglia, fg_color=pop.CARTA, corner_radius=12, border_width=2,
                                   border_color=pop.INCHIOSTRO, cursor="hand2", height=74)
            riga, col, largo = (0, i * 2, 2) if i < 3 else (1, (i - 3) * 3, 3)       # tre sopra, due sotto
            tessera.grid(row=riga, column=col, columnspan=largo, padx=3, pady=3, sticky="nsew")
            strisce = ctk.CTkFrame(tessera, fg_color="transparent")
            strisce.pack(pady=(10, 4))
            for colore in campioni:
                ctk.CTkFrame(strisce, width=14, height=22, corner_radius=3, fg_color=colore, border_width=1,
                             border_color=pop.INCHIOSTRO).pack(side="left", padx=1)
            etichetta = ctk.CTkLabel(tessera, text=nome, font=pop.font(11, True), text_color=pop.INCHIOSTRO)
            etichetta.pack(pady=(0, 8))
            for w in (tessera, strisce, etichetta, *strisce.winfo_children()):
                w.bind("<Button-1>", lambda e, c=codice: scegli(c))
            tessere[codice] = tessera
        scegli(self._scan_colore, a_mano=False)

        pop.etichetta_sezione(parent, tr("TESTO")).pack(anchor="w", pady=(14, 6))
        installate = pdf_engine.lingue_ocr_installate()
        voci = sorted(((c, tr(n)) for c, n in pdf_engine.LINGUE_OCR),
                      key=lambda v: (v[0] != self._scan_lingua_ocr, v[0] not in installate))
        nomi = {nome if c in installate else f"{nome}  ⬇": c for c, nome in voci}

        def mostra_lingua():
            if self.var_scan_ocr.get():
                menu.pack(fill="x", pady=(6, 4))
                contenitore.after(50, lambda: contenitore._parent_canvas.yview_moveto(1.0))
            else:
                menu.pack_forget()

        interruttore(self.var_scan_ocr, tr("Testo ricercabile (OCR)"), tr("Potrai cercare e copiare il testo."),
                     mostra_lingua)
        menu = ctk.CTkComboBox(parent, values=list(nomi), state="readonly",
                               command=lambda nome: setattr(self, "_scan_lingua_ocr", nomi[nome]))
        menu.set(next(n for n, c in nomi.items() if c == self._scan_lingua_ocr))
        if self.var_scan_ocr.get():
            menu.pack(fill="x", pady=(6, 4))


    def _scan_parametri(self):
        ritaglio, raddrizza, colore = self._scan_opzioni()
        return {"pagine": [dict(v) for v in self._scan_pagine], "ritaglio": ritaglio, "raddrizza": raddrizza,
                "colore": colore, "lingue_ocr": [self._scan_lingua_ocr] if self.var_scan_ocr.get() else None}

    @staticmethod
    def _scan_nome_file():
        return f"{tr('scansione')}_{datetime.date.today().isoformat()}.pdf"
