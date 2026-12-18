# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
"""
Strumento "Organizza PDF" (stile iLovePDF).

Mostra le miniature di tutte le pagine dei PDF caricati in una griglia:
  - si trascinano per cambiarne l'ordine (le altre si spostano per fare spazio)
  - passando sopra una pagina compaiono "Ruota" ed "Elimina"
  - il "+" che compare tra due pagine inserisce una pagina bianca
  - con più PDF ogni pagina ha la lettera colorata del file da cui viene (A, B, C...)

Le pagine sono dizionari (vedi pdf_engine.organize_pdf):
  {"id": n, "file": percorso, "pagina": indice da 0, "rotazione": 0/90/180/270}
  {"id": n, "bianca": True, "larghezza": pt, "altezza": pt}
La lista appartiene all'applicazione: questo widget la modifica sul posto e avvisa con on_cambio.
"""
import itertools
import queue
import threading
import tkinter as tk

import customtkinter as ctk
from PIL import Image, ImageTk

import pdf_engine
import pop_stile as pop
from lingua import tr

# Colori dello stile "Pop" (v6)
COLOR_PRIMARY = pop.INCHIOSTRO
COLOR_BG = pop.SFONDO
COLOR_BORDO = pop.INCHIOSTRO
COLOR_TESTO = pop.INCHIOSTRO
COLOR_TESTO_CHIARO = pop.GRIGIO_CHIARO
COLORI_FILE = [pop.ROSA, pop.CIANO, pop.LIME, pop.GIALLO, pop.VIOLA, pop.ARANCIO, pop.BLU, pop.VERDE]
OMBRA_CARD = 5

LARG_CARD = 150             # riquadro della pagina
ALT_CARD = 196
LATO_MINI = (126, 168)      # spazio massimo della miniatura dentro il riquadro
SPAZIO_X = 38               # spazio orizzontale tra le pagine (lì compare il "+")
SPAZIO_Y = 52               # spazio verticale (lì sta il numero di pagina)
MARGINE = 30
SOGLIA_TRASCINAMENTO = 6

_contatore_id = itertools.count(1)


def nuovo_id():
    return next(_contatore_id)


def lettera_file(indice):
    """0 -> A, 1 -> B, ... 25 -> Z, 26 -> AA"""
    testo = ""
    indice += 1
    while indice:
        indice, resto = divmod(indice - 1, 26)
        testo = chr(65 + resto) + testo
    return testo


def colore_file(indice):
    return COLORI_FILE[indice % len(COLORI_FILE)]


def pagine_del_file(percorso):
    """Le pagine di un PDF, nell'ordine originale e senza rotazioni aggiunte."""
    totale = len(pdf_engine.dimensioni_pagine(percorso))
    return [{"id": nuovo_id(), "file": percorso, "pagina": n, "rotazione": 0} for n in range(totale)]


class OrganizzatorePDF(tk.Frame):
    """Griglia di miniature riordinabili. 'file_ordine' serve solo per lettere e colori."""

    def __init__(self, master, pagine, file_ordine, cache_miniature, on_cambio=None):
        super().__init__(master, bg=COLOR_BG)
        self.pagine = pagine
        self.file_ordine = list(file_ordine)
        self.cache = cache_miniature          # {percorso: {"mini": [PIL], "misure": [(w, h)]}} condivisa con l'app
        self.on_cambio = on_cambio
        self._mac = self.tk.call("tk", "windowingsystem") == "aqua"

        self._foto = {}                       # (file, pagina, rotazione) -> PhotoImage
        self._pos = {}                        # id -> (x, y) angolo in alto a sinistra della card
        self._colonne = 1
        self._sinistra = MARGINE
        self._sotto = None                    # id della pagina sotto il mouse
        self._premuto = None                  # dati del clic in corso
        self._trascina = None                 # dati del trascinamento in corso
        self._auto_scorri = None
        self._ridisegno_in_attesa = None
        self._coda = queue.Queue()

        # Sagome delle pagine (bordo nero arrotondato + ombra piena): normale, sotto il mouse, trascinata
        self._img_card = {}
        for stato, colore in (("normale", pop.CARTA), ("sopra", pop.GIALLO), ("trascina", pop.LIME)):
            forma = pop.disegna_forma(LARG_CARD + OMBRA_CARD, ALT_CARD + OMBRA_CARD, colore, 12, OMBRA_CARD, 2.5)
            self._img_card[stato] = ImageTk.PhotoImage(forma)
        self.canvas = tk.Canvas(self, bg=COLOR_BG, highlightthickness=0, cursor="arrow")
        sb = ctk.CTkScrollbar(self, orientation="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)

        c = self.canvas
        c.bind("<Configure>", self._ridimensionato)
        c.bind("<Motion>", self._mouse_mosso)
        c.bind("<Leave>", lambda e: self._imposta_sotto(None, None) if not self._trascina else None)
        c.bind("<ButtonPress-1>", self._mouse_premuto)
        c.bind("<B1-Motion>", self._mouse_trascinato)
        c.bind("<ButtonRelease-1>", self._mouse_rilasciato)
        c.bind("<MouseWheel>", self._rotella)
        c.bind("<Button-4>", lambda e: c.yview_scroll(-3, "units"))
        c.bind("<Button-5>", lambda e: c.yview_scroll(3, "units"))

        self._carica_miniature()

    # ================================================================== MINIATURE
    def _carica_miniature(self):
        """Le miniature dei file non ancora visti si preparano in un thread: intanto si vedono i riquadri vuoti."""
        mancanti = [f for f in self.file_ordine if f not in self.cache]
        for f in mancanti:
            self.cache[f] = {"mini": None, "misure": pdf_engine.dimensioni_pagine(f)}
        if not mancanti:
            return

        def lavoro():
            for f in mancanti:
                try:
                    mini = pdf_engine.miniature_pagine(f, max_size=LATO_MINI)
                except Exception:
                    pdf_engine.logger.exception("Miniature non riuscite: %s", f)
                    mini = []
                self._coda.put((f, mini))

        threading.Thread(target=lavoro, daemon=True).start()
        self.after(80, self._leggi_coda)

    def _leggi_coda(self):
        if not self.winfo_exists():
            return
        arrivate = False
        while True:
            try:
                f, mini = self._coda.get_nowait()
            except queue.Empty:
                break
            self.cache[f]["mini"] = mini
            arrivate = True
        if arrivate and not self._trascina:
            self.ridisegna()
        if any(self.cache[f]["mini"] is None for f in self.file_ordine if f in self.cache):
            self.after(80, self._leggi_coda)
        elif arrivate and self._trascina:
            self.after(200, self._leggi_coda_dopo_trascinamento)

    def _leggi_coda_dopo_trascinamento(self):
        if self._trascina:
            self.after(200, self._leggi_coda_dopo_trascinamento)
        else:
            self.ridisegna()

    def _foto_pagina(self, voce):
        if voce.get("bianca"):
            return None
        dati = self.cache.get(voce["file"])
        if not dati or not dati["mini"] or voce["pagina"] >= len(dati["mini"]):
            return None
        rot = voce.get("rotazione", 0) % 360
        chiave = (voce["file"], voce["pagina"], rot)
        if chiave not in self._foto:
            img = dati["mini"][voce["pagina"]]
            if rot:
                img = img.rotate(-rot, expand=True)          # PIL ruota in senso antiorario
                img.thumbnail(LATO_MINI, Image.Resampling.LANCZOS)
            self._foto[chiave] = ImageTk.PhotoImage(img)
        return self._foto[chiave]

    def misure_visibili(self, voce):
        """(larghezza, altezza) in punti della pagina come apparirà nel PDF finale."""
        if voce.get("bianca"):
            return voce.get("larghezza") or pdf_engine.A4_PT[0], voce.get("altezza") or pdf_engine.A4_PT[1]
        misure = self.cache.get(voce["file"], {}).get("misure") or []
        w, h = misure[voce["pagina"]] if voce["pagina"] < len(misure) else pdf_engine.A4_PT
        if voce.get("rotazione", 0) % 180:
            w, h = h, w
        return w, h

    # ================================================================== GEOMETRIA
    def _calcola_colonne(self):
        larghezza = max(self.canvas.winfo_width(), LARG_CARD + 2 * MARGINE)
        self._colonne = max(1, (larghezza - 2 * MARGINE + SPAZIO_X) // (LARG_CARD + SPAZIO_X))
        usata = self._colonne * LARG_CARD + (self._colonne - 1) * SPAZIO_X
        self._sinistra = max(MARGINE, (larghezza - usata) // 2)

    def _xy_slot(self, i):
        r, c = divmod(i, self._colonne)
        return self._sinistra + c * (LARG_CARD + SPAZIO_X), MARGINE + r * (ALT_CARD + SPAZIO_Y)

    def _slot_da_punto(self, x, y, quanti):
        """Posizione d'inserimento (0..quanti) più vicina al punto, durante il trascinamento."""
        passo_x, passo_y = LARG_CARD + SPAZIO_X, ALT_CARD + SPAZIO_Y
        r = int((y - MARGINE + SPAZIO_Y / 2) // passo_y)
        r = max(0, min(r, quanti // self._colonne))
        c = int(round((x - self._sinistra - LARG_CARD / 2) / passo_x))
        c = max(0, min(c, self._colonne - 1))
        return max(0, min(r * self._colonne + c, quanti))

    def _card_in(self, x, y):
        for voce in self.pagine:
            px, py = self._pos.get(voce["id"], (None, None))
            if px is not None and px <= x <= px + LARG_CARD and py <= y <= py + ALT_CARD:
                return voce["id"]
        return None

    def _spazio_in(self, x, y):
        """Se il punto è nello spazio tra due pagine (o dopo l'ultima), restituisce dove inserire."""
        for i in range(len(self.pagine) + 1):
            if i < len(self.pagine):
                px, py = self._xy_slot(i)
                gx0 = px - SPAZIO_X
            else:
                if not self.pagine:
                    return None
                px, py = self._xy_slot(i - 1)
                gx0 = px + LARG_CARD
                px = gx0 + SPAZIO_X
            if gx0 + 4 <= x <= px - 4 and py + 30 <= y <= py + ALT_CARD - 30:
                if i < len(self.pagine) and i % self._colonne == 0:
                    continue          # a sinistra della prima colonna non c'è spazio "tra" pagine
                return i
        return None

    # ================================================================== DISEGNO
    def _ridimensionato(self, event):
        if self._ridisegno_in_attesa:
            self.after_cancel(self._ridisegno_in_attesa)
        self._ridisegno_in_attesa = self.after(60, self.ridisegna)

    def ridisegna(self):
        self._ridisegno_in_attesa = None
        if self._trascina:
            return
        c = self.canvas
        c.delete("all")
        self._sotto = None
        self._calcola_colonne()
        self._pos = {}
        piu_file = len(self.file_ordine) > 1
        for i, voce in enumerate(self.pagine):
            x, y = self._xy_slot(i)
            self._disegna_card(voce, x, y, i + 1, piu_file)
        righe = (len(self.pagine) + self._colonne - 1) // self._colonne
        altezza = MARGINE * 2 + righe * (ALT_CARD + SPAZIO_Y)
        c.configure(scrollregion=(0, 0, c.winfo_width(), max(altezza, c.winfo_height())))
        if not self.pagine:
            c.create_text(c.winfo_width() / 2, 120, text=tr("Nessuna pagina. Aggiungi un file o ripristina il documento."),
                          fill=COLOR_TESTO_CHIARO, font=(pop.FONT_TESTO, 13))

    def _disegna_card(self, voce, x, y, numero, piu_file):
        c = self.canvas
        tag = f"c{voce['id']}"
        self._pos[voce["id"]] = (x, y)
        c.create_image(x, y, image=self._img_card["normale"], anchor="nw",
                       tags=(tag, "card", f"bordo{voce['id']}"))
        cx, cy = x + LARG_CARD / 2, y + ALT_CARD / 2
        foto = self._foto_pagina(voce)
        if foto is not None:
            c.create_image(cx, cy, image=foto, tags=(tag, "card"))
            w2, h2 = foto.width() / 2, foto.height() / 2
            c.create_rectangle(cx - w2, cy - h2, cx + w2, cy + h2, outline=pop.INCHIOSTRO, tags=(tag, "card"))
        else:
            # pagina bianca, o miniatura ancora in preparazione
            w, h = self.misure_visibili(voce)
            scala = min(LATO_MINI[0] / w, LATO_MINI[1] / h)
            w2, h2 = w * scala / 2, h * scala / 2
            c.create_rectangle(cx - w2, cy - h2, cx + w2, cy + h2, fill="#FFFFFF", outline=pop.INCHIOSTRO,
                               tags=(tag, "card"))
            if voce.get("bianca"):
                c.create_text(cx, cy, text=tr("Pagina\nbianca"), fill=pop.GRIGIO_CHIARO, justify="center",
                              font=(pop.FONT_TESTO, 10), tags=(tag, "card"))
            else:
                c.create_text(cx, cy, text="…", fill=pop.GRIGIO_CHIARO, font=(pop.FONT_TESTO, 16), tags=(tag, "card"))
        if piu_file and not voce.get("bianca") and voce["file"] in self.file_ordine:
            idx = self.file_ordine.index(voce["file"])
            c.create_oval(x + 7, y + 7, x + 29, y + 29, fill=colore_file(idx), outline=pop.INCHIOSTRO, width=2,
                          tags=(tag, "card"))
            c.create_text(x + 18, y + 18, text=lettera_file(idx), fill=pop.INCHIOSTRO,
                          font=(pop.FONT_TESTO, 9, "bold"), tags=(tag, "card"))
        c.create_text(x + LARG_CARD / 2, y + ALT_CARD + 16, text=str(numero), fill=COLOR_TESTO,
                      font=(pop.FONT_TESTO, 11, "bold"), tags=(tag, "card", "numero"))

    def _disegna_azioni(self, id_):
        """Pulsanti Ruota / Elimina sopra la pagina sotto il mouse."""
        c = self.canvas
        c.delete("azioni")
        if id_ is None or id_ not in self._pos:
            return
        x, y = self._pos[id_]
        c.itemconfigure(f"bordo{id_}", image=self._img_card["sopra"])
        voce = self._voce(id_)
        bx = x + LARG_CARD - 18
        for azione, glifo in reversed(self._pulsanti_azione(voce)):
            t = ("azioni", f"az_{azione}_{id_}")
            colore = pop.ROSSO if azione == "elimina" else pop.INCHIOSTRO
            c.create_oval(bx - 14, y + 6, bx + 14, y + 34, fill="#FFFFFF", outline=pop.INCHIOSTRO, width=2, tags=t)
            c.create_text(bx, y + 20, text=glifo, fill=colore, font=("Segoe UI Symbol", 13, "bold"), tags=t)
            bx -= 34

    def _pulsanti_azione(self, voce):
        """(azione, simbolo) dei pulsanti che compaiono sopra una pagina."""
        return ([] if voce.get("bianca") else [("ruota", "↻")]) + [("elimina", "✕")]

    def _esegui_azione(self, tipo, id_):
        if tipo == "ruota":
            self.ruota(id_)
        else:
            self.elimina(id_)

    def _disegna_piu(self, indice):
        c = self.canvas
        c.delete("piu")
        if indice is None:
            return
        if indice < len(self.pagine):
            px, py = self._xy_slot(indice)
            gx = px - SPAZIO_X / 2
        else:
            px, py = self._xy_slot(indice - 1)
            gx = px + LARG_CARD + SPAZIO_X / 2
        gy = py + ALT_CARD / 2
        t = ("piu", f"piu_{indice}")
        c.create_line(gx, py + 10, gx, py + ALT_CARD - 10, fill=pop.INCHIOSTRO, width=2, dash=(4, 3), tags=t)
        c.create_oval(gx - 14, gy - 14, gx + 14, gy + 14, fill=pop.LIME, outline=pop.INCHIOSTRO, width=2, tags=t)
        c.create_text(gx, gy - 1, text="+", fill=pop.INCHIOSTRO, font=(pop.FONT_TESTO, 15, "bold"), tags=t)

    # ================================================================== MOUSE
    def _xy(self, event):
        return self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)

    def _voce(self, id_):
        for v in self.pagine:
            if v["id"] == id_:
                return v
        return None

    def _imposta_sotto(self, id_, spazio):
        if id_ != self._sotto:
            if self._sotto is not None:
                self.canvas.itemconfigure(f"bordo{self._sotto}", image=self._img_card["normale"])
            self._sotto = id_
            self._disegna_azioni(id_)
        self._disegna_piu(spazio if id_ is None else None)
        sopra_qualcosa = id_ is not None or spazio is not None
        self.canvas.configure(cursor="hand2" if sopra_qualcosa else "arrow")

    def _azione_sotto_mouse(self):
        for item in self.canvas.find_withtag("current"):
            for t in self.canvas.gettags(item):
                if t.startswith("az_") or t.startswith("piu_"):
                    return t
        return None

    def _mouse_mosso(self, event):
        if self._trascina:
            return
        x, y = self._xy(event)
        id_ = self._card_in(x, y)
        if id_ is None and self._sotto is not None:
            # i pulsanti sporgono di poco dalla card: restano attivi finché ci si è sopra
            if self._azione_sotto_mouse():
                return
        self._imposta_sotto(id_, None if id_ is not None else self._spazio_in(x, y))

    def _mouse_premuto(self, event):
        self.canvas.focus_set()
        x, y = self._xy(event)
        azione = self._azione_sotto_mouse()
        if azione:
            self._premuto = {"azione": azione}
            return
        id_ = self._card_in(x, y)
        self._premuto = {"id": id_, "x": x, "y": y} if id_ is not None else None

    def _mouse_trascinato(self, event):
        x, y = self._xy(event)
        if self._trascina:
            self._sposta_trascinamento(x, y, event)
            return
        p = self._premuto
        if not p or p.get("id") is None:
            return
        if abs(x - p["x"]) + abs(y - p["y"]) >= SOGLIA_TRASCINAMENTO:
            self._inizia_trascinamento(p["id"], p["x"], p["y"])
            self._sposta_trascinamento(x, y, event)

    def _mouse_rilasciato(self, event):
        if self._trascina:
            self._fine_trascinamento()
            self._premuto = None
            return
        p, self._premuto = self._premuto, None
        if not p or "azione" not in p or self._azione_sotto_mouse() != p["azione"]:
            return
        azione = p["azione"]
        if azione.startswith("piu_"):
            self.inserisci_bianca(int(azione[4:]))
        else:
            _, tipo, id_ = azione.split("_")
            self._esegui_azione(tipo, int(id_))

    def _rotella(self, event):
        if self._mac:
            self.canvas.yview_scroll(-event.delta, "units")
        else:
            # anche i piccoli passi del touchpad (delta non multipli di 120): uno scatto = 30% della vista
            pop.scorri_canvas(self.canvas, pop.pixel_rotella(event, self.canvas.winfo_height() * 0.3))

    # ================================================================== TRASCINAMENTO
    def _inizia_trascinamento(self, id_, x, y):
        c = self.canvas
        c.delete("azioni")
        c.delete("piu")
        c.itemconfigure(f"bordo{id_}", image=self._img_card["trascina"])
        c.delete("numero")
        c.tag_raise(f"c{id_}")
        indice = next(i for i, v in enumerate(self.pagine) if v["id"] == id_)
        resto = [v["id"] for v in self.pagine if v["id"] != id_]
        self._trascina = {"id": id_, "ultimo": (x, y), "resto": resto, "slot": indice,
                          "pos_resto": {i: self._pos[i] for i in resto}}
        self.canvas.configure(cursor="fleur")

    def _sposta_trascinamento(self, x, y, event=None):
        t = self._trascina
        lx, ly = t["ultimo"]
        self.canvas.move(f"c{t['id']}", x - lx, y - ly)
        t["ultimo"] = (x, y)
        slot = self._slot_da_punto(x, y, len(t["resto"]))
        if slot != t["slot"]:
            t["slot"] = slot
            ordine = t["resto"][:slot] + [None] + t["resto"][slot:]
            for i, id_ in enumerate(ordine):
                if id_ is None:
                    continue
                nx, ny = self._xy_slot(i)
                ox, oy = t["pos_resto"][id_]
                if (nx, ny) != (ox, oy):
                    self.canvas.move(f"c{id_}", nx - ox, ny - oy)
                    t["pos_resto"][id_] = (nx, ny)
        if event is not None:
            self._gestisci_auto_scorri(event)

    def _gestisci_auto_scorri(self, event):
        altezza = self.canvas.winfo_height()
        direzione = -1 if event.y < 40 else (1 if event.y > altezza - 40 else 0)
        if direzione and not self._auto_scorri:
            def passo():
                if not self._trascina or not self._auto_scorri:
                    self._auto_scorri = None
                    return
                prima = self.canvas.canvasy(0)
                self.canvas.yview_scroll(self._auto_scorri["dir"], "units")
                spostamento = self.canvas.canvasy(0) - prima
                if spostamento:
                    x, y = self._trascina["ultimo"]
                    self._sposta_trascinamento(x, y + spostamento)
                self._auto_scorri["job"] = self.after(40, passo)
            self._auto_scorri = {"dir": direzione}
            passo()
        elif self._auto_scorri:
            if direzione:
                self._auto_scorri["dir"] = direzione
            else:
                job = self._auto_scorri.get("job")
                if job:
                    self.after_cancel(job)
                self._auto_scorri = None

    def _fine_trascinamento(self):
        t, self._trascina = self._trascina, None
        if self._auto_scorri:
            job = self._auto_scorri.get("job")
            if job:
                self.after_cancel(job)
            self._auto_scorri = None
        voce = self._voce(t["id"])
        vecchio = self.pagine.index(voce)
        self.pagine.remove(voce)
        self.pagine.insert(t["slot"], voce)
        self.ridisegna()
        if vecchio != t["slot"]:
            self._cambiato()

    # ================================================================== AZIONI
    def _cambiato(self):
        if self.on_cambio:
            self.on_cambio()

    def ruota(self, id_, gradi=90):
        voce = self._voce(id_)
        if voce and not voce.get("bianca"):
            voce["rotazione"] = (voce.get("rotazione", 0) + gradi) % 360
            self.ridisegna()
            self._cambiato()

    def ruota_tutte(self, gradi=90):
        for voce in self.pagine:
            if not voce.get("bianca"):
                voce["rotazione"] = (voce.get("rotazione", 0) + gradi) % 360
        self.ridisegna()
        self._cambiato()

    def elimina(self, id_):
        voce = self._voce(id_)
        if voce:
            self.pagine.remove(voce)
            self.ridisegna()
            self._cambiato()

    def inserisci_bianca(self, indice):
        """Pagina bianca grande come quella che la precede (o la segue, se è la prima)."""
        vicina = self.pagine[indice - 1] if indice > 0 else (self.pagine[0] if self.pagine else None)
        w, h = self.misure_visibili(vicina) if vicina else pdf_engine.A4_PT
        self.pagine.insert(indice, {"id": nuovo_id(), "bianca": True, "larghezza": w, "altezza": h})
        self.ridisegna()
        self._cambiato()
