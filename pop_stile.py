# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
"""
Stile grafico "Pop" di PDF Factory Studio (dalla v6).

Tavolozza, caratteri, icone disegnate e cornici con l'ombra piena sfalsata.
Tutto l'aspetto dell'app passa da qui: le funzioni restano in pdf_suite.py.
"""
import itertools
import functools
import os
import sys
import shutil
import tkinter as tk

import customtkinter as ctk
from PIL import Image, ImageDraw

# --- Tavolozza -----------------------------------------------------------
INCHIOSTRO = "#111111"      # bordi, ombre, testo
SFONDO = "#FFF3D1"          # crema della finestra
CARTA = "#FFFFFF"           # schede
CREMA = "#FFFBEE"           # righe e riquadri interni
GRIGIO = "#5B5B5B"          # testo secondario
GRIGIO_CHIARO = "#8A8578"   # testo terziario
LIME = "#C6F432"
LIME_SCURO = "#B3DE22"
GIALLO = "#FFD43B"
GIALLO_SCURO = "#F2C21A"
ROSA = "#FF8FD8"
ROSA_SCURO = "#F777C8"
CIANO = "#5CE1E6"
CIANO_SCURO = "#3FD2D8"
VIOLA = "#B18CFF"
BLU = "#6EA8FF"
ARANCIO = "#FF9F43"
VERDE = "#7CE38B"
CORALLO = "#FF7A6B"
LILLA = "#F5A3FF"
ROSSO = "#E5484D"           # solo per eliminare / errori

BORDO = 2                   # spessore bordi neri
OMBRA = 5                   # spostamento dell'ombra piena

# Colore del pulsante "Apri strumento" (a rotazione come nel progetto grafico)
COLORI_PULSANTE = [LIME, GIALLO, CIANO, ROSA, LIME, GIALLO, CIANO, ROSA, LIME, GIALLO]


def scurisci(colore, fattore=0.88):
    r, g, b = (int(colore[i:i + 2], 16) for i in (1, 3, 5))
    return "#%02X%02X%02X" % (int(r * fattore), int(g * fattore), int(b * fattore))


# --- Cartella delle risorse (funziona anche dentro l'exe di PyInstaller) --
def cartella_risorse():
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, "assets")


# --- Caratteri ------------------------------------------------------------
FONT_TESTO = "Segoe UI" if sys.platform == "win32" else "Helvetica"
FONT_TITOLI = FONT_TESTO
_FILE_FONT = ("SpaceGrotesk-Regular.ttf", "SpaceGrotesk-Bold.ttf", "ArchivoBlack-Regular.ttf")


def carica_font():
    """Rende disponibili Space Grotesk e Archivo Black (inclusi nell'app). Se non riesce
    restano i caratteri di sistema: l'app funziona lo stesso."""
    global FONT_TESTO, FONT_TITOLI
    cartella = os.path.join(cartella_risorse(), "fonts")
    ok = True
    for nome in _FILE_FONT:
        percorso = os.path.join(cartella, nome)
        if not os.path.exists(percorso):
            ok = False
            continue
        try:
            if sys.platform == "darwin":
                # Su Mac si copiano nei font dell'utente (Tk li vede all'avvio)
                dest_dir = os.path.expanduser("~/Library/Fonts")
                os.makedirs(dest_dir, exist_ok=True)
                dest = os.path.join(dest_dir, nome)
                if not os.path.exists(dest):
                    shutil.copy2(percorso, dest)
            else:
                ok = ctk.FontManager.load_font(percorso) and ok
        except Exception:
            ok = False
    if ok:
        FONT_TESTO = "Space Grotesk"
        FONT_TITOLI = "Archivo Black"
    return ok


def font(size, bold=False):
    return ctk.CTkFont(family=FONT_TESTO, size=size, weight="bold" if bold else "normal")


def font_titolo(size):
    # Archivo Black è già "nero": il grassetto finto lo rovinerebbe
    if FONT_TITOLI == FONT_TESTO:
        return ctk.CTkFont(family=FONT_TESTO, size=size, weight="bold")
    return ctk.CTkFont(family=FONT_TITOLI, size=size)


# --- Icone ----------------------------------------------------------------
_cache_icone = {}


def _icona_pil(nome, lato_px, colore=INCHIOSTRO):
    chiave = (nome, lato_px, colore)
    if chiave in _cache_icone:
        return _cache_icone[chiave]
    percorso = os.path.join(cartella_risorse(), "icone", nome + ".png")
    try:
        maschera = Image.open(percorso).convert("RGBA").split()[-1].resize((lato_px, lato_px), Image.Resampling.LANCZOS)
    except Exception:
        return None
    img = Image.new("RGBA", (lato_px, lato_px), colore)
    img.putalpha(maschera)
    _cache_icone[chiave] = img
    return img


def icona(nome, lato=18, colore=INCHIOSTRO):
    """Icona disegnata (linea) come CTkImage, nitida anche con lo zoom di Windows."""
    img = _icona_pil(nome, lato * 2, colore)
    if img is None:
        return None
    return ctk.CTkImage(light_image=img, dark_image=img, size=(lato, lato))


@functools.lru_cache(maxsize=96)   # stessa icona = stessa immagine: niente copie a ogni schermata
def tessera_icona(nome, colore, lato=50, raggio=14, ombra=3, bordo=BORDO):
    """Riquadro colorato con bordo nero, ombra piena e icona nera: l'icona degli strumenti."""
    s = 4
    L = (lato + ombra) * s
    img = Image.new("RGBA", (L, L), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    q = lato * s
    if ombra:
        d.rounded_rectangle((ombra * s, ombra * s, ombra * s + q - 1, ombra * s + q - 1), radius=raggio * s, fill=INCHIOSTRO)
    d.rounded_rectangle((0, 0, q - 1, q - 1), radius=raggio * s, fill=colore, outline=INCHIOSTRO, width=bordo * s)
    glifo = _icona_pil(nome, int(q * 0.5))
    if glifo is not None:
        img.alpha_composite(glifo, ((q - glifo.width) // 2, (q - glifo.height) // 2))
    fin = img.resize(((lato + ombra) * 2, (lato + ombra) * 2), Image.Resampling.LANCZOS)
    return ctk.CTkImage(light_image=fin, dark_image=fin, size=(lato + ombra, lato + ombra))


# --- Cornice con ombra piena ------------------------------------------------
def con_ombra(parent, ombra=OMBRA, raggio=16, colore=CARTA, bordo=BORDO, **kwargs):
    """Restituisce (esterno, interno): 'esterno' va posizionato con pack/grid,
    i contenuti vanno messi in 'interno', che ha bordo nero e ombra piena sotto a destra."""
    esterno = ctk.CTkFrame(parent, fg_color="transparent", corner_radius=0)
    sotto = ctk.CTkFrame(esterno, fg_color=INCHIOSTRO, corner_radius=raggio, border_width=0)
    sotto.place(x=ombra, y=ombra, relwidth=1, relheight=1, width=-ombra, height=-ombra)
    interno = ctk.CTkFrame(esterno, fg_color=colore, corner_radius=raggio, border_width=bordo,
                           border_color=INCHIOSTRO, **kwargs)
    interno.pack(fill="both", expand=True, padx=(0, ombra), pady=(0, ombra))
    return esterno, interno


def pulsante(parent, testo, comando, colore=LIME, altezza=44, raggio=12, dim_font=14, ombra=4,
             immagine=None, larghezza=None, **kwargs):
    """Pulsante Pop: colore pieno, bordo nero, testo nero e ombra piena.
    Restituisce (esterno, bottone)."""
    esterno = ctk.CTkFrame(parent, fg_color="transparent", corner_radius=0)
    if ombra:
        sotto = ctk.CTkFrame(esterno, fg_color=INCHIOSTRO, corner_radius=raggio)
        sotto.place(x=ombra, y=ombra, relwidth=1, relheight=1, width=-ombra, height=-ombra)
    extra = {"width": larghezza} if larghezza else {}
    bottone = ctk.CTkButton(esterno, text=testo, command=comando, fg_color=colore, hover_color=scurisci(colore),
                            text_color=INCHIOSTRO, border_width=BORDO, border_color=INCHIOSTRO,
                            corner_radius=raggio, height=altezza, font=font(dim_font, True),
                            image=immagine, compound="left", **extra, **kwargs)
    bottone.pack(fill="both", expand=True, padx=(0, ombra), pady=(0, ombra))
    return esterno, bottone


def etichetta_sezione(parent, testo):
    """Titoletto di sezione: pillola nera con testo bianco."""
    return ctk.CTkLabel(parent, text=" " + testo + " ", fg_color=INCHIOSTRO, text_color="#FFFFFF",
                        corner_radius=6, font=font(11, True), height=22)


def tema_ctk():
    """Percorso del tema CustomTkinter Pop (colori di base di tutti i controlli)."""
    return os.path.join(cartella_risorse(), "pop_tema.json")


_numero_comando = itertools.count(1)
_register_di_tk = tk.Misc._register


def _register_unico(self, func, subst=None, needcleanup=1):
    """Tkinter dà ai comandi un nome fatto con l'indirizzo in memoria, che si riusa. Un pulsante che chiude la
    sua stessa schermata poteva così cancellare il comando di un pulsante appena creato, e la schermata dopo
    restava bloccata ("can't delete Tcl command"). Con un numero progressivo i nomi non si ripetono mai."""
    def comando(*argomenti):
        return func(*argomenti)
    comando.__name__ = f"{getattr(func, '__name__', type(func).__name__)}_{next(_numero_comando)}"
    return _register_di_tk(self, comando, subst, needcleanup)


def _icona_dell_app(self):
    """CustomTkinter mette la sua icona azzurra alle finestre secondarie: qui ci va quella dell'app."""
    try:
        if not self._iconbitmap_method_called:
            self.iconbitmap(os.path.join(getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__))),
                                         "Icona.ico"))
    except tk.TclError:
        pass


def applica_tema():
    """Da chiamare prima di creare la finestra: tema dei controlli e caratteri Pop."""
    try:
        ctk.set_default_color_theme(tema_ctk())
    except Exception:
        ctk.set_default_color_theme("blue")
    carica_font()
    tk.Misc._register = tk.Misc.register = _register_unico
    ctk.CTkToplevel._windows_set_titlebar_icon = _icona_dell_app
    # CustomTkinter crea questo valore solo al clic: se il trascinamento arriva prima dà errore
    ctk.CTkScrollbar._motion_center_offset = 0
    try:
        for sistema in ctk.ThemeManager.theme.get("CTkFont", {}).values():
            if isinstance(sistema, dict):
                sistema["family"] = FONT_TESTO
    except Exception:
        pass


# =========================================================================
# DISEGNO DI CORNICI E PULSANTI CON OMBRA PIENA (come nel progetto grafico)
# =========================================================================
import tkinter.font as tkfont
from PIL import ImageTk


# --- Scorrimento con rotella e touchpad -------------------------------------
# Con Tk 9 (Python 3.15 su Windows) lo scorrimento a due dita del touchpad non arriva più
# come <MouseWheel> ma come <TouchpadScroll>, e prima arrivava comunque a piccoli passi
# (delta non multipli di 120). Qui si convertono entrambi in pixel, accumulando i resti.

def scorri_canvas(tela, pixel):
    """Scorre una tela in verticale di 'pixel' (anche frazioni: il resto si accumula)."""
    try:
        alto, basso = tela.yview()
        if (alto, basso) == (0.0, 1.0):
            return
        regione = [float(v) for v in str(tela.cget("scrollregion")).split()]
        altezza = (regione[3] - regione[1]) if len(regione) == 4 else 0
        if altezza <= 0:
            return
        pixel += getattr(tela, "_resto_scorrimento", 0.0)
        intero = int(pixel)
        tela._resto_scorrimento = pixel - intero
        if intero:
            tela.yview_moveto(alto + intero / altezza)
    except (tk.TclError, ValueError):
        pass


def pixel_rotella(evento, pixel_per_scatto):
    """Pixel da scorrere per un evento <MouseWheel> (Windows: 120 = uno scatto della rotella)."""
    if sys.platform == "darwin":
        return -evento.delta * pixel_per_scatto / 10
    return -evento.delta / 120 * pixel_per_scatto


def _tela_scorrevole(widget):
    """La prima tela con barra di scorrimento che contiene il widget."""
    while widget is not None:
        if isinstance(widget, tk.Canvas) and str(widget.cget("yscrollcommand")):
            return widget
        widget = getattr(widget, "master", None)
    return None


def attiva_touchpad(radice):
    """Scorrimento a due dita del touchpad su tutte le aree scorrevoli (eventi <TouchpadScroll> di Tk 9)."""
    def al_touchpad(evento):
        valore = evento.delta & 0xFFFF
        dy = valore - 0x10000 if valore >= 0x8000 else valore
        if not dy:
            return
        try:
            sotto = radice.winfo_containing(evento.x_root, evento.y_root)
        except (KeyError, tk.TclError):
            sotto = None
        tela = _tela_scorrevole(sotto)
        if tela is not None:
            scorri_canvas(tela, -dy)
    try:
        radice.bind_all("<TouchpadScroll>", al_touchpad, add="+")
        return True
    except tk.TclError:
        return False   # Tk 8.6: il touchpad arriva già come <MouseWheel>


def colore_sfondo(widget):
    """Colore di sfondo effettivo dietro a un widget (risale i 'transparent')."""
    w = widget
    while w is not None:
        try:
            c = w.cget("fg_color")
            if isinstance(c, (list, tuple)):
                c = c[0]
            if c and c != "transparent":
                return c
        except Exception:
            try:
                c = w.cget("bg")
                if c:
                    return c
            except Exception:
                pass
        w = getattr(w, "master", None)
    return SFONDO


def _scala(widget):
    try:
        return ctk.ScalingTracker.get_widget_scaling(widget)
    except Exception:
        return 1.0


def _rgb(c):
    if c.startswith("#") and len(c) == 7:
        return tuple(int(c[i:i + 2], 16) for i in (1, 3, 5)) + (255,)
    return c


def disegna_forma(l, a, colore, raggio, ombra, bordo, scostamento=0, sfondo=None, colore_bordo=INCHIOSTRO):
    """Immagine (PIL) di un rettangolo arrotondato con bordo nero e ombra piena, antialias.

    Per essere veloce anche mentre si ridimensiona la finestra, la forma viene disegnata una
    sola volta in piccolo (e tenuta in memoria) e poi "allungata" a 9 pezzi: i 4 angoli restano
    identici, i lati e il centro (che sono uniformi) vengono stirati. Il risultato è uguale
    al disegno diretto, ma costa pochissimo a ogni nuova misura.
    """
    c = int(raggio + ombra + scostamento + bordo) + 4   # lato degli angoli
    lato = 2 * c + 2
    # Un asse corto (es. l'altezza di un pulsante) resta disegnato a misura vera.
    pl = lato if l > lato else l
    pa = lato if a > lato else a
    p = _prototipo_forma(pl, pa, colore, raggio, ombra, bordo, scostamento, sfondo, colore_bordo)
    if (pl, pa) == (l, a):
        return p.copy()

    def pezzi(misura, proto):
        # (inizio, fine) nel prototipo -> (posizione, misura) nell'immagine finale
        if misura == proto:
            return [((0, proto), (0, misura))]
        return [((0, c), (0, c)), ((c, c + 1), (c, misura - 2 * c)), ((proto - c, proto), (misura - c, c))]

    img = Image.new(p.mode, (l, a))
    for (x0, x1), (dx, lx) in pezzi(l, pl):
        for (y0, y1), (dy, ly) in pezzi(a, pa):
            pezzo = p.crop((x0, y0, x1, y1))
            if pezzo.size != (lx, ly):
                pezzo = pezzo.resize((lx, ly), Image.Resampling.NEAREST)
            img.paste(pezzo, (dx, dy))
    return img


@functools.lru_cache(maxsize=512)
def _prototipo_forma(l, a, colore, raggio, ombra, bordo, scostamento, sfondo, colore_bordo):
    return _disegna_forma_diretta(l, a, colore, raggio, ombra, bordo, scostamento, sfondo, colore_bordo)


def _disegna_forma_diretta(l, a, colore, raggio, ombra, bordo, scostamento=0, sfondo=None, colore_bordo=INCHIOSTRO):
    S = 3
    img = Image.new("RGBA", (l * S, a * S), _rgb(sfondo) if sfondo else (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    r = raggio * S
    o = ombra * S
    if o:
        d.rounded_rectangle((o, o, l * S - 1, a * S - 1), radius=r, fill=_rgb(colore_bordo))
    k = scostamento * S
    d.rounded_rectangle((k, k, l * S - 1 - o + k, a * S - 1 - o + k), radius=r, fill=_rgb(colore),
                        outline=_rgb(colore_bordo) if bordo else None, width=max(1, round(bordo * S)))
    return img.resize((l, a), Image.Resampling.LANCZOS)


class Cornice(tk.Canvas):
    """Scheda Pop: fondo colorato, bordo nero arrotondato e ombra piena sfalsata.
    I contenuti vanno messi in self.interno (un CTkFrame dello stesso colore)."""

    def __init__(self, parent, colore=CARTA, raggio=18, ombra=OMBRA, bordo=2.5, margine=14,
                 larghezza=None, altezza=None, colore_bordo=INCHIOSTRO, cursor=""):
        self._s = _scala(parent)
        self._sfondo = colore_sfondo(parent)
        # Lo sfondo della tela è quello della scheda (niente fessure chiare); gli angoli
        # fuori dalla forma vengono dipinti nell'immagine col colore di ciò che sta dietro.
        super().__init__(parent, highlightthickness=0, bd=0, bg=colore, cursor=cursor)
        self.colore, self.raggio, self.ombra, self.bordo = colore, raggio, ombra, bordo
        self.colore_bordo = colore_bordo
        self._img = None
        self._dim = None
        s = self._s
        m = round(margine * s)
        o = round(ombra * s)
        self.interno = ctk.CTkFrame(self, fg_color=colore, corner_radius=0, border_width=0)
        self.interno.pack(fill="both", expand=True, padx=(m, m + o), pady=(m, m + o))
        if larghezza and altezza:
            self.configure(width=round(larghezza * s), height=round(altezza * s))
            self.pack_propagate(False)
            self.grid_propagate(False)
        self.bind("<Configure>", lambda e: self._ridisegna())

    def imposta_colore(self, colore=None, colore_bordo=None):
        if colore:
            self.colore = colore
            self.interno.configure(fg_color=colore)
            tk.Canvas.configure(self, bg=colore)
        if colore_bordo:
            self.colore_bordo = colore_bordo
        self._dim = None
        self._ridisegna()

    def _ridisegna(self):
        l, a = self.winfo_width(), self.winfo_height()
        if l < 4 or a < 4 or (l, a, self.colore, self.colore_bordo) == self._dim:
            return
        self._dim = (l, a, self.colore, self.colore_bordo)
        s = self._s
        img = disegna_forma(l, a, self.colore, round(self.raggio * s), round(self.ombra * s),
                            self.bordo * s, colore_bordo=self.colore_bordo, sfondo=self._sfondo)
        self._img = ImageTk.PhotoImage(img)
        self.delete("forma")
        self.create_image(0, 0, image=self._img, anchor="nw", tags="forma")
        self.tag_lower("forma")


class Pulsante(tk.Canvas):
    """Pulsante Pop disegnato: colore pieno, bordo nero, ombra piena; premendolo 'scende' sull'ombra."""

    def __init__(self, parent, testo, comando=None, colore=LIME, altezza=44, larghezza=None, raggio=12,
                 dim_font=14, ombra=4, icona=None, colore_testo=INCHIOSTRO, grassetto=True, bordo=2.5,
                 titolo=False, stato="normal"):
        self._s = s = _scala(parent)
        super().__init__(parent, highlightthickness=0, bd=0, bg=colore_sfondo(parent), cursor="hand2")
        self.testo, self.comando, self.colore = testo, comando, colore
        self.raggio, self.ombra, self.bordo = raggio, ombra, bordo
        self.colore_testo = colore_testo
        self.stato = stato
        self._sopra = self._premuto = False
        self._img = None
        self._ico = None
        self._nome_icona = icona
        if titolo and FONT_TITOLI != FONT_TESTO:
            self._font = tkfont.Font(family=FONT_TITOLI, size=-round(dim_font * s))
        else:
            self._font = tkfont.Font(family=FONT_TESTO, size=-round(dim_font * s), weight="bold" if grassetto else "normal")
        self._dim_icona = round(dim_font * 1.25)
        largh_testo = self._font.measure(testo) / s
        if larghezza is None:
            larghezza = largh_testo + 44 + (self._dim_icona + 8 if icona else 0)
        self.configure(width=round((larghezza + ombra) * s), height=round((altezza + ombra) * s))
        self.bind("<Configure>", lambda e: self._ridisegna())
        self.bind("<Enter>", lambda e: self._imposta(sopra=True))
        self.bind("<Leave>", lambda e: self._imposta(sopra=False, premuto=False))
        self.bind("<ButtonPress-1>", lambda e: self._imposta(premuto=True))
        self.bind("<ButtonRelease-1>", self._rilascio)

    def configure_testo(self, testo):
        self.testo = testo
        self._ridisegna()

    def imposta_stato(self, stato):
        self.stato = stato
        self.configure(cursor="hand2" if stato == "normal" else "")
        self._ridisegna()

    def imposta_colore(self, colore):
        self.colore = colore
        self._ridisegna()

    def _imposta(self, sopra=None, premuto=None):
        if sopra is not None:
            self._sopra = sopra
        if premuto is not None:
            self._premuto = premuto
        self._ridisegna()

    def _rilascio(self, evento):
        dentro = 0 <= evento.x <= self.winfo_width() and 0 <= evento.y <= self.winfo_height()
        era_premuto = self._premuto
        self._imposta(premuto=False)
        if dentro and era_premuto and self.stato == "normal" and self.comando:
            self.after(10, self.comando)

    def _ridisegna(self):
        l, a = self.winfo_width(), self.winfo_height()
        if l < 4 or a < 4:
            return
        s = self._s
        o = round(self.ombra * s)
        attivo = self.stato == "normal"
        colore = self.colore if attivo else "#EFEBE0"
        if attivo and self._sopra:
            colore = scurisci(colore, 0.92)
        k = o if (self._premuto and attivo) else 0
        img = disegna_forma(l, a, colore, round(self.raggio * s), o, self.bordo * s, scostamento=k / s * s,
                            colore_bordo=INCHIOSTRO if attivo else "#9A968C")
        self._img = ImageTk.PhotoImage(img)
        self.delete("all")
        self.create_image(0, 0, image=self._img, anchor="nw")
        cx = (l - o) / 2 + k
        cy = (a - o) / 2 + k
        colore_testo = self.colore_testo if attivo else "#9A968C"
        if self._nome_icona:
            ico = _icona_pil(self._nome_icona, round(self._dim_icona * s), colore_testo)
            larg_t = self._font.measure(self.testo)
            totale = ico.width + round(8 * s) + larg_t
            x0 = cx - totale / 2
            self._ico = ImageTk.PhotoImage(ico)
            self.create_image(x0, cy, image=self._ico, anchor="w")
            self.create_text(x0 + ico.width + round(8 * s), cy, text=self.testo, font=self._font,
                             fill=colore_testo, anchor="w")
        else:
            self.create_text(cx, cy, text=self.testo, font=self._font, fill=colore_testo)


class Pillola(tk.Canvas):
    """Etichetta a pillola disegnata (fondo colorato e bordo nero sempre chiuso, antialias)."""

    def __init__(self, parent, testo, colore=LIME, dim_font=12, altezza=24, bordo=2, padx=10, cursor=""):
        s = _scala(parent)
        super().__init__(parent, highlightthickness=0, bd=0, bg=colore_sfondo(parent), cursor=cursor)
        self._font = tkfont.Font(family=FONT_TESTO, size=-round(dim_font * s), weight="bold")
        l = round(self._font.measure(testo) + 2 * padx * s)
        a = round(altezza * s)
        self.configure(width=l, height=a)
        img = disegna_forma(l, a, colore, a // 2, 0, bordo * s)
        self._img = ImageTk.PhotoImage(img)
        self.create_image(0, 0, image=self._img, anchor="nw")
        self.create_text(l / 2, a / 2, text=testo, font=self._font, fill=INCHIOSTRO)


# =========================================================================
# HOME DISEGNATA SU UNA SOLA TELA (dalla v6.1.1)
# Le schede erano tanti widget dentro un CTkScrollableFrame: su Windows, scorrendo,
# ogni widget si ridisegnava in ritardo e le immagini sembravano "duplicarsi".
# Qui tutta la pagina è un unico tk.Canvas: lo scorrimento sposta solo la tela.
# =========================================================================
class TelaSchede(tk.Canvas):
    """Titolo, sottotitolo e griglia di schede Pop disegnati su un unico Canvas scorrevole.

    schede: lista di dict con icona, colore, badge, nome, desc, colore_pulsante, testo_pulsante, comando.
    """

    COLONNE = 3

    def __init__(self, parent, titolo, sottotitolo, schede, sfondo=SFONDO):
        super().__init__(parent, highlightthickness=0, bd=0, bg=sfondo, yscrollincrement=1)
        self._s = s = _scala(parent)
        self.titolo, self.sottotitolo, self.schede, self.sfondo = titolo, sottotitolo, schede, sfondo
        self._immagini = []
        self._fisse = {}          # immagini che non cambiano con la larghezza (icone, etichette)
        self._larghezza = None
        self._pulsanti = {}       # indice scheda -> (id immagine, id testo, immagini, posizione)
        self._premuto = None
        famiglia_titoli = FONT_TITOLI
        self._f_titolo = tkfont.Font(family=famiglia_titoli, size=-round(28 * s),
                                     weight="normal" if famiglia_titoli != FONT_TESTO else "bold")
        self._f_sotto = tkfont.Font(family=FONT_TESTO, size=-round(14 * s), weight="bold")
        self._f_badge = tkfont.Font(family=FONT_TESTO, size=-round(10 * s), weight="bold")
        self._f_nome = tkfont.Font(family=FONT_TESTO, size=-round(18 * s), weight="bold")
        self._f_desc = tkfont.Font(family=FONT_TESTO, size=-round(12 * s))
        self._f_pulsante = tkfont.Font(family=FONT_TESTO, size=-round(13 * s), weight="bold")
        self.bind("<Configure>", self._al_ridimensiona)
        self.bind("<Enter>", self._attiva_rotella)
        self.bind("<Leave>", self._disattiva_rotella)
        self.bind("<Destroy>", self._disattiva_rotella, add="+")

    # ---- rotella del mouse (solo mentre il puntatore è sulla tela)
    def _attiva_rotella(self, _=None):
        self.bind_all("<MouseWheel>", self._rotella)
        self.bind_all("<Button-4>", lambda e: self._scorri(-60))
        self.bind_all("<Button-5>", lambda e: self._scorri(60))

    def _disattiva_rotella(self, _=None):
        try:
            self.unbind_all("<MouseWheel>")
            self.unbind_all("<Button-4>")
            self.unbind_all("<Button-5>")
        except tk.TclError:
            pass

    def _rotella(self, evento):
        self._scorri(pixel_rotella(evento, 60))

    def _scorri(self, pixel):
        scorri_canvas(self, pixel * self._s)

    # ---- disegno
    def _al_ridimensiona(self, evento):
        # Mentre si trascina il bordo della finestra arrivano decine di eventi al secondo:
        # si ridisegna una volta sola, con l'ultima larghezza, appena Tk è libero.
        if evento.width != self._larghezza and evento.width > 50:
            self._larghezza = evento.width
            if not getattr(self, "_ridisegno_in_attesa", None):
                self._ridisegno_in_attesa = self.after_idle(self._ridisegna_in_attesa)

    def _ridisegna_in_attesa(self):
        self._ridisegno_in_attesa = None
        self.ridisegna()

    def _foto(self, img):
        foto = ImageTk.PhotoImage(img)
        self._immagini.append(foto)
        return foto

    def _foto_fissa(self, chiave, crea):
        if chiave not in self._fisse:
            self._fisse[chiave] = ImageTk.PhotoImage(crea())
        return self._fisse[chiave]

    def ridisegna(self):
        s = self._s
        L = self._larghezza or self.winfo_width()
        self.delete("all")
        self._immagini = []
        self._pulsanti = {}
        px = lambda v: round(v * s)  # noqa: E731

        # Titolo con la sottolineatura rosa
        y = px(24)
        t = self.create_text(L / 2, y, text=self.titolo, font=self._f_titolo, fill=INCHIOSTRO, anchor="n")
        x0, y0, x1, y1 = self.bbox(t)
        barra = disegna_forma(max(4, x1 - x0 - px(12)), px(8), ROSA, px(4), 0, 0)
        b = self.create_image(L / 2, y1 - px(4), image=self._foto(barra), anchor="n")
        self.tag_lower(b, t)
        y = y1 - px(4) + px(8) + px(4) + px(14)
        t = self.create_text(L / 2, y, text=self.sottotitolo, font=self._f_sotto, fill=INCHIOSTRO, anchor="n",
                             width=L - px(20), justify="center")
        y = self.bbox(t)[3] + px(28)

        # Griglia delle schede (stesse misure della v6: margini 6+9, cornice 16, ombra 6)
        n = self.COLONNE
        bordo_esterno = px(11)     # a sinistra 11, a destra 6 (come la cornice scorrevole della v6)
        spazio = px(9)
        larg_col = (L - bordo_esterno - px(6)) / n
        larg_scheda = round(larg_col - 2 * spazio)
        margine, ombra = px(16), px(6)
        larg_interna = larg_scheda - 2 * margine - ombra
        a_tessera = px(53)
        for inizio in range(0, len(self.schede), n):
            riga = self.schede[inizio:inizio + n]
            # altezza della riga = la scheda più alta (la descrizione può andare a capo)
            altezze_desc = []
            for sc in riga:
                tmp = self.create_text(0, 0, text=sc["desc"], font=self._f_desc, width=min(px(270), larg_interna),
                                       anchor="nw")
                bb = self.bbox(tmp)
                altezze_desc.append(bb[3] - bb[1])
                self.delete(tmp)
            alt_nome = self._f_nome.metrics("linespace")
            contenuto = px(2) + a_tessera + px(13) + px(2) + alt_nome + px(6) + max(altezze_desc) + px(14) + px(41)
            alt_scheda = contenuto + 2 * margine + ombra
            y_riga = y + px(10)
            for k, sc in enumerate(riga):
                self._disegna_scheda(inizio + k, sc, round(bordo_esterno + k * larg_col + spazio), y_riga,
                                     larg_scheda, alt_scheda)
            y = y_riga + alt_scheda + px(10)
        self.configure(scrollregion=(0, 0, L, y + px(16)))

    def _disegna_scheda(self, i, sc, x, y, larg, alt):
        s = self._s
        px = lambda v: round(v * s)  # noqa: E731
        tag = f"scheda{i}"
        fondo = disegna_forma(larg, alt, CARTA, px(18), px(6), 2.5 * s, sfondo=self.sfondo)
        self.create_image(x, y, image=self._foto(fondo), anchor="nw", tags=(tag,))
        m = px(16)
        cx, cy = x + m, y + m + px(2)
        larg_interna = larg - 2 * m - px(6)

        # icona dello strumento
        def crea_tessera():
            t = tessera_icona(sc["icona"], sc["colore"], lato=round(50 * s), raggio=round(14 * s),
                              ombra=round(3 * s))
            return t._light_image.resize(t._size)
        self.create_image(cx, cy, image=self._foto_fissa(("icona", i), crea_tessera), anchor="nw",
                          tags=(tag,))
        # etichetta in alto a destra
        larg_badge = self._f_badge.measure(sc["badge"]) + px(36)
        self.create_image(cx + larg_interna, cy, image=self._foto_fissa(
            ("etichetta", i), lambda: disegna_forma(larg_badge, px(22), INCHIOSTRO, px(10), 0, 0)),
                          anchor="ne", tags=(tag,))
        self.create_text(cx + larg_interna - larg_badge / 2, cy + px(11), text=sc["badge"], font=self._f_badge,
                         fill="#FFFFFF", tags=(tag,))
        cy += px(53) + px(13) + px(2)
        # nome e descrizione
        t = self.create_text(cx, cy, text=sc["nome"], font=self._f_nome, fill=INCHIOSTRO, anchor="nw", tags=(tag,))
        cy = self.bbox(t)[3] + px(6)
        t = self.create_text(cx, cy, text=sc["desc"], font=self._f_desc, fill=GRIGIO, anchor="nw",
                             width=min(px(270), larg_interna), tags=(tag,))
        cy = self.bbox(t)[3] + px(14)
        # pulsante in fondo alla scheda (con ombra; scende quando lo si preme)
        alt_p, ombra_p = px(38) + px(3), px(3)
        yp = cy                     # come nella v6: il pulsante segue subito la descrizione
        immagini = {}
        for stato, colore, k in (("normale", sc["colore_pulsante"], 0),
                                 ("sopra", scurisci(sc["colore_pulsante"], 0.92), 0),
                                 ("premuto", scurisci(sc["colore_pulsante"], 0.92), ombra_p)):
            immagini[stato] = self._foto(disegna_forma(larg_interna, alt_p, colore, px(12), ombra_p, 2.5 * s,
                                                       scostamento=k, sfondo=CARTA))
        tag_p = f"pulsante{i}"
        img_id = self.create_image(cx, yp, image=immagini["normale"], anchor="nw", tags=(tag, tag_p))
        centro = (cx + (larg_interna - ombra_p) / 2, yp + (alt_p - ombra_p) / 2)
        txt_id = self.create_text(*centro, text=sc["testo_pulsante"], font=self._f_pulsante, fill=INCHIOSTRO,
                                  tags=(tag, tag_p))
        self._pulsanti[i] = (img_id, txt_id, immagini, centro)

        self.tag_bind(tag, "<Enter>", lambda e: self.configure(cursor="hand2"))
        self.tag_bind(tag, "<Leave>", lambda e: self.configure(cursor=""))
        self.tag_bind(tag_p, "<Enter>", lambda e, i=i: self._stato_pulsante(i, "sopra"))
        self.tag_bind(tag_p, "<Leave>", lambda e, i=i: self._stato_pulsante(i, "normale"))
        self.tag_bind(tag_p, "<ButtonPress-1>", lambda e, i=i: self._stato_pulsante(i, "premuto"))
        self.tag_bind(tag, "<ButtonPress-1>", lambda e, i=i: setattr(self, "_premuto", i), add="+")
        self.tag_bind(tag, "<ButtonRelease-1>", lambda e, i=i: self._rilascio(e, i))

    def _stato_pulsante(self, i, stato):
        img_id, txt_id, immagini, (x, y) = self._pulsanti[i]
        self.itemconfigure(img_id, image=immagini[stato])
        k = round(3 * self._s) if stato == "premuto" else 0
        self.coords(txt_id, x + k, y + k)

    def _rilascio(self, evento, i):
        premuto, self._premuto = self._premuto, None
        if i in self._pulsanti:
            self._stato_pulsante(i, "sopra")
        x, y = self.canvasx(evento.x), self.canvasy(evento.y)
        dentro = i in [int(t[6:]) for item in self.find_overlapping(x, y, x, y)
                       for t in self.gettags(item) if t.startswith("scheda")]
        if premuto == i and dentro:
            self.after(10, self.schede[i]["comando"])
