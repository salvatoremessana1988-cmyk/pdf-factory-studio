# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
"""
Motore di "Firma PDF" (v6.6), senza interfaccia:

  - firma scritta (6 caratteri a mano inclusi in assets/firme), disegnata o da immagine:
    il risultato è sempre un'immagine con lo sfondo trasparente, rifilata attorno alla firma;
  - archivio delle firme salvate, solo su questo computer (cartella "firme" dei dati dell'utente).

Le firme si mettono sulle pagine con pdf_engine.apply_edits, come le immagini di "Modifica PDF".
È una firma semplice (l'immagine della firma sulla pagina), non una firma digitale con certificato.
"""
import datetime
import json
import os
import re
import shutil
import tempfile
import unicodedata
import uuid

import numpy as np
import pymupdf
from PIL import Image, ImageDraw, ImageFont, ImageOps

import lingua
import pdf_engine
import pop_stile
from lingua import tr

# (codice, file in assets/firme, proporzione della misura, peso per i caratteri variabili)
STILI = [
    ("great_vibes", "GreatVibes.ttf", 1.0, None),
    ("dancing_script", "DancingScript.ttf", 0.95, 600),
    ("caveat", "Caveat.ttf", 1.0, 600),
    ("sacramento", "Sacramento.ttf", 1.05, None),
    ("homemade_apple", "HomemadeApple.ttf", 0.68, None),
    ("mrs_saint_delafield", "MrsSaintDelafield.ttf", 1.1, None),
]
COLORI = ["#111111", "#1D3FBB", "#D92D2D", "#1E8E3E"]
TIPI = ("firma", "iniziali", "timbro")
MAX_SALVATE = {"firma": 4, "iniziali": 4, "timbro": 4}      # le più vecchie si tolgono da sole
LATO_MASSIMO = 1600        # pixel del lato lungo delle firme salvate
MESI_EN = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def _rgb(colore):
    return tuple(int(colore[i:i + 2], 16) for i in (1, 3, 5))


def iniziali_da_nome(nome):
    """"Mario Rossi" -> "MR" (al massimo 4 lettere)."""
    return "".join(p[0] for p in nome.replace("-", " ").split() if p[0].isalpha())[:4].upper()


def data_di_oggi(oggi=None):
    """19/12/2026 in italiano, 19 Dec 2026 in inglese (così giorno e mese non si confondono)."""
    d = oggi or datetime.date.today()
    return f"{d.day:02d}/{d.month:02d}/{d.year}" if lingua.LINGUA == "it" else f"{d.day} {MESI_EN[d.month - 1]} {d.year}"


# =========================================================================
# FIRMA SCRITTA
# =========================================================================
_font_pil = {}
_font_caratteri = {}


def _percorso_stile(stile):
    for codice, nome, scala, peso in STILI:
        if codice == stile:
            return os.path.join(pop_stile.cartella_risorse(), "firme", nome), scala, peso
    raise ValueError(stile)


def _font(stile, px):
    percorso, scala, peso = _percorso_stile(stile)
    chiave = (stile, px)
    if chiave not in _font_pil:
        f = ImageFont.truetype(percorso, max(4, round(px * scala)))
        if peso:
            f.set_variation_by_axes([peso])
        _font_pil[chiave] = f
    return _font_pil[chiave]


def _caratteri(stile):
    if stile not in _font_caratteri:
        with open(_percorso_stile(stile)[0], "rb") as f:
            _font_caratteri[stile] = set(pymupdf.Font(fontbuffer=f.read()).valid_codepoints())
    return _font_caratteri[stile]


def testo_per_stile(testo, stile):
    """(testo, mancanti): una lettera accentata che il carattere non ha diventa la lettera semplice;
    'mancanti' sono i caratteri che questo stile non può proprio scrivere."""
    noti = _caratteri(stile)
    uscita, mancanti = [], []
    for c in unicodedata.normalize("NFC", " ".join(testo.split())):
        if c == " " or ord(c) in noti:
            uscita.append(c)
            continue
        base = "".join(b for b in unicodedata.normalize("NFD", c) if not unicodedata.combining(b))
        if base and base != c and all(ord(b) in noti for b in base):
            uscita.append(base)
        else:
            mancanti.append(c)
    return "".join(uscita), mancanti


def firma_scritta(testo, stile, colore="#111111", px=260):
    """Immagine RGBA rifilata del testo scritto con uno degli STILI."""
    scritto, mancanti = testo_per_stile(testo, stile)
    if mancanti:
        raise pdf_engine.PdfSuiteError(tr("Questo stile non ha i caratteri «{caratteri}»: scegli un altro stile "
                                          "oppure disegna la firma.", caratteri="".join(dict.fromkeys(mancanti))))
    if not scritto.strip():
        raise pdf_engine.PdfSuiteError(tr("Scrivi il tuo nome per creare la firma."))
    f = _font(stile, px)
    x0, y0, x1, y1 = f.getbbox(scritto)
    m = px // 2          # le lettere a mano escono spesso dal loro riquadro
    maschera = Image.new("L", (int(x1 - x0) + 2 * m, int(y1 - y0) + 2 * m), 0)
    ImageDraw.Draw(maschera).text((m - x0, m - y0), scritto, font=f, fill=255)
    return _rifila(_colora(maschera, colore))


def _colora(maschera, colore):
    img = Image.new("RGBA", maschera.size, _rgb(colore) + (0,))
    img.putalpha(maschera)
    return img


def _rifila(img, margine=0.02):
    """Toglie il vuoto attorno e limita la misura."""
    alfa = img.getchannel("A").point(lambda a: 255 if a > 12 else 0)
    area = alfa.getbbox()
    if not area:
        raise pdf_engine.PdfSuiteError(tr("La firma è vuota."))
    m = max(2, round(max(area[2] - area[0], area[3] - area[1]) * margine))
    area = (max(0, area[0] - m), max(0, area[1] - m), min(img.width, area[2] + m), min(img.height, area[3] + m))
    img = img.crop(area)
    if max(img.size) > LATO_MASSIMO:
        img.thumbnail((LATO_MASSIMO, LATO_MASSIMO), Image.Resampling.HAMMING)     # LANCZOS altera il colore ai bordi
    return img


# =========================================================================
# FIRMA DISEGNATA
# =========================================================================
def _curva(punti, passi=14):
    """Curva morbida (Catmull-Rom) che passa per tutti i punti del tratto."""
    if len(punti) < 3:
        return list(punti)
    p = [punti[0]] + list(punti) + [punti[-1]]
    uscita = [punti[0]]
    for i in range(1, len(p) - 2):
        (x0, y0), (x1, y1), (x2, y2), (x3, y3) = p[i - 1:i + 3]
        for k in range(1, passi + 1):
            t = k / passi
            uscita.append(tuple(
                0.5 * (2 * b + (c - a) * t + (2 * a - 5 * b + 4 * c - d) * t * t + (3 * b - a - 3 * c + d) * t ** 3)
                for a, b, c, d in ((x0, x1, x2, x3), (y0, y1, y2, y3))))
    return uscita


def firma_disegnata(tratti, colore="#111111", spessore=4.0, altezza=500):
    """Immagine RGBA rifilata dei tratti disegnati: liste di punti (x, y) in pixel dello schermo."""
    tratti = [[(float(x), float(y)) for x, y in t] for t in tratti if t]
    if not tratti:
        raise pdf_engine.PdfSuiteError(tr("Disegna la tua firma nel riquadro."))
    xs = [x for t in tratti for x, _ in t]
    ys = [y for t in tratti for _, y in t]
    largo, alto = max(xs) - min(xs) + 2 * spessore, max(ys) - min(ys) + 2 * spessore
    s = min(altezza / alto, LATO_MASSIMO / largo, 8) * 2      # il doppio, poi si dimezza: bordi morbidi
    ox, oy = min(xs) - spessore, min(ys) - spessore
    maschera = Image.new("L", (max(1, round(largo * s)), max(1, round(alto * s))), 0)
    d = ImageDraw.Draw(maschera)
    r = spessore * s / 2
    for t in tratti:
        curva = [((x - ox) * s, (y - oy) * s) for x, y in _curva(t)]
        if len(curva) > 1:
            d.line(curva, fill=255, width=max(1, round(2 * r)))
        for x, y in curva:           # cerchi su ogni punto: giunture ed estremi tondi
            d.ellipse((x - r, y - r, x + r, y + r), fill=255)
    maschera = maschera.resize((max(1, maschera.width // 2), max(1, maschera.height // 2)), Image.Resampling.LANCZOS)
    return _rifila(_colora(maschera, colore))


# =========================================================================
# FIRMA DA IMMAGINE
# =========================================================================
def _togli_sfondo(img):
    """Foto o scansione di una firma su carta -> solo l'inchiostro, con lo sfondo trasparente.
    Lo sfondo è stimato zona per zona, così ombre e luce non uniforme non restano attorno alla firma."""
    import cv2
    rgb = np.asarray(img.convert("RGB"))
    lato = max(rgb.shape[:2])
    # Carta senza i tratti: chiusura morfologica su una copia piccola, poi sfocata
    k = 400 / lato if lato > 400 else 1.0
    piccola = cv2.resize(rgb, None, fx=k, fy=k, interpolation=cv2.INTER_AREA) if k < 1 else rgb
    nucleo = max(9, round(max(piccola.shape[:2]) * 0.09) | 1)
    carta = cv2.morphologyEx(piccola, cv2.MORPH_CLOSE, cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (nucleo, nucleo)))
    carta = cv2.GaussianBlur(carta, (0, 0), nucleo / 3)
    carta = cv2.resize(carta, (rgb.shape[1], rgb.shape[0]), interpolation=cv2.INTER_LINEAR).astype(np.float32)
    rapporto = np.clip(rgb.astype(np.float32) / np.maximum(carta, 1), 0, 1)
    scuro = 1 - cv2.GaussianBlur(rapporto, (0, 0), 1.0).min(axis=2)      # appena sfocato contro la grana; il canale
                                                                          # più scuro vale anche per i colori

    # Soglia adatta alla foto: sopra il rumore della carta, sotto l'inchiostro
    rumore = float(np.median(scuro) + 4 * np.median(np.abs(scuro - np.median(scuro))))
    forte = float(np.percentile(scuro, 99.7))
    basso = min(max(0.08, rumore, forte * 0.33), 0.35)
    if forte < basso + 0.06:
        raise pdf_engine.PdfSuiteError(tr("Non trovo la firma in questa immagine: usa una foto più nitida, "
                                          "con la firma scura su un foglio chiaro."))
    alto = max(basso + 0.08, basso + (forte - basso) * 0.55)
    alfa = np.clip((scuro - basso) / (alto - basso), 0, 1)

    # Via i puntini isolati (polvere, grana della carta)
    n, etichette, dati, _ = cv2.connectedComponentsWithStats((alfa > 0.25).astype(np.uint8), connectivity=8)
    if n > 1:
        aree = dati[:, cv2.CC_STAT_AREA].copy()
        aree[0] = 0
        buone = aree >= max(6, aree.max() * 0.004)
        vicino = cv2.dilate(buone[etichette].astype(np.uint8), np.ones((5, 5), np.uint8))
        alfa = alfa * vicino

    # Colore dell'inchiostro senza il bianco della carta che traspare dai bordi
    a = np.maximum(alfa, 0.05)[..., None]
    inchiostro = np.clip((rapporto - (1 - a)) / a, 0, 1)
    uscita = np.dstack([inchiostro * 255, alfa * 255]).round().astype(np.uint8)
    return Image.fromarray(uscita, "RGBA")


def firma_da_immagine(sorgente, togli_sfondo=True, colore=None):
    """Immagine RGBA rifilata da un file (o da un'immagine PIL già aperta).
    colore=None lascia i colori originali."""
    try:
        img = sorgente if isinstance(sorgente, Image.Image) else Image.open(sorgente)
        img = pdf_engine.a_8_bit(ImageOps.exif_transpose(img)).convert("RGBA")
    except Exception:
        raise pdf_engine.PdfSuiteError(tr("Impossibile leggere questa immagine."))
    if max(img.size) > 2400:
        img.thumbnail((2400, 2400), Image.Resampling.LANCZOS)
    gia_trasparente = np.mean(np.asarray(img.getchannel("A")) < 128) > 0.05
    if togli_sfondo and not gia_trasparente:
        img = _togli_sfondo(img)
    if colore and (togli_sfondo or gia_trasparente):
        img = _colora(img.getchannel("A"), colore)
    return _rifila(img, 0 if not (togli_sfondo or gia_trasparente) else 0.02)


# =========================================================================
# ARCHIVIO DELLE FIRME (solo su questo computer)
# =========================================================================
def cartella_firme():
    return os.path.join(os.path.dirname(lingua.PERCORSO_IMPOSTAZIONI), "firme")


class ArchivioFirme:
    """Firme, iniziali e timbri. Quelle con ricorda=False stanno in una cartella temporanea
    che sparisce con chiudi().

    Ogni voce può avere una "ricetta", cioè come è stata fatta, per riaprirla e modificarla:
    {"modo": "scrivi" | "disegna" | "immagine", "colore", "testo", "stile", "tratti", "togli", "sorgente": file}."""

    def __init__(self, cartella=None):
        self.cartella = cartella or cartella_firme()
        self._temporanea = None
        self.ricorda = True
        self.voci = []            # dalla più recente: {"id", "tipo", "file", "ricorda", "ricetta"}
        self._tolte = []          # eliminate in questa sessione: possono essere ancora su una pagina
        self.attive = {}          # {tipo: id}
        self._leggi()

    @property
    def _indice(self):
        return os.path.join(self.cartella, "firme.json")

    def _leggi(self):
        dati = {}
        try:
            with open(self._indice, encoding="utf-8") as f:
                dati = json.load(f)
            if not isinstance(dati.get("voci"), list):
                raise ValueError("elenco delle firme mancante")
        except FileNotFoundError:
            dati = {}
        except Exception:
            # Elenco rovinato: le immagini ci sono ancora, si riparte da quelle (senza le ricette)
            pdf_engine.logger.warning("Archivio delle firme non leggibile: lo ricostruisco", exc_info=True)
            dati = {"voci": self._voci_dalle_immagini()}
        rovinate = False
        for v in dati.get("voci", []):
            try:
                nome = os.path.basename(str(v["file"]))
                if v["tipo"] in TIPI and os.path.isfile(os.path.join(self.cartella, nome)):
                    self.voci.append({"id": str(v["id"]), "tipo": v["tipo"], "file": nome, "ricorda": True,
                                      "ricetta": self._ricetta_valida(v.get("ricetta"))})
            except (KeyError, TypeError, AttributeError):
                pdf_engine.logger.warning("Voce dell'archivio delle firme non valida: %r", v)
                rovinate = True
        if rovinate:
            presenti = {v["file"] for v in self.voci}
            self.voci += [{**v, "ricorda": True, "ricetta": None} for v in self._voci_dalle_immagini()
                          if v["file"] not in presenti]
        ids = {v["id"]: v["tipo"] for v in self.voci}
        attive = dati.get("attive")
        self.attive = {t: i for t, i in (attive if isinstance(attive, dict) else {}).items() if ids.get(i) == t}
        for t in TIPI:
            if t not in self.attive and self.elenco(t):
                self.attive[t] = self.elenco(t)[0]["id"]

    def _voci_dalle_immagini(self):
        """Le firme trovate nella cartella, dalla più recente."""
        try:
            nomi = [n for n in os.listdir(self.cartella) if re.fullmatch(r"(%s)_[0-9a-f]+\.png" % "|".join(TIPI), n)]
            nomi.sort(key=lambda n: os.path.getmtime(os.path.join(self.cartella, n)), reverse=True)
        except OSError:
            return []
        return [{"id": n.split("_")[1][:-4], "tipo": n.split("_")[0], "file": n} for n in nomi]

    def _ricetta_valida(self, r):
        """La ricetta letta dal file, o None se manca qualcosa (allora si modifica l'immagine com'è)."""
        if not isinstance(r, dict) or r.get("modo") not in ("scrivi", "disegna", "immagine"):
            return None
        if r["modo"] == "scrivi" and (not isinstance(r.get("testo"), str) or r.get("stile") not in {s[0] for s in STILI}):
            return None
        if r["modo"] == "disegna":
            try:
                r = dict(r, tratti=[[(float(x), float(y)) for x, y in t] for t in r["tratti"]])
            except (KeyError, TypeError, ValueError):
                return None
        if r["modo"] == "immagine":
            nome = os.path.basename(str(r.get("sorgente", "")))
            if not nome or not os.path.isfile(os.path.join(self.cartella, nome)):
                return None
            r = dict(r, sorgente=nome)
        if r.get("colore") not in COLORI:
            r = dict(r, colore=None if r["modo"] == "immagine" else COLORI[0])
        return r

    def _salva(self):
        salvate = [v for v in self.voci if v["ricorda"]]
        if not salvate and not os.path.exists(self._indice):
            return                 # niente da ricordare: non si lascia traccia sul computer
        ids = {v["id"] for v in salvate}
        dati = {"voci": [{k: v[k] for k in ("id", "tipo", "file", "ricetta")} for v in salvate],
                "attive": {t: i for t, i in self.attive.items() if i in ids}}
        os.makedirs(self.cartella, exist_ok=True)
        provvisorio = self._indice + ".tmp"
        with open(provvisorio, "w", encoding="utf-8") as f:
            json.dump(dati, f, ensure_ascii=False, indent=2)
        os.replace(provvisorio, self._indice)

    def percorso(self, voce):
        return os.path.join(self.cartella if voce["ricorda"] else self._temporanea, voce["file"])

    def elenco(self, tipo):
        return [v for v in self.voci if v["tipo"] == tipo]

    def attiva(self, tipo):
        return next((v for v in self.voci if v["id"] == self.attive.get(tipo)), None)

    def voce(self, id_):
        """La voce con questo id, anche se è stata eliminata in questa sessione."""
        return next((v for v in self.voci + self._tolte if v["id"] == id_), None)

    def sorgente(self, voce):
        """L'immagine di partenza: la foto originale, oppure la firma salvata se non c'è."""
        nome = (voce.get("ricetta") or {}).get("sorgente") or voce["file"]
        with Image.open(os.path.join(os.path.dirname(self.percorso(voce)), nome)) as img:
            return img.convert("RGBA")

    def scegli(self, id_):
        voce = next((v for v in self.voci if v["id"] == id_), None)
        if voce:
            self.attive[voce["tipo"]] = id_
            self._salva()

    def _scrivi(self, tipo, img, ricorda, ricetta, sorgente):
        """Scrive i file (sempre con un nome nuovo) e restituisce i campi della voce che li descrivono."""
        if ricorda:
            os.makedirs(self.cartella, exist_ok=True)
        elif not self._temporanea:
            self._temporanea = tempfile.mkdtemp(prefix="pdfsuite_firme_")
        cartella = self.cartella if ricorda else self._temporanea
        nome = f"{tipo}_{uuid.uuid4().hex[:12]}"
        img.save(os.path.join(cartella, nome + ".png"), "PNG")
        ricetta = dict(ricetta) if ricetta else None
        if ricetta and sorgente is not None:
            foto = sorgente.copy()
            foto.thumbnail((2400, 2400), Image.Resampling.LANCZOS)
            opaca = foto.mode != "RGBA" or foto.getchannel("A").getextrema()[0] == 255
            ricetta["sorgente"] = nome + ("_foto.jpg" if opaca else "_foto.png")
            destinazione = os.path.join(cartella, ricetta["sorgente"])
            if opaca:
                foto.convert("RGB").save(destinazione, "JPEG", quality=93, subsampling=0)
            else:
                foto.save(destinazione, "PNG")
        return {"file": nome + ".png", "ricorda": bool(ricorda), "ricetta": ricetta}

    def modifica(self, id_, img, ricorda=True, ricetta=None, sorgente=None):
        """Aggiorna una voce al suo posto. I file di prima restano fino a chiudi(): servono ad Annulla."""
        voce = next((v for v in self.voci if v["id"] == id_), None)
        if voce is None:               # eliminata nel frattempo: torna come nuova
            return self.aggiungi(self.voce(id_)["tipo"], img, ricorda, ricetta, sorgente)
        voce.update(self._scrivi(voce["tipo"], img, ricorda, ricetta, sorgente))
        self.attive[voce["tipo"]] = id_
        self._salva()
        return voce

    def aggiungi(self, tipo, img, ricorda=True, ricetta=None, sorgente=None):
        """Salva l'immagine, la rende attiva e restituisce la voce."""
        id_ = uuid.uuid4().hex[:12]
        voce = {"id": id_, "tipo": tipo, **self._scrivi(tipo, img, ricorda, ricetta, sorgente)}
        self.voci.insert(0, voce)
        self.attive[tipo] = id_
        for vecchia in self.elenco(tipo)[MAX_SALVATE[tipo]:]:
            self.voci.remove(vecchia)
            self._tolte.append(vecchia)    # il file resta fino a chiudi(): può essere già su una pagina
        self._salva()
        return voce

    def _testo(self, tipo):
        """Il testo della voce attiva, o della più recente tra quelle scritte."""
        attiva = self.attiva(tipo)
        for v in ([attiva] if attiva else []) + self.elenco(tipo):
            if (v["ricetta"] or {}).get("modo") == "scrivi":
                return v["ricetta"]["testo"]
        return ""

    @property
    def nome(self):
        """Nome da mettere nel campo "Nome": quello della firma. Senza firme scritte non si ricorda."""
        return self._testo("firma")

    @property
    def iniziali(self):
        return self._testo("iniziali")

    def togli(self, id_):
        voce = next((v for v in self.voci if v["id"] == id_), None)
        if not voce:
            return
        self.voci.remove(voce)
        self._tolte.append(voce)
        if self.attive.get(voce["tipo"]) == id_:
            self.attive.pop(voce["tipo"])
            if self.elenco(voce["tipo"]):
                self.attive[voce["tipo"]] = self.elenco(voce["tipo"])[0]["id"]
        self._salva()

    def chiudi(self):
        """Toglie le firme da non ricordare e i file di quelle eliminate."""
        if self._temporanea:
            shutil.rmtree(self._temporanea, ignore_errors=True)
            self._temporanea = None
            self.voci = [v for v in self.voci if v["ricorda"]]
        self._tolte = []
        tenuti = {v["file"] for v in self.voci} | {(v["ricetta"] or {}).get("sorgente") for v in self.voci}
        nomi = os.listdir(self.cartella) if os.path.isdir(self.cartella) else []
        for nome in nomi:
            if nome.endswith((".png", "_foto.jpg")) and nome.startswith(TIPI) and nome not in tenuti:
                try:
                    os.remove(os.path.join(self.cartella, nome))
                except OSError:
                    pass               # in uso: si riprova alla prossima chiusura


# =========================================================================
# PDF
# =========================================================================
def ha_firma_digitale(percorso):
    """Vero se il PDF contiene già una firma digitale: aggiungere qualcosa la renderebbe non valida."""
    doc = pymupdf.open(percorso)
    try:
        if doc.get_sigflags() <= 0:
            return False
        for pagina in doc:
            for campo in pagina.widgets(types=[pymupdf.PDF_WIDGET_TYPE_SIGNATURE]):
                if campo.is_signed:
                    return True
        return False
    finally:
        doc.close()
