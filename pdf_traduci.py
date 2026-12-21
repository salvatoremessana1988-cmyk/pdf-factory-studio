# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
"""Traduci PDF: traduce il testo di un PDF in un'altra lingua, tutto sul computer (offline).

Due impaginazioni, come iLovePDF:
- "mantieni": il PDF tradotto ha lo stesso aspetto dell'originale (immagini, grafica, colori,
  posizione e stile di ogni paragrafo); il testo originale viene tolto e al suo posto
  si scrive la traduzione, allargata nello spazio libero o rimpicciolita quando serve;
- "solo_testo": un PDF nuovo con il solo testo tradotto, con titoli e paragrafi, facile da copiare.

Le pagine scansionate (senza testo) passano prima dall'OCR; lì la traduzione si scrive
sopra un riquadro del colore dello sfondo.

Motore: modelli neurali open source OPUS-MT (italiano, Università di Helsinki) e Argos Translate
(cinese, francese), con CTranslate2 + SentencePiece, eseguiti sul computer: nessun testo lascia il PC e non servono account o chiavi. Ogni modello
(una direzione da/verso l'inglese) si scarica una volta sola al primo uso.
"""
import html
import json
import os
import re
import shutil
import statistics
import sys
import threading
import urllib.request
import zipfile
from collections import Counter

import pymupdf

import lingue_traduzione as LT
from lingua import tr
import pdf_engine
from pdf_engine import PdfSuiteError, OperazioneAnnullata, _avanza, _open_pdf, logger

# Modelli di traduzione, da/verso l'inglese (licenze in THIRD_PARTY_LICENSES.txt).
# Italiano: OPUS-MT dell'Università di Helsinki (Apache 2.0), convertiti per CTranslate2 e
# pubblicati nella Release "modelli-traduzione" del repository pubblico dell'app.
URL_MODELLI_OPUS = ("https://github.com/salvatoremessana1988-cmyk/pdf-factory-studio/releases/download/"
                    "modelli-traduzione/opus_{da}_{a}.zip")
MODELLI_OPUS = {("en", "it"), ("it", "en")}
# Cinese e francese: pacchetti di Argos Translate 1.9 (anch'essi OPUS-MT, CC BY 4.0)
URL_MODELLI = "https://argos-net.com/v1/translate-{da}_{a}-{versione}.argosmodel"
VERSIONI_MODELLI = {
    ("en", "fr"): "1_9", ("fr", "en"): "1_9",
    ("en", "zh"): "1_9", ("zh", "en"): "1_9",
}
_RE_LETTERE = re.compile(r"[^\W\d_]", re.UNICODE)


# =========================================================================
# MODELLI DI TRADUZIONE (scaricati al primo uso)
# =========================================================================
def cartella_modelli():
    if sys.platform == "darwin":
        return os.path.join(os.path.expanduser("~"), "Library", "Application Support", "PDFSuite", "traduzione")
    return os.path.join(pdf_engine._cartella_dati_utente(), "traduzione")


def _cartella_modello(da, a):
    nome = f"opus_{da}_{a}" if (da, a) in MODELLI_OPUS else f"{da}_{a}"
    return os.path.join(cartella_modelli(), nome)


def _url_modello(da, a):
    if (da, a) in MODELLI_OPUS:
        return URL_MODELLI_OPUS.format(da=da, a=a)
    versione = VERSIONI_MODELLI.get((da, a))
    return URL_MODELLI.format(da=da, a=a, versione=versione) if versione else None


def _modello_presente(da, a):
    cartella = _cartella_modello(da, a)
    return os.path.isdir(os.path.join(cartella, "model")) and os.path.isfile(os.path.join(cartella, "metadata.json"))


def percorso(da, a):
    """Coppie di modelli da usare: diretto se una delle due lingue è l'inglese, altrimenti passando dall'inglese."""
    if da == a:
        return []
    if da == "en" or a == "en":
        return [(da, a)]
    return [(da, "en"), ("en", a)]


def modelli_mancanti(da, a):
    return [c for c in percorso(da, a) if not _modello_presente(*c)]


def _scarica_modello(da, a, progress_callback=None, inizio=0.0, fine=1.0):
    """Scarica e scompatta il modello da->a nella cartella dei dati dell'utente."""
    url = _url_modello(da, a)
    if not url:
        raise PdfSuiteError(tr("Questa coppia di lingue non è disponibile."))
    nome_coppia = f"{LT.nome(da, _lingua_ui())} → {LT.nome(a, _lingua_ui())}"
    destinazione = _cartella_modello(da, a)
    os.makedirs(cartella_modelli(), exist_ok=True)
    parziale = destinazione + ".part"
    try:
        richiesta = urllib.request.Request(url, headers={"User-Agent": "PDFFactoryStudio"})
        with urllib.request.urlopen(richiesta, timeout=60) as risposta, open(parziale, "wb") as f:
            totale = int(risposta.headers.get("Content-Length") or 0)
            letti = 0
            while True:
                blocco = risposta.read(1 << 18)
                if not blocco:
                    break
                f.write(blocco)
                letti += len(blocco)
                quota = letti / totale if totale else 0.0
                _avanza(progress_callback, inizio + (fine - inizio) * quota,
                        tr("Download della lingua {nome}: {mb} MB di {tot} MB...", nome=nome_coppia,
                           mb=letti // 1_000_000, tot=(totale // 1_000_000) or "?"))
        # il pacchetto è uno zip con una cartella dentro: si tiene solo il contenuto
        temporanea = destinazione + ".tmp"
        shutil.rmtree(temporanea, ignore_errors=True)
        with zipfile.ZipFile(parziale) as z:
            z.extractall(temporanea)
        interne = [os.path.join(temporanea, n) for n in os.listdir(temporanea)]
        radice = interne[0] if len(interne) == 1 and os.path.isdir(interne[0]) else temporanea
        shutil.rmtree(destinazione, ignore_errors=True)
        shutil.move(radice, destinazione)
        shutil.rmtree(temporanea, ignore_errors=True)
    except OperazioneAnnullata:
        raise
    except Exception as e:
        logger.warning("Download modello %s_%s fallito: %s", da, a, e)
        shutil.rmtree(destinazione, ignore_errors=True)
        raise PdfSuiteError(tr("Non è stato possibile scaricare la lingua {nome}.\n"
                               "Serve Internet solo la prima volta: controlla la connessione e riprova.",
                               nome=nome_coppia))
    finally:
        try:
            os.remove(parziale)
        except OSError:
            pass
    if not _modello_presente(da, a):
        shutil.rmtree(destinazione, ignore_errors=True)
        raise PdfSuiteError(tr("Il modello della lingua {nome} è danneggiato. Riprova.", nome=nome_coppia))


def prepara_modelli(da, a, progress_callback=None, inizio=0.0, fine=1.0):
    mancanti = modelli_mancanti(da, a)
    for i, (x, y) in enumerate(mancanti):
        passo = (fine - inizio) / len(mancanti)
        _scarica_modello(x, y, progress_callback, inizio + i * passo, inizio + (i + 1) * passo)


class _Modello:
    """Un modello caricato: tokenizzatore SentencePiece + traduttore CTranslate2.

    Due formati: Argos (un solo sentencepiece.model) e OPUS-MT/Marian (source.spm e target.spm
    separati, con "</s>" in fondo a ogni frase)."""
    _cache = {}
    _lock = threading.Lock()

    def __init__(self, da, a):
        import ctranslate2
        import sentencepiece
        cartella = _cartella_modello(da, a)
        with open(os.path.join(cartella, "metadata.json"), encoding="utf-8") as f:
            self.metadati = json.load(f)
        spm = os.path.join(cartella, "sentencepiece.model")
        spm_da, spm_a = os.path.join(cartella, "source.spm"), os.path.join(cartella, "target.spm")
        if os.path.isfile(spm_da) and os.path.isfile(spm_a):
            self.sp = sentencepiece.SentencePieceProcessor(model_file=spm_da)
            self.sp_a = sentencepiece.SentencePieceProcessor(model_file=spm_a)
            self.fine_frase = ["</s>"]
        elif os.path.isfile(spm):
            self.sp = self.sp_a = sentencepiece.SentencePieceProcessor(model_file=spm)
            self.fine_frase = []
        else:
            raise PdfSuiteError(tr("Il modello della lingua non è compatibile. Cancellalo e riprova."))
        fili = max(1, min(8, (os.cpu_count() or 2)))
        self.traduttore = ctranslate2.Translator(os.path.join(cartella, "model"), device="cpu",
                                                 inter_threads=1, intra_threads=fili)
        prefisso = self.metadati.get("target_prefix") or ""
        self.prefisso = [self.sp_a.encode(prefisso, out_type=str)] if prefisso else None

    @classmethod
    def carica(cls, da, a):
        with cls._lock:
            if (da, a) not in cls._cache:
                cls._cache[(da, a)] = cls(da, a)
            return cls._cache[(da, a)]

    def traduci(self, frasi):
        if not frasi:
            return []
        token = [self.sp.encode(f, out_type=str) + self.fine_frase for f in frasi]
        prefissi = [self.prefisso[0]] * len(token) if self.prefisso else None
        risultati = self.traduttore.translate_batch(
            token, target_prefix=prefissi, beam_size=2, max_batch_size=32, max_decoding_length=256,
            replace_unknowns=True)
        tradotte = []
        for r in risultati:
            pezzi = r.hypotheses[0]
            if self.prefisso:
                pezzi = pezzi[len(self.prefisso[0]):]
            pezzi = [p for p in pezzi if p not in ("</s>", "<pad>")]
            tradotte.append(_pulisci_traduzione(self.sp_a.decode(pezzi)))
        return tradotte


_RE_SPAZIO_CJK = re.compile(r"(?<=[　-〿一-鿿＀-￯])\s+(?=[　-〿一-鿿＀-￯])")


def _pulisci_traduzione(testo):
    """Toglie i segni di servizio di SentencePiece ("▁") e gli spazi tra caratteri cinesi."""
    testo = testo.replace("▁", " ")
    testo = re.sub(r"\s+", " ", testo).strip()
    return _RE_SPAZIO_CJK.sub("", testo)


_RE_PARENTESI = re.compile(r"\s*[\(（][^\)）]*[\)）]")


def _togli_aggiunte(originale, tradotto):
    """I modelli a volte "inventano" spiegazioni tra parentesi sui testi brevi (celle di tabella):
    se l'originale non ha parentesi, quelle della traduzione si tolgono."""
    if not re.search(r"[\(（]", originale) and re.search(r"[\(（]", tradotto):
        pulito = _RE_PARENTESI.sub("", tradotto).strip()
        return pulito or tradotto
    return tradotto


# =========================================================================
# RICONOSCIMENTO DELLA LINGUA (senza Internet)
# =========================================================================
_PAROLE_TIPICHE = {
    "en": "the and of to is in that for with are this be on as by it from or have not was you we an",
    "it": "il la di che e è per non un una del della dei sono con gli le si da al nel anche come più",
    "fr": "le la les de des et est un une du que pour dans qui sur pas au avec ce il par sont",
    # lingue che non si traducono: servono per accorgersene invece di scambiarle per una delle altre
    "de": "der die das und ist nicht ein eine den dem des mit von zu auf für im sich sie wir werden bis durch",
    "es": "el los las de y en que es un una por con para del se su al no lo como más está fue son",
    "pt": "o os as de e em que é um uma por com para do da no na não se ao mais foi são dos",
}
NOMI_NON_DISPONIBILI = {"de": "tedesco", "es": "spagnolo", "pt": "portoghese"}
_PAROLE_TIPICHE = {k: set(v.split()) for k, v in _PAROLE_TIPICHE.items()}


def rileva_lingua(testi):
    """Lingua del documento, dalla scrittura (cinese) o dalle parole più comuni.
    Può essere anche una di NOMI_NON_DISPONIBILI."""
    testo = " ".join(testi)[:200000]
    han = sum(1 for c in testo if "\u4e00" <= c <= "\u9fff")
    lettere = sum(1 for c in testo if c.isalpha()) or 1
    if han / lettere > 0.2:
        return "zh"
    parole = re.findall(r"[a-zà-ÿ']+", testo.lower())
    punti = {k: sum(1 for p in parole if p in insieme) for k, insieme in _PAROLE_TIPICHE.items()}
    migliore = max(punti, key=punti.get)
    return migliore if punti[migliore] else "en"


# =========================================================================
# TRADUZIONE DEI TESTI
# =========================================================================
_RE_SEGNO = re.compile(r"^\s*(?:[•·▪■●◦‣\-–—*]|\(?\d{1,3}[.)]|\(?[a-zA-Z][.)])\s+")
_RE_FRASI = re.compile(r"(?<=[.!?;:。！？；])\s+|(?<=[。！？；])")


def _da_tradurre(testo):
    """Solo i testi con almeno una lettera (numeri, date e simboli restano come sono)."""
    return bool(_RE_LETTERE.search(testo))


def _frasi(testo):
    """Divide un paragrafo in frasi (i modelli lavorano meglio frase per frase)."""
    frasi = [f.strip() for f in _RE_FRASI.split(testo) if f and f.strip()]
    risultato = []
    for f in frasi:
        while len(f) > 600:          # frase lunghissima (elenchi senza punti): a pezzi tra le parole
            taglio = f.rfind(" ", 0, 600)
            taglio = taglio if taglio > 200 else 600
            risultato.append(f[:taglio].strip())
            f = f[taglio:].strip()
        if f:
            risultato.append(f)
    return risultato or [testo]


def _unisci_frasi(frasi, lingua):
    if lingua == "zh":
        return "".join(frasi)
    return " ".join(frasi)


# Email, siti e numeri con le migliaia: i modelli li rovinano ("info@emple.it", "1,234,56").
# Si traduce la frase con un segnaposto (ZX1, ZX2...) e poi si rimettono.
_RE_PROTETTI = re.compile(
    r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+"                                                # email
    r"|(?:https?://|www\.)[^\s<>()\"«»，。；、]*[^\s<>()\"«»，。；、.,;:!?'’]"           # siti
    r"|(?<![\w@.])(?:[a-zA-Z0-9-]+\.)+(?:it|com|org|net|eu|fr|cn|uk|de|es|ch|info|gov|edu|io)(?:/[^\s<>()\"«»]*[^\s<>()\"«».,;:!?])?(?![\w.-]*\w)"
    r"|(?<![\w.,])\d{1,3}(?:([.,'’\u00a0\u202f])\d{3})(?:\1\d{3})*(?:[.,]\d+)?(?![\d]|[.,]\d)"  # 1.234,56
    r"|(?<![\w.,])\d{1,3}(?: \d{3})+,\d+(?![\d]|[.,]\d)", re.UNICODE)                  # 1 234,56
_SEPARATORI = {"it": (".", ","), "fr": ("\u00a0", ","), "en": (",", "."), "zh": (",", ".")}


def _numero_tradotto(testo, da, a):
    """Un numero con le migliaia scritto come si usa nella lingua di arrivo: 1.234,56 -> 1,234.56."""
    mil_da, dec_da = _SEPARATORI[da]
    m = re.fullmatch(r"(\d{1,3}(?:[%s]\d{3})+)(?:%s(\d+))?" % (" \u00a0\u202f." if da == "fr" else re.escape(mil_da),
                                                              re.escape(dec_da)), testo)
    if not m:
        return testo             # scritto in un altro modo: si lascia com'è
    mil, dec = _SEPARATORI[a]
    return re.sub(r"\D", mil, m.group(1)) + (dec + m.group(2) if m.group(2) else "")


def _proteggi(frase, da, a):
    """(frase con i segnaposto, pezzi da rimettere al loro posto)."""
    pezzi = []

    def segnaposto(m):
        pezzi.append(_numero_tradotto(m.group(0), da, a) if m.group(0)[0].isdigit() and "@" not in m.group(0)
                     else m.group(0))
        return f"ZX{len(pezzi)}"
    if re.search(r"ZX\d", frase):
        return frase, []
    return _RE_PROTETTI.sub(segnaposto, frase), pezzi


def _rimetti(tradotta, pezzi):
    """La traduzione con i pezzi veri, o None se il modello ha perso o ripetuto un segnaposto."""
    trovati = re.findall(r"ZX(\d+)", tradotta)
    if sorted(map(int, trovati)) != list(range(1, len(pezzi) + 1)):
        return None
    return re.sub(r"ZX(\d+)", lambda m: pezzi[int(m.group(1)) - 1], tradotta)


def traduci_testi(testi, da, a, progress_callback=None, inizio=0.0, fine=1.0):
    """Traduce una lista di testi. Restituisce {testo: traduzione}.
    I testi senza lettere non vengono tradotti."""
    unici = list(dict.fromkeys(t for t in testi if t and _da_tradurre(t)))
    if not unici:
        return {}
    # il segno dell'elenco ("•", "1.", "a)") resta quello originale: si traduce solo il resto
    segni = {}
    for t in unici:
        m = _RE_SEGNO.match(t)
        segni[t] = (m.group(0), t[m.end():]) if m and _da_tradurre(t[m.end():]) else ("", t)
    passaggi = percorso(da, a)
    modelli = [_Modello.carica(x, y) for x, y in passaggi]
    # tutte le frasi di tutti i paragrafi, tradotte a gruppi
    divisi = [_frasi(segni[t][1]) for t in unici]
    originali = list(dict.fromkeys(f for gruppo in divisi for f in gruppo))
    protette = {f: _proteggi(f, da, a) for f in originali}
    # una frase fatta solo di email, siti e numeri non ha niente da tradurre
    frasi = list(dict.fromkeys(p for p, _ in protette.values() if _da_tradurre(re.sub(r"ZX\d+", "", p))))
    lavoro_totale = len(frasi) * len(modelli) or 1
    fatto = 0
    gruppo = 24
    correnti = list(frasi)
    for modello in modelli:
        tradotte = []
        for i in range(0, len(correnti), gruppo):
            _avanza(progress_callback, inizio + (fine - inizio) * fatto / lavoro_totale,
                    tr("Traduzione del testo: {p}%...", p=int(100 * fatto / lavoro_totale)))
            tradotte += modello.traduci(correnti[i:i + gruppo])
            fatto += len(correnti[i:i + gruppo])
        correnti = tradotte
    tradotte = dict(zip(frasi, correnti))
    mappa = {}
    for f in originali:
        protetta, pezzi = protette[f]
        mappa[f] = _rimetti(tradotte.get(protetta, protetta), pezzi) if pezzi else tradotte.get(protetta, protetta)
        if mappa[f] is None:
            # segnaposto perso (raro): si traduce quello che sta intorno, un pezzo alla volta
            parti = re.split(r"ZX(\d+)", protetta)
            for i in range(0, len(parti), 2):
                if _da_tradurre(parti[i]):
                    testo = [parti[i].strip()]
                    for modello in modelli:
                        testo = modello.traduci(testo)
                    parti[i] = (" " if parti[i][0].isspace() else "") + testo[0] + (" " if parti[i][-1].isspace() else "")
            mappa[f] = "".join(x if i % 2 == 0 else pezzi[int(x) - 1] for i, x in enumerate(parti))
    _avanza(progress_callback, fine, tr("Traduzione del testo: {p}%...", p=100))
    risultato = {}
    for t, gruppo_frasi in zip(unici, divisi):
        frasi_tradotte = [_togli_aggiunte(f, _pulisci_traduzione(mappa.get(f, f))) for f in gruppo_frasi]
        risultato[t] = segni[t][0] + _unisci_frasi(frasi_tradotte, a)
    return risultato


# =========================================================================
# LETTURA DEI PARAGRAFI
# =========================================================================
def _unisci_righe(righe):
    """Unisce le righe di un paragrafo, togliendo i trattini di fine riga ("tradu-\nzione")."""
    testo = ""
    for r in righe:
        r = r.strip()
        if not r:
            continue
        if testo.endswith("-") and len(testo) > 1 and testo[-2].isalpha() and r[:1].islower():
            testo = testo[:-1] + r
        elif testo:
            testo += " " + r
        else:
            testo = r
    return re.sub(r"\s+", " ", testo).strip()


_RE_ELENCO = re.compile(r"^\s*([•·▪■●◦\-–—*]|\d{1,3}[.)]|[a-zA-Z][.)])\s+")


def _pezzi_della_riga(span):
    """Divide una riga dove ci sono spazi grandi (colonne di una tabella, modulo...).
    Restituisce [(testo, [span])]; tra span vicini ma staccati si mette uno spazio."""
    pezzi, attuale, testo = [], [], ""
    for s in span:
        if attuale:
            prima = attuale[-1]
            distanza = s["bbox"][0] - prima["bbox"][2]
            dim = max(s["size"], prima["size"])
            if distanza > max(1.6 * dim, 10):
                pezzi.append((testo, attuale))
                attuale, testo = [], ""
            elif distanza > 0.15 * dim and not testo.endswith(" ") and not s["text"].startswith(" "):
                testo += " "
        attuale.append(s)
        testo += s["text"]
    if attuale:
        pezzi.append((testo, attuale))
    return pezzi


def _paragrafi_della_pagina(page, da_ocr=False):
    """Paragrafi di testo orizzontale della pagina, ciascuno con posizione e stile."""
    dati = page.get_text("dict", flags=pymupdf.TEXT_PRESERVE_WHITESPACE | pymupdf.TEXT_MEDIABOX_CLIP)
    blocchi = [b for b in dati.get("blocks", []) if b.get("type") == 0]
    if da_ocr:
        # l'OCR mette spesso ogni riga in un blocco: si ragiona su tutte le righe in fila
        blocchi = [{"type": 0, "lines": [r for b in blocchi for r in b.get("lines", [])]}]
    paragrafi = []
    for blocco in blocchi:
        gruppo = []
        ultima = None
        for riga in blocco.get("lines", []):
            span = [s for s in riga.get("spans", []) if s.get("text", "").strip()]
            if not span:
                continue
            dx, dy = riga.get("dir", (1, 0))
            if abs(dy) > 0.05 or dx < 0:
                # testo verticale o capovolto: resta com'è
                if gruppo:
                    paragrafi.append(gruppo)
                    gruppo = []
                ultima = None
                continue
            pezzi = _pezzi_della_riga(span)
            if len(pezzi) > 1:
                # riga a colonne: ogni pezzo è un paragrafo a sé
                if gruppo:
                    paragrafi.append(gruppo)
                    gruppo = []
                ultima = None
                for testo, sp in pezzi:
                    bbox = pymupdf.Rect()
                    for x in sp:
                        bbox |= pymupdf.Rect(x["bbox"])
                    paragrafi.append([{"bbox": bbox, "dim": max(x["size"] for x in sp), "testo": testo, "span": sp}])
                continue
            testo = pezzi[0][0]
            dim = statistics.median(s["size"] for s in span) if da_ocr else max(s["size"] for s in span)
            bbox = pymupdf.Rect()
            for x in span:
                bbox |= pymupdf.Rect(x["bbox"])
            nuovo = False
            if ultima is not None:
                salto = bbox.y0 - ultima["bbox"].y1
                tolleranza = max(1.5, 0.2 * dim) if da_ocr else 1.5
                if (salto > 0.9 * dim or abs(dim - ultima["dim"]) > tolleranza or _RE_ELENCO.match(testo)
                        or bbox.y0 < ultima["bbox"].y0 - 1
                        or bbox.x0 > ultima["bbox"].x1 or bbox.x1 < ultima["bbox"].x0):
                    nuovo = True
            if nuovo and gruppo:
                paragrafi.append(gruppo)
                gruppo = []
            ultima = {"bbox": bbox, "dim": dim, "testo": testo, "span": span}
            gruppo.append(ultima)
        if gruppo:
            paragrafi.append(gruppo)

    risultato = []
    for gruppo in paragrafi:
        testo = _unisci_righe(r["testo"] for r in gruppo)
        if not testo:
            continue
        span = [s for r in gruppo for s in r["span"]]
        pesi = Counter()
        colori, grassetti, corsivi, serif, mono = Counter(), 0, 0, 0, 0
        totale = 0
        for s in span:
            n = len(s["text"].strip()) or 1
            totale += n
            pesi[round(s["size"] * 2) / 2] += n
            colori[s.get("color", 0)] += n
            f = s.get("flags", 0)
            nome_font = s.get("font", "").lower()
            if f & 16 or "bold" in nome_font or "black" in nome_font or "heavy" in nome_font:
                grassetti += n
            if f & 2 or "italic" in nome_font or "oblique" in nome_font:
                corsivi += n
            if f & 4 or "times" in nome_font or "serif" in nome_font and "sans" not in nome_font:
                serif += n
            if f & 8 or "courier" in nome_font or "mono" in nome_font:
                mono += n
        bbox = pymupdf.Rect()
        for r in gruppo:
            bbox |= r["bbox"]
        righe_bbox = [r["bbox"] for r in gruppo]
        if len(gruppo) > 1:
            passo = statistics.median(b.y0 - a.y0 for a, b in zip(righe_bbox, righe_bbox[1:]))
        else:
            passo = 0
        risultato.append({
            "testo": testo,
            "bbox": bbox,
            "righe": righe_bbox,
            "span": [pymupdf.Rect(s["bbox"]) for s in span],
            "dim": pesi.most_common(1)[0][0],
            "colore": colori.most_common(1)[0][0],
            "grassetto": grassetti > totale / 2,
            "corsivo": corsivi > totale / 2,
            "famiglia": "monospace" if mono > totale / 2 else ("serif" if serif > totale / 2 else "sans-serif"),
            "allineamento": _allineamento(righe_bbox, bbox),
            "passo": passo,
            "elenco": bool(_RE_ELENCO.match(gruppo[0]["testo"])),
        })
        if da_ocr:
            # il testo dell'OCR è invisibile e senza stile: carattere normale, colore letto dall'immagine
            risultato[-1].update(famiglia="sans-serif", grassetto=False, corsivo=False, colore=None)
    return risultato


def _allineamento(righe, bbox):
    if len(righe) < 2:
        return "left"
    sinistre = [r.x0 for r in righe]
    destre = [r.x1 for r in righe]
    centri = [(r.x0 + r.x1) / 2 for r in righe]
    if max(sinistre) - min(sinistre) <= 2:
        # giustificato: tutte le righe tranne l'ultima arrivano al bordo destro
        if len(righe) >= 3 and max(destre[:-1]) - min(destre[:-1]) <= 2:
            return "justify"
        return "left"
    if max(destre) - min(destre) <= 2:
        return "right"
    if max(centri) - min(centri) <= 3:
        return "center"
    return "left"


# =========================================================================
# SCRITTURA DELLA TRADUZIONE
# =========================================================================
def _css_colore(c):
    return f"#{int(c) & 0xFFFFFF:06x}"


def _html_paragrafo(testo, par, rtl, dim=None):
    dim = dim or par["dim"]
    interlinea = 1.15
    if par["passo"] and dim:
        interlinea = min(max(par["passo"] / dim, 1.0), 1.8)
    allineamento = par["allineamento"]
    if rtl and allineamento == "left":
        allineamento = "right"
    stile = [f"font-family:{par['famiglia']}", f"font-size:{dim:.2f}px", f"line-height:{interlinea:.2f}",
             f"color:{_css_colore(par['colore'] or 0)}", f"text-align:{allineamento}", "margin:0", "padding:0"]
    if par["grassetto"]:
        stile.append("font-weight:bold")
    if par["corsivo"]:
        stile.append("font-style:italic")
    direzione = ' dir="rtl"' if rtl else ""
    return f'<p{direzione} style="{";".join(stile)}">{html.escape(testo)}</p>'


def _colori_scansione(page, rect):
    """(sfondo, testo) di un riquadro di una scansione: lo sfondo è il colore più frequente
    lungo il bordo, il testo la media dei punti più lontani dallo sfondo."""
    try:
        clip = (rect + (-2, -2, 2, 2)) & page.rect
        pix = page.get_pixmap(clip=clip, dpi=100, alpha=False, annots=False, colorspace=pymupdf.csRGB)
        w, h, n = pix.width, pix.height, pix.n
        if w < 3 or h < 3:
            return (1, 1, 1), 0
        px = pix.samples
        punti = [(x, 0) for x in range(w)] + [(x, h - 1) for x in range(w)] + \
                [(0, y) for y in range(h)] + [(w - 1, y) for y in range(h)]
        conteggio = Counter()
        for x, y in punti:
            i = (y * w + x) * n
            conteggio[tuple(v // 8 * 8 for v in px[i:i + 3])] += 1
        sfondo = conteggio.most_common(1)[0][0]
        distanze = []
        for i in range(0, w * h * n, n * 2):
            c = px[i:i + 3]
            distanze.append((abs(c[0] - sfondo[0]) + abs(c[1] - sfondo[1]) + abs(c[2] - sfondo[2]), c))
        distanze.sort(key=lambda d: d[0], reverse=True)
        lontani = [c for d, c in distanze[:max(1, len(distanze) // 12)]]
        testo = [sum(c[k] for c in lontani) // len(lontani) for k in range(3)]
        colore_testo = (testo[0] << 16) | (testo[1] << 8) | testo[2]
        return tuple(min(255, v + 4) / 255 for v in sfondo), colore_testo
    except Exception:
        return (1, 1, 1), 0


def _ostacoli(page, paragrafi):
    """Riquadri da non invadere (testi e immagini) e contenitori (celle e riquadri disegnati)."""
    ostacoli = [p["bbox"] for p in paragrafi]
    try:
        ostacoli += [pymupdf.Rect(i["bbox"]) for i in page.get_image_info()]
    except Exception:
        pass
    contenitori = []
    area_pagina = abs(page.rect)
    try:
        for d in page.get_drawings():
            r = pymupdf.Rect(d["rect"])
            if r.width > 4 and r.height > 4 and abs(r) < 0.8 * area_pagina:
                contenitori.append(r)
    except Exception:
        pass
    return ostacoli, contenitori


def _spazio_libero(page, par, ostacoli, contenitori):
    """Fin dove può allargarsi il paragrafo: (sinistra, destra, basso)."""
    r = par["bbox"]
    margine = 24
    sx, dx, giu = page.rect.x0 + margine, page.rect.x1 - margine, page.rect.y1 - margine
    contenitore = None
    for c in contenitori:
        if c.contains(r + (1, 1, -1, -1)) and (contenitore is None or abs(c) < abs(contenitore)):
            contenitore = c
    if contenitore is not None:
        sx, dx, giu = max(sx, contenitore.x0 + 2), min(dx, contenitore.x1 - 2), min(giu, contenitore.y1 - 1)
    for o in ostacoli:
        if o == r or o.intersects(r):
            continue
        if o.y0 < r.y1 and o.y1 > r.y0:          # stessa fascia orizzontale
            if o.x0 >= r.x1 - 1:
                dx = min(dx, o.x0 - 4)
            elif o.x1 <= r.x0 + 1:
                sx = max(sx, o.x1 + 4)
        if o.x0 < r.x1 and o.x1 > r.x0 and o.y0 >= r.y1 - 1:   # sotto
            giu = min(giu, o.y0 - 1)
    return min(sx, r.x0), max(dx, r.x1), max(giu, r.y1)


def _togli_testo_originale(page, paragrafi):
    """Toglie dalla pagina SOLO il testo dei paragrafi tradotti (immagini e grafica restano)."""
    for par in paragrafi:
        for r in par["span"]:
            # riquadro un po' ristretto in altezza per non toccare le righe vicine
            altezza = r.height
            page.add_redact_annot(pymupdf.Rect(r.x0, r.y0 + altezza * 0.15, r.x1, r.y1 - altezza * 0.15))
    page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE,
                          graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                          text=pymupdf.PDF_REDACT_TEXT_REMOVE)


def _scrivi_traduzione(page, par, testo, rtl, spazio):
    """Scrive la traduzione al posto del paragrafo. Se non ci sta, prima la allarga nello spazio
    libero accanto (righe singole) o sotto (paragrafi), poi la rimpicciolisce."""
    sx, dx, giu = spazio
    base = pymupdf.Rect(par["bbox"])
    # un po' d'aria: il riquadro del testo PDF è stretto attorno ai caratteri
    base.x1 = min(dx, base.x1 + max(2.0, par["dim"] * 0.3))
    base.y1 = min(giu, base.y1 + par["dim"] * 0.3)
    largo = pymupdf.Rect(base)
    if len(par["righe"]) == 1:
        if par["allineamento"] == "center":
            delta = min(dx - base.x1, base.x0 - sx)
            largo.x0, largo.x1 = base.x0 - delta, base.x1 + delta
        elif par["allineamento"] == "right":
            largo.x0 = sx
        else:
            largo.x1 = dx
    alto = pymupdf.Rect(largo)
    alto.y1 = giu
    html_testo = _html_paragrafo(testo, par, rtl)
    for rect in (base, largo, alto):
        if rect.is_empty:
            continue
        esito, _ = page.insert_htmlbox(rect, html_testo, scale_low=1)
        if esito >= 0:
            return True
    esito, _ = page.insert_htmlbox(largo if not largo.is_empty else base, html_testo, scale_low=0)
    if esito < 0:
        logger.warning("Paragrafo tradotto non inserito (pagina %d)", page.number + 1)
        return False
    return True


def _pagina_da_ocr(page, lingua_ocr, tessdata):
    """Paragrafi di una pagina scansionata letti con l'OCR."""
    ocr = pdf_engine._strato_testo_ocr(page, lingua_ocr, tessdata)
    try:
        return _paragrafi_della_pagina(ocr[0], da_ocr=True)
    finally:
        ocr.close()


def _lingue_ocr(da):
    if da != LT.AUTOMATICA and LT.codice_ocr(da):
        return [LT.codice_ocr(da)]
    return ["eng", "ita", "fra"]


# =========================================================================
# FUNZIONE PRINCIPALE
# =========================================================================
@pdf_engine._scrive_in_sicurezza()
def translate_pdf(input_path, output_path, da=LT.AUTOMATICA, a="it", layout="mantieni",
                  progress_callback=None):
    """
    Traduce il PDF dalla lingua 'da' (codice di lingue_traduzione, o "auto") alla lingua 'a'.
    layout: "mantieni" (stesso aspetto dell'originale) o "solo_testo".
    Restituisce un riepilogo: pagine, paragrafi tradotti, pagine lette con l'OCR, lingua rilevata.
    """
    if a not in LT.CODICI:
        raise PdfSuiteError(tr("Scegli la lingua in cui tradurre il documento."))
    if da != LT.AUTOMATICA and da not in LT.CODICI:
        da = LT.AUTOMATICA
    if da == a:
        raise PdfSuiteError(tr("La lingua del documento e quella della traduzione sono uguali: scegline due diverse."))
    if layout not in ("mantieni", "solo_testo"):
        layout = "mantieni"
    rtl = a in LT.DESTRA_SINISTRA

    doc = _open_pdf(input_path)
    esito = {"pagine": len(doc), "paragrafi": 0, "ocr": 0, "rilevata": None, "da": da, "a": a}
    try:
        totale = len(doc)
        # 1. Lettura dei paragrafi (con OCR per le pagine scansionate)
        pagine = []
        tessdata = None
        for i, page in enumerate(doc):
            _avanza(progress_callback, 0.02 + 0.18 * i / max(totale, 1),
                    tr("Lettura del testo: pagina {n} di {tot}...", n=i + 1, tot=totale))
            if page.rotation:
                # si lavora sulla pagina senza rotazione: coordinate del testo e della scrittura coincidono
                pdf_engine._raddrizza_pagina(page)
            scansione = pdf_engine._pagina_scansionata(page)
            if pdf_engine._pagina_ha_testo(page, scansione) or not scansione:
                pagine.append((_paragrafi_della_pagina(page), False))
                continue
            if tessdata is None:
                lingue = _lingue_ocr(da)
                tessdata = pdf_engine.prepara_lingue_ocr(lingue, progress_callback)
                lingua_ocr = "+".join(lingue)
            _avanza(progress_callback, 0.02 + 0.18 * i / max(totale, 1),
                    tr("Riconoscimento del testo: pagina {n} di {tot}...", n=i + 1, tot=totale))
            paragrafi = _pagina_da_ocr(page, lingua_ocr, tessdata)
            pagine.append((paragrafi, True))
            if paragrafi:
                esito["ocr"] += 1

        testi = [p["testo"] for paragrafi, _ in pagine for p in paragrafi]
        if not any(_da_tradurre(t) for t in testi):
            raise PdfSuiteError(tr("Nel PDF non c'è testo da tradurre."))

        # 2. Lingua del documento e modelli
        origine = rileva_lingua(testi) if da == LT.AUTOMATICA else da
        if origine in NOMI_NON_DISPONIBILI:
            raise PdfSuiteError(tr("Il documento sembra scritto in {lingua}, che non è tra le lingue disponibili.\n"
                                   "Se non è così, scegli tu la lingua del documento e riprova.",
                                   lingua=tr(NOMI_NON_DISPONIBILI[origine])))
        esito["rilevata"] = origine
        if origine == a:
            raise PdfSuiteError(tr("Il documento è già in {lingua}: scegli un'altra lingua di traduzione.",
                                   lingua=LT.nome(a, _lingua_ui())))
        inizio = 0.2
        if modelli_mancanti(origine, a):
            prepara_modelli(origine, a, progress_callback, 0.2, 0.4)
            inizio = 0.4

        # 3. Traduzione
        _avanza(progress_callback, inizio, tr("Preparazione della traduzione..."))
        traduzioni = traduci_testi(testi, origine, a, progress_callback, inizio, 0.8)

        # 4. Scrittura
        if layout == "mantieni":
            _scrivi_mantieni(doc, pagine, traduzioni, rtl, esito, progress_callback)
            _avanza(progress_callback, 0.97, tr("Salvataggio del PDF tradotto..."))
            _riduci_font(doc)
            doc.save(output_path, garbage=3, deflate=True)
        else:
            _scrivi_solo_testo(pagine, traduzioni, rtl, output_path, esito, progress_callback)
    finally:
        doc.close()
    _avanza(progress_callback, 1.0, tr("Traduzione completata!"))
    return esito


def _riduci_font(doc):
    """Nel PDF restano solo i caratteri usati dei font aggiunti (il font cinese intero pesa 19 MB)."""
    try:
        doc.subset_fonts()
    except Exception:
        logger.warning("Riduzione dei font non riuscita", exc_info=True)


def _lingua_ui():
    import lingua
    return lingua.LINGUA


def _scrivi_mantieni(doc, pagine, traduzioni, rtl, esito, progress_callback):
    totale = len(doc)
    for i, (page, (paragrafi, da_ocr)) in enumerate(zip(doc, pagine)):
        _avanza(progress_callback, 0.8 + 0.17 * i / max(totale, 1),
                tr("Scrittura della traduzione: pagina {n} di {tot}...", n=i + 1, tot=totale))
        da_scrivere = [(p, traduzioni[p["testo"]]) for p in paragrafi
                       if p["testo"] in traduzioni and traduzioni[p["testo"]]]
        if not da_scrivere:
            continue
        ostacoli, contenitori = _ostacoli(page, paragrafi)
        if da_ocr:
            # scansione: si copre il testo stampato con il colore dello sfondo
            for par, _ in da_scrivere:
                sfondo, colore_testo = _colori_scansione(page, par["bbox"])
                par["colore"] = colore_testo
                page.draw_rect(par["bbox"] + (-1, -1, 1, 1), color=None, fill=sfondo, overlay=True)
        else:
            _togli_testo_originale(page, [p for p, _ in da_scrivere])
        for par, testo in da_scrivere:
            spazio = _spazio_libero(page, par, ostacoli, contenitori)
            if _scrivi_traduzione(page, par, testo, rtl, spazio):
                esito["paragrafi"] += 1


def _scrivi_solo_testo(pagine, traduzioni, rtl, output_path, esito, progress_callback):
    """PDF A4 con il solo testo tradotto: titoli (testi più grandi) e paragrafi."""
    tutte = [p for paragrafi, _ in pagine for p in paragrafi]
    dimensioni = [p["dim"] for p in tutte if len(p["testo"]) > 40] or [p["dim"] for p in tutte] or [11]
    corpo = statistics.median(dimensioni)
    pezzi = []
    for n, (paragrafi, _) in enumerate(pagine):
        for p in paragrafi:
            testo = traduzioni.get(p["testo"]) or p["testo"]
            t = html.escape(testo)
            if p["dim"] >= corpo * 1.6 and len(testo) < 200:
                pezzi.append(f"<h1>{t}</h1>")
            elif p["dim"] >= corpo * 1.2 and len(testo) < 200:
                pezzi.append(f"<h2>{t}</h2>")
            elif p["grassetto"] and len(testo) < 120 and _da_tradurre(testo):
                pezzi.append(f"<h3>{t}</h3>")
            else:
                pezzi.append(f"<p>{t}</p>")
            if testo is not p["testo"]:
                esito["paragrafi"] += 1
    direzione = ' dir="rtl"' if rtl else ""
    allinea = "right" if rtl else "left"
    css = (f"body{{font-family:sans-serif;font-size:11pt;line-height:1.45;color:#111;text-align:{allinea}}}"
           "h1{font-size:20pt;margin:0 0 10pt 0}h2{font-size:15pt;margin:12pt 0 6pt 0}"
           "h3{font-size:12pt;margin:10pt 0 4pt 0}p{margin:0 0 8pt 0}")
    sorgente = f"<body{direzione}>" + "\n".join(pezzi) + "</body>"
    _avanza(progress_callback, 0.85, tr("Impaginazione del testo tradotto..."))
    storia = pymupdf.Story(html=sorgente, user_css=css)
    formato = pymupdf.paper_rect("a4")
    area = formato + (56, 56, -56, -56)
    scrittore = pymupdf.DocumentWriter(output_path)
    altro = True
    while altro:
        dispositivo = scrittore.begin_page(formato)
        altro, _ = storia.place(area)
        storia.draw(dispositivo)
        scrittore.end_page()
    scrittore.close()
    # su Windows il file resta bloccato finché esistono gli oggetti del DocumentWriter
    del dispositivo, scrittore
    doc = pymupdf.open(output_path)
    try:
        _riduci_font(doc)
        doc.save(output_path + ".tmp", garbage=3, deflate=True)
    finally:
        doc.close()
    os.replace(output_path + ".tmp", output_path)
