# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
"""
Conversioni tra PDF e documenti Office (v6.4):
- PDF in PowerPoint (.pptx): ogni pagina diventa una diapositiva con lo sfondo originale
  e il testo in caselle modificabili;
- PDF in Excel (.xlsx): le tabelle e le righe di testo diventano celle (con OCR per le scansioni);
- PowerPoint, Excel e Word in PDF: con Microsoft Office se è installato sul computer
  (risultato identico all'originale), altrimenti con LibreOffice, altrimenti con il
  convertitore interno dell'app (solo .pptx, .xlsx e .docx, senza programmi esterni).

Librerie: python-pptx e openpyxl (licenza MIT), python-docx (MIT), PyMuPDF (AGPL).
"""
import io
import os
import re
import sys
import time
import shutil
import tempfile
import subprocess

import pymupdf

import pdf_engine
from pdf_engine import PdfSuiteError, OperazioneAnnullata, _avanza, _scrive_in_sicurezza, logger
from lingua import tr

EMU_PER_PT = 12700

ESTENSIONI_POWERPOINT = (".pptx", ".ppt", ".pptm", ".ppsx", ".pps", ".odp")
ESTENSIONI_EXCEL = (".xlsx", ".xls", ".xlsm", ".ods", ".csv")
ESTENSIONI_WORD = (".docx", ".doc", ".docm", ".odt", ".rtf")
# Formati che il convertitore interno sa leggere da solo (gli altri vogliono Office o LibreOffice)
ESTENSIONI_INTERNE = (".pptx", ".pptm", ".ppsx", ".xlsx", ".xlsm", ".csv", ".docx", ".docm")


def tipo_documento(percorso):
    """'powerpoint', 'excel', 'word' oppure None."""
    e = os.path.splitext(percorso)[1].lower()
    if e in ESTENSIONI_POWERPOINT:
        return "powerpoint"
    if e in ESTENSIONI_EXCEL:
        return "excel"
    if e in ESTENSIONI_WORD:
        return "word"
    return None


# =========================================================================
# PDF IN POWERPOINT
# =========================================================================

# PowerPoint accetta diapositive da 1 a 56 pollici di lato
_LATO_MIN_PT, _LATO_MAX_PT = 72.0, 56 * 72.0


def _colore_rgb(c):
    return ((c >> 16) & 255, (c >> 8) & 255, c & 255)


# Caratteri dei font Symbol/Wingdings (zona privata Unicode) usati per i punti elenco
_SIMBOLI_PRIVATI = {"\uf0b7": "•", "\uf0a7": "▪", "\uf0d8": "➢", "\uf0fc": "✓", "\uf076": "❖",
                    "\uf0a8": "□", "\uf06e": "■", "\uf0e0": "→", "\uf0d2": "®", "\uf0e2": "®"}


def _testo_span(testo):
    return "".join(_SIMBOLI_PRIVATI.get(ch, ch) for ch in testo)


def nome_font_office(nome_pdf):
    """Nome del font da usare in PowerPoint: quello vero se è noto o installato
    ('ABCDEF+Calibri-Bold' -> 'Calibri'), altrimenti Arial / Times New Roman / Courier New."""
    chiave = pdf_engine.famiglia_da_nome_pdf(nome_pdf)
    noti = {pdf_engine._chiave_font(n): n for n in pdf_engine.FONT_PROPOSTI}
    noti.update({"calibrilight": "Calibri Light", "aptos": "Aptos", "segoeui": "Segoe UI", "carlito": "Carlito",
                 "liberationsans": "Liberation Sans", "liberationserif": "Liberation Serif", "dejavusans": "DejaVu Sans"})
    if chiave in noti:
        return noti[chiave]
    try:
        voce = pdf_engine.indice_font().get(chiave)
    except Exception:
        voce = None
    if voce:
        return voce["nome"]
    return pdf_engine._word_font_family(nome_pdf)


def _righe_riproducibili(page):
    """Gruppi di span da ricreare come caselle di testo (stessa logica di PDF in Word)."""
    gruppi = []
    for b in page.get_text("dict")["blocks"]:
        if b["type"] != 0:
            continue
        for line in b["lines"]:
            if not pdf_engine._is_line_reproducible(line):
                continue
            for g in pdf_engine._group_line_spans(line["spans"]):
                if "".join(s["text"] for s in g).strip():
                    gruppi.append(g)
    return gruppi


def _immagine_compatta(pix):
    """PNG o JPEG, quello che pesa meno a parità di aspetto."""
    png = pix.tobytes("png")
    try:
        jpg = pix.tobytes("jpeg", jpg_quality=88)
    except Exception:
        return png
    return jpg if len(jpg) < len(png) * 0.7 else png


@_scrive_in_sicurezza()
def pdf_to_pptx(input_path, output_path, progress_callback=None):
    """Ogni pagina del PDF diventa una diapositiva: grafica e immagini restano uguali
    all'originale (sfondo), il testo va in caselle di testo modificabili."""
    from pptx import Presentation
    from pptx.util import Emu, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_AUTO_SIZE

    _avanza(progress_callback, 0.02, tr("Apertura del PDF..."))
    doc = pdf_engine._pdf_senza_rotazioni(pdf_engine._open_pdf(input_path))
    try:
        totale = len(doc)
        if totale == 0:
            raise PdfSuiteError(tr("Il PDF non contiene pagine."))
        # Dimensione delle diapositive = prima pagina (riportata nei limiti di PowerPoint)
        r0 = doc[0].rect
        k = 1.0
        if max(r0.width, r0.height) > _LATO_MAX_PT:
            k = _LATO_MAX_PT / max(r0.width, r0.height)
        elif min(r0.width, r0.height) * k < _LATO_MIN_PT:
            k = _LATO_MIN_PT / min(r0.width, r0.height)
        larg, alt = r0.width * k, r0.height * k

        prs = Presentation()
        prs.slide_width = Emu(int(larg * EMU_PER_PT))
        prs.slide_height = Emu(int(alt * EMU_PER_PT))
        vuota = prs.slide_layouts[6]
        caselle = 0

        for pno in range(totale):
            _avanza(progress_callback, 0.05 + 0.9 * pno / totale,
                    tr("Creazione della diapositiva {n} di {tot}...", n=pno + 1, tot=totale))
            page = doc[pno]
            # Pagine di misura diversa: si adattano alla diapositiva, centrate
            s = min(larg / page.rect.width, alt / page.rect.height)
            dx = (larg - page.rect.width * s) / 2
            dy = (alt - page.rect.height * s) / 2

            def emu(v):
                return Emu(int(round(v * EMU_PER_PT)))

            gruppi = _righe_riproducibili(page)
            da_togliere = [pymupdf.Rect(sp["bbox"]) for g in gruppi for sp in g]
            dpi = 150 if max(page.rect.width, page.rect.height) <= 1000 else 110
            pix = pdf_engine._render_background_without_text(doc, pno, da_togliere, dpi=dpi)
            slide = prs.slides.add_slide(vuota)
            slide.shapes.add_picture(io.BytesIO(_immagine_compatta(pix)), emu(dx), emu(dy),
                                     emu(page.rect.width * s), emu(page.rect.height * s))

            for g in gruppi:
                principale = max(g, key=lambda sp: len(sp["text"]))
                famiglia = pdf_engine._word_font_family(principale["font"])
                size = max(1.0, principale["size"] * s)
                x0 = min(sp["bbox"][0] for sp in g) * s + dx
                x1 = max(sp["bbox"][2] for sp in g) * s + dx
                base = principale["origin"][1] * s + dy
                # In PowerPoint la linea di base sta a circa 0,9 volte la dimensione dal bordo della casella
                top = base - size * pdf_engine._BASELINE_OFFSET.get(famiglia, 0.93)
                larghezza = max(x1 - x0, sum(pdf_engine._measure_text_width(
                    sp["text"], max(1.0, sp["size"] * s), famiglia, pdf_engine._span_is_bold(sp)) for sp in g))
                box = slide.shapes.add_textbox(emu(x0), emu(top), emu(larghezza * 1.04 + 2), emu(size * 1.25))
                tf = box.text_frame
                tf.word_wrap = False
                tf.auto_size = MSO_AUTO_SIZE.NONE
                tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
                par = tf.paragraphs[0]
                for sp in g:
                    if not sp["text"]:
                        continue
                    run = par.add_run()
                    run.text = _testo_span(sp["text"])
                    f = run.font
                    f.size = Pt(round(max(1.0, sp["size"] * s) * 2) / 2)
                    simbolo = any(ch in _SIMBOLI_PRIVATI for ch in sp["text"])
                    f.name = "Arial" if simbolo else nome_font_office(sp["font"])
                    f.bold = pdf_engine._span_is_bold(sp)
                    f.italic = pdf_engine._span_is_italic(sp)
                    f.color.rgb = RGBColor(*_colore_rgb(sp["color"]))
                caselle += 1

        _avanza(progress_callback, 0.97, tr("Salvataggio della presentazione..."))
        prs.save(output_path)
        return {"pagine": totale, "caselle": caselle}
    finally:
        doc.close()


# =========================================================================
# PDF IN EXCEL
# =========================================================================

_RE_NUMERO = re.compile(r"^(?P<neg>[-−–]|\()?\s*(?P<val>\d(?:[\d.,'’ ]*\d)?)\s*(?P<chiusa>\))?$")
_SIMBOLI_VALUTA = "€$£"
_RE_ILLEGALI = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f]")      # caratteri che un file Excel non accetta


def _parti_numero(testo):
    """(segno, numero com'è scritto, simbolo di valuta, percento) oppure None se non è un numero."""
    t, valuta = testo, ""
    for simbolo in _SIMBOLI_VALUTA:
        if simbolo in t:
            valuta = simbolo
            t = t.replace(simbolo, "", 1).strip()
    percento = t.endswith("%")
    if percento:
        t = t[:-1].strip()
    m = _RE_NUMERO.match(t)
    if not m or (m.group("neg") == "(") != bool(m.group("chiusa")):
        return None
    return m.group("neg"), m.group("val").replace("’", "'"), valuta, percento


def stile_numeri(testi):
    """Come sono scritti i numeri del documento: "it" (1.234,56), "en" (1,234.56) o None se non si capisce.
    Contano solo quelli scritti in un modo che non lascia dubbi."""
    voti = {"it": 0, "en": 0}
    for testo in testi:
        parti = _parti_numero(" ".join(str(testo or "").split()))
        if not parti:
            continue
        v = re.sub(r"[' ]", "", parti[1])
        for stile, mil, dec in (("it", ".", ","), ("en", ",", ".")):
            certo = (r"(\d{1,3}(\%s\d{3})+\%s\d+" % (mil, dec)               # 1.234,56
                     + r"|\d{1,3}(\%s\d{3}){2,}" % mil                       # 1.234.567
                     + r"|0\%s\d+|\d+\%s(\d{1,2}|\d{4,}))" % (dec, dec))   # 0,125 ; 12,5
            if re.fullmatch(certo, v):
                voti[stile] += 1
    if voti["it"] == voti["en"]:
        return None
    return max(voti, key=voti.get)


def valore_cella(testo, stile=None):
    """
    Trasforma il testo di una cella nel valore giusto per Excel.
    Restituisce (valore, formato_numero) - formato None per il testo.
    '1.234,56' -> 1234.56 ; '12%' -> 0.12 ; '(50)' -> -50 ; '007' resta testo.
    'stile' ("it" o "en", vedi stile_numeri) decide i casi dubbi come "1.500" e "1,500";
    senza, vale l'uso della lingua dell'app.
    """
    if testo is None:
        return None, None
    grezzo = " ".join(_RE_ILLEGALI.sub("", str(testo)).split())
    if not grezzo:
        return None, None
    parti = _parti_numero(grezzo)
    if not parti:
        return grezzo, None
    negativo, v, valuta, percento = parti
    if stile not in ("it", "en"):
        import lingua
        stile = "it" if lingua.LINGUA == "it" else "en"
    if valuta in ("$", "£"):
        stile = "en"                 # dollari e sterline si scrivono 1,200.50
    migliaia = False
    for sep in " '":                 # "1 234 567" e "1'234": solo a gruppi di tre, altrimenti non è un numero
        if sep in v:
            m = re.fullmatch(r"(\d{1,3}(?:%s\d{3})+)([.,]\d+)?" % sep, v)
            if not m:
                return grezzo, None
            if sep == " " and not m.group(2) and not valuta and re.fullmatch(r"\d{3} \d{3} \d{3}", v):
                return grezzo, None  # più probabile un telefono o un codice
            v = m.group(1).replace(sep, "") + (m.group(2) or "").replace(",", ".")
            migliaia, stile = True, "en"
            if m.group(2):           # la parte decimale è già chiara
                intero, decimali = v.split(".")
            else:
                intero, decimali = v, ""
            break
    cifre = re.sub(r"\D", "", v)
    if len(cifre) > 15 or (len(cifre) > 1 and cifre[0] == "0" and not re.match(r"^0[.,]\d+$", v)):
        return grezzo, None          # codici, numeri di telefono, IBAN...
    if migliaia:
        pass
    elif "." in v and "," in v:
        dec = "," if v.rfind(",") > v.rfind(".") else "."
        mil = "." if dec == "," else ","
        if not re.fullmatch(r"\d{1,3}(\%s\d{3})*\%s\d+" % (mil, dec), v):
            return grezzo, None
        intero, decimali = v.rsplit(dec, 1)
        intero = intero.replace(mil, "")
        migliaia = True
    elif "," in v or "." in v:
        sep = "," if "," in v else "."
        parti = v.split(sep)
        if len(parti) > 2:
            if not re.fullmatch(r"\d{1,3}(\%s\d{3})+" % sep, v):
                return grezzo, None
            intero, decimali, migliaia = v.replace(sep, ""), "", True
        elif (len(parti[1]) == 3 and len(parti[0]) <= 3 and parti[0] != "0" and not percento
              and sep == ("." if stile == "it" else ",")):
            intero, decimali, migliaia = parti[0] + parti[1], "", True    # in italiano "1.500" è millecinquecento
        else:
            intero, decimali = parti
    else:
        intero, decimali = v, ""
    numero = float(f"{intero}.{decimali}") if decimali else int(intero)
    if negativo:
        numero = -numero
    formato = ("#,##0" if (migliaia or valuta) else "0") + ("." + "0" * len(decimali) if decimali else "")
    if percento:
        numero = numero / 100
        formato = "0" + ("." + "0" * len(decimali) if decimali else "") + "%"
    elif valuta:
        formato = (formato + " " + valuta) if valuta == "€" else (valuta + formato)
    return numero, formato


def _scrivi_cella(foglio, riga, colonna, testo, stile):
    """Scrive il testo come numero o come testo (mai come formula, anche se inizia con "=").
    Restituisce la cella, o None se non c'è niente da scrivere."""
    valore, formato = valore_cella(testo, stile)
    if valore is None:
        return None
    cella = foglio.cell(row=riga, column=colonna, value=valore)
    if isinstance(valore, str):
        cella.data_type = "s"
    if formato:
        cella.number_format = formato
    return cella


def _segmenti_riga(spans):
    """Pezzi di una riga separati da spazi grandi: [(x0, x1, testo, grassetto, size)]."""
    out = []
    for g in pdf_engine._group_line_spans(spans):
        testo = "".join(s["text"] for s in g).strip()
        if testo:
            out.append((g[0]["bbox"][0], g[-1]["bbox"][2], testo,
                        any(pdf_engine._span_is_bold(s) for s in g if s["text"].strip()),
                        max(s["size"] for s in g)))
    return out


_SEPARATORI_OCR = "|[]{}¦"


def _segmenti_ocr(spans):
    """Come _segmenti_riga, ma per il testo letto con l'OCR: le linee della tabella vengono
    lette come '|' o '[' e qui diventano separatori di cella."""
    out, corrente = [], []

    def chiudi():
        testo = "".join(c["c"] for c in corrente).strip()
        if testo:
            out.append((corrente[0]["bbox"][0], corrente[-1]["bbox"][2], testo, False, size))
        corrente.clear()

    size = 10.0
    precedente = None
    for sp in spans:
        size = sp.get("size", size)
        for c in sp.get("chars", []):
            if c["c"] in _SEPARATORI_OCR:
                chiudi()
                precedente = None
                continue
            if precedente is not None and c["bbox"][0] - precedente["bbox"][2] > size * 1.5:
                chiudi()
            if c["c"].strip() or corrente:
                corrente.append(c)
            precedente = c
    chiudi()
    return out


def _colonne_da_posizioni(xs, tolleranza):
    """Raggruppa le x di inizio dei pezzi di testo in colonne."""
    colonne = []
    for x in sorted(xs):
        if not colonne or x - colonne[-1][-1] > tolleranza:
            colonne.append([x])
        else:
            colonne[-1].append(x)
    return [min(c) for c in colonne]


def contenuto_pagina_excel(page, da_ocr=False):
    """
    Righe della pagina pronte per Excel, dall'alto in basso:
    [{"celle": [testo, ...], "grassetto": bool, "tabella": bool, "intestazione": bool}]
    Le tabelle con le linee vengono riconosciute da PyMuPDF; il resto del testo viene
    messo in colonne secondo la posizione orizzontale.
    """
    elementi = []   # (y, ordine, riga)
    aree_tabelle = []
    try:
        tabelle = page.find_tables().tables
    except Exception:
        logger.warning("Ricerca tabelle non riuscita a pagina %d", page.number, exc_info=True)
        tabelle = []
    for t in tabelle:
        dati = t.extract()
        if not dati or len(dati) < 1 or max(len(r) for r in dati) < 2:
            continue
        aree_tabelle.append(pymupdf.Rect(t.bbox))
        intestazione = False
        try:
            intestazione = bool(t.header and not t.header.external)
        except Exception:
            pass
        for i, riga in enumerate(dati):
            celle = [(" ".join(c.split()) if c else "") for c in riga]
            elementi.append((t.bbox[1] + i * 0.001, 0, {"celle": celle, "tabella": True,
                                                         "grassetto": False,
                                                         "intestazione": intestazione and i == 0}))
        elementi.append((t.bbox[3], 1, None))    # riga vuota dopo la tabella

    # Testo fuori dalle tabelle
    righe = []
    for b in page.get_text("rawdict" if da_ocr else "dict", sort=True)["blocks"]:
        if b["type"] != 0:
            continue
        for line in b["lines"]:
            dx, dy = line.get("dir", (1, 0))
            if abs(dy) > 0.01 or dx < 0:
                continue
            r = pymupdf.Rect(line["bbox"])
            centro = pymupdf.Point((r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2)
            if any(centro in a for a in aree_tabelle):
                continue
            seg = _segmenti_ocr(line["spans"]) if da_ocr else _segmenti_riga(line["spans"])
            if seg:
                righe.append([(r.y0 + r.y1) / 2, r.height, seg])
    # Righe sulla stessa altezza (blocchi diversi) = una sola riga di Excel
    righe.sort(key=lambda r: r[0])
    unite = []
    for r in righe:
        if unite and abs(r[0] - unite[-1][0]) < max(2.0, min(r[1], unite[-1][1]) * 0.45):
            unite[-1][2].extend(r[2])
        else:
            unite.append(r)
    if unite:
        dimensioni = sorted(s[4] for r in unite for s in r[2])
        dim_media = dimensioni[len(dimensioni) // 2]
        colonne = _colonne_da_posizioni([s[0] for r in unite for s in r[2]], max(4.0, dim_media * 0.9))
        for y, _, seg in unite:
            seg.sort(key=lambda s: s[0])
            celle = [""] * len(colonne)
            for x0, x1, testo, gr, size in seg:
                idx = max(i for i, c in enumerate(colonne) if c <= x0 + 0.01)
                celle[idx] = (celle[idx] + " " + testo).strip() if celle[idx] else testo
            while celle and not celle[-1]:
                celle.pop()
            # Togli le colonne vuote iniziali comuni si fa dopo (per tutta la pagina)
            elementi.append((y, 0, {"celle": celle, "tabella": False,
                                    "grassetto": all(s[3] for s in seg), "intestazione": False}))

    elementi.sort(key=lambda e: (e[0], e[1]))
    risultato = []
    for _, _, riga in elementi:
        if riga is None:
            if risultato and risultato[-1] is not None:
                risultato.append(None)
        else:
            risultato.append(riga)
    while risultato and risultato[-1] is None:
        risultato.pop()
    # Le righe di testo partono tutte dalla colonna A (niente colonne vuote a sinistra)
    testo = [r for r in risultato if r and not r["tabella"]]
    if testo:
        vuote = min((next((i for i, c in enumerate(r["celle"]) if c), 0) for r in testo), default=0)
        for r in testo:
            r["celle"] = r["celle"][vuote:]
    return risultato


def _pagine_da_ocr(doc):
    """Indici delle pagine scansionate senza testo (servono l'OCR)."""
    return [p.number for p in doc
            if pdf_engine._pagina_scansionata(p) and not pdf_engine._pagina_ha_testo(p, True)]


@_scrive_in_sicurezza()
def pdf_to_excel(input_path, output_path, un_foglio_per_pagina=True, progress_callback=None):
    """Tabelle e testo del PDF in un foglio Excel. Le pagine scansionate vengono lette con l'OCR."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, Border, Side, Alignment, PatternFill
    from openpyxl.utils import get_column_letter

    _avanza(progress_callback, 0.02, tr("Apertura del PDF..."))
    doc = pdf_engine._pdf_senza_rotazioni(pdf_engine._open_pdf(input_path))
    temporanea = None
    pagine_ocr = 0
    try:
        totale = len(doc)
        if totale == 0:
            raise PdfSuiteError(tr("Il PDF non contiene pagine."))
        da_ocr = _pagine_da_ocr(doc)
        peso_ocr = 0.0
        if da_ocr:
            # Scansioni: prima si riconosce il testo (italiano e inglese, inclusi nell'app)
            peso_ocr = 0.6
            temporanea = tempfile.mkdtemp(prefix="pdfsuite_xlsocr_")
            letto = os.path.join(temporanea, "ocr.pdf")
            lingue = [l for l in ("ita", "eng") if l in pdf_engine.lingue_ocr_installate()] or ["ita"]

            def cb_ocr(v, msg):
                _avanza(progress_callback, 0.02 + v * peso_ocr, msg)
            pdf_engine.ocr_pdf(input_path, letto, lingue=lingue, rotazione_auto=True, raddrizza=True,
                               progress_callback=cb_ocr, griglie=True)
            doc.close()
            doc = pdf_engine._open_pdf(letto)
            pagine_ocr = len(da_ocr)

        wb = Workbook()
        wb.remove(wb.active)
        sottile = Side(style="thin", color="808080")
        bordo = Border(left=sottile, right=sottile, top=sottile, bottom=sottile)
        grigio = PatternFill("solid", fgColor="E8E8E8")
        foglio = None
        riga_excel = 1
        celle_scritte = 0
        larghezze = {}

        def chiudi_foglio(ws):
            for col, w in larghezze.items():
                ws.column_dimensions[get_column_letter(col)].width = max(8, min(60, w * 1.1 + 2))
            larghezze.clear()

        contenuti = []
        for pno in range(totale):
            _avanza(progress_callback, 0.02 + peso_ocr + (0.93 - peso_ocr) * pno / totale,
                    tr("Lettura delle tabelle: pagina {n} di {tot}...", n=pno + 1, tot=totale))
            contenuti.append(contenuto_pagina_excel(doc[pno], da_ocr=pno in da_ocr))
        # I casi dubbi ("1.500") si decidono guardando come sono scritti gli altri numeri del documento
        stile = stile_numeri(t for righe in contenuti for r in righe if r for t in r["celle"])
        for pno, righe in enumerate(contenuti):
            if un_foglio_per_pagina or foglio is None:
                if foglio is not None:
                    chiudi_foglio(foglio)
                nome = tr("Pagina {n}", n=pno + 1) if un_foglio_per_pagina else "PDF"
                foglio = wb.create_sheet(nome[:31])
                riga_excel = 1
            elif righe:
                riga_excel += 1     # una riga vuota tra una pagina e l'altra
            for r in righe:
                if r is None:
                    riga_excel += 1
                    continue
                for c, testo in enumerate(r["celle"], start=1):
                    if r["tabella"]:
                        cella = foglio.cell(row=riga_excel, column=c)
                        cella.border = bordo
                        cella.alignment = Alignment(vertical="top", wrap_text=bool(testo) and len(testo) > 40)
                        if r["intestazione"]:
                            cella.fill = grigio
                    cella = _scrivi_cella(foglio, riga_excel, c, testo, stile)
                    if cella is None:
                        continue
                    celle_scritte += 1
                    if r["grassetto"] or r["intestazione"]:
                        cella.font = Font(bold=True)
                    lung = min(len(str(testo)), 45) if r["tabella"] else min(len(str(testo)), 60)
                    if r["tabella"] or len(r["celle"]) > 1:
                        larghezze[c] = max(larghezze.get(c, 0), lung)
                riga_excel += 1
        if foglio is not None:
            chiudi_foglio(foglio)
        if celle_scritte == 0:
            raise PdfSuiteError(tr("Nel PDF non è stato trovato testo da mettere nel foglio Excel."))
        _avanza(progress_callback, 0.97, tr("Salvataggio del foglio Excel..."))
        wb.save(output_path)
        return {"pagine": totale, "celle": celle_scritte, "ocr": pagine_ocr}
    finally:
        doc.close()
        if temporanea:
            shutil.rmtree(temporanea, ignore_errors=True)


# =========================================================================
# POWERPOINT / EXCEL / WORD IN PDF
# 1) Microsoft Office installato (Windows): il PDF è identico a "Salva come PDF" di Office;
# 2) LibreOffice installato: ottimo risultato anche senza Office;
# 3) convertitore interno: funziona sempre, per .pptx, .xlsx e .docx.
# =========================================================================

_PROGID = {"powerpoint": "PowerPoint.Application", "excel": "Excel.Application", "word": "Word.Application"}
_NOMI_PROGRAMMI = {"powerpoint": "Microsoft PowerPoint", "excel": "Microsoft Excel", "word": "Microsoft Word"}

# Script PowerShell che usano Office senza mostrarlo. Percorsi passati con variabili d'ambiente
# (niente problemi con apostrofi e spazi nei nomi dei file). Office viene chiuso solo se
# l'ha aperto lo script: i documenti già aperti dall'utente restano dove sono.
# In PFS_PID lo script scrive i numeri dei processi di Office che ha fatto partire (riga vuota se ha
# usato un programma già aperto): servono per chiuderli se si preme Annulla.
# La password finta fa fallire subito i file protetti: senza, Office la chiederebbe in una finestra invisibile.
_SCRIPT_AVVIO = r"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$prima = @(Get-Process -Name '%(processo)s' -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$app = New-Object -ComObject %(progid)s
$nuovi = @(Get-Process -Name '%(processo)s' -ErrorAction SilentlyContinue | Where-Object { $prima -notcontains $_.Id } | ForEach-Object { $_.Id })
[IO.File]::WriteAllText($env:PFS_PID + '.tmp', ($nuovi -join ','))
[IO.File]::Move($env:PFS_PID + '.tmp', $env:PFS_PID)
"""
_PROCESSI = {"powerpoint": "POWERPNT", "excel": "EXCEL", "word": "WINWORD"}
_SCRIPT_LAVORO = {
    "powerpoint": r"""
$giaAperti = $app.Presentations.Count
try {
    $pres = $app.Presentations.Open($env:PFS_IN, -1, 0, 0)
    try { $pres.SaveAs($env:PFS_OUT, 32) } finally { $pres.Close() }
} finally { if ($giaAperti -eq 0 -and $app.Presentations.Count -eq 0) { $app.Quit() } }
""",
    "excel": r"""
$giaAperti = $app.Workbooks.Count
try {
    $app.Visible = $false
    $app.DisplayAlerts = $false
    $app.AskToUpdateLinks = $false
    $app.AutomationSecurity = 3
    $wb = $app.Workbooks.Open($env:PFS_IN, 0, $true, 5, 'pfs-nessuna', 'pfs-nessuna', $true)
    try { $wb.ExportAsFixedFormat(0, $env:PFS_OUT) } finally { $wb.Close($false) }
} finally { if ($giaAperti -eq 0 -and $app.Workbooks.Count -eq 0) { $app.Quit() } }
""",
    "word": r"""
$giaAperti = $app.Documents.Count
try {
    $app.Visible = $false
    $app.DisplayAlerts = 0
    $app.AutomationSecurity = 3
    $doc = $app.Documents.Open($env:PFS_IN, $false, $true, $false, 'pfs-nessuna')
    try { $doc.ExportAsFixedFormat($env:PFS_OUT, 17) } finally { $doc.Close(0) }
} finally { if ($giaAperti -eq 0 -and $app.Documents.Count -eq 0) { $app.Quit() } }
""",
}


def _script_office(tipo):
    return _SCRIPT_AVVIO % {"processo": _PROCESSI[tipo], "progid": _PROGID[tipo]} + _SCRIPT_LAVORO[tipo]


def office_installato(tipo):
    """True se su Windows è installato il programma di Office per questo tipo di file."""
    if sys.platform != "win32" or tipo not in _PROGID:
        return False
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, _PROGID[tipo] + r"\CLSID"):
            return True
    except OSError:
        return False


def trova_libreoffice():
    """Percorso di soffice (LibreOffice) se è installato, altrimenti None."""
    candidati = []
    if sys.platform == "win32":
        for base in (os.environ.get("ProgramFiles", r"C:\Program Files"),
                     os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")):
            candidati.append(os.path.join(base, "LibreOffice", "program", "soffice.exe"))
    elif sys.platform == "darwin":
        candidati.append("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    for c in candidati:
        if os.path.isfile(c):
            return c
    for nome in ("soffice", "libreoffice"):
        p = shutil.which(nome)
        if p:
            return p
    return None


def motore_per(percorso):
    """Con che cosa verrà convertito il file: ('office', nome) / ('libreoffice', None) /
    ('interno', None) / (None, None) se non c'è modo di leggerlo."""
    tipo = tipo_documento(percorso)
    if office_installato(tipo):
        return "office", _NOMI_PROGRAMMI[tipo]
    if trova_libreoffice():
        return "libreoffice", None
    if os.path.splitext(percorso)[1].lower() in ESTENSIONI_INTERNE:
        return "interno", None
    return None, None


_SENZA_FINESTRA = {"creationflags": 0x08000000} if sys.platform == "win32" else {}     # niente finestra nera


def _chiudi_processo(proc):
    """Ferma un programma avviato da noi insieme a quelli che ha aperto lui (soffice.exe -> soffice.bin)."""
    if sys.platform == "win32":
        subprocess.run(["taskkill", "/F", "/T", "/PID", str(proc.pid)], stdout=subprocess.DEVNULL,
                       stderr=subprocess.DEVNULL, **_SENZA_FINESTRA)
    if proc.poll() is None:
        proc.kill()
    proc.wait()


def _esegui_attendendo(cmd, env, progress_callback, inizio, messaggio, timeout=300, interrompi=_chiudi_processo):
    """Avvia un programma esterno e aspetta che finisca, controllando il tasto Annulla.
    Con Annulla, o se non risponde in tempo, 'interrompi(proc)' lo ferma."""
    proc = subprocess.Popen(cmd, env=env, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                            stdin=subprocess.DEVNULL, **_SENZA_FINESTRA)
    partenza = time.monotonic()
    try:
        while True:
            trascorso = time.monotonic() - partenza
            if trascorso > timeout:
                raise TimeoutError(f"{cmd[0]} non ha risposto entro {timeout} secondi")
            # La barra avanza piano mentre il programma lavora (non sappiamo quanto manca)
            _avanza(progress_callback, inizio + (0.9 - inizio) * (1 - 1 / (1 + trascorso / 8)), messaggio)
            try:
                out, err = proc.communicate(timeout=0.25)
                break
            except subprocess.TimeoutExpired:
                pass
    except BaseException:
        interrompi(proc)
        raise
    return proc.returncode, (out or b"").decode(errors="replace"), (err or b"").decode(errors="replace")


# Chiude un processo solo se è davvero l'Office avviato da noi: ha ancora quel nome, è partito
# per un altro programma ("Embedding") e non ha finestre, cioè l'utente non lo sta usando.
_SCRIPT_CHIUDI = r"""
foreach ($id in $env:PFS_IDS.Split(',')) {
    $c = Get-CimInstance Win32_Process -Filter "ProcessId=$id" -ErrorAction SilentlyContinue
    $p = Get-Process -Id $id -ErrorAction SilentlyContinue
    if ($c -and $p -and $p.ProcessName -eq $env:PFS_NOME -and $c.CommandLine -match 'Embedding' -and -not $p.MainWindowTitle) {
        Stop-Process -Id $id -Force
        Wait-Process -Id $id -Timeout 10 -ErrorAction SilentlyContinue
    }
}
"""


def _powershell(script):
    return ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", script]


def _chiudi_office_avviato(tipo, file_pid):
    """Chiude l'Office nascosto che lo script ha fatto partire, se è ancora lì."""
    ids = ""
    if os.path.isfile(file_pid):
        with open(file_pid, encoding="utf-8-sig") as f:
            ids = f.read().strip()
    if re.fullmatch(r"\d+(,\d+)*", ids):
        subprocess.run(_powershell(_SCRIPT_CHIUDI), env=dict(os.environ, PFS_IDS=ids, PFS_NOME=_PROCESSI[tipo]),
                       stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                       timeout=60, **_SENZA_FINESTRA)


def _ferma_office(proc, tipo, file_pid, cartella):
    """Dopo Annulla: chiude l'Office nascosto avviato per la conversione e butta i file provvisori.
    Se invece è il programma che l'utente aveva già aperto, si lascia finire lo script da solo."""
    try:
        limite = time.monotonic() + 60
        while not os.path.isfile(file_pid) and proc.poll() is None and time.monotonic() < limite:
            time.sleep(0.1)            # Office sta ancora partendo: senza il suo numero resterebbe aperto
        if os.path.isfile(file_pid) and not os.path.getsize(file_pid):
            try:
                proc.wait(timeout=120)
            except subprocess.TimeoutExpired:
                pass
        if proc.poll() is None:
            proc.kill()
            proc.wait()
        _chiudi_office_avviato(tipo, file_pid)
    except Exception:
        logger.warning("Chiusura di Office dopo Annulla non riuscita", exc_info=True)
    finally:
        shutil.rmtree(cartella, ignore_errors=True)


def _con_office(tipo, input_path, output_path, progress_callback, timeout=300):
    import threading
    cartella = tempfile.mkdtemp(prefix="pdfsuite_office_")
    uscita, file_pid = os.path.join(cartella, "uscita.pdf"), os.path.join(cartella, "pid.txt")
    fermato = False

    def interrompi(proc):
        # in un thread a parte: Annulla risponde subito anche se Office ci mette un po' a chiudersi
        nonlocal fermato
        fermato = True
        threading.Thread(target=_ferma_office, args=(proc, tipo, file_pid, cartella), name="chiudi-office").start()
    try:
        env = dict(os.environ, PFS_IN=os.path.abspath(input_path), PFS_OUT=uscita, PFS_PID=file_pid)
        codice, out, err = _esegui_attendendo(
            _powershell(_script_office(tipo)), env, progress_callback, 0.1,
            tr("Conversione con {programma}...", programma=_NOMI_PROGRAMMI[tipo]), timeout, interrompi)
        if codice != 0 or not os.path.isfile(uscita) or os.path.getsize(uscita) == 0:
            _chiudi_office_avviato(tipo, file_pid)
            raise RuntimeError(f"Office ha restituito {codice}: {err.strip()[:500]}")
        shutil.copyfile(uscita, output_path)
    finally:
        if not fermato:
            shutil.rmtree(cartella, ignore_errors=True)


def _con_libreoffice(soffice, input_path, output_path, progress_callback):
    cartella = tempfile.mkdtemp(prefix="pdfsuite_lo_")
    try:
        profilo = pymupdf_path_uri(os.path.join(cartella, "profilo"))
        uscita = os.path.join(cartella, "pdf")
        cmd = [soffice, f"-env:UserInstallation={profilo}", "--headless", "--norestore", "--nolockcheck",
               "--convert-to", "pdf", "--outdir", uscita, os.path.abspath(input_path)]
        codice, out, err = _esegui_attendendo(cmd, dict(os.environ), progress_callback, 0.1,
                                              tr("Conversione con LibreOffice..."), timeout=300)
        prodotti = [f for f in os.listdir(uscita) if f.lower().endswith(".pdf")] if os.path.isdir(uscita) else []
        if not prodotti:
            raise RuntimeError(f"LibreOffice ha restituito {codice}: {(err or out).strip()[:500]}")
        shutil.copyfile(os.path.join(uscita, prodotti[0]), output_path)
    finally:
        shutil.rmtree(cartella, ignore_errors=True)


def pymupdf_path_uri(percorso):
    """Percorso -> file:///... (serve a LibreOffice per il profilo temporaneo)."""
    from pathlib import Path
    return Path(os.path.abspath(percorso)).as_uri()


@_scrive_in_sicurezza()
def office_to_pdf(input_path, output_path, progress_callback=None, motori=("office", "libreoffice", "interno")):
    """
    Converte un file PowerPoint, Excel o Word in PDF. Prova i motori nell'ordine dato
    e passa al successivo se uno non è disponibile o non riesce.
    Restituisce {"motore": "office"|"libreoffice"|"interno", "programma": nome, "pagine": n, "avvisi": [...]}.
    """
    tipo = tipo_documento(input_path)
    if tipo is None:
        raise PdfSuiteError(tr("Formato di file non supportato."))
    if not os.path.isfile(input_path):
        raise PdfSuiteError(tr("File non trovato: {nome}", nome=os.path.basename(input_path)))
    estensione = os.path.splitext(input_path)[1].lower()
    _avanza(progress_callback, 0.03, tr("Preparazione..."))
    if ha_password(input_path):
        raise PdfSuiteError(tr(_AVVISO_PASSWORD))
    if estensione != ".csv":
        return _converti_office(tipo, estensione, input_path, output_path, progress_callback, motori)
    # Un CSV aperto direttamente da Excel avrebbe accenti rotti e date "########": prima diventa un .xlsx
    cartella = tempfile.mkdtemp(prefix="pdfsuite_csv_")
    try:
        foglio = os.path.join(cartella, "dati.xlsx")
        _csv_in_cartella(input_path).save(foglio)
        return _converti_office(tipo, ".xlsx", foglio, output_path, progress_callback, motori)
    finally:
        shutil.rmtree(cartella, ignore_errors=True)


_AVVISO_PASSWORD = "Il file è protetto da password: aprilo, togli la password e riprova."


def ha_password(percorso):
    """True se il file Office o OpenDocument è cifrato (si apre solo con la password).
    I vecchi .doc e .xls non sempre si riconoscono qui: per quelli risponde Office."""
    import mmap
    import zipfile
    try:
        with open(percorso, "rb") as f:
            inizio = f.read(8)
            if inizio == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":       # contenitore dei vecchi formati
                segni = ["EncryptedPackage".encode("utf-16-le")]
                if percorso.lower().endswith((".ppt", ".pps")):
                    # l'intestazione di un .ppt cifrato (CurrentUserAtom) ha un valore diverso dal solito
                    segni += ["EncryptedSummary".encode("utf-16-le"), b"\x14\x00\x00\x00\xdf\xc4\xd1\xf3"]
                with mmap.mmap(f.fileno(), 0, access=mmap.ACCESS_READ) as dati:
                    return any(dati.find(segno) >= 0 for segno in segni)
        if inizio[:2] == b"PK" and percorso.lower().endswith((".odt", ".ods", ".odp")):
            with zipfile.ZipFile(percorso) as z:
                return b"encryption-data" in z.read("META-INF/manifest.xml")
    except Exception:
        logger.warning("Controllo della password non riuscito: %s", percorso, exc_info=True)
    return False


def _converti_office(tipo, estensione, input_path, output_path, progress_callback, motori):
    errori = []
    for motore in motori:
        try:
            if motore == "office" and office_installato(tipo):
                _con_office(tipo, input_path, output_path, progress_callback)
                esito = {"motore": "office", "programma": _NOMI_PROGRAMMI[tipo], "avvisi": []}
            elif motore == "libreoffice" and trova_libreoffice():
                _con_libreoffice(trova_libreoffice(), input_path, output_path, progress_callback)
                esito = {"motore": "libreoffice", "programma": "LibreOffice", "avvisi": []}
            elif motore == "interno" and estensione in ESTENSIONI_INTERNE:
                avvisi = []
                if tipo == "powerpoint":
                    avvisi = _pptx_in_pdf(input_path, output_path, progress_callback)
                elif tipo == "excel":
                    avvisi = _xlsx_in_pdf(input_path, output_path, progress_callback)
                else:
                    avvisi = _docx_in_pdf(input_path, output_path, progress_callback)
                esito = {"motore": "interno", "programma": None, "avvisi": avvisi}
            else:
                continue
        except (OperazioneAnnullata, PdfSuiteError):
            raise
        except Exception as e:
            logger.warning("Conversione %s con %s non riuscita: %s", input_path, motore, e, exc_info=True)
            if motore == "office" and _file_protetto(e):
                raise PdfSuiteError(tr(_AVVISO_PASSWORD))      # gli altri programmi non potrebbero fare di più
            errori.append((motore, e))
            continue
        _avanza(progress_callback, 0.97, tr("Controllo del PDF..."))
        with pymupdf.open(output_path) as d:
            esito["pagine"] = len(d)
        return esito

    if errori:
        motore, e = errori[-1]
        if _file_protetto(e):
            raise PdfSuiteError(tr(_AVVISO_PASSWORD))
        raise PdfSuiteError(tr("Non è stato possibile convertire il file.") + f"\n\n{e}")
    raise PdfSuiteError(tr("Per convertire i file {estensione} serve Microsoft Office o LibreOffice installato sul "
                           "computer. In alternativa salva il file come {moderno} e riprova.",
                           estensione=estensione, moderno={"powerpoint": ".pptx", "excel": ".xlsx",
                                                           "word": ".docx"}[tipo]))


def _file_protetto(e):
    testo = str(e).lower()
    return "password" in testo or "encrypted" in testo or "not a zip file" in testo


# -------------------------------------------------------------------------
# Strumenti comuni del convertitore interno: colori del tema e font del computer
# -------------------------------------------------------------------------

_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def colori_tema(xml_tema):
    """{'dk1': 'RRGGBB', 'lt1': ..., 'accent1': ...} e font {'major': 'Calibri Light', 'minor': 'Calibri'}."""
    from lxml import etree
    colori, font = {}, {}
    if not xml_tema:
        return colori, font
    try:
        radice = etree.fromstring(xml_tema)
    except Exception:
        return colori, font
    ns = {"a": _NS_A}
    for el in radice.xpath("//a:clrScheme/*", namespaces=ns):
        nome = etree.QName(el).localname
        srgb = el.xpath("a:srgbClr/@val", namespaces=ns)
        sysc = el.xpath("a:sysClr/@lastClr", namespaces=ns)
        if srgb or sysc:
            colori[nome] = (srgb or sysc)[0].upper()
    for chi in ("major", "minor"):
        f = radice.xpath(f"//a:fontScheme/a:{chi}Font/a:latin/@typeface", namespaces=ns)
        if f:
            font[chi] = f[0]
    return colori, font


def _schiarisci(hex6, fattore):
    """fattore > 0 schiarisce verso il bianco, < 0 scurisce (tint/brightness di Office)."""
    r, g, b = (int(hex6[i:i + 2], 16) for i in (0, 2, 4))
    if fattore > 0:
        r, g, b = (int(c + (255 - c) * fattore) for c in (r, g, b))
    elif fattore < 0:
        r, g, b = (int(c * (1 + fattore)) for c in (r, g, b))
    return f"{max(0, min(255, r)):02X}{max(0, min(255, g)):02X}{max(0, min(255, b)):02X}"


class FontDelComputer:
    """Regole @font-face per usare nel PDF i font veri installati (Calibri, Arial...)."""

    _GENERICI = {"times new roman": "serif", "cambria": "serif", "georgia": "serif", "garamond": "serif",
                 "book antiqua": "serif", "courier new": "monospace", "consolas": "monospace"}
    # Font simili con le stesse misure (se quello originale non c'è, es. su Linux o Mac)
    _SOSTITUTI = {"calibri": "Carlito", "cambria": "Caladea", "arial": "Liberation Sans",
                  "times new roman": "Liberation Serif", "courier new": "Liberation Mono"}

    def __init__(self):
        self.archivio = pymupdf.Archive()
        self._cartelle = set()
        self._regole = {}
        try:
            self._indice = pdf_engine.indice_font()
        except Exception:
            self._indice = {}

    def famiglia(self, nome):
        """Valore CSS font-family per il font 'nome' (registrandolo se è installato)."""
        nome = (nome or "").strip() or "Calibri"
        generico = self._GENERICI.get(nome.lower(), "sans-serif")
        voce = self._indice.get(pdf_engine._chiave_font(nome))
        if not voce and nome.lower() in self._SOSTITUTI:
            voce = self._indice.get(pdf_engine._chiave_font(self._SOSTITUTI[nome.lower()]))
        if not voce:
            return generico
        css = "f" + pdf_engine._chiave_font(nome)
        if css not in self._regole:
            regole = []
            for (grassetto, corsivo), percorso in voce["file"].items():
                if percorso.lower().endswith(".ttc"):
                    continue
                percorso = _font_senza_legature(percorso)
                cartella = os.path.dirname(percorso)
                if cartella not in self._cartelle:
                    self.archivio.add(cartella)
                    self._cartelle.add(cartella)
                regole.append("@font-face{font-family:%s;src:url('%s');font-weight:%s;font-style:%s}" % (
                    css, os.path.basename(percorso), "bold" if grassetto else "normal",
                    "italic" if corsivo else "normal"))
            self._regole[css] = "\n".join(regole)
        return f"{css}, {generico}" if self._regole[css] else generico

    def css(self):
        return "\n".join(r for r in self._regole.values() if r)


def _font_senza_legature(percorso):
    """
    Copia del font senza le legature tipografiche ("ti", "fi", "ff"...): con le legature
    il testo del PDF non si copierebbe e non si cercherebbe bene (es. "Diaposi?va").
    Per lo stesso motivo toglie lo spazio non separabile se condivide il glifo dello spazio.
    Le copie stanno nella cartella dei dati dell'app e si creano una volta sola.
    """
    try:
        from fontTools.ttLib import TTFont
        info = os.stat(percorso)
        cartella = os.path.join(os.path.dirname(pdf_engine.LOG_PATH), "font_senza_legature")
        nome = "%s_%d_%d_v2%s" % (os.path.splitext(os.path.basename(percorso))[0], info.st_size,
                                  int(info.st_mtime), os.path.splitext(percorso)[1].lower())
        copia = os.path.join(cartella, nome)
        if os.path.isfile(copia):
            return copia
        font = TTFont(percorso)
        cambiato = False
        if "GSUB" in font and font["GSUB"].table.FeatureList is not None:
            for rec in font["GSUB"].table.FeatureList.FeatureRecord:
                if rec.FeatureTag in ("liga", "clig", "dlig", "hlig") and rec.Feature.LookupListIndex:
                    rec.Feature.LookupListIndex = []      # la funzione resta, ma non sostituisce più nulla
                    rec.Feature.LookupCount = 0
                    cambiato = True
        # Se lo spazio non separabile (U+00A0) usa lo stesso glifo dello spazio, nel PDF
        # ogni spazio si copierebbe come U+00A0: lo togliamo dal font (quei pochi caratteri
        # si scrivono con il font di riserva).
        if "cmap" in font:
            for tabella in font["cmap"].tables:
                mappa = getattr(tabella, "cmap", None)
                if mappa and 0xA0 in mappa and mappa.get(0xA0) == mappa.get(0x20):
                    del mappa[0xA0]
                    cambiato = True
        if not cambiato:
            return percorso
        os.makedirs(cartella, exist_ok=True)
        temporaneo = copia + ".part"
        font.save(temporaneo)
        os.replace(temporaneo, copia)
        return copia
    except Exception:
        logger.warning("Font %s usato con le legature", percorso, exc_info=True)
        return percorso


def _esc(testo):
    import html
    return html.escape(str(testo), quote=True)


def _correggi_emoji(doc):
    """Le tabelle ToUnicode scritte da MuPDF hanno le emoji come <1f600> invece della coppia <d83dde00>:
    si vedrebbero bene, ma copiandole o cercandole uscirebbe un altro carattere."""
    def coppia(m):
        n = int(m.group(1), 16) - 0x10000
        return b"<%04x%04x>" % (0xD800 + (n >> 10), 0xDC00 + (n & 0x3FF))
    for xref in range(1, doc.xref_length()):
        tipo, valore = doc.xref_get_key(xref, "ToUnicode")
        if tipo == "xref":
            n = int(valore.split()[0])
            tabella = doc.xref_stream(n)
            nuova = re.sub(rb"<(1[0-9a-fA-F]{4})>", coppia, tabella)
            if nuova != tabella:
                doc.update_stream(n, nuova)


def _scrivi_storia(html, css, archivio, pagina, margini, scala=1.0, progress_callback=None,
                   inizio=0.5, fine=0.95):
    """Impagina l'HTML su pagine 'pagina' (Rect in pt) con i margini (sx, su, dx, giù).
    Con scala < 1 il contenuto viene rimpicciolito per stare nella larghezza."""
    buf = io.BytesIO()
    larghezza = (pagina.width - margini[0] - margini[2]) / scala
    altezza = (pagina.height - margini[1] - margini[3]) / scala
    extra = 3.0 / scala     # un filo di spazio oltre il margine: i bordi sul bordo non vengono tagliati
    area = pymupdf.Rect(0, 0, larghezza, altezza)
    pagina_storia = pymupdf.Rect(0, 0, larghezza + extra, altezza + extra)
    story = pymupdf.Story(html, user_css=css, archive=archivio)
    scrittore = pymupdf.DocumentWriter(buf)
    ancora, n = True, 0
    while ancora:
        dispositivo = scrittore.begin_page(pagina_storia)
        ancora, _ = story.place(area)
        story.draw(dispositivo)
        scrittore.end_page()
        n += 1
        if n > 5000:
            break
        _avanza(progress_callback, min(fine, inizio + 0.01 * n), tr("Impaginazione: pagina {n}...", n=n))
    scrittore.close()
    temp = pymupdf.open("pdf", buf.getvalue())
    _correggi_emoji(temp)
    finale = pymupdf.open()
    dest = pymupdf.Rect(margini[0], margini[1], pagina.width - margini[2] + 3, pagina.height - margini[3] + 3)
    for i in range(len(temp)):
        p = finale.new_page(width=pagina.width, height=pagina.height)
        p.show_pdf_page(dest, temp, i)
    temp.close()
    return finale


# -------------------------------------------------------------------------
# Excel -> PDF (interno)
# -------------------------------------------------------------------------

_LIMITE_CELLE = 200_000
_ORDINE_TEMA_EXCEL = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5",
                      "accent6", "hlink", "folHlink"]


def _colore_excel(colore, tema, predefinito=None):
    """Colore openpyxl -> 'RRGGBB' (o il predefinito)."""
    if colore is None:
        return predefinito
    try:
        if colore.type == "rgb" and isinstance(colore.rgb, str) and len(colore.rgb) >= 6:
            if len(colore.rgb) == 8 and colore.rgb[:2] == "00" and colore.rgb != "00000000":
                pass
            return colore.rgb[-6:].upper()
        if colore.type == "indexed" and colore.indexed is not None:
            from openpyxl.styles.colors import COLOR_INDEX
            if colore.indexed < len(COLOR_INDEX) and colore.indexed not in (64, 65):
                return COLOR_INDEX[colore.indexed][-6:].upper()
            return predefinito
        if colore.type == "theme" and colore.theme is not None and colore.theme < len(_ORDINE_TEMA_EXCEL):
            base = tema.get(_ORDINE_TEMA_EXCEL[colore.theme])
            if base:
                return _schiarisci(base, colore.tint or 0)
    except Exception:
        pass
    return predefinito


def _separatori():
    """Separatori dei numeri come in Excel nella lingua dell'app."""
    import lingua
    return (",", ".") if lingua.LINGUA == "it" else (".", ",")


def formatta_valore_excel(valore, formato):
    """Testo come lo mostrerebbe Excel (formati più comuni). Restituisce (testo, a_destra)."""
    import datetime
    if valore is None:
        return "", False
    if isinstance(valore, bool):
        return ("VERO" if valore else "FALSO") if _separatori()[0] == "," else str(valore).upper(), False
    formato = formato or "General"
    if isinstance(valore, (datetime.datetime, datetime.date, datetime.time)):
        f = formato.lower()
        if isinstance(valore, datetime.time):
            return valore.strftime("%H:%M" if "ss" not in f else "%H:%M:%S"), True
        if isinstance(valore, datetime.datetime) and ("h" in f) and ("d" in f or "y" in f):
            return valore.strftime("%d/%m/%Y %H:%M"), True
        if "mmmm" in f:
            return valore.strftime("%d %B %Y"), True
        return valore.strftime("%d/%m/%Y"), True
    if isinstance(valore, (int, float)):
        dec, mil = _separatori()
        sezione = formato.split(";")[0]
        if formato == "General" or not re.search(r"[0#]", sezione):
            if isinstance(valore, float):
                testo = f"{valore:.10g}"
                if "e" in testo:
                    return testo.replace(".", dec), True
                return testo.replace(".", dec), True
            return str(valore), True
        percento = "%" in sezione
        v = valore * 100 if percento else valore
        m = re.search(r"[0#,]*\.?([0#]*)", sezione[re.search(r"[0#]", sezione).start():])
        decimali = len(m.group(1)) if m else 0
        con_migliaia = "," in sezione.split(".")[0]
        testo = f"{abs(v):,.{decimali}f}" if con_migliaia else f"{abs(v):.{decimali}f}"
        testo = testo.replace(",", "\x00").replace(".", dec).replace("\x00", mil)
        if v < 0:
            testo = "-" + testo
        if percento:
            testo += "%"
        for simbolo in ("€", "$", "£"):
            if simbolo in sezione:
                testo = (testo + " " + simbolo) if sezione.find(simbolo) > sezione.find("0") else (simbolo + " " + testo)
                break
        return testo, True
    return str(valore), False


def _bordo_css(lato):
    if lato is None or not lato.style:
        return None
    spessore = {"thin": 0.75, "hair": 0.5, "medium": 1.5, "thick": 2.25, "double": 2.25,
                "dashed": 0.75, "dotted": 0.75, "mediumDashed": 1.5}.get(lato.style, 0.75)
    stile = "dashed" if "ash" in lato.style else ("dotted" if lato.style in ("dotted", "hair") else "solid")
    return f"{spessore}pt {stile} #{_colore_excel(lato.color, {}, '000000') if lato.color is not None else '000000'}"


def _foglio_in_html(ws, tema, font_pc, font_predefinito, limite_righe=None):
    """Un foglio di Excel come tabella HTML. Restituisce (html, larghezza_pt) o (None, 0) se è vuoto.
    Con limite_righe si prendono solo le prime righe (per l'anteprima)."""
    from openpyxl.utils import get_column_letter, range_boundaries
    # Area da stampare: l'area di stampa se c'è, altrimenti le celle usate
    min_c, min_r, max_c, max_r = None, None, 0, 0
    area = None
    try:
        if ws.print_area:
            pa = ws.print_area if isinstance(ws.print_area, str) else ws.print_area[0]
            area = range_boundaries(pa.split("!")[-1].replace("$", ""))
    except Exception:
        area = None
    if area:
        min_c, min_r, max_c, max_r = area
    else:
        for riga in ws.iter_rows():
            for c in riga:
                if c.value is not None and str(c.value) != "":
                    min_c = c.column if min_c is None else min(min_c, c.column)
                    min_r = c.row if min_r is None else min(min_r, c.row)
                    max_c, max_r = max(max_c, c.column), max(max_r, c.row)
        if min_c is None:
            return None, 0
        min_c, min_r = 1, 1     # come Excel: la stampa parte da A1
        for rng in ws.merged_cells.ranges:
            if rng.min_row <= max_r and rng.min_col <= max_c:
                max_c, max_r = max(max_c, rng.max_col), max(max_r, rng.max_row)
    if (max_r - min_r + 1) * (max_c - min_c + 1) > _LIMITE_CELLE:
        max_r = min_r + _LIMITE_CELLE // max(1, max_c - min_c + 1)
    if limite_righe:
        max_r = min(max_r, min_r + limite_righe - 1)

    # Celle unite
    unite, coperte = {}, set()
    for rng in ws.merged_cells.ranges:
        unite[(rng.min_row, rng.min_col)] = (rng.max_row - rng.min_row + 1, rng.max_col - rng.min_col + 1)
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                if (r, c) != (rng.min_row, rng.min_col):
                    coperte.add((r, c))

    larg_predef = ws.sheet_format.defaultColWidth or 8.43
    alt_predef = ws.sheet_format.defaultRowHeight or 15
    colonne = []
    for c in range(min_c, max_c + 1):
        dim = ws.column_dimensions.get(get_column_letter(c))
        if dim is not None and dim.hidden:
            colonne.append(0)
            continue
        caratteri = dim.width if (dim is not None and dim.width) else larg_predef
        colonne.append(round((caratteri * 7 + 5) * 0.75, 1))     # da caratteri a punti
    larghezza = sum(colonne)

    parti = ["<table style='border-collapse:collapse;table-layout:fixed'>"]
    for r in range(min_r, max_r + 1):
        dim_r = ws.row_dimensions.get(r)
        if dim_r is not None and dim_r.hidden:
            continue
        alt = (dim_r.height if dim_r is not None and dim_r.height else alt_predef)
        parti.append(f"<tr style='height:{alt:.1f}pt'>")
        for i, c in enumerate(range(min_c, max_c + 1)):
            if (r, c) in coperte or colonne[i] == 0:
                continue
            cella = ws.cell(row=r, column=c)
            span_r, span_c = unite.get((r, c), (1, 1))
            larg = sum(colonne[i:i + span_c])
            testo, a_destra = formatta_valore_excel(cella.value, cella.number_format)
            stile = [f"width:{larg:.1f}pt", "padding:0 2pt", "vertical-align:bottom", "overflow:hidden"]
            f = cella.font
            if f is not None:
                stile.append(f"font-size:{(f.sz or 11):.1f}pt")
                stile.append(f"font-family:{font_pc.famiglia(f.name or font_predefinito)}")
                if f.b:
                    stile.append("font-weight:bold")
                if f.i:
                    stile.append("font-style:italic")
                if f.u:
                    stile.append("text-decoration:underline")
                colore = _colore_excel(f.color, tema)
                if colore and colore != "000000":
                    stile.append(f"color:#{colore}")
            riempimento = cella.fill
            if riempimento is not None and riempimento.fill_type == "solid":
                sfondo = _colore_excel(riempimento.fgColor, tema)
                if sfondo and sfondo != "000000" or (sfondo == "000000" and riempimento.fgColor.type == "rgb"
                                                     and riempimento.fgColor.rgb == "FF000000"):
                    stile.append(f"background-color:#{sfondo}")
            al = cella.alignment
            orizz = al.horizontal if al is not None else None
            if orizz in ("center", "centerContinuous"):
                stile.append("text-align:center")
            elif orizz == "right" or (orizz in (None, "general") and a_destra):
                stile.append("text-align:right")
            if al is not None and al.vertical in ("center", "top"):
                stile[2] = "vertical-align:" + ("middle" if al.vertical == "center" else "top")
            if not (al is not None and al.wrap_text):
                stile.append("white-space:nowrap")
            b = cella.border
            if b is not None:
                for lato, nome in ((b.left, "left"), (b.right, "right"), (b.top, "top"), (b.bottom, "bottom")):
                    css = _bordo_css(lato)
                    if css:
                        stile.append(f"border-{nome}:{css}")
            attributi = ""
            if span_c > 1:
                attributi += f" colspan='{span_c}'"
            if span_r > 1:
                attributi += f" rowspan='{span_r}'"
            parti.append(f"<td{attributi} style='{';'.join(stile)}'>{_esc(testo)}</td>")
        parti.append("</tr>")
    parti.append("</table>")
    return "".join(parti), larghezza


def _xlsx_in_pdf(input_path, output_path, progress_callback=None):
    """Excel -> PDF senza Office: ogni foglio visibile su pagine A4 (orizzontali se il foglio è
    largo), rimpicciolito per far stare tutte le colonne in larghezza come "Adatta colonne"."""
    import openpyxl
    avvisi = []
    _avanza(progress_callback, 0.05, tr("Lettura del foglio Excel..."))
    if input_path.lower().endswith(".csv"):
        wb = _csv_in_cartella(input_path)
    else:
        try:
            wb = openpyxl.load_workbook(input_path, data_only=True)
        except Exception as e:
            if _file_protetto(e) or "zip" in str(e).lower():
                raise PdfSuiteError(tr("Il file Excel è protetto da password o danneggiato: "
                                       "aprilo, togli la password e riprova."))
            raise
    tema, font_tema = colori_tema(getattr(wb, "loaded_theme", None))
    font_predefinito = font_tema.get("minor", "Calibri")
    font_pc = FontDelComputer()
    finale = pymupdf.open()
    fogli = [ws for ws in wb.worksheets if ws.sheet_state == "visible"]
    if not input_path.lower().endswith(".csv") and _formule_senza_valore(input_path, {ws.title for ws in fogli}):
        avvisi.append(tr("Alcune formule non hanno un risultato salvato e restano vuote: "
                         "apri il file in Excel, salvalo e riprova."))
    for n, ws in enumerate(fogli):
        _avanza(progress_callback, 0.1 + 0.8 * n / max(1, len(fogli)),
                tr("Foglio {n} di {tot}: {nome}...", n=n + 1, tot=len(fogli), nome=ws.title))
        if getattr(ws, "_charts", None) or getattr(ws, "_images", None):
            avvisi.append(tr("Grafici e immagini dei fogli non vengono riportati (serve Office o LibreOffice)."))
        html, larghezza = _foglio_in_html(ws, tema, font_pc, font_predefinito)
        if html is None:
            continue
        orizzontale = getattr(ws.page_setup, "orientation", None) == "landscape" or larghezza > 523 * 1.15
        pagina = pymupdf.paper_rect("a4-l" if orizzontale else "a4")
        margini = (36, 36, 36, 36)
        utile = pagina.width - margini[0] - margini[2]
        scala = min(1.0, utile / max(1.0, larghezza + 4))
        css = font_pc.css() + "\nbody{margin:0;font-size:11pt}\ntd{line-height:1.15}"
        parziale = _scrivi_storia(html, css, font_pc.archivio, pagina, margini, scala)
        finale.insert_pdf(parziale)
        parziale.close()
    if len(finale) == 0:
        raise PdfSuiteError(tr("Il file Excel non contiene celle da stampare."))
    finale.save(output_path, garbage=3, deflate=True)
    finale.close()
    return list(dict.fromkeys(avvisi))


def _formule_senza_valore(percorso, nomi):
    """True se nei fogli indicati c'è una formula di cui il file non contiene il risultato.
    (Una formula che dà un testo vuoto il risultato ce l'ha: va distinta leggendo il file com'è.)"""
    import zipfile
    import openpyxl
    from lxml import etree
    try:
        wb = openpyxl.load_workbook(percorso, read_only=True)
        try:
            parti = [ws._worksheet_path for ws in wb.worksheets if ws.title in nomi]
        finally:
            wb.close()
        with zipfile.ZipFile(percorso) as z:
            for parte in parti:
                with z.open(parte.lstrip("/")) as f:
                    for _, c in etree.iterparse(f, tag="{*}c"):
                        if c.find("{*}f") is not None and c.find("{*}is") is None:
                            v = c.find("{*}v")
                            if v is None or (not v.text and c.get("t") != "str"):
                                return True
                        c.clear()
    except Exception:
        logger.warning("Controllo delle formule non riuscito", exc_info=True)
    return False


def _prima_pagina_xlsx(percorso):
    """Prima pagina del primo foglio non vuoto di un file Excel/CSV disegnata dall'app (per l'anteprima)."""
    import openpyxl
    if percorso.lower().endswith(".csv"):
        wb = _csv_in_cartella(percorso)
    else:
        wb = openpyxl.load_workbook(percorso, data_only=True)
    tema, font_tema = colori_tema(getattr(wb, "loaded_theme", None))
    font_pc = FontDelComputer()
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        html, larghezza = _foglio_in_html(ws, tema, font_pc, font_tema.get("minor", "Calibri"), limite_righe=60)
        if html is None:
            continue
        orizzontale = getattr(ws.page_setup, "orientation", None) == "landscape" or larghezza > 523 * 1.15
        pagina = pymupdf.paper_rect("a4-l" if orizzontale else "a4")
        margini = (36, 36, 36, 36)
        scala = min(1.0, (pagina.width - 72) / max(1.0, larghezza + 4))
        css = font_pc.css() + "\nbody{margin:0;font-size:11pt}\ntd{line-height:1.15}"
        doc = _scrivi_storia(html, css, font_pc.archivio, pagina, margini, scala)
        if len(doc) > 1:
            doc.delete_pages(1, len(doc) - 1)
        return doc
    raise PdfSuiteError(tr("Il file Excel non contiene celle da stampare."))


def _testo_csv(percorso):
    """Testo di un CSV: UTF-8 (o UTF-16 con la firma iniziale), altrimenti la codifica di Windows."""
    with open(percorso, "rb") as f:
        dati = f.read()
    if dati[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return dati.decode("utf-16", errors="replace")
    try:
        return dati.decode("utf-8-sig")
    except UnicodeDecodeError:
        return dati.decode("cp1252", errors="replace")


def _csv_in_cartella(percorso):
    """Un file CSV come cartella di lavoro openpyxl: numeri riconosciuti, date e testi come sono scritti,
    colonne larghe quanto serve."""
    import csv
    import openpyxl
    from openpyxl.styles import Alignment
    from openpyxl.utils import get_column_letter
    testo = _testo_csv(percorso)
    try:
        dialetto = csv.Sniffer().sniff(testo[:4096], delimiters=";,\t|")
    except csv.Error:
        dialetto = csv.excel
    righe = list(csv.reader(io.StringIO(testo, newline=""), dialetto))
    stile = stile_numeri(v for riga in righe for v in riga)
    if stile is None and getattr(dialetto, "delimiter", ",") == ";":
        stile = "it"                 # il punto e virgola si usa dove la virgola è dei decimali
    wb = openpyxl.Workbook()
    ws = wb.active
    larghezze = {}
    for r, riga in enumerate(righe, start=1):
        for c, v in enumerate(riga, start=1):
            cella = _scrivi_cella(ws, r, c, v, stile)
            if cella is None:
                continue
            larghezze[c] = max(larghezze.get(c, 0), len(v.strip()))
            if isinstance(cella.value, str) and len(cella.value) > 60:
                cella.alignment = Alignment(wrap_text=True, vertical="top")
    for c, larghezza in larghezze.items():
        ws.column_dimensions[get_column_letter(c)].width = max(8.43, min(60, larghezza * 1.1 + 2))
    # Tutte le colonne sulla larghezza della pagina, come fa il convertitore interno
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    if sum(d.width for d in ws.column_dimensions.values()) > 105:
        ws.page_setup.orientation = "landscape"
    return wb


# -------------------------------------------------------------------------
# Word -> PDF (interno)
# -------------------------------------------------------------------------

_NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_W = "{%s}" % _NS_W

_DIM_TITOLI = {"title": 28, "subtitle": 15, "heading 1": 16, "heading 2": 13, "heading 3": 12,
               "heading 4": 11, "heading 5": 11, "heading 6": 11}


class _DocxInHtml:
    """Trasforma un documento python-docx in HTML per l'impaginazione di MuPDF."""

    def __init__(self, documento, font_pc):
        self.doc = documento
        self.font_pc = font_pc
        self.immagini = {}       # nome -> byte
        self.contatori = {}      # (numId, ilvl) -> numero corrente
        tema_xml = None
        try:
            for rel in documento.part.rels.values():
                if rel.reltype.endswith("/theme"):
                    tema_xml = rel.target_part.blob
        except Exception:
            pass
        self.tema, font_tema = colori_tema(tema_xml)
        self.font_predefinito = font_tema.get("minor", "Calibri")
        self.font_titoli = font_tema.get("major", self.font_predefinito)
        self.dim_predefinita = 11.0
        try:
            normale = documento.styles["Normal"].font
            if normale.size:
                self.dim_predefinita = normale.size.pt
            if normale.name:
                self.font_predefinito = normale.name
        except Exception:
            pass
        self.formati_elenchi = self._leggi_numerazioni()

    # --- elenchi puntati e numerati
    def _leggi_numerazioni(self):
        formati = {}
        try:
            numerazione = self.doc.part.numbering_part.element
        except Exception:
            return formati
        astratti = {}
        for a in numerazione.findall(_W + "abstractNum"):
            livelli = {}
            for lvl in a.findall(_W + "lvl"):
                fmt = lvl.find(_W + "numFmt")
                testo = lvl.find(_W + "lvlText")
                livelli[int(lvl.get(_W + "ilvl", "0"))] = (
                    fmt.get(_W + "val") if fmt is not None else "decimal",
                    testo.get(_W + "val") if testo is not None else "%1.")
            astratti[a.get(_W + "abstractNumId")] = livelli
        for num in numerazione.findall(_W + "num"):
            rif = num.find(_W + "abstractNumId")
            if rif is not None:
                formati[num.get(_W + "numId")] = astratti.get(rif.get(_W + "val"), {})
        return formati

    def _numerazione(self, paragrafo):
        """(simbolo, livello) se il paragrafo fa parte di un elenco, altrimenti None."""
        pPr = paragrafo._p.pPr
        numPr = pPr.numPr if pPr is not None else None
        if numPr is None:
            # Elenco definito nello stile (es. "List Bullet")
            try:
                stile = paragrafo.style
                while stile is not None and numPr is None:
                    sp = stile.element.pPr
                    numPr = sp.numPr if sp is not None else None
                    stile = stile.base_style
            except Exception:
                numPr = None
        if numPr is None or numPr.numId is None:
            return None
        num_id = str(numPr.numId.val)
        livello = int(numPr.ilvl.val) if numPr.ilvl is not None else 0
        if num_id == "0":
            return None
        fmt, testo = self.formati_elenchi.get(num_id, {}).get(livello, ("bullet", "•"))
        if fmt == "bullet":
            simbolo = _SIMBOLI_PRIVATI.get(testo, testo) if testo else "•"
            if not simbolo.strip() or ord(simbolo[0]) >= 0xF000:
                simbolo = "•"
            return simbolo, livello
        chiave = (num_id, livello)
        self.contatori[chiave] = self.contatori.get(chiave, 0) + 1
        for (n, l) in list(self.contatori):
            if n == num_id and l > livello:
                del self.contatori[(n, l)]
        n = self.contatori[chiave]
        if fmt == "lowerLetter":
            valore = chr(ord("a") + (n - 1) % 26)
        elif fmt == "upperLetter":
            valore = chr(ord("A") + (n - 1) % 26)
        elif fmt in ("lowerRoman", "upperRoman"):
            valore = _romano(n)
            valore = valore.lower() if fmt == "lowerRoman" else valore
        else:
            valore = str(n)
        return re.sub(r"%\d", valore, testo or "%1."), livello

    # --- testo
    def _colore(self, colore_run):
        try:
            if colore_run is None or colore_run.type is None:
                return None
            if colore_run.rgb is not None:
                return str(colore_run.rgb)
            if colore_run.theme_color is not None:
                nome = {"TEXT_1": "dk1", "BACKGROUND_1": "lt1", "TEXT_2": "dk2", "BACKGROUND_2": "lt2",
                        "DARK_1": "dk1", "LIGHT_1": "lt1", "DARK_2": "dk2", "LIGHT_2": "lt2"}.get(
                    colore_run.theme_color.name, colore_run.theme_color.name.lower().replace("_", ""))
                return self.tema.get(nome)
        except Exception:
            return None
        return None

    def _run(self, run, base):
        parti = []
        # Immagini nella riga
        for blip in run._r.iter("{%s}blip" % _NS_A):
            rid = blip.get("{%s}embed" % _NS_R)
            try:
                parte = self.doc.part.related_parts[rid]
            except Exception:
                continue
            nome = f"img{len(self.immagini)}{os.path.splitext(parte.partname)[1] or '.png'}"
            self.immagini[nome] = parte.blob
            estensione = run._r.find(".//{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent")
            dim = ""
            if estensione is not None:
                dim = "width:%.1fpt;height:%.1fpt" % (int(estensione.get("cx")) / EMU_PER_PT,
                                                     int(estensione.get("cy")) / EMU_PER_PT)
            parti.append(f"<img src='{nome}' style='{dim}'/>")
        for br in run._r.findall(_W + "br"):
            if br.get(_W + "type") == "page":
                parti.append("<div style='page-break-before:always'></div>")
        testo = run.text
        if testo:
            f = run.font
            stile = []
            if f.bold or (f.bold is None and base.get("b")):
                stile.append("font-weight:bold")
            if f.italic or (f.italic is None and base.get("i")):
                stile.append("font-style:italic")
            if f.underline:
                stile.append("text-decoration:underline")
            if f.strike:
                stile.append("text-decoration:line-through")
            if f.size:
                stile.append(f"font-size:{f.size.pt:.1f}pt")
            if f.name:
                stile.append(f"font-family:{self.font_pc.famiglia(f.name)}")
            colore = self._colore(f.color)
            if colore:
                stile.append(f"color:#{colore}")
            try:
                if f.highlight_color is not None:
                    stile.append("background-color:#FFFF00")
            except Exception:
                pass
            if f.superscript:
                stile.append("vertical-align:super;font-size:70%")
            elif f.subscript:
                stile.append("vertical-align:sub;font-size:70%")
            contenuto = _esc(testo).replace("\t", "&#160;&#160;&#160;&#160;").replace("\n", "<br/>")
            if testo.startswith(" ") or testo.endswith(" ") or "  " in testo:
                contenuto = contenuto.replace("  ", " &#160;")
            parti.append(f"<span style='{';'.join(stile)}'>{contenuto}</span>" if stile else contenuto)
        return "".join(parti)

    def _stile_paragrafo(self, p):
        nome = (p.style.name if p.style is not None else "").lower()
        base, css = {}, []
        dim = _DIM_TITOLI.get(nome)
        if nome.startswith("heading") or nome in ("title", "subtitle"):
            css.append(f"font-family:{self.font_pc.famiglia(self.font_titoli)}")
            colore = self.tema.get("accent1", "2F5496")
            if nome == "title":
                css.append("border-bottom:1pt solid #%s;padding-bottom:3pt" % colore)
            else:
                css.append(f"color:#{_schiarisci(colore, -0.25)}")
            css.append("margin-top:12pt;margin-bottom:4pt")
            base["b"] = nome.startswith("heading") and nome in ("heading 1", "heading 2", "heading 3")
        # Stile dichiarato nel documento (dimensione, grassetto, colore)
        try:
            stile = p.style
            while stile is not None:
                if stile.font.size and dim is None:
                    dim = stile.font.size.pt
                if stile.font.bold:
                    base["b"] = True
                if stile.font.italic:
                    base["i"] = True
                colore = self._colore(stile.font.color)
                if colore and "colore" not in base:
                    base["colore"] = colore
                stile = stile.base_style
        except Exception:
            pass
        if dim:
            css.append(f"font-size:{dim:.1f}pt")
        pf = p.paragraph_format
        try:
            from docx.enum.text import WD_ALIGN_PARAGRAPH as A
            allineamento = pf.alignment
            if allineamento == A.CENTER:
                css.append("text-align:center")
            elif allineamento == A.RIGHT:
                css.append("text-align:right")
            elif allineamento in (A.JUSTIFY, A.DISTRIBUTE):
                css.append("text-align:justify")
        except Exception:
            pass
        if pf.left_indent:
            css.append(f"margin-left:{pf.left_indent.pt:.1f}pt")
        if pf.first_line_indent:
            css.append(f"text-indent:{pf.first_line_indent.pt:.1f}pt")
        if pf.space_before is not None:
            css.append(f"margin-top:{pf.space_before.pt:.1f}pt")
        if pf.space_after is not None:
            css.append(f"margin-bottom:{pf.space_after.pt:.1f}pt")
        if pf.page_break_before:
            css.append("page-break-before:always")
        return css, base

    def paragrafo(self, p, in_tabella=False):
        css, base = self._stile_paragrafo(p)
        contenuto = "".join(self._run(r, base) for r in p.runs)
        # Collegamenti ipertestuali: il loro testo non è nei run "diretti"
        for h in p._p.findall(_W + "hyperlink"):
            testo = "".join(t.text or "" for t in h.iter(_W + "t"))
            if testo:
                contenuto += f"<span style='color:#0563C1;text-decoration:underline'>{_esc(testo)}</span>"
        numerazione = self._numerazione(p)
        if numerazione:
            simbolo, livello = numerazione
            rientro = 18 * (livello + 1)
            css.append(f"margin-left:{rientro}pt;text-indent:-14pt")
            contenuto = (f"<span style='font-family:sans-serif'>{_esc(simbolo)}</span>&#160;&#160;&#160;"
                         + contenuto)
            if not any(c.startswith("margin-bottom") for c in css):
                css.append("margin-bottom:0")
        if base.get("b"):
            css.append("font-weight:bold")
        if base.get("i"):
            css.append("font-style:italic")
        if base.get("colore"):
            css = [c for c in css if not c.startswith("color:")] + [f"color:#{base['colore']}"]
        if not contenuto:
            contenuto = "&#160;"
        if in_tabella:
            css = [c for c in css if not c.startswith("margin-bottom") and not c.startswith("margin-top")]
            css.append("margin:0")
        return f"<p style='{';'.join(css)}'>{contenuto}</p>"

    def tabella(self, t):
        from docx.table import _Cell
        bordi = "Grid" in (t.style.name if t.style is not None else "") or \
            t._tbl.tblPr is not None and t._tbl.tblPr.find(_W + "tblBorders") is not None
        bordo = "border:0.75pt solid #000000;" if bordi else ""
        parti = ["<table style='border-collapse:collapse;margin:0 0 6pt 0;width:99%'>"]
        for tr_el in t._tbl.tr_lst:
            parti.append("<tr>")
            for tc in tr_el.tc_lst:
                tcPr = tc.tcPr
                vmerge = tcPr.find(_W + "vMerge") if tcPr is not None else None
                if vmerge is not None and vmerge.get(_W + "val") != "restart":
                    continue     # continua la cella unita sopra
                righe = 1
                if vmerge is not None:
                    # conta quante righe sotto proseguono l'unione
                    indice = tr_el.tc_lst.index(tc)
                    for successiva in t._tbl.tr_lst[t._tbl.tr_lst.index(tr_el) + 1:]:
                        celle = successiva.tc_lst
                        if indice < len(celle):
                            vm = celle[indice].tcPr.find(_W + "vMerge") if celle[indice].tcPr is not None else None
                            if vm is not None and vm.get(_W + "val") != "restart":
                                righe += 1
                                continue
                        break
                span = tc.grid_span
                larg = ""
                if tcPr is not None and tcPr.tcW is not None and tcPr.tcW.type == "dxa" and tcPr.tcW.w:
                    w = tcPr.tcW.w
                    larg = "width:%.1fpt;" % max(8.0, (w.pt if hasattr(w, "pt") else int(w) / 20) - 11)
                sfondo = ""
                shd = tcPr.find(_W + "shd") if tcPr is not None else None
                if shd is not None and shd.get(_W + "fill") not in (None, "auto"):
                    sfondo = "background-color:#%s;" % shd.get(_W + "fill")
                cella = _Cell(tc, t)
                contenuto = "".join(self.paragrafo(p, True) for p in cella.paragraphs)
                contenuto += "".join(self.tabella(tt) for tt in cella.tables)
                attr = (f" colspan='{span}'" if span > 1 else "") + (f" rowspan='{righe}'" if righe > 1 else "")
                parti.append(f"<td{attr} style='{bordo}{larg}{sfondo}padding:1pt 5pt;vertical-align:top'>"
                             f"{contenuto}</td>")
            parti.append("</tr>")
        parti.append("</table>")
        return "".join(parti)

    def corpo(self, progress_callback=None, limite=None):
        from docx.table import Table
        from docx.text.paragraph import Paragraph
        parti = []
        elementi = list(self.doc.element.body.iterchildren())[:limite]
        for i, el in enumerate(elementi):
            if i % 50 == 0:
                _avanza(progress_callback, 0.1 + 0.35 * i / max(1, len(elementi)), tr("Lettura del documento..."))
            if el.tag == _W + "p":
                parti.append(self.paragrafo(Paragraph(el, self.doc)))
            elif el.tag == _W + "tbl":
                parti.append(self.tabella(Table(el, self.doc)))
        return "".join(parti)


def _romano(n):
    valori = [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"),
              (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")]
    out = ""
    for v, s in valori:
        while n >= v:
            out += s
            n -= v
    return out


def _prima_pagina_docx(percorso):
    """Prima pagina di un documento Word disegnata dall'app (per l'anteprima)."""
    import docx
    documento = docx.Document(percorso)
    font_pc = FontDelComputer()
    conv = _DocxInHtml(documento, font_pc)
    html = conv.corpo(limite=40)
    css = font_pc.css() + (f"\nbody{{font-family:{font_pc.famiglia(conv.font_predefinito)};"
                           f"font-size:{conv.dim_predefinita:.1f}pt;line-height:1.15;margin:0}}\np{{margin:0 0 8pt 0}}")
    archivio = pymupdf.Archive(font_pc.archivio)
    for nome, dati in conv.immagini.items():
        archivio.add((dati, nome))
    sez = documento.sections[0]
    pagina = pymupdf.Rect(0, 0, sez.page_width.pt, sez.page_height.pt)
    margini = tuple(getattr(sez, m).pt for m in ("left_margin", "top_margin", "right_margin", "bottom_margin"))
    area = pymupdf.Rect(margini[0], margini[1], pagina.width - margini[2], pagina.height - margini[3])
    buf = io.BytesIO()
    scrittore = pymupdf.DocumentWriter(buf)
    dispositivo = scrittore.begin_page(pagina)
    story = pymupdf.Story(html, user_css=css, archive=archivio)
    story.place(area)
    story.draw(dispositivo)
    scrittore.end_page()
    scrittore.close()
    return pymupdf.open("pdf", buf.getvalue())


def _docx_in_pdf(input_path, output_path, progress_callback=None):
    """Word -> PDF senza Office: testo, titoli, elenchi, tabelle e immagini, con il formato
    pagina e i margini del documento."""
    import docx
    _avanza(progress_callback, 0.05, tr("Lettura del documento Word..."))
    try:
        documento = docx.Document(input_path)
    except Exception as e:
        raise PdfSuiteError(tr("Il file Word è protetto da password o danneggiato: "
                               "aprilo, togli la password e riprova.")) from e
    avvisi = []
    font_pc = FontDelComputer()
    conv = _DocxInHtml(documento, font_pc)
    html = conv.corpo(progress_callback)
    famiglia = font_pc.famiglia(conv.font_predefinito)
    css = font_pc.css() + (f"\nbody{{font-family:{famiglia};font-size:{conv.dim_predefinita:.1f}pt;"
                           "line-height:1.15;margin:0}\np{margin:0 0 8pt 0}\nimg{display:inline}")
    archivio = pymupdf.Archive(font_pc.archivio)
    for nome, dati in conv.immagini.items():
        archivio.add((dati, nome))
    pagina, margini = pymupdf.paper_rect("a4"), (72, 72, 72, 72)
    try:
        sez = documento.sections[0]
        if sez.page_width and sez.page_height:
            pagina = pymupdf.Rect(0, 0, sez.page_width.pt, sez.page_height.pt)
        margini = tuple(getattr(sez, m).pt if getattr(sez, m) is not None else 72
                        for m in ("left_margin", "top_margin", "right_margin", "bottom_margin"))
    except Exception:
        pass
    if documento.inline_shapes is not None:
        pass
    if documento.element.body.find(".//{http://schemas.openxmlformats.org/drawingml/2006/chart}chart") is not None:
        avvisi.append(tr("I grafici di Word non vengono riportati (serve Office o LibreOffice)."))
    _avanza(progress_callback, 0.5, tr("Impaginazione..."))
    finale = _scrivi_storia(html, css, archivio, pagina, margini, 1.0, progress_callback, 0.5, 0.95)
    finale.save(output_path, garbage=3, deflate=True)
    finale.close()
    return avvisi


# -------------------------------------------------------------------------
# PowerPoint -> PDF (interno)
# -------------------------------------------------------------------------

_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_NS = {"a": _NS_A, "p": _NS_P, "r": _NS_R}
_A = "{%s}" % _NS_A
_P = "{%s}" % _NS_P
_SCHEMA_SINONIMI = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}


def _x(el, percorso):
    """XPath con i prefissi a:, p:, r: (anche sugli elementi di python-pptx)."""
    from lxml import etree
    return etree._Element.xpath(el, percorso, namespaces=_NS) if el is not None else []


class _DiapositivaInPdf:
    """Disegna le diapositive di un .pptx su pagine PDF con PyMuPDF (forme, immagini, testo, tabelle)."""

    def __init__(self, prs, font_pc):
        self.prs = prs
        self.font_pc = font_pc
        self.avvisi = []
        master = prs.slide_master
        tema_xml = None
        for rel in master.part.rels.values():
            if rel.reltype.endswith("/theme"):
                tema_xml = rel.target_part.blob
        self.tema, self.font_tema = colori_tema(tema_xml)
        self.larghezza = prs.slide_width / EMU_PER_PT
        self.altezza = prs.slide_height / EMU_PER_PT

    # --- colori
    def colore_da(self, el, mappa=None):
        """'RRGGBB' da un elemento che contiene srgbClr/schemeClr/sysClr/prstClr (con lumMod/lumOff/tint/shade)."""
        if el is None:
            return None
        for figlio in el:
            nome = figlio.tag.split("}")[-1]
            base = None
            if nome == "srgbClr":
                base = figlio.get("val")
            elif nome == "schemeClr":
                chiave = figlio.get("val")
                chiave = (mappa or {}).get(chiave, _SCHEMA_SINONIMI.get(chiave, chiave))
                base = self.tema.get(chiave)
            elif nome == "sysClr":
                base = figlio.get("lastClr") or ("FFFFFF" if figlio.get("val") == "window" else "000000")
            elif nome == "prstClr":
                base = {"black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "008000",
                        "blue": "0000FF", "yellow": "FFFF00", "gray": "808080"}.get(figlio.get("val"), "000000")
            elif nome == "scrgbClr":
                try:
                    base = "".join(f"{int(float(figlio.get(c)) / 100000 * 255):02X}" for c in ("r", "g", "b"))
                except Exception:
                    base = None
            if not base:
                continue
            base = base.upper()
            for mod in figlio:
                m = mod.tag.split("}")[-1]
                try:
                    v = int(mod.get("val")) / 100000
                except (TypeError, ValueError):
                    continue
                if m == "lumMod":
                    base = _schiarisci(base, v - 1)
                elif m == "lumOff":
                    base = _schiarisci(base, v)
                elif m == "tint":
                    base = _schiarisci(base, 1 - v)
                elif m == "shade":
                    base = _schiarisci(base, v - 1)
            alfa = _x(figlio, "a:alpha/@val")
            if alfa and int(alfa[0]) < 20000:
                return None      # quasi trasparente: non si disegna
            return base
        return None

    @staticmethod
    def rgb(hex6):
        return tuple(int(hex6[i:i + 2], 16) / 255 for i in (0, 2, 4)) if hex6 else None

    def riempimento(self, spPr, stile_forma=None):
        """Colore di riempimento di una forma (None = nessuno). Le sfumature usano il primo colore."""
        if spPr is None:
            return None
        if _x(spPr, "a:noFill"):
            return None
        solido = _x(spPr, "a:solidFill")
        if solido:
            return self.colore_da(solido[0])
        grad = _x(spPr, "a:gradFill/a:gsLst/a:gs")
        if grad:
            return self.colore_da(grad[0])
        if stile_forma is not None and not _x(spPr, "a:blipFill|a:pattFill|a:grpFill"):
            rif = _x(stile_forma, "a:fillRef")
            if rif and rif[0].get("idx") not in (None, "0"):
                return self.colore_da(rif[0])
        return None

    def linea(self, spPr, stile_forma=None):
        """(colore, spessore_pt) del contorno, o (None, 0)."""
        ln = _x(spPr, "a:ln") if spPr is not None else []
        spessore = 0.75
        if ln:
            ln = ln[0]
            if ln.get("w"):
                spessore = int(ln.get("w")) / EMU_PER_PT
            if _x(ln, "a:noFill"):
                return None, 0
            solido = _x(ln, "a:solidFill")
            if solido:
                return self.colore_da(solido[0]), spessore
        if stile_forma is not None:
            rif = _x(stile_forma, "a:lnRef")
            if rif and rif[0].get("idx") not in (None, "0"):
                return self.colore_da(rif[0]), spessore
        return None, 0

    # --- sfondo
    def sfondo(self, slide, pagina):
        for fonte in (slide, slide.slide_layout, slide.slide_layout.slide_master):
            bg = _x(fonte._element, "p:cSld/p:bg")
            if not bg:
                continue
            bg = bg[0]
            blip = _x(bg, ".//a:blip/@r:embed")
            if blip:
                try:
                    dati = fonte.part.related_part(blip[0]).blob
                    pagina.insert_image(pagina.rect, stream=dati, keep_proportion=False)
                    return
                except Exception:
                    pass
            pr = _x(bg, "p:bgPr")
            colore = None
            if pr:
                colore = self.riempimento(pr[0])
            else:
                rif = _x(bg, "p:bgRef")
                if rif:
                    colore = self.colore_da(rif[0])
            if colore:
                pagina.draw_rect(pagina.rect, color=None, fill=self.rgb(colore), width=0)
            return

    # --- testo
    def _livelli_ereditati(self, forma, fonte_slide):
        """Elementi lstStyle/txStyles da cui la forma eredita lo stile del testo, dal più vicino."""
        catena = []
        tipo_ph, idx_ph = None, None
        ph = _x(forma._element, "p:nvSpPr/p:nvPr/p:ph")
        if ph:
            tipo_ph = ph[0].get("type", "body")
            idx_ph = ph[0].get("idx")
        catena += _x(forma._element, "p:txBody/a:lstStyle")
        if ph and fonte_slide is not None:
            layout = fonte_slide.slide_layout
            for contenitore in (layout, layout.slide_master):
                for sp in _x(contenitore._element, "p:cSld/p:spTree/p:sp"):
                    p2 = _x(sp, "p:nvSpPr/p:nvPr/p:ph")
                    if not p2:
                        continue
                    t2, i2 = p2[0].get("type", "body"), p2[0].get("idx")
                    if (idx_ph is not None and i2 == idx_ph and contenitore is layout) or t2 == tipo_ph or \
                            (tipo_ph in ("ctrTitle",) and t2 == "title") or (tipo_ph in ("subTitle", "obj") and t2 == "body"):
                        catena += _x(sp, "p:txBody/a:lstStyle")
                        catena.append(("bodyPr", _x(sp, "p:txBody/a:bodyPr")))
                        break
        master = (fonte_slide.slide_layout.slide_master if fonte_slide is not None else self.prs.slide_master)
        if tipo_ph in ("title", "ctrTitle"):
            catena += _x(master._element, "p:txStyles/p:titleStyle")
        elif ph:
            catena += _x(master._element, "p:txStyles/p:bodyStyle")
        else:
            catena += _x(master._element, "p:txStyles/p:otherStyle")
        return catena, tipo_ph

    def _testo_html(self, forma, txBody, fonte_slide, scala_font=1.0):
        """HTML dei paragrafi di una casella di testo e (ancoraggio, margini)."""
        catena, tipo_ph = self._livelli_ereditati(forma, fonte_slide) if forma is not None else ([], None)
        stili = [c for c in catena if not isinstance(c, tuple)]
        body_ereditati = [c[1][0] for c in catena if isinstance(c, tuple) and c[1]]
        bodyPr = _x(txBody, "a:bodyPr")
        bodyPr = bodyPr[0] if bodyPr else None
        corpo_ph = tipo_ph not in (None, "title", "ctrTitle", "sldNum", "dt", "ftr")

        def attributo_body(nome, predefinito):
            for b in ([bodyPr] if bodyPr is not None else []) + body_ereditati:
                if b.get(nome) is not None:
                    return b.get(nome)
            return predefinito

        fattore = scala_font
        autofit = _x(bodyPr, "a:normAutofit/@fontScale") if bodyPr is not None else []
        if autofit:
            fattore *= int(autofit[0]) / 100000
        ancoraggio = attributo_body("anchor", "t")
        margini = tuple(int(attributo_body(n, d)) / EMU_PER_PT for n, d in
                        (("lIns", 91440), ("tIns", 45720), ("rIns", 91440), ("bIns", 45720)))
        a_capo = attributo_body("wrap", "square") != "none"

        def dal_livello(livello, percorso):
            for st in stili:
                v = _x(st, f"a:lvl{livello + 1}pPr/{percorso}")
                if v:
                    return v[0]
            return None

        parti = []
        for p in _x(txBody, "a:p"):
            pPr = _x(p, "a:pPr")
            pPr = pPr[0] if pPr else None
            livello = int(pPr.get("lvl", "0")) if pPr is not None else 0
            algn = (pPr.get("algn") if pPr is not None else None) or dal_livello(livello, "@algn") or "l"
            sz_base = dal_livello(livello, "a:defRPr/@sz")
            b_base = dal_livello(livello, "a:defRPr/@b")
            colore_base = dal_livello(livello, "a:defRPr/a:solidFill")
            font_base = dal_livello(livello, "a:defRPr/a:latin/@typeface")
            # Punto elenco
            elenco = ""
            if pPr is not None and _x(pPr, "a:buNone"):
                elenco = None
            elif pPr is not None and _x(pPr, "a:buChar/@char"):
                elenco = _x(pPr, "a:buChar/@char")[0]
            elif pPr is not None and _x(pPr, "a:buAutoNum"):
                elenco = "#"
            else:
                car = None
                for st in stili:
                    lv = _x(st, f"a:lvl{livello + 1}pPr")
                    if lv:
                        if _x(lv[0], "a:buNone"):
                            car = None
                            break
                        c = _x(lv[0], "a:buChar/@char")
                        if c:
                            car = c[0]
                            break
                elenco = car if corpo_ph or car else None
            corse = []
            dim_max = 0
            for r in p:
                tag = r.tag.split("}")[-1]
                if tag == "br":
                    corse.append("<br/>")
                    continue
                if tag not in ("r", "fld"):
                    continue
                testo = "".join(t.text or "" for t in _x(r, "a:t"))
                if tag == "fld" and _x(r, "@type") and "slidenum" in r.get("type", ""):
                    testo = str(getattr(self, "_numero", 1))
                if not testo:
                    continue
                rPr = _x(r, "a:rPr")
                rPr = rPr[0] if rPr else None
                sz = (rPr.get("sz") if rPr is not None else None) or sz_base or "1800"
                dim = int(sz) / 100 * fattore
                dim_max = max(dim_max, dim)
                css = [f"font-size:{dim:.1f}pt"]
                b = (rPr.get("b") if rPr is not None else None) or b_base
                if b in ("1", "true"):
                    css.append("font-weight:bold")
                if rPr is not None and rPr.get("i") in ("1", "true"):
                    css.append("font-style:italic")
                if rPr is not None and rPr.get("u") not in (None, "none"):
                    css.append("text-decoration:underline")
                colore = None
                if rPr is not None and _x(rPr, "a:solidFill"):
                    colore = self.colore_da(_x(rPr, "a:solidFill")[0])
                elif colore_base is not None:
                    colore = self.colore_da(colore_base)
                else:
                    colore = self.tema.get("dk1", "000000")
                if colore:
                    css.append(f"color:#{colore}")
                font = (_x(rPr, "a:latin/@typeface") or [None])[0] if rPr is not None else None
                font = font or font_base or "+mn-lt"
                if font.startswith("+mj"):
                    font = self.font_tema.get("major", "Calibri")
                elif font.startswith("+mn"):
                    font = self.font_tema.get("minor", "Calibri")
                css.append(f"font-family:{self.font_pc.famiglia(font)}")
                contenuto = _esc(testo).replace("  ", " &#160;")
                corse.append(f"<span style='{';'.join(css)}'>{contenuto}</span>")
            if not corse:
                sz = (_x(p, "a:endParaRPr/@sz") or [sz_base or "1800"])[0]
                dim = int(sz) / 100 * fattore
                parti.append(f"<p style='font-size:{dim:.1f}pt;margin:0'>&#160;</p>")
                continue
            css_p = ["margin:0", "text-align:" + {"ctr": "center", "r": "right", "just": "justify"}.get(algn, "left")]
            rientro = livello * 27
            simbolo = ""
            marL = (pPr.get("marL") if pPr is not None else None) or dal_livello(livello, "@marL")
            ind = (pPr.get("indent") if pPr is not None else None) or dal_livello(livello, "@indent")
            if elenco:
                if elenco == "#":
                    self._contatore = getattr(self, "_contatore", 0) + 1
                    simbolo = f"{self._contatore}."
                else:
                    simbolo = _SIMBOLI_PRIVATI.get(elenco, elenco)
                    if ord(simbolo[0]) >= 0xF000:
                        simbolo = "•"
            margine = int(marL) / EMU_PER_PT if marL is not None else livello * 27 + (20 if elenco else 0)
            sporgenza = abs(int(ind) / EMU_PER_PT) if (ind is not None and int(ind) < 0) else (18 if elenco else 0)
            spazio = dal_livello(livello, "a:spcBef/a:spcPts/@val")
            if spazio and parti:
                css_p.append(f"margin-top:{int(spazio) / 100 * fattore:.1f}pt")
            elif corpo_ph and parti:
                css_p.append(f"margin-top:{dim_max * 0.2:.1f}pt")
            if elenco:
                # Punto elenco con rientro sporgente: tabella a due colonne (il testo a capo resta allineato)
                d = dim_max or 18
                sinistra = max(0.0, margine - sporgenza)
                css_tab = [c for c in css_p if c.startswith("margin-top")] + [f"margin-left:{sinistra:.1f}pt"]
                parti.append(
                    f"<table style='border-collapse:collapse;{';'.join(css_tab)}'><tr>"
                    f"<td style='width:{sporgenza:.1f}pt;padding:0;vertical-align:top;font-family:sans-serif;"
                    f"font-size:{d:.1f}pt'>{_esc(simbolo)}</td>"
                    f"<td style='padding:0;vertical-align:top'><p style='margin:0;{css_p[1]}'>{''.join(corse)}</p>"
                    f"</td></tr></table>")
                continue
            if margine:
                css_p.append(f"margin-left:{margine:.1f}pt")
            parti.append(f"<p style='{';'.join(css_p)}'>{''.join(corse)}</p>")
        css_corpo = "line-height:1.2"
        if not a_capo:
            css_corpo += ";white-space:nowrap"
        return f"<div style='{css_corpo}'>{''.join(parti)}</div>", ancoraggio, margini

    def scrivi_testo(self, pagina, rect, html, ancoraggio):
        """Scrive l'HTML nel riquadro con l'allineamento verticale della casella."""
        css = self.font_pc.css()
        archivio = self.font_pc.archivio
        if rect.width < 2 or rect.height < 2:
            return
        if ancoraggio in ("ctr", "b"):
            prova = pymupdf.open()
            alt_prova = max(rect.height, 10) * 4
            pp = prova.new_page(width=rect.width + 10, height=alt_prova)
            spazio, scala = pp.insert_htmlbox(pymupdf.Rect(0, 0, rect.width, alt_prova), html, css=css,
                                               archive=archivio, scale_low=1)
            prova.close()
            if spazio >= 0:
                usato = alt_prova - spazio
                libero = rect.height - usato
                if libero > 0:
                    sposta = libero / 2 if ancoraggio == "ctr" else libero
                    rect = pymupdf.Rect(rect.x0, rect.y0 + sposta, rect.x1, rect.y1 + 0.5)
        # Il testo che non entra viene rimpicciolito (come "Adatta testo alla forma")
        pagina.insert_htmlbox(rect, html, css=css, archive=archivio, scale_low=0.4)

    # --- forme
    def disegna_forme(self, pagina, forme, fonte_slide, trasformazione=(0, 0, 1, 1), dal_layout=False):
        for forma in forme:
            try:
                self.disegna_forma(pagina, forma, fonte_slide, trasformazione, dal_layout)
            except OperazioneAnnullata:
                raise
            except Exception:
                logger.warning("Forma non disegnata nella diapositiva", exc_info=True)

    def _rect(self, forma, trasformazione):
        ox, oy, sx, sy = trasformazione
        if forma.left is None or forma.width is None:
            return None
        x0 = ox + forma.left / EMU_PER_PT * sx
        y0 = oy + forma.top / EMU_PER_PT * sy
        return pymupdf.Rect(x0, y0, x0 + forma.width / EMU_PER_PT * sx, y0 + forma.height / EMU_PER_PT * sy)

    def disegna_forma(self, pagina, forma, fonte_slide, trasformazione, dal_layout):
        el = forma._element
        tag = el.tag.split("}")[-1]
        if dal_layout and _x(el, "p:nvSpPr/p:nvPr/p:ph|p:nvPicPr/p:nvPr/p:ph"):
            return    # i segnaposto del layout/master non si stampano
        if tag == "grpSp":
            xfrm = _x(el, "p:grpSpPr/a:xfrm")
            if not xfrm:
                return
            off, ext = _x(xfrm[0], "a:off"), _x(xfrm[0], "a:ext")
            choff, chext = _x(xfrm[0], "a:chOff"), _x(xfrm[0], "a:chExt")
            if not (off and ext and choff and chext):
                return
            ox, oy, sx, sy = trasformazione
            cx, cy = int(chext[0].get("cx")) or 1, int(chext[0].get("cy")) or 1
            gsx = int(ext[0].get("cx")) / cx
            gsy = int(ext[0].get("cy")) / cy
            nx = ox + (int(off[0].get("x")) - int(choff[0].get("x")) * gsx) / EMU_PER_PT * sx
            ny = oy + (int(off[0].get("y")) - int(choff[0].get("y")) * gsy) / EMU_PER_PT * sy
            self.disegna_forme(pagina, forma.shapes, fonte_slide, (nx, ny, sx * gsx, sy * gsy), dal_layout)
            return
        rect = self._rect(forma, trasformazione)
        if rect is None or rect.is_empty and tag not in ("cxnSp", "sp"):
            return
        if tag == "pic":
            self._immagine(pagina, forma, rect)
            return
        if tag == "graphicFrame":
            if getattr(forma, "has_table", False) and forma.has_table:
                self._tabella(pagina, forma, rect, fonte_slide)
            elif getattr(forma, "has_chart", False) and forma.has_chart:
                self._grafico_segnaposto(pagina, forma, rect)
            else:
                fallback = _x(el, ".//a:blip/@r:embed")
                if fallback:
                    try:
                        pagina.insert_image(rect, stream=forma.part.related_part(fallback[0]).blob)
                    except Exception:
                        pass
            return
        spPr = _x(el, "p:spPr")
        spPr = spPr[0] if spPr else None
        stile_forma = _x(el, "p:style")
        stile_forma = stile_forma[0] if stile_forma else None
        geometria = (_x(spPr, "a:prstGeom/@prst") or ["rect"])[0] if spPr is not None else "rect"
        riemp = self.riempimento(spPr, stile_forma)
        col_linea, spessore = self.linea(spPr, stile_forma)
        # Immagine usata come riempimento della forma
        blip = _x(spPr, "a:blipFill/a:blip/@r:embed") if spPr is not None else []
        if blip:
            try:
                pagina.insert_image(rect, stream=forma.part.related_part(blip[0]).blob, keep_proportion=False)
            except Exception:
                pass
        self._geometria(pagina, geometria, rect, riemp, col_linea, spessore, el, tag)
        txBody = _x(el, "p:txBody")
        if txBody and "".join(_x(txBody[0], ".//a:t/text()")).strip():
            html, ancoraggio, margini = self._testo_html(forma, txBody[0], fonte_slide,
                                                         scala_font=trasformazione[3])
            interno = pymupdf.Rect(rect.x0 + margini[0], rect.y0 + margini[1],
                                   rect.x1 - margini[2], rect.y1 - margini[3])
            if interno.width < 4:
                interno.x1 = interno.x0 + 4
            self.scrivi_testo(pagina, interno, html, ancoraggio)

    def _geometria(self, pagina, geometria, rect, riemp, col_linea, spessore, el, tag):
        if not riemp and not col_linea:
            return
        fill = self.rgb(riemp) if riemp else None
        color = self.rgb(col_linea) if col_linea else None
        larghezza = spessore if color else 0
        r = rect
        if tag == "cxnSp" or geometria in ("line", "straightConnector1", "bentConnector3", "curvedConnector3"):
            if color:
                capovolto_h = bool(_x(el, "p:spPr/a:xfrm/@flipH") and _x(el, "p:spPr/a:xfrm/@flipH")[0] in ("1", "true"))
                capovolto_v = bool(_x(el, "p:spPr/a:xfrm/@flipV") and _x(el, "p:spPr/a:xfrm/@flipV")[0] in ("1", "true"))
                p1 = pymupdf.Point(r.x1 if capovolto_h else r.x0, r.y1 if capovolto_v else r.y0)
                p2 = pymupdf.Point(r.x0 if capovolto_h else r.x1, r.y0 if capovolto_v else r.y1)
                pagina.draw_line(p1, p2, color=color, width=spessore)
            return
        if geometria == "ellipse":
            pagina.draw_oval(r, color=color, fill=fill, width=larghezza)
        elif geometria in ("roundRect", "snip1Rect", "round1Rect", "round2SameRect"):
            pagina.draw_rect(r, color=color, fill=fill, width=larghezza, radius=min(0.16, 0.16 * min(r.width, r.height) / max(1, min(r.width, r.height))))
        elif geometria in ("triangle", "rtTriangle"):
            punti = ([r.bl, pymupdf.Point((r.x0 + r.x1) / 2, r.y0), r.br] if geometria == "triangle"
                     else [r.tl, r.bl, r.br])
            pagina.draw_polyline(punti + [punti[0]], color=color, fill=fill, width=larghezza, closePath=True)
        elif geometria == "diamond":
            c = pymupdf.Point((r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2)
            punti = [pymupdf.Point(c.x, r.y0), pymupdf.Point(r.x1, c.y), pymupdf.Point(c.x, r.y1), pymupdf.Point(r.x0, c.y)]
            pagina.draw_polyline(punti + [punti[0]], color=color, fill=fill, width=larghezza, closePath=True)
        elif geometria in ("homePlate", "chevron", "rightArrow"):
            punta = min(r.height / 2, r.width / 2)
            if geometria == "rightArrow":
                y1, y2 = r.y0 + r.height * 0.25, r.y1 - r.height * 0.25
                punti = [pymupdf.Point(r.x0, y1), pymupdf.Point(r.x1 - punta, y1), pymupdf.Point(r.x1 - punta, r.y0),
                         pymupdf.Point(r.x1, (r.y0 + r.y1) / 2), pymupdf.Point(r.x1 - punta, r.y1),
                         pymupdf.Point(r.x1 - punta, y2), pymupdf.Point(r.x0, y2)]
            else:
                punti = [r.tl, pymupdf.Point(r.x1 - punta, r.y0), pymupdf.Point(r.x1, (r.y0 + r.y1) / 2),
                         pymupdf.Point(r.x1 - punta, r.y1), r.bl]
                if geometria == "chevron":
                    punti.append(pymupdf.Point(r.x0 + punta, (r.y0 + r.y1) / 2))
            pagina.draw_polyline(punti + [punti[0]], color=color, fill=fill, width=larghezza, closePath=True)
        else:
            pagina.draw_rect(r, color=color, fill=fill, width=larghezza)

    def _immagine(self, pagina, forma, rect):
        try:
            dati = forma.image.blob
        except Exception:
            blip = _x(forma._element, ".//a:blip/@r:embed")
            if not blip:
                return
            dati = forma.part.related_part(blip[0]).blob
        ritaglio = [getattr(forma, n, 0) or 0 for n in ("crop_left", "crop_top", "crop_right", "crop_bottom")]
        try:
            from PIL import Image
            img = Image.open(io.BytesIO(dati))
            if any(ritaglio):
                w, h = img.size
                img = img.crop((int(w * ritaglio[0]), int(h * ritaglio[1]),
                                int(w * (1 - ritaglio[2])), int(h * (1 - ritaglio[3]))))
            if img.mode not in ("RGB", "RGBA", "L"):
                img = img.convert("RGBA")
            buf = io.BytesIO()
            img.save(buf, "PNG" if img.mode == "RGBA" else "JPEG", quality=90)
            dati = buf.getvalue()
        except Exception:
            pass     # formati che PIL non apre (es. EMF): si prova direttamente
        rotazione = int(round((forma.rotation or 0) / 90)) * 90 % 360 if hasattr(forma, "rotation") else 0
        try:
            pagina.insert_image(rect, stream=dati, keep_proportion=False, rotate=(360 - rotazione) % 360)
        except Exception:
            logger.info("Immagine non supportata in una diapositiva")

    def _tabella(self, pagina, forma, rect, fonte_slide):
        tab = forma.table
        larghezze = [c.width / EMU_PER_PT for c in tab.columns]
        altezze = [r.height / EMU_PER_PT for r in tab.rows]
        sx = rect.width / max(1, sum(larghezze))
        larghezze = [w * sx for w in larghezze]
        # Stile predefinito delle tabelle di PowerPoint: intestazione colore accento, righe a bande
        accento = self.tema.get("accent1", "4472C4")
        tblPr = _x(forma._element, ".//a:tblPr")
        prima_riga = bool(tblPr and tblPr[0].get("firstRow") in ("1", "true"))
        bande = bool(tblPr and tblPr[0].get("bandRow") in ("1", "true"))
        con_stile = bool(_x(forma._element, ".//a:tblPr/a:tableStyleId"))
        y = rect.y0
        for ri, riga in enumerate(tab.rows):
            x = rect.x0
            alt_riga = altezze[ri]
            for ci, cella in enumerate(riga.cells):
                w = larghezze[ci]
                if cella.is_spanned:
                    x += w
                    continue
                cw = sum(larghezze[ci:ci + cella.span_width]) if cella.is_merge_origin else w
                ch = sum(altezze[ri:ri + cella.span_height]) if cella.is_merge_origin else alt_riga
                r = pymupdf.Rect(x, y, x + cw, y + ch)
                tcPr = _x(cella._tc, "a:tcPr")
                fill = self.riempimento(tcPr[0]) if tcPr else None
                intestazione = con_stile and prima_riga and ri == 0
                if fill is None and con_stile:
                    if intestazione:
                        fill = accento
                    elif bande:
                        fill = _schiarisci(accento, 0.8 if ri % 2 else 0.9)
                pagina.draw_rect(r, color=(1, 1, 1) if con_stile else (0, 0, 0),
                                 fill=self.rgb(fill) if fill else None, width=0.75)
                html, ancoraggio, _ = self._testo_html(None, cella._tc.txBody, fonte_slide)
                if intestazione:
                    html = html.replace("color:#%s" % self.tema.get("dk1", "000000"), "color:#FFFFFF;font-weight:bold")
                self.scrivi_testo(pagina, r + (7.2, 3.6, -7.2, -3.6), html,
                                  {"ctr": "ctr", "b": "b"}.get(tcPr[0].get("anchor") if tcPr else None, "t"))
                x += w
            y += alt_riga

    def _grafico_segnaposto(self, pagina, forma, rect):
        """I grafici non si possono ridisegnare: si mostra un riquadro con il titolo."""
        pagina.draw_rect(rect, color=(0.75, 0.75, 0.75), fill=(0.97, 0.97, 0.97), width=0.75, dashes="[3] 0")
        titolo = tr("Grafico")
        try:
            if forma.chart.has_title and forma.chart.chart_title.has_text_frame:
                titolo = forma.chart.chart_title.text_frame.text or titolo
        except Exception:
            pass
        pagina.insert_htmlbox(rect + (6, 6, -6, -6), f"<p style='text-align:center;color:#777;font-size:12pt'>"
                                                     f"{_esc(titolo)}</p>")
        msg = tr("I grafici di PowerPoint non vengono ridisegnati: per un risultato identico serve Office o LibreOffice.")
        if msg not in self.avvisi:
            self.avvisi.append(msg)

    def disegna(self, slide, numero):
        self._numero = numero
        self._contatore = 0
        doc = pymupdf.open()
        pagina = doc.new_page(width=self.larghezza, height=self.altezza)
        self.sfondo(slide, pagina)
        layout = slide.slide_layout
        mostra_master = _x(layout._element, "@showMasterSp") != ["0"] and _x(slide._element, "@showMasterSp") != ["0"]
        if mostra_master:
            self.disegna_forme(pagina, layout.slide_master.shapes, slide, dal_layout=True)
        if _x(slide._element, "@showMasterSp") != ["0"]:
            self.disegna_forme(pagina, layout.shapes, slide, dal_layout=True)
        self.disegna_forme(pagina, slide.shapes, slide)
        return doc


def _pptx_in_pdf(input_path, output_path, progress_callback=None):
    """PowerPoint -> PDF senza Office: una pagina per diapositiva."""
    from pptx import Presentation
    _avanza(progress_callback, 0.05, tr("Lettura della presentazione..."))
    try:
        prs = Presentation(input_path)
    except Exception as e:
        raise PdfSuiteError(tr("Il file PowerPoint è protetto da password o danneggiato: "
                               "aprilo, togli la password e riprova.")) from e
    pittore = _DiapositivaInPdf(prs, FontDelComputer())
    finale = pymupdf.open()
    diapositive = [s for s in prs.slides if s._element.get("show") not in ("0", "false")]
    if not diapositive:
        raise PdfSuiteError(tr("La presentazione non contiene diapositive."))
    for i, slide in enumerate(diapositive):
        _avanza(progress_callback, 0.1 + 0.85 * i / len(diapositive),
                tr("Diapositiva {n} di {tot}...", n=i + 1, tot=len(diapositive)))
        pagina = pittore.disegna(slide, i + 1)
        finale.insert_pdf(pagina)
        pagina.close()
    finale.save(output_path, garbage=3, deflate=True)
    finale.close()
    return pittore.avvisi


def miniatura_documento(percorso, max_size=(160, 220)):
    """Anteprima di un documento Office: per le presentazioni la prima diapositiva disegnata
    dall'app, per gli altri l'anteprima salvata da Office dentro il file (se c'è); altrimenti None."""
    import zipfile
    from PIL import Image
    if os.path.splitext(percorso)[1].lower() in (".pptx", ".pptm", ".ppsx"):
        try:
            from pptx import Presentation
            prs = Presentation(percorso)
            if len(prs.slides):
                pittore = _DiapositivaInPdf(prs, FontDelComputer())
                doc = pittore.disegna(prs.slides[0], 1)
                pagina = doc[0]
                zoom = min(max_size[0] / pagina.rect.width, max_size[1] / pagina.rect.height) * 2
                pix = pagina.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom))
                doc.close()
                img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                img.thumbnail(max_size, Image.Resampling.LANCZOS)
                return img
        except Exception:
            logger.info("Anteprima della presentazione non riuscita", exc_info=True)
    estensione = os.path.splitext(percorso)[1].lower()
    if estensione in (".docx", ".docm", ".xlsx", ".xlsm", ".csv"):
        try:
            doc = _prima_pagina_docx(percorso) if estensione.startswith(".doc") else _prima_pagina_xlsx(percorso)
            pagina = doc[0]
            zoom = min(max_size[0] / pagina.rect.width, max_size[1] / pagina.rect.height) * 2
            pix = pagina.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom))
            doc.close()
            img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            img.thumbnail(max_size, Image.Resampling.LANCZOS)
            return img
        except Exception:
            logger.info("Anteprima del documento non riuscita", exc_info=True)
    if estensione == ".csv":
        return None
    try:
        with zipfile.ZipFile(percorso) as z:
            nomi = [n for n in z.namelist() if n.lower().startswith("docprops/thumbnail")]
            if not nomi:
                return None
            img = Image.open(io.BytesIO(z.read(nomi[0])))
            img.load()
    except Exception:
        return None
    if img.mode not in ("RGB", "RGBA"):
        img = img.convert("RGB")
    img.thumbnail(max_size)
    return img
