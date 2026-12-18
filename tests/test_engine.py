"""
Test automatici del motore (pdf_engine.py).
Si lanciano dalla cartella del progetto con:  python -m pytest tests
Creano da soli i file di prova in una cartella temporanea.
"""
import io
import os
import sys

import pymupdf
import pytest
from PIL import Image

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import pdf_engine as pe  # noqa: E402


# ---------- file di prova ----------

def _pdf_testo(path, pagine=3):
    doc = pymupdf.open()
    for i in range(pagine):
        p = doc.new_page()
        p.insert_text((72, 72), f"Pagina {i + 1} testo di prova", fontsize=14)
    doc.save(path)
    doc.close()
    return path


def _pdf_con_foto(path):
    """PDF con testo e una foto grande (rumore = difficile da comprimere senza perdite)."""
    import random
    random.seed(1)
    img = Image.effect_noise((2400, 1800), 60).convert("RGB")
    buf = io.BytesIO()
    img.save(buf, "PNG")
    doc = pymupdf.open()
    p = doc.new_page()
    p.insert_text((72, 60), "Testo che deve restare selezionabile", fontsize=12)
    p.insert_image(pymupdf.Rect(72, 80, 400, 330), stream=buf.getvalue())
    doc.save(path)
    doc.close()
    return path


def _testo(path):
    with pymupdf.open(path) as d:
        return "".join(p.get_text() for p in d)


# ---------- Comprimi ----------

def test_compressione_riduce_e_mantiene_il_testo(tmp_path):
    src = _pdf_con_foto(str(tmp_path / "foto.pdf"))
    for livello in ("recommended", "extreme"):
        out = str(tmp_path / f"out_{livello}.pdf")
        info = pe.compress_pdf(src, out, level=livello)
        assert os.path.getsize(out) < os.path.getsize(src)
        assert info["dopo"] < info["prima"]
        assert "Testo che deve restare selezionabile" in _testo(out)


def test_compressione_non_ingrandisce_mai(tmp_path):
    src = _pdf_testo(str(tmp_path / "testo.pdf"))
    for livello in ("recommended", "extreme", "low"):
        out = str(tmp_path / f"t_{livello}.pdf")
        pe.compress_pdf(src, out, level=livello)
        assert os.path.getsize(out) <= os.path.getsize(src)
        assert "Pagina 2" in _testo(out)


# ---------- Immagini in PDF ----------

def test_immagini_exif_a4_trasparenza_margini(tmp_path):
    # Foto "del telefono": salvata in orizzontale con EXIF che dice di ruotarla di 90°
    foto = Image.new("RGB", (400, 200), (200, 30, 30))
    exif = Image.Exif()
    exif[0x0112] = 6  # Orientation = ruota di 90° in senso orario
    jpg = str(tmp_path / "telefono.jpg")
    foto.save(jpg, exif=exif)

    png = str(tmp_path / "trasparente.png")
    Image.new("RGBA", (300, 300), (0, 0, 0, 0)).save(png)

    out = str(tmp_path / "img.pdf")
    pe.images_to_pdf([jpg, png], out, orientation="auto", margin=10, page_size="A4")
    with pymupdf.open(out) as d:
        assert len(d) == 2
        # La foto raddrizzata è verticale -> pagina A4 verticale
        assert d[0].rect.width < d[0].rect.height
        assert abs(d[0].rect.width - 595.28) < 1
        # Immagine dentro i margini (10 mm = 28.35 pt)
        r = d[0].get_image_rects(d[0].get_images()[0][0])[0]
        assert r.x0 >= 28 and r.y0 >= 28
        # PNG trasparente -> sfondo bianco, non nero
        pix = d[1].get_pixmap(dpi=30)
        assert pix.pixel(pix.width // 2, pix.height // 2)[:3] == (255, 255, 255)


def test_immagini_orientamento_forzato_e_adatta(tmp_path):
    png = str(tmp_path / "a.png")
    Image.new("RGB", (100, 300), "blue").save(png)
    out = str(tmp_path / "o.pdf")
    pe.images_to_pdf([png], out, orientation="landscape", page_size="A4")
    with pymupdf.open(out) as d:
        assert d[0].rect.width > d[0].rect.height
    out2 = str(tmp_path / "f.pdf")
    pe.images_to_pdf([png], out2, page_size="adatta")
    with pymupdf.open(out2) as d:
        assert abs(d[0].rect.width - 75) < 1 and abs(d[0].rect.height - 225) < 1


# ---------- Dividi / pagine ----------

def test_parse_page_ranges():
    assert pe.parse_page_ranges("1, 3, 5-7", 10) == [1, 3, 5, 6, 7]
    assert pe.parse_page_ranges("2-2;4", 5) == [2, 4]
    for sbagliato in ("", "0", "12", "5-3", "a", "1-x"):
        with pytest.raises(pe.PdfSuiteError):
            pe.parse_page_ranges(sbagliato, 10)


def test_dividi(tmp_path):
    src = _pdf_testo(str(tmp_path / "s.pdf"), pagine=5)
    out = str(tmp_path / "r.pdf")
    pe.split_pdf(src, "range", (2, 4), out)
    with pymupdf.open(out) as d:
        assert len(d) == 3 and "Pagina 2" in d[0].get_text()
    pe.split_pdf(src, "custom", "1, 5", out)
    with pymupdf.open(out) as d:
        assert len(d) == 2 and "Pagina 5" in d[1].get_text()
    cartella = str(tmp_path / "tutte")
    pe.split_pdf(src, "all", None, cartella)
    assert len(os.listdir(cartella)) == 5
    for dati in ((0, 2), (3, 9), (4, 2), ("a", 2)):
        with pytest.raises(pe.PdfSuiteError):
            pe.split_pdf(src, "range", dati, out)


# ---------- Unisci / Ruota ----------

def test_unisci_rispetta_l_ordine(tmp_path):
    a = _pdf_testo(str(tmp_path / "a.pdf"), 1)
    doc = pymupdf.open()
    doc.new_page().insert_text((72, 72), "SECONDO FILE")
    b = str(tmp_path / "b.pdf")
    doc.save(b)
    out = str(tmp_path / "u.pdf")
    pe.merge_pdfs([b, a], out)
    with pymupdf.open(out) as d:
        assert len(d) == 2 and "SECONDO FILE" in d[0].get_text()


def test_ruota_solo_pagine_scelte(tmp_path):
    src = _pdf_testo(str(tmp_path / "r.pdf"), 4)
    out = str(tmp_path / "ro.pdf")
    pe.rotate_pdf(src, out, angle=90, pages="2-3")
    with pymupdf.open(out) as d:
        assert [p.rotation for p in d] == [0, 90, 90, 0]
    pe.rotate_pdf(src, out, angle=180)
    with pymupdf.open(out) as d:
        assert all(p.rotation == 180 for p in d)


# ---------- Password ----------

def test_pdf_protetto(tmp_path):
    src = _pdf_testo(str(tmp_path / "chiaro.pdf"), 2)
    prot = str(tmp_path / "protetto.pdf")
    with pymupdf.open(src) as d:
        d.save(prot, encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="segreta", owner_pw="segreta")
    assert pe.pdf_needs_password(prot)
    assert not pe.pdf_needs_password(src)
    with pytest.raises(pe.PdfSuiteError):
        pe.merge_pdfs([prot, src], str(tmp_path / "x.pdf"))
    with pytest.raises(pe.PdfSuiteError):
        pe.decrypt_pdf_to_temp(prot, "sbagliata")
    sbloccato = pe.decrypt_pdf_to_temp(prot, "segreta")
    assert os.path.basename(sbloccato) == "protetto.pdf"
    assert not pe.pdf_needs_password(sbloccato)
    assert "Pagina 1" in _testo(sbloccato)


# ---------- Annulla ----------

def test_annulla_interrompe(tmp_path):
    src = _pdf_testo(str(tmp_path / "a.pdf"), 5)

    def cb(v, msg):
        if v > 0.3:
            raise pe.OperazioneAnnullata()

    with pytest.raises(pe.OperazioneAnnullata):
        pe.split_pdf(src, "all", None, str(tmp_path / "tutte"), progress_callback=cb)


# ---------- PDF -> Word (alta fedeltà) ----------

def test_word_alta_fedelta(tmp_path):
    src = _pdf_testo(str(tmp_path / "w.pdf"), 2)
    out = str(tmp_path / "w.docx")
    pe.convert_pdf_to_word_high_fidelity(src, out)
    import docx
    d = docx.Document(out)
    assert len(d.sections) == 2
    assert not os.path.exists(os.path.join(str(tmp_path), "_temp_pdf_bg"))


# ---------- Modifica PDF ----------

def test_modifica_pdf(tmp_path):
    src = _pdf_testo(str(tmp_path / "m.pdf"), 2)
    logo = str(tmp_path / "logo.png")
    Image.new("RGB", (60, 30), (0, 120, 255)).save(logo)
    elementi = [
        {"tipo": "testo", "page": 0, "x": 100, "y": 200, "w": 200, "h": 40, "testo": "Ciao è così\nseconda riga",
         "font": "Helvetica", "size": 14, "colore": "#E5322D", "grassetto": True},
        {"tipo": "immagine", "page": 0, "x": 300, "y": 300, "w": 120, "h": 60, "percorso": logo},
        {"tipo": "rettangolo", "page": 1, "x": 50, "y": 50, "w": 100, "h": 50, "colore": "#000000", "spessore": 2},
        {"tipo": "ellisse", "page": 1, "x": 200, "y": 50, "w": 100, "h": 50, "colore": "#00AA00", "riempimento": "#CCFFCC"},
        {"tipo": "freccia", "page": 1, "punti": [(50, 200), (250, 260)], "colore": "#0000FF", "spessore": 3},
        {"tipo": "disegno", "page": 1, "punti": [(50, 300), (60, 310), (80, 305)], "colore": "#000000", "spessore": 2},
        {"tipo": "evidenzia", "page": 1, "punti": [(50, 400), (300, 400)], "colore": "#FFFF00", "spessore": 14},
        {"tipo": "cancella", "page": 0, "x": 60, "y": 55, "w": 200, "h": 25},
    ]
    out = str(tmp_path / "mod.pdf")
    pe.apply_edits(src, out, elementi)
    with pymupdf.open(out) as d:
        t0 = d[0].get_text()
        assert "Ciao è così" in t0 and "seconda riga" in t0
        assert "Pagina 1" in t0  # il testo originale resta (coperto dal riquadro bianco ma non cancellato)
        assert len(d[0].get_images()) == 1
        assert len(d[1].get_drawings()) >= 5
        # il riquadro "cancella" è bianco sopra il titolo
        pix = d[0].get_pixmap(clip=pymupdf.Rect(70, 60, 150, 75))
        assert pix.pixel(10, 5)[:3] == (255, 255, 255)
    assert "Pagina 2" in _testo(out)


def test_modifica_pagina_ruotata(tmp_path):
    src = str(tmp_path / "rot.pdf")
    doc = pymupdf.open()
    p = doc.new_page(width=595, height=842)
    p.set_rotation(90)
    doc.save(src)
    doc.close()
    out = str(tmp_path / "rot_mod.pdf")
    # Pagina vista in orizzontale (842 x 595): testo in alto a sinistra
    pe.apply_edits(src, out, [{"tipo": "testo", "page": 0, "x": 40, "y": 40, "w": 300, "h": 30,
                               "testo": "In alto a sinistra", "size": 16, "colore": "#000000"}])
    with pymupdf.open(out) as d:
        page = d[0]
        words = page.get_text("words")
        assert words, "testo non inserito"
        # get_text usa le coordinate non ruotate: le riportiamo alla pagina come si vede
        r = pymupdf.Rect(words[0][:4]) * page.rotation_matrix
        assert r.x0 < 200 and r.y0 < 120, r


def test_word_alta_fedelta_pagina_ruotata(tmp_path):
    src = str(tmp_path / "r.pdf")
    doc = pymupdf.open()
    p = doc.new_page(width=595, height=842)
    p.insert_text((72, 100), "Testo ruotato", fontsize=14)
    p.set_rotation(90)
    doc.save(src)
    doc.close()
    out = str(tmp_path / "r.docx")
    pe.convert_pdf_to_word_high_fidelity(src, out)
    import docx
    sec = docx.Document(out).sections[0]
    assert sec.page_width > sec.page_height  # la pagina Word è orizzontale come quella vista


def test_modifica_sovrascrive_lo_stesso_file(tmp_path):
    src = _pdf_testo(str(tmp_path / "same.pdf"), 1)
    pe.apply_edits(src, src, [{"tipo": "testo", "page": 0, "x": 50, "y": 300, "w": 100, "h": 20,
                               "testo": "Aggiunto", "size": 12}])
    assert "Aggiunto" in _testo(src) and "Pagina 1" in _testo(src)
    assert [f for f in os.listdir(tmp_path) if f.endswith(".pdf")] == ["same.pdf"]


def test_testo_stile_e_opacita(tmp_path):
    src = _pdf_testo(str(tmp_path / "s.pdf"), 1)
    out = str(tmp_path / "s2.pdf")
    pe.apply_edits(src, out, [{"tipo": "testo", "page": 0, "x": 100, "y": 300, "testo": "Corsivo sottolineato",
                               "font": "Times", "size": 20, "corsivo": True, "sottolineato": True,
                               "allinea": "centro", "sfondo": "#FFFF00", "opacita": 0.5, "colore": "#2563EB"}])
    with pymupdf.open(out) as d:
        spans = [s for b in d[0].get_text("dict")["blocks"] for l in b["lines"] for s in l["spans"]
                 if "Corsivo" in s["text"]]
        assert spans and "Italic" in spans[0]["font"]
        # la linea di base è dove l'editor la mostra: y + 0.891 * size
        assert abs(spans[0]["origin"][1] - (300 + 0.891 * 20)) < 0.5
        assert len(d[0].get_drawings()) >= 2  # sfondo + sottolineatura


def test_sostituisci_testo_esistente(tmp_path):
    src = str(tmp_path / "orig.pdf")
    doc = pymupdf.open()
    p = doc.new_page()
    p.insert_text((72, 100), "Totale: 100 euro", fontname="helv", fontsize=12)
    p.insert_text((72, 140), "Riga da non toccare", fontname="helv", fontsize=12)
    p.draw_rect(pymupdf.Rect(60, 80, 300, 160), color=(1, 0, 0))
    doc.save(src)
    doc.close()

    righe = pe.righe_di_testo(src, 0)
    riga = next(r for r in righe if r["testo"].startswith("Totale"))
    assert riga["font"] == "Arial" and riga["esatto"] and abs(riga["size"] - 12) < 0.2

    out = str(tmp_path / "nuovo.pdf")
    pe.apply_edits(src, out, [{"tipo": "sostituisci", "page": 0, "orig_bbox": riga["bbox"],
                               "x": riga["bbox"][0], "y": riga["origine_y"] - 0.905 * riga["size"],
                               "testo": "Totale: 250 euro", "font": riga["font"], "size": riga["size"],
                               "colore": riga["colore"]}])
    with pymupdf.open(out) as d:
        t = d[0].get_text()
        assert "250 euro" in t and "100 euro" not in t and "Riga da non toccare" in t
        assert len(d[0].get_drawings()) == 1  # il riquadro rosso resta
        nuovo = next(s for b in d[0].get_text("dict")["blocks"] for l in b["lines"] for s in l["spans"]
                     if "250" in s["text"])
        assert abs(nuovo["origin"][1] - 100) < 0.6  # stessa linea di base dell'originale


def test_font_base_per():
    assert pe.font_base_per("ArialMT") == ("Helvetica", True)
    assert pe.font_base_per("TimesNewRomanPS-BoldMT") == ("Times", True)
    assert pe.font_base_per("CourierNewPSMT") == ("Courier", True)
    assert pe.font_base_per("Calibri")[1] is False


def test_nomi_font_del_pdf():
    assert pe.famiglia_da_nome_pdf("ABCDEF+Calibri-Bold") == "calibri"
    assert pe.famiglia_da_nome_pdf("TimesNewRomanPS-BoldMT") == "timesnewroman"
    assert pe.famiglia_da_nome_pdf("Calibri-Light") == "calibrilight"
    assert pe.famiglia_da_nome_pdf("ArialMT") == "arial"


def test_testo_a_capo_nel_riquadro():
    el = {"tipo": "testo", "testo": "uno due tre quattro cinque sei", "font": "Arial", "size": 12,
          "w": 60, "a_capo": True}
    righe = pe.righe_testo(el)
    assert len(righe) > 1 and " ".join(righe) == el["testo"]
    assert all(pe.larghezza_testo(el, r) <= 60.01 for r in righe)
    larg, alt = pe.ingombro_testo(el)
    assert larg == 60 and alt > 12 * len(righe)


def test_sostituisci_con_font_installato_e_righe_vicine(tmp_path):
    """Riga in un font non base (come Calibri dei PDF di Word) con interlinea stretta:
    si cambia solo quella riga, con lo stesso font se è installato."""
    indice = pe.indice_font()
    voce = indice.get("carlito") or indice.get("liberationsans") or indice.get("dejavusans")
    if not voce or (False, False) not in voce["file"]:
        pytest.skip("nessun font TrueType adatto installato")
    src = str(tmp_path / "word.pdf")
    doc = pymupdf.open()
    p = doc.new_page()
    p.insert_font(fontname="F0", fontfile=voce["file"][(False, False)])
    righe_orig = ["Prima riga che resta", "Corrispondenza ordinaria", "Ultima riga che resta"]
    for i, t in enumerate(righe_orig):
        p.insert_text((72, 100 + i * 13.4), t, fontname="F0", fontsize=11)
    doc.subset_fonts()
    doc.save(src)
    doc.close()

    righe = pe.righe_di_testo(src, 0)
    riga = next(r for r in righe if r["testo"].startswith("Corrispondenza"))
    assert riga["esatto"] and riga["font"] == voce["nome"]
    el = {"tipo": "sostituisci", "page": 0, "orig_bbox": riga["bbox"], "orig_base": riga["origine_y"],
          "orig_size": riga["size"], "x": riga["bbox"][0], "y": riga["origine_y"] - riga["ascent"] * riga["size"],
          "ascent": riga["ascent"], "interlinea": riga["interlinea"], "testo": "Pacchi e raccomandate",
          "font": riga["font"], "size": riga["size"], "colore": riga["colore"]}
    out = str(tmp_path / "out.pdf")
    pe.apply_edits(src, out, [el])
    with pymupdf.open(out) as d:
        t = d[0].get_text()
        assert "Prima riga che resta" in t and "Ultima riga che resta" in t
        assert "Pacchi e raccomandate" in t and "ordinaria" not in t
        span = next(s for b in d[0].get_text("dict")["blocks"] for l in b["lines"] for s in l["spans"]
                    if "Pacchi" in s["text"])
        assert pe.famiglia_da_nome_pdf(span["font"]) == pe._chiave_font(voce["nome"])
        assert abs(span["origin"][1] - riga["origine_y"]) < 0.6


# ---------- Organizza PDF ----------

def _testo_pagine(path):
    doc = pymupdf.open(path)
    try:
        return [p.get_text().strip() for p in doc]
    finally:
        doc.close()


def test_organizza_riordina_elimina_e_unisce(tmp_path):
    a = _pdf_testo(str(tmp_path / "a.pdf"), pagine=3)
    b = str(tmp_path / "b.pdf")
    doc = pymupdf.open()
    for i in range(2):
        doc.new_page(width=842, height=595).insert_text((72, 72), f"B{i + 1}", fontsize=14)
    doc.save(b)
    doc.close()
    out = str(tmp_path / "out.pdf")
    pagine = [{"file": a, "pagina": 2}, {"file": b, "pagina": 1}, {"file": a, "pagina": 0}]  # pagina 2 di A eliminata
    pe.organize_pdf(pagine, out)
    assert _testo_pagine(out) == ["Pagina 3 testo di prova", "B2", "Pagina 1 testo di prova"]


def test_organizza_rotazione_si_somma(tmp_path):
    a = _pdf_testo(str(tmp_path / "a.pdf"), pagine=2)
    doc = pymupdf.open(a)
    doc[0].set_rotation(90)
    doc.saveIncr()
    doc.close()
    out = str(tmp_path / "out.pdf")
    pe.organize_pdf([{"file": a, "pagina": 0, "rotazione": 90}, {"file": a, "pagina": 1, "rotazione": 270}], out)
    doc = pymupdf.open(out)
    assert [p.rotation for p in doc] == [180, 270]
    doc.close()


def test_organizza_pagina_bianca_prende_misure_precedenti(tmp_path):
    b = str(tmp_path / "b.pdf")
    doc = pymupdf.open()
    doc.new_page(width=842, height=595).insert_text((72, 72), "orizzontale")
    doc.save(b)
    doc.close()
    out = str(tmp_path / "out.pdf")
    pe.organize_pdf([{"bianca": True}, {"file": b, "pagina": 0}, {"bianca": True}], out)
    doc = pymupdf.open(out)
    misure = [(round(p.rect.width), round(p.rect.height)) for p in doc]
    doc.close()
    assert misure == [(595, 842), (842, 595), (842, 595)]
    assert _testo_pagine(out)[0] == "" and _testo_pagine(out)[2] == ""


def test_organizza_errori(tmp_path):
    a = _pdf_testo(str(tmp_path / "a.pdf"), pagine=1)
    with pytest.raises(pe.PdfSuiteError):
        pe.organize_pdf([], str(tmp_path / "x.pdf"))
    with pytest.raises(pe.PdfSuiteError):
        pe.organize_pdf([{"bianca": True}], str(tmp_path / "x.pdf"))
    with pytest.raises(pe.PdfSuiteError):
        pe.organize_pdf([{"file": a, "pagina": 5}], str(tmp_path / "x.pdf"))


def test_miniature_pagine(tmp_path):
    a = _pdf_testo(str(tmp_path / "a.pdf"), pagine=3)
    mini = pe.miniature_pagine(a, max_size=(100, 130))
    assert len(mini) == 3 and all(m.width <= 100 and m.height <= 130 for m in mini)
    assert len(pe.dimensioni_pagine(a)) == 3


# ---------- OCR PDF (v5.5) ----------

TESTO_OCR = ("Fattura numero 2026 Spett.le Rossi Mario Via Garibaldi Palermo "
             "Descrizione consulenza tecnica per il mese di novembre Importo totale euro")

richiede_ita = pytest.mark.skipif(
    not os.path.exists(os.path.join(pe.TESSDATA_DIR, "ita.traineddata")),
    reason="manca tessdata/ita.traineddata")


def _immagine_scansione(angolo=0.0, gira90=False):
    src = pymupdf.open()
    p = src.new_page()
    p.insert_textbox(pymupdf.Rect(60, 80, 540, 400), TESTO_OCR, fontsize=14, fontname="helv")
    pix = p.get_pixmap(dpi=200)
    img = Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")
    if angolo:
        img = img.rotate(angolo, fillcolor=(255, 255, 255))
    if gira90:
        img = img.rotate(90, expand=True)
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=85)
    return buf.getvalue(), img.size


def _pdf_scansione(path, angolo=0.0, gira90=False):
    dati, (w, h) = _immagine_scansione(angolo, gira90)
    doc = pymupdf.open()
    larg, alt = (842, 595) if gira90 else (595, 842)
    p = doc.new_page(width=larg, height=alt)
    p.insert_image(p.rect, stream=dati)
    doc.save(path)
    doc.close()
    return path


@richiede_ita
def test_ocr_rende_ricercabile_e_lascia_identico(tmp_path):
    src = _pdf_scansione(str(tmp_path / "scan.pdf"))
    out = str(tmp_path / "out.pdf")
    esito = pe.ocr_pdf(src, out, ["ita"], rotazione_auto=False, raddrizza=False)
    assert esito["riconosciute"] == 1 and esito["parole"] > 10
    with pymupdf.open(src) as a, pymupdf.open(out) as b:
        assert b[0].search_for("Garibaldi")
        assert "consulenza" in b[0].get_text()
        # aspetto identico: il testo aggiunto è invisibile
        pa = a[0].get_pixmap(dpi=50).samples
        pb = b[0].get_pixmap(dpi=50).samples
        assert pa == pb
    assert os.path.getsize(out) < os.path.getsize(src) * 1.2


@richiede_ita
def test_ocr_salta_pagine_con_testo(tmp_path):
    src = _pdf_testo(str(tmp_path / "t.pdf"), pagine=2)
    out = str(tmp_path / "o.pdf")
    esito = pe.ocr_pdf(src, out, ["ita"])
    assert esito["gia_testo"] == 2 and esito["riconosciute"] == 0
    with pymupdf.open(out) as d:
        assert d[0].get_text().count("Pagina 1") == 1   # testo non duplicato


@richiede_ita
def test_ocr_rotazione_automatica(tmp_path):
    src = _pdf_scansione(str(tmp_path / "g.pdf"), gira90=True)
    out = str(tmp_path / "o.pdf")
    esito = pe.ocr_pdf(src, out, ["ita"], raddrizza=False)
    assert esito["ruotate"] == 1
    with pymupdf.open(out) as d:
        assert d[0].rect.width < d[0].rect.height       # ora è verticale
        assert d[0].search_for("Garibaldi")


@richiede_ita
def test_ocr_pagina_gia_ruotata_dallo_scanner(tmp_path):
    src = _pdf_scansione(str(tmp_path / "r.pdf"), gira90=True)
    with pymupdf.open(src) as d:
        d[0].set_rotation(90)
        d.save(str(tmp_path / "r2.pdf"))
    out = str(tmp_path / "o.pdf")
    esito = pe.ocr_pdf(str(tmp_path / "r2.pdf"), out, ["ita"], raddrizza=False)
    assert esito["ruotate"] == 0
    with pymupdf.open(out) as d:
        assert d[0].rotation == 0 and d[0].search_for("Garibaldi")


def test_rileva_inclinazione(tmp_path):
    with pymupdf.open(_pdf_scansione(str(tmp_path / "s.pdf"), angolo=-2.5)) as d:
        assert abs(pe.rileva_inclinazione(d[0]) - 2.5) <= 0.3
    with pymupdf.open(_pdf_scansione(str(tmp_path / "d.pdf"))) as d:
        assert pe.rileva_inclinazione(d[0]) == 0.0


@richiede_ita
def test_ocr_bianco_e_nero_e_raddrizza(tmp_path):
    src = _pdf_scansione(str(tmp_path / "s.pdf"), angolo=-2.5)
    out = str(tmp_path / "bn.pdf")
    esito = pe.ocr_pdf(src, out, ["ita"], colore="bn")
    assert esito["raddrizzate"] == 1
    with pymupdf.open(out) as d:
        assert d[0].search_for("Garibaldi")
        img = d[0].get_images(full=True)
        assert len(img) == 1
        assert d.extract_image(img[0][0])["colorspace"] == 1   # immagine in scala di grigi / 1 bit
    assert os.path.getsize(out) < os.path.getsize(src)


def test_prepara_lingue_copia_e_scarica(tmp_path, monkeypatch):
    app_dir, utente = tmp_path / "app", tmp_path / "utente"
    app_dir.mkdir()
    (app_dir / "ita.traineddata").write_bytes(b"x" * 2000)
    monkeypatch.setattr(pe, "TESSDATA_DIR", str(app_dir))
    monkeypatch.setattr(pe, "_cartella_lingue_utente", lambda: str(utente))
    assert pe.prepara_lingue_ocr(["ita"]) == str(app_dir)

    scaricate = []
    def finto_download(url, dest):
        scaricate.append(url)
        with open(dest, "wb") as f:
            f.write(b"y" * 2000)
    monkeypatch.setattr(pe.urllib.request, "urlretrieve", finto_download)
    cartella = pe.prepara_lingue_ocr(["ita", "deu"])
    assert cartella == str(utente)
    assert (utente / "ita.traineddata").exists() and (utente / "deu.traineddata").exists()
    assert scaricate == [pe.URL_TESSDATA_FAST.format("deu")]
    assert {"ita", "deu"} <= pe.lingue_ocr_installate()


def test_prepara_lingue_errori(tmp_path, monkeypatch):
    monkeypatch.setattr(pe, "TESSDATA_DIR", str(tmp_path))
    monkeypatch.setattr(pe, "_cartella_lingue_utente", lambda: str(tmp_path / "u"))
    with pytest.raises(pe.PdfSuiteError):
        pe.prepara_lingue_ocr([])
    with pytest.raises(pe.PdfSuiteError):
        pe.prepara_lingue_ocr(["../x"])
    def rete_assente(url, dest):
        raise OSError("offline")
    monkeypatch.setattr(pe.urllib.request, "urlretrieve", rete_assente)
    with pytest.raises(pe.PdfSuiteError, match="scaricare"):
        pe.prepara_lingue_ocr(["fra"])
    assert not os.path.exists(tmp_path / "u" / "fra.traineddata.part")


# ---------- Sblocca PDF e Proteggi PDF (v6.2) ----------

def _pdf_bloccato(path, user_pw="", stampa=False, copia=False, metodo=pymupdf.PDF_ENCRYPT_AES_256):
    """PDF cifrato con limiti: stampa/copia = True se permesse."""
    _pdf_testo(path.replace(".pdf", "_base.pdf"), pagine=2)
    doc = pymupdf.open(path.replace(".pdf", "_base.pdf"))
    perm = pymupdf.PDF_PERM_ACCESSIBILITY
    if stampa:
        perm |= pymupdf.PDF_PERM_PRINT | pymupdf.PDF_PERM_PRINT_HQ
    if copia:
        perm |= pymupdf.PDF_PERM_COPY
    doc.save(path, encryption=metodo, owner_pw="proprietario-segreto", user_pw=user_pw, permissions=perm)
    doc.close()
    return path


def test_info_protezione_file_normale(tmp_path):
    p = _pdf_testo(str(tmp_path / "a.pdf"))
    assert pe.info_protezione(p) == {"password_apertura": False, "cifrato": False, "blocchi": []}


def test_info_protezione_solo_limiti(tmp_path):
    p = _pdf_bloccato(str(tmp_path / "b.pdf"))
    info = pe.info_protezione(p)
    assert not info["password_apertura"] and info["cifrato"]
    assert info["blocchi"] == ["stampa", "copia", "modifica"]
    p2 = _pdf_bloccato(str(tmp_path / "b2.pdf"), stampa=True)
    assert pe.info_protezione(p2)["blocchi"] == ["copia", "modifica"]


def test_info_protezione_password_apertura(tmp_path):
    p = _pdf_bloccato(str(tmp_path / "c.pdf"), user_pw="1234")
    senza = pe.info_protezione(p)
    assert senza["password_apertura"] and senza["blocchi"] == []
    con = pe.info_protezione(p, "1234")
    assert con["password_apertura"] and con["blocchi"] == ["stampa", "copia", "modifica"]


@pytest.mark.parametrize("metodo", [pymupdf.PDF_ENCRYPT_AES_256, pymupdf.PDF_ENCRYPT_AES_128,
                                    pymupdf.PDF_ENCRYPT_RC4_128])
def test_sblocca_limiti_senza_password(tmp_path, metodo):
    p = _pdf_bloccato(str(tmp_path / "d.pdf"), metodo=metodo)
    out = str(tmp_path / "d_sbloccato.pdf")
    esito = pe.unlock_pdf(p, out)
    assert esito["blocchi"] == ["stampa", "copia", "modifica"]
    assert pe.info_protezione(out) == {"password_apertura": False, "cifrato": False, "blocchi": []}
    with pymupdf.open(out) as doc:
        assert len(doc) == 2 and "Pagina 2 testo di prova" in doc[1].get_text()


def test_sblocca_password_apertura(tmp_path):
    p = _pdf_bloccato(str(tmp_path / "e.pdf"), user_pw="segreta")
    out = str(tmp_path / "e_sbloccato.pdf")
    with pytest.raises(pe.PdfSuiteError):
        pe.unlock_pdf(p, out)                       # serve la password: niente tentativi
    with pytest.raises(pe.PdfSuiteError):
        pe.unlock_pdf(p, out, password="sbagliata")
    esito = pe.unlock_pdf(p, out, password="segreta")
    assert esito["password_apertura"]
    assert not pe.pdf_needs_password(out)
    assert pe.info_protezione(out)["cifrato"] is False


def test_sblocca_copia_temporanea_dell_app(tmp_path):
    """Come fa l'app: prima la copia sbloccata con la password, poi Sblocca."""
    p = _pdf_bloccato(str(tmp_path / "f.pdf"), user_pw="abc")
    temp = pe.decrypt_pdf_to_temp(p, "abc")
    out = str(tmp_path / "f_sbloccato.pdf")
    pe.unlock_pdf(temp, out)
    assert pe.info_protezione(out) == {"password_apertura": False, "cifrato": False, "blocchi": []}


def test_proteggi_password(tmp_path):
    p = _pdf_testo(str(tmp_path / "g.pdf"))
    out = str(tmp_path / "g_protetto.pdf")
    pe.protect_pdf(p, out, "Ciao123!")
    with pymupdf.open(out) as doc:
        assert doc.needs_pass
        assert not doc.authenticate("sbagliata")
        assert doc.authenticate("Ciao123!")
        assert "Pagina 1 testo di prova" in doc[0].get_text()
    info = pe.info_protezione(out, "Ciao123!")
    assert info["password_apertura"] and info["blocchi"] == []


def test_proteggi_con_limiti_e_sblocca(tmp_path):
    p = _pdf_testo(str(tmp_path / "h.pdf"))
    out = str(tmp_path / "h_protetto.pdf")
    pe.protect_pdf(p, out, "pw", blocca_stampa=True, blocca_copia=True)
    assert pe.info_protezione(out, "pw")["blocchi"] == ["stampa", "copia"]
    pe.protect_pdf(p, out, "pw", blocca_copia=True)
    assert pe.info_protezione(out, "pw")["blocchi"] == ["copia"]
    # e Sblocca PDF lo riporta come prima
    libero = str(tmp_path / "h_libero.pdf")
    pe.unlock_pdf(out, libero, password="pw")
    assert pe.info_protezione(libero) == {"password_apertura": False, "cifrato": False, "blocchi": []}


def test_proteggi_letto_da_un_altro_programma(tmp_path):
    """Il file protetto deve funzionare anche fuori dall'app (controllo con pypdf)."""
    pypdf = pytest.importorskip("pypdf")
    pytest.importorskip("cryptography")
    p = _pdf_testo(str(tmp_path / "i.pdf"))
    out = str(tmp_path / "i_protetto.pdf")
    pe.protect_pdf(p, out, "pw", blocca_stampa=True)
    r = pypdf.PdfReader(out)
    assert r.is_encrypted
    assert r.decrypt("pw") != 0
    assert "Pagina 1" in r.pages[0].extract_text()
    assert not r.user_access_permissions & pypdf.constants.UserAccessPermissions.PRINT
    assert r.user_access_permissions & pypdf.constants.UserAccessPermissions.EXTRACT


def test_proteggi_senza_password(tmp_path):
    p = _pdf_testo(str(tmp_path / "l.pdf"))
    with pytest.raises(pe.PdfSuiteError):
        pe.protect_pdf(p, str(tmp_path / "l_out.pdf"), "")


# ---------- v6.2.2: correzioni del check completo ----------

def _font_vero_disponibile():
    indice = pe.indice_font()
    return any(k in indice for k in pe._FONT_VERI_BASE["Helvetica"])


@pytest.mark.parametrize("scritta", ["Totale € 12,50", "Ελληνικά", "Привет"])
def test_modifica_euro_e_lettere_straniere(tmp_path, scritta):
    """Con Arial il simbolo € e le lettere non latine devono restare nel PDF salvato."""
    if not _font_vero_disponibile():
        pytest.skip("nessun font Arial (o equivalente) installato")
    src = _pdf_testo(str(tmp_path / "e.pdf"), pagine=1)
    out = str(tmp_path / "e_out.pdf")
    pe.apply_edits(src, out, [{"tipo": "testo", "page": 0, "x": 72, "y": 200, "testo": scritta,
                               "font": "Arial", "size": 16}])
    assert scritta in _testo(out)


def test_modifica_testo_normale_resta_con_font_base(tmp_path):
    """Il testo con soli caratteri Latin-1 continua a usare i font base (file piccolo)."""
    risorsa, file_font, _ = pe.risolvi_font({"font": "Arial", "testo": "àèìòù normale"})
    assert file_font is None and risorsa == "helv"


def test_parole_plausibili():
    for buona in ("Questo", "documento", "PAGINA", "perché"):
        assert pe._parola_plausibile(buona)
    for cattiva in ("aUoISUEIS", "E|jap", "auei|ezi", "xzkt", "ab"):
        assert not pe._parola_plausibile(cattiva)


@pytest.mark.parametrize("funzione", ["ruota", "ocr", "proteggi", "sblocca", "unisci", "organizza",
                                      "comprimi", "dividi"])
def test_salvare_sopra_il_file_di_partenza(tmp_path, funzione):
    """Si può scegliere come destinazione lo stesso file di partenza."""
    p = _pdf_testo(str(tmp_path / "stesso.pdf"), pagine=2)
    chiamate = {
        "ruota": lambda: pe.rotate_pdf(p, p, 90),
        "ocr": lambda: pe.ocr_pdf(p, p),
        "proteggi": lambda: pe.protect_pdf(p, p, "pw"),
        "sblocca": lambda: pe.unlock_pdf(p, p),
        "unisci": lambda: pe.merge_pdfs([p, p], p),
        "organizza": lambda: pe.organize_pdf([{"file": p, "pagina": 1}], p),
        "comprimi": lambda: pe.compress_pdf(p, p),
        "dividi": lambda: pe.split_pdf(p, "range", ("2", "2"), p),
    }
    chiamate[funzione]()
    with pymupdf.open(p) as d:
        if funzione == "proteggi":
            assert d.needs_pass and d.authenticate("pw")
        assert len(d) >= 1
    assert [f for f in os.listdir(tmp_path) if f.startswith(".~pdfsuite_")] == []


def test_errore_non_rovina_il_file_che_esisteva(tmp_path):
    """Se l'operazione fallisce a metà, il file di destinazione che c'era resta intatto."""
    p = _pdf_testo(str(tmp_path / "a.pdf"), pagine=3)
    dest = _pdf_testo(str(tmp_path / "esistente.pdf"), pagine=1)
    prima = open(dest, "rb").read()

    def annulla(valore, messaggio):
        if valore > 0:
            raise pe.OperazioneAnnullata()

    with pytest.raises(pe.OperazioneAnnullata):
        pe.rotate_pdf(p, dest, 90, progress_callback=annulla)
    assert open(dest, "rb").read() == prima
    assert [f for f in os.listdir(tmp_path) if f.startswith(".~pdfsuite_")] == []


def test_word_standard_si_annulla_e_avanza(tmp_path):
    p = _pdf_testo(str(tmp_path / "w.pdf"), pagine=4)
    valori = []
    pe.convert_pdf_to_word(p, str(tmp_path / "w.docx"), mode="standard",
                           progress_callback=lambda v, m: valori.append(v))
    assert len(valori) >= 5 and os.path.getsize(str(tmp_path / "w.docx")) > 0

    def annulla(valore, messaggio):
        if valore > 0.2:
            raise pe.OperazioneAnnullata()
    with pytest.raises(pe.OperazioneAnnullata):
        pe.convert_pdf_to_word(p, str(tmp_path / "w2.docx"), mode="standard", progress_callback=annulla)
    assert not os.path.exists(str(tmp_path / "w2.docx"))


def test_pdf_rovinato(tmp_path):
    rotto = tmp_path / "rotto.pdf"
    rotto.write_bytes(b"%PDF-1.4\nnon e' un pdf")
    assert not pe.pdf_apribile(str(rotto))
    assert pe.pdf_apribile(_pdf_testo(str(tmp_path / "ok.pdf")))
    with pytest.raises(pe.PdfSuiteError):
        pe.convert_pdf_to_word(str(rotto), str(tmp_path / "x.docx"))


def test_anteprima_immagine_raddrizzata_e_su_bianco(tmp_path):
    foto = str(tmp_path / "foto.jpg")
    img = Image.new("RGB", (400, 200), "red")
    exif = img.getexif()
    exif[0x0112] = 6                      # foto del telefono da girare di 90°
    img.save(foto, exif=exif)
    mini = pe.generate_image_thumbnail(foto, max_size=(100, 100))
    assert mini.height > mini.width
    png = str(tmp_path / "t.png")
    Image.new("RGBA", (50, 50), (0, 0, 0, 0)).save(png)
    assert pe.generate_image_thumbnail(png).getpixel((5, 5)) == (255, 255, 255)


def test_pulizia_temporanei_orfani(tmp_path, monkeypatch):
    monkeypatch.setattr(pe.tempfile, "gettempdir", lambda: str(tmp_path))
    morta = tmp_path / "pdfsuite_morta"
    morta.mkdir()
    (morta / ".pid").write_text("999999")
    viva = tmp_path / "pdfsuite_viva"
    viva.mkdir()
    (viva / ".pid").write_text(str(os.getpid()))
    monkeypatch.setattr(pe, "_processo_attivo", lambda pid: pid == os.getpid())
    assert pe.pulisci_temporanei_orfani() == 1
    assert not morta.exists() and viva.exists()
