# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
"""Test dei problemi corretti nella v6.7."""
import os
import sys

import pymupdf
import pytest
from PIL import Image, ImageDraw, ImageFont

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pdf_engine  # noqa: E402
from pdf_engine import PdfSuiteError, OperazioneAnnullata  # noqa: E402

RITAGLIO = pymupdf.Rect(50, 80, 500, 700)


def _pagina_dritta_ruotata(doc, rot, ritaglio=False, testo="Testo che si legge dritto"):
    """Una pagina con /Rotate il cui testo, visto sullo schermo, è orizzontale."""
    p = doc.new_page(width=600, height=800)
    if ritaglio:
        p.set_cropbox(RITAGLIO)
    p.set_rotation(rot)
    m = pymupdf.Matrix(p.derotation_matrix)
    p.set_rotation(0)
    p.insert_text(pymupdf.Point(60, 100) * m, testo, fontsize=14, rotate=rot)
    p.set_rotation(rot)
    return p


def _riquadro(page, colore):
    pix = page.get_pixmap()
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    r, g, b = colore
    maschera = Image.new("L", img.size)
    maschera.putdata([255 if abs(p[0] - r) + abs(p[1] - g) + abs(p[2] - b) < 30 else 0 for p in img.get_flattened_data()])
    return maschera.getbbox()


# ------------------------------------------------------------------ pagine ruotate e ritagliate
@pytest.mark.parametrize("rot", [0, 90, 180, 270])
@pytest.mark.parametrize("ritaglio", [False, True])
def test_raddrizza_pagina(rot, ritaglio):
    doc = pymupdf.open()
    p = _pagina_dritta_ruotata(doc, rot, ritaglio)
    prima, misura = p.get_pixmap().samples, (p.rect.width, p.rect.height)
    pdf_engine._raddrizza_pagina(p)
    assert p.rotation == 0 and (p.rect.width, p.rect.height) == misura and p.get_pixmap().samples == prima
    riga = p.get_text("dict")["blocks"][0]["lines"][0]
    assert riga["dir"] == pytest.approx((1, 0)) and riga["bbox"][0] == pytest.approx(60, abs=2)


@pytest.mark.parametrize("rot", [0, 90, 180, 270])
@pytest.mark.parametrize("ritaglio", [False, True])
def test_modifiche_nel_posto_giusto(tmp_path, rot, ritaglio):
    sorgente, uscita, foto = (str(tmp_path / n) for n in ("a.pdf", "b.pdf", "f.png"))
    doc = pymupdf.open()
    _pagina_dritta_ruotata(doc, rot, ritaglio)
    doc.save(sorgente)
    img = Image.new("RGB", (40, 20), (0, 0, 255))
    img.paste((0, 200, 0), (0, 0, 10, 20))          # verde a sinistra: si vede se è girata
    img.save(foto)
    pdf_engine.apply_edits(sorgente, uscita, [
        {"tipo": "rettangolo", "page": 0, "x": 100, "y": 150, "w": 80, "h": 40, "colore": "#FF0000",
         "riempimento": "#FF0000", "spessore": 0},
        {"tipo": "immagine", "page": 0, "x": 200, "y": 200, "w": 80, "h": 40, "percorso": foto},
        {"tipo": "testo", "page": 0, "x": 100, "y": 300, "testo": "Aggiunto", "size": 14}])
    with pymupdf.open(uscita) as d:
        p = d[0]
        assert p.rotation == rot
        assert _riquadro(p, (255, 0, 0)) == pytest.approx((100, 150, 180, 190), abs=2)
        assert _riquadro(p, (0, 0, 255)) == pytest.approx((220, 200, 280, 240), abs=2)
        assert _riquadro(p, (0, 200, 0)) == pytest.approx((200, 200, 220, 240), abs=2)
        r = p.search_for("Aggiunto")[0] * p.rotation_matrix
        r.normalize()
        assert (r.x0, r.y0) == pytest.approx((100, 300), abs=3) and r.width > r.height


def test_testo_sostituito_su_pagina_ruotata_e_ritagliata(tmp_path):
    sorgente, uscita = str(tmp_path / "a.pdf"), str(tmp_path / "b.pdf")
    doc = pymupdf.open()
    _pagina_dritta_ruotata(doc, 90, True)
    doc.save(sorgente)
    riga = pdf_engine.righe_di_testo(sorgente, 0)[0]
    x0, y0, x1, y1 = riga["bbox"]
    assert (x0, riga["origine_y"]) == pytest.approx((60, 100), abs=1)
    pdf_engine.apply_edits(sorgente, uscita, [{"tipo": "sostituisci", "page": 0, "x": x0, "y": y0, "size": 14,
                                               "testo": "Nuovo", "orig_bbox": riga["bbox"],
                                               "orig_base": riga["origine_y"], "orig_size": riga["size"]}])
    assert [r["testo"] for r in pdf_engine.righe_di_testo(uscita, 0)] == ["Nuovo"]


@pytest.mark.parametrize("rot", [90, 180, 270])
def test_conversioni_di_pagine_ruotate(tmp_path, rot):
    import openpyxl
    from pptx import Presentation
    import pdf_office
    pdf = str(tmp_path / "r.pdf")
    doc = pymupdf.open()
    _pagina_dritta_ruotata(doc, rot)
    doc.save(pdf)
    pdf_office.pdf_to_excel(pdf, str(tmp_path / "r.xlsx"))
    celle = [v for r in openpyxl.load_workbook(str(tmp_path / "r.xlsx")).active.iter_rows(values_only=True) for v in r]
    assert "Testo che si legge dritto" in celle
    pdf_office.pdf_to_pptx(pdf, str(tmp_path / "r.pptx"))
    prs = Presentation(str(tmp_path / "r.pptx"))
    caselle = [s for s in prs.slides[0].shapes if s.has_text_frame]
    assert [s.text_frame.text for s in caselle] == ["Testo che si legge dritto"]
    assert caselle[0].left / 12700 == pytest.approx(60, abs=2)
    assert (prs.slide_width > prs.slide_height) == (rot != 180)
    pdf_engine.convert_pdf_to_word(pdf, str(tmp_path / "r.docx"), mode="high_fidelity")
    import docx
    assert "Testo che si legge dritto" in docx.Document(str(tmp_path / "r.docx")).element.xml


# ------------------------------------------------------------------ segnalibri e collegamenti
def _pdf_con_indice(percorso, nome, pagine=4):
    doc = pymupdf.open()
    for i in range(pagine):
        doc.new_page().insert_text((72, 72), f"{nome} pagina {i + 1}")
    doc[0].insert_link({"kind": pymupdf.LINK_GOTO, "from": pymupdf.Rect(72, 60, 200, 80), "page": 2,
                        "to": pymupdf.Point(0, 100)})
    doc.set_toc([[1, f"{nome} uno", 1], [2, f"{nome} uno-a", 2], [2, f"{nome} uno-b", 3], [1, f"{nome} due", 4]])
    doc.save(percorso)


def _indice(percorso):
    with pymupdf.open(percorso) as d:
        return d.get_toc()


def test_segnalibri_unisci(tmp_path):
    a, b, u = (str(tmp_path / n) for n in ("a.pdf", "b.pdf", "u.pdf"))
    _pdf_con_indice(a, "A")
    _pdf_con_indice(b, "B")
    pdf_engine.merge_pdfs([a, b], u)
    assert _indice(u) == [[1, "A uno", 1], [2, "A uno-a", 2], [2, "A uno-b", 3], [1, "A due", 4],
                          [1, "B uno", 5], [2, "B uno-a", 6], [2, "B uno-b", 7], [1, "B due", 8]]


def test_segnalibri_e_collegamenti_dividi_e_organizza(tmp_path):
    a, u = str(tmp_path / "a.pdf"), str(tmp_path / "u.pdf")
    _pdf_con_indice(a, "A")
    pdf_engine.split_pdf(a, "custom", "1, 3", u)
    assert _indice(u) == [[1, "A uno", 1], [2, "A uno-b", 2]]
    with pymupdf.open(u) as d:
        assert [c["page"] for c in d[0].get_links()] == [1]
    pdf_engine.split_pdf(a, "range", (3, 4), u)         # il capitolo resta, ma punta alla sua prima voce
    assert _indice(u) == [[1, "A uno", 1], [2, "A uno-b", 1], [1, "A due", 2]]
    pdf_engine.organize_pdf([{"file": a, "pagina": 2}, {"bianca": True}, {"file": a, "pagina": 0, "rotazione": 90}], u)
    assert _indice(u) == [[1, "A uno", 3], [2, "A uno-b", 1]]
    with pymupdf.open(u) as d:
        assert [c["page"] for c in d[2].get_links()] == [0]


# ------------------------------------------------------------------ file nella cartella
def _annulla_a(quota):
    def cb(valore, _):
        if valore >= quota:
            raise OperazioneAnnullata()
    return cb


@pytest.mark.parametrize("ext", ["pdf", "png"])
def test_pagina_per_pagina_non_lascia_file_a_meta(tmp_path, ext):
    a, dest = str(tmp_path / "a.pdf"), tmp_path / "uscita"
    _pdf_con_indice(a, "A")

    def lavora(cb=None):
        if ext == "pdf":
            pdf_engine.split_pdf(a, "all", None, str(dest), progress_callback=cb)
        else:
            pdf_engine.pdf_to_images(a, str(dest), progress_callback=cb)
    with pytest.raises(OperazioneAnnullata):
        lavora(_annulla_a(0.5))
    assert not dest.exists()
    assert pdf_engine.file_gia_presenti(a, str(dest), ext) == []
    dest.mkdir()
    (dest / f"a_pagina_1.{ext}").write_text("mio")
    with pytest.raises(OperazioneAnnullata):
        lavora(_annulla_a(0.5))
    assert os.listdir(dest) == [f"a_pagina_1.{ext}"] and (dest / f"a_pagina_1.{ext}").read_text() == "mio"
    assert pdf_engine.file_gia_presenti(a, str(dest), ext) == [f"a_pagina_1.{ext}"]
    lavora()
    assert sorted(os.listdir(dest)) == [f"a_pagina_{i}.{ext}" for i in (1, 2, 3, 4)]


# ------------------------------------------------------------------ immagini
def test_png_16_bit(tmp_path):
    import numpy as np
    f = str(tmp_path / "g.png")
    a = np.tile(np.linspace(0, 65535, 200).astype(np.uint16), (100, 1))
    Image.fromarray(a).save(f)
    img = pdf_engine._carica_immagine_corretta(f)
    assert img.mode == "RGB" and abs(img.getpixel((100, 50))[0] - 128) < 4 and img.getpixel((2, 50))[0] < 8


def test_tiff_a_piu_pagine_e_heic(tmp_path):
    t, h, u = str(tmp_path / "fax.tif"), str(tmp_path / "foto.heic"), str(tmp_path / "u.pdf")
    colori = [(255, 0, 0), (0, 160, 0), (0, 0, 255)]
    pagine = [Image.new("RGB", (300, 400), c) for c in colori]
    pagine[0].save(t, save_all=True, append_images=pagine[1:])
    Image.new("RGB", (400, 300), (200, 100, 0)).save(h)
    pdf_engine.images_to_pdf([t, h], u)
    with pymupdf.open(u) as d:
        assert len(d) == 4
        for p, c in zip(d, colori + [(200, 100, 0)]):
            pix = p.get_pixmap()
            assert pix.pixel(pix.width // 2, pix.height // 2) == pytest.approx(c, abs=8)


# ------------------------------------------------------------------ messaggi chiari
def test_messaggi_chiari(tmp_path):
    a = str(tmp_path / "a.pdf")
    _pdf_con_indice(a, "A")
    with pytest.raises(PdfSuiteError, match="40 caratteri"):
        pdf_engine.protect_pdf(a, str(tmp_path / "p.pdf"), "x" * 41)
    pdf_engine.protect_pdf(a, str(tmp_path / "p.pdf"), "è" * 40)
    with pytest.raises(PdfSuiteError, match="File non trovato: sparito.pdf"):
        pdf_engine.merge_pdfs([a, str(tmp_path / "sparito.pdf")], str(tmp_path / "u.pdf"))
    with pytest.raises(PdfSuiteError, match="File non trovato: sparita.png"):
        pdf_engine.images_to_pdf([str(tmp_path / "sparita.png")], str(tmp_path / "u.pdf"))


# ------------------------------------------------------------------ scansioni
FRASI = ["Contratto di locazione firmato a Palermo", "Il canone mensile viene pagato entro il giorno cinque",
         "Le spese di condominio restano a carico del proprietario", "Il presente accordo dura quattro anni"]


def _font(dim):
    for f in pdf_engine._FONT_FILES[("Arial", False)]:
        if os.path.isfile(f):
            return ImageFont.truetype(f, dim)
    return ImageFont.load_default(dim)


def _scansione(doc, sfondo=(255, 255, 255), testo=(0, 0, 0)):
    img = Image.new("RGB", (1240, 1754), "white")
    d = ImageDraw.Draw(img)
    for i, f in enumerate(FRASI * 2):
        if i % 2:
            d.rectangle((80, 130 + i * 90, 1160, 210 + i * 90), fill=sfondo)
        d.text((100, 150 + i * 90), f, font=_font(36), fill=testo if i % 2 else (0, 0, 0))
    import io
    buf = io.BytesIO()
    img.save(buf, "PNG")
    p = doc.new_page()
    p.insert_image(p.rect, stream=buf.getvalue())


def test_poco_testo_non_e_una_scansione(tmp_path):
    f = str(tmp_path / "poco.pdf")
    doc = pymupdf.open()
    doc.new_page().insert_text((72, 72), "Capitolo 1")
    doc.save(f)
    assert not pdf_engine.get_pdf_info(f)["is_scanned"]
    doc = pymupdf.open()
    _scansione(doc)
    doc.save(f)
    assert pdf_engine.get_pdf_info(f)["is_scanned"]


def test_word_automatico_con_una_pagina_scansionata(tmp_path):
    import docx
    f, w = str(tmp_path / "misto.pdf"), str(tmp_path / "misto.docx")
    doc = pymupdf.open()
    p = doc.new_page()
    for i in range(8):
        p.insert_text((72, 72 + i * 20), f"Riga digitale numero {i} con testo vero")
    _scansione(doc)
    doc.save(f)
    pdf_engine.convert_pdf_to_word(f, w, mode="auto", lang="ita")
    testo = " ".join(" ".join(t.text or "" for t in docx.Document(w).element.iter(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t")).split())
    assert "Riga digitale numero 3" in testo and "locazione firmato" in testo and "quattro anni" in testo


@pytest.mark.parametrize("sfondo, colore_testo", [((150, 190, 235), (0, 0, 0)), ((20, 60, 130), (255, 255, 255))])
def test_ocr_bianco_e_nero_su_colori(tmp_path, sfondo, colore_testo):
    f = str(tmp_path / "c.pdf")
    doc = pymupdf.open()
    _scansione(doc, sfondo, colore_testo)
    doc.save(f)
    parole = {}
    for colore in ("originale", "bn"):
        u = str(tmp_path / f"{colore}.pdf")
        pdf_engine.ocr_pdf(f, u, lingue=["ita"], colore=colore)
        with pymupdf.open(u) as d:
            parole[colore] = len(d[0].get_text("words"))
    assert parole["bn"] == parole["originale"] >= (45 if colore_testo == (0, 0, 0) else 25)


# ------------------------------------------------------------------ PDF in Excel: numeri
@pytest.mark.parametrize("testo, stile, valore, formato", [
    ("0.125", None, 0.125, "0.000"), ("0,125", "en", 0.125, "0.000"), ("3.141", "en", 3.141, "0.000"),
    ("3.141", "it", 3141, "#,##0"), ("1,234", "en", 1234, "#,##0"), ("1,234", "it", 1.234, "0.000"),
    ("$1,200", "it", 1200, "$#,##0"), ("£1,200.50", None, 1200.5, "£#,##0.00"), ("€ 1.500", "it", 1500, "#,##0 €"),
    ("1 234 567", None, 1234567, "#,##0"), ("1 234,50", "it", 1234.5, "#,##0.00"), ("1'234.50", None, 1234.5, "#,##0.00"),
    ("12,5%", None, 0.125, "0.0%"), ("-€ 50", None, -50, "#,##0 €"), ("(1.234,56)", None, -1234.56, "#,##0.00"),
    ("1234.567", "it", 1234.567, "0.000"),
])
def test_numeri_secondo_lo_stile(testo, stile, valore, formato):
    import pdf_office
    v, f = pdf_office.valore_cella(testo, stile)
    assert v == pytest.approx(valore) and f == formato


@pytest.mark.parametrize("testo", ["10 20", "1)", "(5", "333 123 4567", "333 123 456", "06 1234567", "02 123 456", "=A1+1",
                                   "1.2.3", "12.05.2026", "5-6", "1,2,3"])
def test_non_sono_numeri(testo):
    import pdf_office
    assert pdf_office.valore_cella(testo) == (testo, None)


def test_stile_numeri():
    import pdf_office
    assert pdf_office.stile_numeri(["Totale", "1.500", "2,50", "12.05.2026"]) == "it"
    assert pdf_office.stile_numeri(["3.141", "0.125", "1,234"]) == "en"
    assert pdf_office.stile_numeri(["1.500", "7", None]) is None


def test_excel_numeri_inglesi_e_formule(tmp_path):
    import openpyxl
    import pdf_office
    pdf, xlsx = str(tmp_path / "t.pdf"), str(tmp_path / "t.xlsx")
    doc = pymupdf.open()
    p = doc.new_page()
    for i, t in enumerate(["0.125", "1,234", "3.141", "=SUM(A1:A3)"]):
        p.insert_text((72, 72 + i * 20), t)
    doc.save(pdf)
    pdf_office.pdf_to_excel(pdf, xlsx)
    celle = [c for r in openpyxl.load_workbook(xlsx).active.iter_rows() for c in r if c.value is not None]
    assert [c.value for c in celle] == [0.125, 1234, 3.141, "=SUM(A1:A3)"] and celle[-1].data_type == "s"


# ------------------------------------------------------------------ Office in PDF
@pytest.mark.parametrize("codifica", ["utf-8", "utf-8-sig", "utf-16"])
def test_csv_accenti_e_date(tmp_path, codifica):
    import pdf_office
    f, u = tmp_path / "d.csv", str(tmp_path / "d.pdf")
    f.write_bytes("Città;Data;Totale;Nota 😀\r\nForlì;31/12/2026;1.500;=1+1\r\nPerù;01/02/2026;12,50;€ 3\r\n".encode(codifica))
    ws = pdf_office._csv_in_cartella(str(f)).active
    assert [c.value for c in ws[2]] == ["Forlì", "31/12/2026", 1500, "=1+1"] and ws["D2"].data_type == "s"
    assert ws.column_dimensions["B"].width > 11
    esito = pdf_office.office_to_pdf(str(f), u, motori=("interno",))
    assert esito["avvisi"] == []
    with pymupdf.open(u) as d:
        testo = d[0].get_text()
    assert all(t in testo for t in ("Città", "Nota 😀", "Forlì", "31/12/2026", "1.500", "12,50", "3 €"))


def test_formule_senza_risultato_avvisano(tmp_path):
    import openpyxl
    import pdf_office
    f, u = str(tmp_path / "f.xlsx"), str(tmp_path / "f.pdf")
    wb = openpyxl.Workbook()
    wb.active["A1"], wb.active["A2"] = 5, "=A1*2"
    wb.save(f)
    avvisi = pdf_office.office_to_pdf(f, u, motori=("interno",))["avvisi"]
    assert len(avvisi) == 1 and "formule" in avvisi[0]
    wb.active["A2"] = 10
    wb.save(f)
    assert pdf_office.office_to_pdf(f, u, motori=("interno",))["avvisi"] == []


@pytest.mark.parametrize("nome, dentro", [("a.docx", "EncryptedPackage"), ("a.xlsx", "EncryptedPackage"), ("a.ppt", "EncryptedSummary")])
def test_file_con_password_fermati_subito(tmp_path, nome, dentro):
    import pdf_office
    f = tmp_path / nome
    f.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 600 + dentro.encode("utf-16-le") + b"\0" * 600)
    with pytest.raises(PdfSuiteError, match="protetto da password"):
        pdf_office.office_to_pdf(str(f), str(tmp_path / "x.pdf"))
    assert os.listdir(tmp_path) == [nome]


def test_csv_vecchia_codifica_di_windows(tmp_path):
    import pdf_office
    f = tmp_path / "d.csv"
    f.write_bytes("Città;Prezzo\r\nForlì;3 €\r\n".encode("cp1252"))
    ws = pdf_office._csv_in_cartella(str(f)).active
    assert [c.value for r in ws.iter_rows() for c in r] == ["Città", "Prezzo", "Forlì", 3]


# ------------------------------------------------------------------ Traduci
def test_lingue_non_disponibili_riconosciute():
    import pdf_traduci as pt
    assert pt.rileva_lingua(["Der Vertrag wurde gestern von beiden Parteien unterschrieben. Die Zahlung ist fällig."]) == "de"
    assert pt.rileva_lingua(["El contrato fue firmado ayer por ambas partes. El pago vence a finales de mes."]) == "es"
    assert pt.rileva_lingua(["O contrato foi assinado ontem por ambas as partes. O pagamento não foi feito."]) == "pt"


@pytest.mark.parametrize("frase, da, a, pezzi", [
    ("Scrivi a info@esempio.it o visita www.esempio.it/aiuto.", "it", "en", ["info@esempio.it", "www.esempio.it/aiuto"]),
    ("Paga 1.234,56 € e 1.500 € subito, poi 12,5 €", "it", "en", ["1,234.56", "1,500"]),
    ("Pay 1,234.56 now", "en", "it", ["1.234,56"]), ("Pay 1,234,567 now", "en", "fr", ["1\u00a0234\u00a0567"]),
    ("Payez 1 234,56 euros", "fr", "it", ["1.234,56"]), ("Vai su https://a.b.com/x?y=1 (ora)", "it", "en", ["https://a.b.com/x?y=1"]),
    ("Versione 1.2.345 del 31.12.2026", "it", "en", []), ("Fine.Inizio della frase", "it", "en", []),
    ("Vedi esempio.it.", "it", "en", ["esempio.it"]),
])
def test_email_siti_e_numeri_protetti(frase, da, a, pezzi):
    import pdf_traduci as pt
    protetta, trovati = pt._proteggi(frase, da, a)
    assert trovati == pezzi
    assert pt._rimetti(protetta, trovati) is not None and pt._rimetti("testo perso", ["x"]) is None


def test_segnaposto_perso_dal_modello(monkeypatch):
    import pdf_traduci as pt

    class Finto:
        def traduci(self, frasi):
            return [f.replace("ZX1", "").upper() for f in frasi]
    monkeypatch.setattr(pt._Modello, "carica", classmethod(lambda cls, da, a: Finto()))
    assert pt.traduci_testi(["scrivi a info@esempio.it oggi"], "it", "en") == {
        "scrivi a info@esempio.it oggi": "SCRIVI A info@esempio.it OGGI"}


# =========================================================================
# FIRME SALVATE
# =========================================================================
def _archivio_con_due_firme(cartella):
    import pdf_firma
    a = pdf_firma.ArchivioFirme(str(cartella))
    img = Image.new("RGBA", (80, 30), (0, 0, 120, 255))
    nomi = [a.aggiungi("firma", img)["file"], a.aggiungi("timbro", img)["file"]]
    a.chiudi()
    return a, nomi


@pytest.mark.parametrize("contenuto", ["", "{rotto", "[]", '{"voci": 3}', "null"])
def test_elenco_delle_firme_rovinato(tmp_path, contenuto):
    """Prima la chiusura dell'app cancellava tutte le firme salvate."""
    import pdf_firma
    a, nomi = _archivio_con_due_firme(tmp_path / "f")
    with open(a._indice, "w", encoding="utf-8") as f:
        f.write(contenuto)
    b = pdf_firma.ArchivioFirme(str(tmp_path / "f"))
    assert sorted(v["file"] for v in b.voci) == sorted(nomi)
    assert b.attiva("firma")["file"] == nomi[0] and b.attiva("timbro")["file"] == nomi[1]
    b.chiudi()
    assert all(os.path.exists(os.path.join(b.cartella, n)) for n in nomi)


def test_una_sola_firma_rovinata(tmp_path):
    import json
    import pdf_firma
    a, nomi = _archivio_con_due_firme(tmp_path / "f")
    with open(a._indice, encoding="utf-8") as f:
        dati = json.load(f)
    dati["voci"] = [v for v in dati["voci"] if v["tipo"] == "timbro"] + [{"file": nomi[0]}]
    with open(a._indice, "w", encoding="utf-8") as f:
        json.dump(dati, f)
    b = pdf_firma.ArchivioFirme(str(tmp_path / "f"))
    b.chiudi()
    assert b.attiva("firma")["file"] == nomi[0] and os.path.exists(b.percorso(b.attiva("firma")))


def test_le_firme_eliminate_non_tornano(tmp_path):
    import pdf_firma
    a, nomi = _archivio_con_due_firme(tmp_path / "f")
    with open(os.path.join(a.cartella, "firma_0123456789ab.png"), "wb") as f:
        f.write(b"resto di una firma tolta")
    b = pdf_firma.ArchivioFirme(str(tmp_path / "f"))
    assert len(b.voci) == 2
    b.chiudi()
    assert sorted(n for n in os.listdir(b.cartella) if n.endswith(".png")) == sorted(nomi)


# =========================================================================
# MODIFICA PDF E INTERFACCIA
# =========================================================================
@pytest.fixture
def editor(tmp_path):
    import tkinter as tk
    import customtkinter as ctk
    import pdf_editor
    percorso = str(tmp_path / "e.pdf")
    with pymupdf.open() as d:
        d.new_page().insert_text((72, 100), "Una riga del documento", fontsize=14)
        d.new_page()
        d.save(percorso)
    try:
        finestra = ctk.CTk()
    except tk.TclError as e:
        pytest.skip(f"schermo non disponibile: {e}")
    finestra.geometry("1100x700")
    ed = pdf_editor.EditorPDF(finestra, percorso)
    ed.pack(fill="both", expand=True)
    _gira(finestra, 400)
    yield ed
    _gira(finestra, 400)
    finestra.destroy()


def _gira(finestra, ms=100):
    finestra.after(ms, finestra.quit)
    finestra.mainloop()


def _scrivi(ed, testo):
    ed._editor_testo[0].insert("end", testo)
    ed._chiudi_editor_testo()


def test_annulla_toglie_solo_l_ultima_scrittura(editor):
    el = editor._nuovo_testo(100, 200)
    _scrivi(editor, "Ciao")
    assert len(editor._storia) == 1
    editor.seleziona(el["id"], scrivi=True)
    _scrivi(editor, " mondo")
    assert editor.elementi[0]["testo"] == "Ciao mondo"
    editor.annulla()
    assert editor.elementi[0]["testo"] == "Ciao"
    editor.ripeti()
    assert editor.elementi[0]["testo"] == "Ciao mondo"
    editor.annulla()
    editor.annulla()
    assert editor.elementi == []


def test_testo_vuoto_o_riga_uguale_senza_passi(editor):
    editor._nuovo_testo(100, 200)
    editor._chiudi_editor_testo()
    editor.cambia_modalita("modifica")
    riga = editor._riga_in(100, 96)
    editor._nuovo_sostituisci(riga)
    editor._chiudi_editor_testo()
    assert editor.elementi == [] and editor._storia == []


def test_misure_scritte_a_mano(editor):
    el = editor._nuovo_testo(100, 200)
    _scrivi(editor, "Ciao")
    editor.var_size.set("33")
    editor._conferma_misure()
    assert editor._elemento(el["id"])["size"] == 33
    passi = len(editor._storia)
    editor.var_size.set("abc")
    editor.var_spessore.set("")
    editor._conferma_misure()
    assert (editor.var_size.get(), editor.var_spessore.get()) == ("33", "2")
    assert len(editor._storia) == passi and editor._elemento(el["id"])["size"] == 33
    editor.var_spessore.set("9,5")
    editor._conferma_misure()
    assert editor._stile_corrente()["spessore"] == 9.5


def test_le_caselle_confermano_quando_si_esce(editor):
    import customtkinter as ctk

    def caselle(w):
        for c in w.winfo_children():
            if isinstance(c, ctk.CTkComboBox) and c.cget("variable") in (editor.var_size, editor.var_spessore):
                yield c
            yield from caselle(c)
    trovate = list(caselle(editor))
    assert len(trovate) == 2
    for c in trovate:
        assert c._entry.bind("<FocusOut>") and c._entry.bind("<Return>")


def test_stato_dell_editor_con_la_storia(editor):
    editor._nuovo_testo(100, 200)
    _scrivi(editor, "Ciao")
    editor.vai_a_pagina(1)
    stato = editor.stato()
    editor.elementi, editor._storia, editor.pagina = [], [], 0
    editor.riprendi(stato)
    assert editor.pagina == 1 and editor.elementi[0]["testo"] == "Ciao"
    editor.annulla()
    assert editor.elementi == []


def test_barra_trascinata_prima_del_clic():
    import customtkinter as ctk
    import pop_stile
    pop_stile.applica_tema()
    assert ctk.CTkScrollbar._motion_center_offset == 0


def test_pulsante_che_chiude_la_sua_schermata():
    """I comandi della schermata nuova non devono sparire quando finisce quello della vecchia."""
    import tkinter as tk
    import pop_stile
    prima = tk.Misc._register
    pop_stile.applica_tema()
    try:
        finestra = tk.Tk()
    except tk.TclError as e:
        tk.Misc._register = tk.Misc.register = prima
        pytest.skip(f"schermo non disponibile: {e}")
    errori = []
    finestra.report_callback_exception = lambda e, v, t: errori.append(v)
    stato = {"n": 0, "cornice": None}

    def schermata():
        if stato["cornice"] is not None:
            stato["cornice"].destroy()
        c = stato["cornice"] = tk.Frame(finestra)
        for _ in range(20):
            b = tk.Button(c)
            for evento in ("<Enter>", "<Leave>", "<Button-1>"):
                b.bind(evento, lambda e: None)
        stato["n"] += 1
        if stato["n"] < 150:
            b.after(1, lambda: schermata())
        else:
            finestra.quit()
    schermata()
    finestra.after(15000, finestra.quit)
    finestra.mainloop()
    finestra.destroy()
    assert not errori and stato["n"] == 150


# =========================================================================
# TABELLE CON LE LINEE NEI DOCUMENTI SCANSIONATI
# =========================================================================
TABELLA = [["Articolo", "Pezzi", "Prezzo"], ["Carta bianca", "10", "4,50"], ["Toner nero", "25", "89,90"],
           ["Penne blu", "100", "12,50"]]


@pytest.fixture(params=["pulita", "storta e sporca"])
def tabella_scansionata(tmp_path, request):
    import numpy as np
    with pymupdf.open() as d:
        p = d.new_page()
        p.insert_text((60, 80), "Elenco del materiale ordinato per il nuovo ufficio", fontsize=14)
        for i, riga in enumerate(TABELLA):
            for j, testo in enumerate(riga):
                c = pymupdf.Rect(60 + j * 130, 150 + i * 26, 190 + j * 130, 176 + i * 26)
                p.draw_rect(c, width=1, fill=(0.85, 0.9, 1) if i == 0 else None)
                p.insert_text((c.x0 + 6, c.y0 + 18), testo, fontsize=12)
        pix = p.get_pixmap(dpi=200)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    if request.param != "pulita":
        img = img.rotate(1.5, resample=Image.BICUBIC, fillcolor="white")
        rumore = np.random.default_rng(1).normal(0, 8, (img.height, img.width, 1))
        img = Image.fromarray(np.clip(np.asarray(img) * 0.94 + rumore, 0, 255).astype("uint8"))
    img.save(tmp_path / "t.jpg", quality=80)
    percorso = str(tmp_path / "t.pdf")
    with pymupdf.open() as d:
        p = d.new_page()
        p.insert_image(p.rect, filename=str(tmp_path / "t.jpg"))
        d.save(percorso)
    return percorso


def test_tabella_scansionata_ocr(tabella_scansionata, tmp_path):
    uscita = str(tmp_path / "o.pdf")
    pdf_engine.ocr_pdf(tabella_scansionata, uscita)
    with pymupdf.open(uscita) as d:
        testo = d[0].get_text()
        assert not d[0].get_drawings()          # il PDF di chi usa l'OCR non cambia aspetto
    for riga in TABELLA:
        for cella in riga:
            assert cella in testo


def test_tabella_scansionata_in_excel(tabella_scansionata, tmp_path):
    import openpyxl
    import pdf_office
    uscita = str(tmp_path / "o.xlsx")
    pdf_office.pdf_to_excel(tabella_scansionata, uscita)
    righe = [list(r[:3]) for r in openpyxl.load_workbook(uscita).active.iter_rows(values_only=True)]
    assert ["Carta bianca", 10, 4.5] in righe and ["Toner nero", 25, 89.9] in righe and ["Penne blu", 100, 12.5] in righe


def test_tabella_scansionata_in_word(tabella_scansionata, tmp_path):
    import docx
    uscita = str(tmp_path / "o.docx")
    pdf_engine.convert_pdf_to_word(tabella_scansionata, uscita)
    tabelle = docx.Document(uscita).tables
    assert [[c.text for c in r.cells] for r in tabelle[0].rows] == TABELLA


def test_senza_tabelle_l_immagine_non_si_tocca():
    with pymupdf.open() as d:
        p = d.new_page()
        p.insert_text((60, 100), "ILLUSTRE Titolo sottolineato", fontsize=40)
        p.draw_line((60, 110), (500, 110), width=1)
        pix = p.get_pixmap(dpi=300)
        assert pdf_engine._senza_griglie(pix, 300)[0] is pix
        p.draw_rect(pymupdf.Rect(60, 200, 400, 300), width=1)      # un riquadro non è una tabella
        assert pdf_engine._senza_griglie(p.get_pixmap(dpi=300), 300)[1] == []
