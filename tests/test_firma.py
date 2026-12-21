# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
"""Test di "Firma PDF": firma scritta, disegnata e da foto, archivio delle firme, PDF firmato."""
import datetime
import json
import os
import sys

import numpy as np
import pymupdf
import pytest
from PIL import Image, ImageDraw

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import lingua  # noqa: E402
import pdf_engine as pe  # noqa: E402
import pdf_firma as pf  # noqa: E402

CARTELLA = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TRATTO = [(10, 100), (40, 20), (70, 100), (100, 20), (130, 100)]


def alfa(img):
    return np.asarray(img)[:, :, 3]


def foto_firma(misura=(900, 500), ombra=0.35):
    """Foto finta di una firma blu su un foglio in ombra."""
    caso = np.random.default_rng(3)
    img = Image.new("RGB", misura, (235, 232, 225))
    ImageDraw.Draw(img).line([(200, 350), (300, 150), (400, 350), (500, 150), (700, 300)], fill=(30, 40, 120), width=9)
    a = np.asarray(img).astype(float)
    a *= np.linspace(1, 1 - ombra, misura[0])[None, :, None]
    return Image.fromarray(np.clip(a + caso.normal(0, 4, a.shape), 0, 255).astype(np.uint8))


# ------------------------------------------------------------------ nomi e date
@pytest.mark.parametrize("nome, attese", [("Mario Rossi", "MR"), ("", ""), ("  anna  ", "A")])
def test_iniziali(nome, attese):
    assert pf.iniziali_da_nome(nome) == attese


def test_data_secondo_la_lingua():
    giorno, prima = datetime.date(2026, 12, 19), lingua.LINGUA
    try:
        lingua.imposta_lingua("it")
        assert pf.data_di_oggi(giorno) == "19/12/2026"
        lingua.imposta_lingua("en")
        assert "2026" in pf.data_di_oggi(giorno) and "19" in pf.data_di_oggi(giorno)
    finally:
        lingua.imposta_lingua(prima)


# ------------------------------------------------------------------ firma scritta
@pytest.mark.parametrize("stile", [s[0] for s in pf.STILI])
def test_firma_scritta(stile):
    img = pf.firma_scritta("Niccolò D'Angelò", stile, "#1D3FBB")
    a = alfa(img)
    assert img.mode == "RGBA" and img.width > img.height
    assert a.max() == 255 and a[0, 0] == 0                        # sfondo trasparente
    colore = np.asarray(img)[a == 255][:, :3].astype(int)
    assert np.abs(colore - (0x1D, 0x3F, 0xBB)).max() <= 4


def test_caratteri_mancanti_si_segnalano():
    with pytest.raises(pe.PdfSuiteError):
        pf.firma_scritta("李小龙", pf.STILI[0][0])


def test_ogni_carattere_ha_la_sua_licenza():
    cartella = os.path.join(CARTELLA, "assets", "firme")
    nomi = os.listdir(cartella)
    with open(os.path.join(CARTELLA, "THIRD_PARTY_LICENSES.txt"), encoding="utf-8") as f:
        terze = f.read()
    ttf = [n[:-4] for n in nomi if n.endswith(".ttf")]
    assert len(ttf) == len(pf.STILI)
    for n in ttf:
        assert f"OFL_{n}.txt" in nomi or f"APACHE_{n}.txt" in nomi, n
    for n in ("Great Vibes", "Dancing Script", "Caveat", "Sacramento", "Mrs Saint Delafield", "Homemade Apple"):
        assert f"{n} font" in terze, n


# ------------------------------------------------------------------ firma disegnata e da foto
def test_firma_disegnata():
    img = pf.firma_disegnata([TRATTO, [(160, 60)]], "#D92D2D")
    a = alfa(img)
    assert 0.02 < (a > 128).mean() < 0.5
    assert (a[:, int(img.width * 0.85):] > 128).any(), "anche un punto singolo lascia il segno"


def test_disegno_vuoto():
    with pytest.raises(pe.PdfSuiteError):
        pf.firma_disegnata([])


def test_firma_da_foto_toglie_il_foglio():
    img = pf.firma_da_immagine(foto_firma())
    a = alfa(img)
    assert 470 < img.width < 560 and 190 < img.height < 250       # rifilata attorno al tratto
    assert 0.02 < (a > 128).mean() < 0.15                         # resta solo l'inchiostro, ombra compresa
    r, g, b = np.asarray(img)[a > 200][:, :3].mean(0)
    assert b > r + 30 and b > g + 30                              # colore originale
    nera = np.asarray(pf.firma_da_immagine(foto_firma(), colore="#111111"))
    assert tuple(nera[nera[:, :, 3] > 200][0][:3]) == (0x11,) * 3


def test_foto_con_sfondo():
    img = pf.firma_da_immagine(foto_firma(), togli_sfondo=False)
    assert alfa(img).min() == 255


def test_foglio_bianco_senza_firma():
    with pytest.raises(pe.PdfSuiteError):
        pf.firma_da_immagine(Image.new("RGB", (400, 300), (240, 240, 238)))


# ------------------------------------------------------------------ archivio
@pytest.fixture
def archivio(tmp_path):
    return pf.ArchivioFirme(str(tmp_path / "firme"))


def prova(colore="#111111"):
    return pf.firma_disegnata([TRATTO], colore)


def test_archivio_ricorda(archivio):
    a = archivio.aggiungi("firma", prova(), True, SCRITTA)
    b = archivio.aggiungi("firma", prova("#1D3FBB"))
    archivio.scegli(a["id"])
    archivio.chiudi()
    nuovo = pf.ArchivioFirme(archivio.cartella)
    assert (nuovo.nome, nuovo.iniziali) == ("Mario Rossi", "")
    assert [v["id"] for v in nuovo.elenco("firma")] == [b["id"], a["id"]]
    assert nuovo.attiva("firma")["id"] == a["id"] and os.path.isfile(nuovo.percorso(nuovo.attiva("firma")))


def test_archivio_non_ricorda(archivio):
    v = archivio.aggiungi("firma", prova(), ricorda=False)
    percorso = archivio.percorso(v)
    assert os.path.isfile(percorso)
    archivio.chiudi()
    assert not os.path.exists(percorso) and not os.path.exists(archivio.cartella)


def test_archivio_numero_massimo_ed_elimina(archivio):
    voci = [archivio.aggiungi("firma", prova()) for _ in range(pf.MAX_SALVATE["firma"] + 1)]
    assert len(archivio.elenco("firma")) == pf.MAX_SALVATE["firma"]
    archivio.togli(voci[-1]["id"])
    assert archivio.attiva("firma")["id"] == voci[-2]["id"]
    assert os.path.isfile(archivio.percorso(voci[-1])), "può essere ancora su una pagina"
    archivio.chiudi()
    assert len([n for n in os.listdir(archivio.cartella) if n.endswith(".png")]) == pf.MAX_SALVATE["firma"] - 1


SCRITTA = {"modo": "scrivi", "colore": "#1D3FBB", "testo": "Mario Rossi", "stile": "caveat"}


def test_archivio_ricorda_come_e_fatta(archivio):
    """Testo, tratti e foto originale si ritrovano dopo il riavvio."""
    disegno = {"modo": "disegna", "colore": "#111111", "tratti": [TRATTO]}
    foto = {"modo": "immagine", "colore": None, "togli": True}
    archivio.aggiungi("firma", prova(), True, SCRITTA)
    archivio.aggiungi("iniziali", prova(), True, disegno)
    archivio.aggiungi("timbro", prova(), True, foto, foto_firma())
    archivio.chiudi()
    nuovo = pf.ArchivioFirme(archivio.cartella)
    assert nuovo.attiva("firma")["ricetta"] == SCRITTA
    assert nuovo.attiva("iniziali")["ricetta"]["tratti"] == [TRATTO]
    timbro = nuovo.attiva("timbro")
    assert timbro["ricetta"]["togli"] is True and timbro["ricetta"]["colore"] is None
    assert nuovo.sorgente(timbro).size == foto_firma().size


def test_nome_dimenticato_con_le_firme(archivio):
    """Eliminata l'ultima firma scritta, del nome non resta traccia."""
    a = archivio.aggiungi("firma", prova(), True, SCRITTA)
    foto = archivio.aggiungi("firma", prova())
    assert archivio.attiva("firma") is foto and archivio.nome == "Mario Rossi"
    archivio.togli(a["id"])
    assert archivio.nome == ""
    with open(archivio._indice, encoding="utf-8") as f:
        assert "Rossi" not in f.read()


def test_archivio_modifica_al_suo_posto(archivio):
    a = archivio.aggiungi("firma", prova(), True, SCRITTA)
    archivio.aggiungi("firma", prova(), True, SCRITTA)
    vecchio = archivio.percorso(a)
    archivio.modifica(a["id"], prova("#D92D2D"), True, dict(SCRITTA, colore="#D92D2D"))
    assert len(archivio.elenco("firma")) == 2 and archivio.elenco("firma")[1]["id"] == a["id"]
    assert archivio.attiva("firma")["ricetta"]["colore"] == "#D92D2D"
    assert archivio.percorso(a) != vecchio and os.path.isfile(vecchio), "serve ad Annulla"
    archivio.chiudi()
    assert not os.path.exists(vecchio)


def test_archivio_modifica_di_una_eliminata(archivio):
    a = archivio.aggiungi("firma", prova(), True, SCRITTA)
    archivio.togli(a["id"])
    assert archivio.voce(a["id"]) and not archivio.elenco("firma")
    nuova = archivio.modifica(a["id"], prova(), True, SCRITTA)
    assert archivio.elenco("firma") == [nuova]


def test_foto_da_non_ricordare_sparisce(archivio):
    v = archivio.aggiungi("firma", prova(), False, {"modo": "immagine", "colore": None, "togli": True}, foto_firma())
    cartella = os.path.dirname(archivio.percorso(v))
    assert len(os.listdir(cartella)) == 2
    archivio.chiudi()
    assert not os.path.exists(cartella) and not os.path.exists(archivio.cartella)


@pytest.mark.parametrize("ricetta", [None, "x", {"modo": "boh"}, {"modo": "scrivi", "testo": "A", "stile": "boh"},
                                     {"modo": "disegna", "tratti": [[1, 2]]}, {"modo": "immagine", "sorgente": "../a.png"}])
def test_ricetta_rovinata(archivio, ricetta):
    """Senza una ricetta buona la firma resta, e si modifica partendo dall'immagine."""
    v = archivio.aggiungi("firma", prova())
    with open(archivio._indice, encoding="utf-8") as f:
        dati = json.load(f)
    dati["voci"][0]["ricetta"] = ricetta
    with open(archivio._indice, "w", encoding="utf-8") as f:
        json.dump(dati, f)
    letta = pf.ArchivioFirme(archivio.cartella).attiva("firma")
    assert letta["id"] == v["id"] and letta["ricetta"] is None
    assert archivio.sorgente(letta).mode == "RGBA"


def test_archivio_rovinato(tmp_path):
    (tmp_path / "firme.json").write_text("{rotto", encoding="utf-8")
    assert pf.ArchivioFirme(str(tmp_path)).voci == []


def test_archivio_non_esce_dalla_cartella(tmp_path):
    (tmp_path / "fuori.png").write_bytes(b"x")
    cartella = tmp_path / "firme"
    cartella.mkdir()
    (cartella / "firme.json").write_text(json.dumps({"voci": [{"id": "1", "tipo": "firma", "file": "../fuori.png"}]}),
                                         encoding="utf-8")
    assert pf.ArchivioFirme(str(cartella)).voci == []


# ------------------------------------------------------------------ PDF firmato
@pytest.mark.parametrize("rotazione", [0, 90, 180, 270])
def test_firma_sulla_pagina(tmp_path, archivio, rotazione):
    """La firma finisce dove si vede sullo schermo, dritta, anche sulle pagine ruotate."""
    origine, uscita = str(tmp_path / "a.pdf"), str(tmp_path / "b.pdf")
    doc = pymupdf.open()
    doc.new_page(width=400, height=600).set_rotation(rotazione)
    doc.save(origine)
    img = Image.new("RGBA", (200, 100), (255, 0, 0, 255))
    img.paste((0, 0, 255, 255), (0, 0, 100, 100))                 # blu a sinistra, rosso a destra
    percorso = archivio.percorso(archivio.aggiungi("firma", img))
    pe.apply_edits(origine, uscita, [{"tipo": "immagine", "page": 0, "x": 50, "y": 80, "w": 100, "h": 50,
                                      "percorso": percorso, "opacita": 1.0, "campo": "firma", "gruppo": "g1"}])
    pix = pymupdf.open(uscita)[0].get_pixmap()
    assert pix.pixel(70, 105) == (0, 0, 255) and pix.pixel(130, 105) == (255, 0, 0)
    assert pix.pixel(40, 105) == (255, 255, 255) and pix.pixel(100, 140) == (255, 255, 255)


def test_firma_ripetuta_pesa_una_volta_sola(tmp_path, archivio):
    origine, uscita = str(tmp_path / "a.pdf"), str(tmp_path / "b.pdf")
    doc = pymupdf.open()
    for _ in range(30):
        doc.new_page()
    doc.save(origine)
    percorso = archivio.percorso(archivio.aggiungi("iniziali", pf.firma_scritta("MR", pf.STILI[0][0])))
    el = {"tipo": "immagine", "x": 500, "y": 780, "w": 40, "h": 25, "percorso": percorso, "opacita": 1.0}
    pe.apply_edits(origine, uscita, [dict(el, page=i) for i in range(30)])
    xref = {p.get_images()[0][0] for p in pymupdf.open(uscita)}
    assert len(xref) == 1


def test_pdf_senza_firma_digitale(tmp_path):
    doc = pymupdf.open()
    doc.new_page()
    doc.save(str(tmp_path / "a.pdf"))
    assert pf.ha_firma_digitale(str(tmp_path / "a.pdf")) is False


def test_pdf_con_firma_digitale(tmp_path):
    """Campo firma compilato (contenuto finto: conta solo che la firma ci sia) e campo ancora vuoto."""
    for nome, valore in (("firmato", True), ("vuoto", False)):
        doc = pymupdf.open()
        pagina = doc.new_page()
        campo, firma = doc.get_new_xref(), doc.get_new_xref()
        doc.update_object(firma, "<</Type/Sig/Filter/Adobe.PPKLite/SubFilter/adbe.pkcs7.detached"
                                 "/ByteRange[0 1 2 3]/Contents<00>>>")
        v = f"/V {firma} 0 R" if valore else ""
        doc.update_object(campo, f"<</Type/Annot/Subtype/Widget/FT/Sig/T(Firma){v}/Rect[50 50 200 100]/P {pagina.xref} 0 R>>")
        doc.xref_set_key(pagina.xref, "Annots", f"[{campo} 0 R]")
        doc.xref_set_key(doc.pdf_catalog(), "AcroForm", f"<</Fields[{campo} 0 R]/SigFlags {3 if valore else 1}>>")
        percorso = str(tmp_path / f"{nome}.pdf")
        doc.save(percorso)
        assert pf.ha_firma_digitale(percorso) is valore, nome
