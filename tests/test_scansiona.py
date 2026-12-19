# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
"""Test di "Scansiona PDF": ritaglio del foglio, colori, PDF finale, invio dal telefono, scanner WIA simulato."""
import io
import math
import os
import sys
import urllib.error
import urllib.request

import cv2
import numpy as np
import pymupdf
import pytest
from PIL import Image

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import lingua  # noqa: E402
import pdf_engine as pe  # noqa: E402
import pdf_scansiona as ps  # noqa: E402

RIGHE = ["Contratto di affitto", "Il proprietario consegna le chiavi della casa il primo giorno del mese.",
         "Il canone mensile viene pagato con bonifico bancario entro il giorno cinque.",
         "La durata del contratto è di quattro anni e può essere rinnovata.",
         "Le spese di condominio sono comprese nel prezzo indicato sopra.",
         "Ogni modifica deve essere scritta e firmata dalle due parti."] * 4


def foglio(tabella=False, misura=(595, 842)):
    """Immagine di un foglio stampato (circa 200 DPI)."""
    doc = pymupdf.open()
    p = doc.new_page(width=misura[0], height=misura[1])
    if tabella:
        p.draw_rect(pymupdf.Rect(60, 90, misura[0] - 60, misura[1] - 90), width=2)
    for i, riga in enumerate(RIGHE):
        if 110 + i * 27 < misura[1] - 100:
            p.insert_text((75, 120 + i * 27), riga, fontsize=12)
    pix = p.get_pixmap(dpi=200)
    return np.frombuffer(pix.samples, np.uint8).reshape(pix.h, pix.w, 3)


def foto(angoli, tavolo=(70, 95, 130), misura=(1500, 2000), pagina=None, rumore=5, ombra=0.45):
    """Foto finta: il foglio in prospettiva su un tavolo con venature, ombra e rumore.
    'angoli' sono frazioni, nell'ordine alto-sx, alto-dx, basso-dx, basso-sx. Colori BGR del tavolo in RGB."""
    caso = np.random.default_rng(7)
    larg, alt = misura
    sfondo = np.ones((alt, larg, 3), np.float32) * tavolo
    venature = cv2.resize(caso.normal(0, 9, (alt // 4, 12)).astype(np.float32), (larg, alt))
    sfondo += venature[:, :, None]
    pagina = foglio() if pagina is None else pagina
    h, w = pagina.shape[:2]
    dest = np.array([(x * larg, y * alt) for x, y in angoli], np.float32)
    m = cv2.getPerspectiveTransform(np.array([(0, 0), (w, 0), (w, h), (0, h)], np.float32), dest)
    sopra = cv2.warpPerspective(pagina, m, (larg, alt), flags=cv2.INTER_AREA).astype(np.float32)
    maschera = cv2.warpPerspective(np.ones((h, w), np.float32), m, (larg, alt))[:, :, None]
    img = sfondo * (1 - maschera) + sopra * maschera * 0.93
    luce = np.linspace(1, 1 - ombra, larg, dtype=np.float32)[None, :, None]
    img = img * luce + caso.normal(0, rumore, img.shape)
    return Image.fromarray(np.clip(img, 0, 255).astype(np.uint8))


DRITTO = ((0.14, 0.1), (0.86, 0.12), (0.88, 0.9), (0.11, 0.88))
STORTO = ((0.22, 0.12), (0.85, 0.2), (0.8, 0.9), (0.1, 0.8))
PROSPETTIVA = ((0.25, 0.2), (0.76, 0.2), (0.93, 0.88), (0.08, 0.88))


def errore(trovati, veri):
    return max(math.dist(a, b) for a, b in zip(trovati, veri))


@pytest.mark.parametrize("angoli", [DRITTO, STORTO, PROSPETTIVA])
@pytest.mark.parametrize("tavolo", [(120, 80, 50), (60, 60, 65), (175, 150, 120)])
def test_trova_il_foglio(angoli, tavolo):
    trovati = ps.trova_foglio(foto(angoli, tavolo))
    assert trovati is not None
    assert errore(trovati, angoli) < 0.025


def test_non_ritaglia_se_il_foglio_riempie_la_foto():
    assert ps.trova_foglio(Image.fromarray(foglio())) is None
    # il riquadro di una tabella non è un foglio: ritagliarlo farebbe perdere il resto della pagina
    assert ps.trova_foglio(Image.fromarray(foglio(tabella=True))) is None
    ombreggiato = foto(ps.INTERA, pagina=foglio(tabella=True))
    assert ps.trova_foglio(ombreggiato) is None


def test_figure_nella_pagina_non_sono_fogli():
    pagina = foglio().copy()
    pagina[500:1500, 300:1300] = (40, 90, 160)
    assert ps.trova_foglio(Image.fromarray(pagina)) is None


def test_tavolo_vuoto():
    vuoto = foto(((0.4, 0.4), (0.41, 0.4), (0.41, 0.41), (0.4, 0.41)))
    assert ps.trova_foglio(vuoto) is None


def test_ritaglio_toglie_tavolo_e_prospettiva():
    img = foto(PROSPETTIVA, ombra=0)
    pagina = ps.ritaglia(img, ps.trova_foglio(img))
    a = np.asarray(pagina.convert("L")).astype(float)
    for striscia in (a[:12], a[-12:], a[:, :12], a[:, -12:]):
        assert striscia.mean() > 200            # carta, non tavolo, lungo tutti e quattro i lati


@pytest.mark.parametrize("inclinata", [0, 20, 35])
@pytest.mark.parametrize("girata", [0, 12, 30])
def test_proporzioni_vere_in_prospettiva(inclinata, girata):
    """Un A4 visto da una fotocamera vera (focale 27 mm equivalente) torna un A4."""
    larg, alt = 1500, 2000
    focale = 0.65 * math.hypot(larg, alt)
    a, b = math.radians(inclinata), math.radians(girata)
    rx = np.array([[1, 0, 0], [0, math.cos(a), -math.sin(a)], [0, math.sin(a), math.cos(a)]])
    rz = np.array([[math.cos(b), -math.sin(b), 0], [math.sin(b), math.cos(b), 0], [0, 0, 1]])
    punti = []
    for x, y in ((-105, -148.5), (105, -148.5), (105, 148.5), (-105, 148.5)):
        px, py, pz = rx @ rz @ np.array([x, y, 0]) + np.array([0, 0, 430])
        punti.append((px / pz * focale + larg / 2, py / pz * focale + alt / 2))
    assert 1 / ps._proporzione(punti, larg, alt) == pytest.approx(297 / 210, rel=0.06)


def test_bianco_e_nero_con_ombra():
    img = ps.elabora(foto(DRITTO, ombra=0.6), {"angoli": DRITTO}, colore="bn")
    assert img.mode == "1"
    quota_nera = 1 - np.asarray(img).mean()
    assert 0.005 < quota_nera < 0.12            # il testo resta, l'ombra sparisce


def test_raddrizza_senza_ritaglio():
    storta = Image.fromarray(foglio()).rotate(3, fillcolor=(255, 255, 255))
    dritta = ps.elabora(storta, {"dpi": 200})
    prova = dritta.convert("L")
    prova.thumbnail((842, 842))
    assert abs(pe.inclinazione_immagine(prova)) < 0.5


def test_misure_delle_pagine():
    assert ps.misura_pagina(Image.new("L", (1000, 1414))) == pe.A4_PT
    assert ps.misura_pagina(Image.new("L", (1414, 1000))) == (pe.A4_PT[1], pe.A4_PT[0])
    lingua.imposta_lingua("en")
    assert ps.misura_pagina(Image.new("L", (1000, 1294))) == (612.0, 792.0)
    lingua.imposta_lingua("it")
    w, h = ps.misura_pagina(Image.new("L", (400, 1600)))            # scontrino
    assert h / w == pytest.approx(4, rel=0.01) and h <= pe.A4_PT[1] + 1
    assert ps.misura_pagina(Image.new("L", (1240, 1754)), 150) == pytest.approx((595.2, 841.9), abs=0.1)


def test_pdf_finale_e_rotazione(tmp_path):
    a, b = tmp_path / "a.jpg", tmp_path / "b.png"
    foto(STORTO).save(a, quality=92)
    Image.fromarray(foglio()).save(b)
    pagine = [{"file": str(a), "rotazione": 0, "dpi": None}, {"file": str(b), "rotazione": 90, "dpi": 200}]
    for colore in ("originale", "magico", "schiarisci", "grigi", "bn"):
        uscita = tmp_path / f"{colore}.pdf"
        esito = ps.crea_pdf(pagine, str(uscita), colore=colore)
        assert esito["pagine"] == 2 and esito["ritagliate"] == 1
        with pymupdf.open(uscita) as doc:
            assert len(doc) == 2
            assert (round(doc[0].rect.width), round(doc[0].rect.height)) == (595, 842)
            assert doc[1].rect.width > doc[1].rect.height
    assert os.path.getsize(tmp_path / "bn.pdf") < os.path.getsize(tmp_path / "originale.pdf")


def test_pdf_ricercabile(tmp_path):
    a = tmp_path / "a.jpg"
    foto(PROSPETTIVA, misura=(2250, 3000)).save(a, quality=92)
    uscita = tmp_path / "ocr.pdf"
    esito = ps.crea_pdf([{"file": str(a), "rotazione": 0}], str(uscita), colore="bn", lingue_ocr=["ita"])
    assert esito["ocr"]["riconosciute"] == 1
    with pymupdf.open(uscita) as doc:
        testo = doc[0].get_text()
    assert "proprietario" in testo and "bonifico bancario" in testo


def test_senza_pagine(tmp_path):
    with pytest.raises(pe.PdfSuiteError):
        ps.crea_pdf([], str(tmp_path / "x.pdf"))


# ---------------------------------------------------------------------- telefono
@pytest.fixture
def server(tmp_path):
    arrivate = []
    s = ps.ServerTelefono(str(tmp_path), arrivate.append, indirizzo="127.0.0.1")
    s.arrivate = arrivate
    yield s
    s.ferma()


def chiedi(url, dati=None):
    try:
        with urllib.request.urlopen(urllib.request.Request(url, data=dati), timeout=10) as r:
            return r.status, r.read()
    except urllib.error.HTTPError as e:
        return e.code, b""


def test_telefono_invia_foto(server):
    stato, pagina = chiedi(server.url)
    assert stato == 200 and b'capture="environment"' in pagina and b"@" not in pagina.split(b"<body>")[1].split(b"<script>")[0]
    buf = io.BytesIO()
    Image.new("RGB", (300, 400), "white").save(buf, "JPEG")
    assert chiedi(server.url + "foto", buf.getvalue()) == (200, b'{"n": 1}')
    assert len(server.arrivate) == 1 and Image.open(server.arrivate[0]).size == (300, 400)


def test_telefono_senza_codice_o_con_file_falsi(server):
    radice = server.url.rsplit("/", 2)[0]
    assert chiedi(radice + "/")[0] == 404
    assert chiedi(radice + "/sbagliato/")[0] == 404
    assert chiedi(radice + "/sbagliato/foto", b"x")[0] == 404
    assert chiedi(server.url + "../../pdf_suite.py")[0] == 404
    assert chiedi(server.url + "foto", b"MZ questo non e' una foto")[0] == 415
    assert server.arrivate == [] and os.listdir(server.cartella) == []


def test_telefono_server_fermato(server):
    server.ferma()
    with pytest.raises(OSError):
        urllib.request.urlopen(server.url, timeout=3)


def test_qr_leggibile():
    testo = "http://192.168.1.50:53211/AbCdEf123456/"
    img = ps.qr_pil(testo, 230).convert("RGB")
    grande = cv2.copyMakeBorder(np.asarray(img), 30, 30, 30, 30, cv2.BORDER_CONSTANT, value=(255, 255, 255))
    assert cv2.QRCodeDetector().detectAndDecode(grande)[0] == testo


# ---------------------------------------------------------------------- scanner (WIA simulato)
WIA_FINTO = r"""
$global:proprieta = @{}
function P($id, $v) { $o = [pscustomobject]@{PropertyID=$id; Value=$v}; $global:proprieta[$id] = $o; $o }
function New-Object {
  param([string]$ComObject)
  $global:fogli = [int]$env:FINTI_FOGLI
  $item = [pscustomobject]@{Properties=@((P 6146 0),(P 6147 75),(P 6148 75),(P 6149 5),(P 6150 5),(P 6151 10),(P 6152 10))}
  $item | Add-Member ScriptMethod Transfer {
    param($formato)
    if ($global:proprieta[3088].Value -eq 1 -and $global:fogli -le 0) {
      throw ([Runtime.InteropServices.COMException]::new('vuoto', -2145320957)) }
    $global:fogli--
    $img = [pscustomobject]@{}
    $img | Add-Member ScriptMethod SaveFile { param($dove)
      Add-Type -AssemblyName System.Drawing
      $b = [Drawing.Bitmap]::new([int]$global:proprieta[6151].Value, [int]$global:proprieta[6152].Value)
      $b.Save($dove, [Drawing.Imaging.ImageFormat]::Bmp); $b.Dispose() }
    $img
  }
  $dev = [pscustomobject]@{Items=@($item); Properties=@((P 3086 3),(P 3088 2),(P 3096 0),(P 3074 8500),(P 3075 11700),(P 3076 8500),(P 3077 14000))}
  $info = [pscustomobject]@{Type=1; DeviceID='{prova}\0001'; Dev=$dev; Properties=@([pscustomobject]@{PropertyID=7; Value="Scanner finto $([char]0xE8)"})}
  $info | Add-Member ScriptMethod Connect { $this.Dev }
  [pscustomobject]@{DeviceInfos=@($info)}
}
"""
solo_windows = pytest.mark.skipif(sys.platform != "win32", reason="WIA esiste solo su Windows")


@pytest.fixture
def scanner_finto(monkeypatch):
    monkeypatch.setattr(ps, "_SCRIPT_ELENCO", WIA_FINTO + ps._SCRIPT_ELENCO)
    monkeypatch.setattr(ps, "_SCRIPT_SCANSIONE", WIA_FINTO + ps._SCRIPT_SCANSIONE)
    monkeypatch.setenv("FINTI_FOGLI", "3")


@solo_windows
def test_scanner_elenco(scanner_finto):
    assert ps.elenca_scanner() == [{"id": r"{prova}\0001", "nome": "Scanner finto è", "alimentatore": True, "piano": True}]


@solo_windows
def test_scanner_piano_e_alimentatore(scanner_finto, tmp_path):
    una = ps.scansiona(r"{prova}\0001", str(tmp_path), dpi=100)
    assert len(una) == 1 and una[0][1] == 100
    assert Image.open(una[0][0]).size == (850, 1170)
    viste = []
    tante = ps.scansiona(r"{prova}\0001", str(tmp_path), dpi=100, alimentatore=True, su_pagina=lambda p, d: viste.append(p))
    assert len(tante) == 3 and viste == [p for p, _ in tante]
    assert not [f for f in os.listdir(tmp_path) if f.endswith(".bmp")]


@solo_windows
def test_scanner_errori(scanner_finto, tmp_path, monkeypatch):
    with pytest.raises(pe.PdfSuiteError, match="non è più collegato"):
        ps.scansiona("altro", str(tmp_path))
    monkeypatch.setenv("FINTI_FOGLI", "0")
    with pytest.raises(pe.PdfSuiteError, match="Non ci sono fogli"):
        ps.scansiona(r"{prova}\0001", str(tmp_path), alimentatore=True)


@solo_windows
def test_scanner_vero_di_windows_risponde():
    assert isinstance(ps.elenca_scanner(), list)      # anche senza scanner collegati non deve dare errori


# ---- filtri Magico e Schiarisci
def _pagina_con_figure(grigia=False):
    """Foglio con testo, fascia blu e fotografia, sotto una luce gialla con un'ombra. -> (foto, pagina pulita)"""
    import numpy as np
    alt, larg = 1400, 1000
    pagina = np.full((alt, larg, 3), 252, np.uint8)
    for y in range(300, 700, 40):
        for x in range(80, 900, 24):
            pagina[y:y + 14, x:x + 4] = 25
    pagina[60:160, 80:920] = (30, 95, 175)
    y, x = np.mgrid[0:400, 0:500]
    if grigia:
        pagina[850:1250, 80:580] = (100 + 45 * np.sin(x / 40) * np.cos(y / 55)).astype(np.uint8)[..., None]
    else:
        pagina[850:1250, 80:580] = np.dstack([120 + 80 * np.sin(x / 60), 120 + 80 * np.cos(y / 50), 60 + x * 0.2])
    y, x = np.mgrid[0:alt, 0:larg]
    ombra = 1 - 0.4 / (1 + np.exp(-(x + 0.6 * y - 1250) / 50))
    foto_ = pagina * (ombra * (0.9 - 0.2 * x / larg))[..., None] * np.array([1.0, 0.93, 0.78])
    return Image.fromarray(foto_.clip(0, 255).astype(np.uint8)), pagina


@pytest.mark.parametrize("grigia", [False, True])
@pytest.mark.parametrize("colore", ["magico", "schiarisci"])
def test_filtri_carta_bianca_e_figure_intatte(colore, grigia):
    import numpy as np
    img, pulita = _pagina_con_figure(grigia)
    a = np.asarray(ps.elabora(img, {"rotazione": 0}, None, False, colore)).astype(int)
    assert a.shape == pulita.shape
    carta = a[720:830, 60:940]
    assert carta.min() >= (250 if colore == "magico" else 232)          # bianca anche nell'ombra
    assert a[300:314, 80:84].max() < 60 and a[660:674, 872:876].max() < 75
    r, g, b = a[110, 500]
    assert b > r + 90 and b > g + 50                                    # la fascia resta blu
    foto_, vera = a[870:1230, 100:560], pulita[870:1230, 100:560].astype(int)
    if colore == "schiarisci":
        assert np.abs(foto_ - vera).mean() < 22
    assert np.corrcoef(foto_.ravel(), vera.ravel())[0, 1] > 0.93        # nessuna macchia bianca


def test_bianco_nero_non_svuota_le_fasce():
    import numpy as np
    img, _ = _pagina_con_figure()
    a = np.asarray(ps.elabora(img, {"rotazione": 0}, None, False, "bn").convert("L"))
    assert a[70:150, 90:910].max() == 0 and a[720:830, 60:940].min() == 255


@pytest.mark.parametrize("colore", ["magico", "schiarisci", "grigi", "bn"])
def test_filtri_su_immagini_senza_carta(colore):
    import numpy as np
    for a in (np.zeros((300, 200, 3)), np.full((300, 200, 3), 255), np.random.default_rng(0).integers(0, 255, (300, 200, 3)),
              np.full((8, 5, 3), 120)):
        img = Image.fromarray(a.astype(np.uint8))
        assert ps.elabora(img, {"rotazione": 0}, None, True, colore).size == img.size


# ---- sfondi difficili: chiari quanto la carta, a trama o a quadri
def _tavolo_difficile(tipo, larg=1200, alt=1600):
    caso = np.random.default_rng(3)
    macchie = cv2.resize(caso.normal(0, 22, (alt // 14, larg // 14)).astype(np.float32), (larg, alt),
                         interpolation=cv2.INTER_CUBIC)[:, :, None]
    if tipo == "tappeto":
        return np.array([172, 160, 148]) + macchie
    if tipo == "granito":
        return np.array([150, 150, 152]) + caso.normal(0, 30, (alt, larg, 1))
    y, x = np.mgrid[0:alt, 0:larg]
    return np.array([225, 220, 215]) - (((x // 75) % 2 + (y // 75) % 2)[:, :, None] * np.array([20, 60, 65]))


def _foto_difficile(tipo, angoli):
    sfondo = _tavolo_difficile(tipo)
    alt, larg = sfondo.shape[:2]
    pagina = foglio().copy()
    h, w = pagina.shape[:2]
    pagina[:h // 5] = (165, 120, 35)                      # testata colorata, più scura dello sfondo
    m = cv2.getPerspectiveTransform(np.float32([(0, 0), (w, 0), (w, h), (0, h)]),
                                    np.float32([(x * larg, y * alt) for x, y in angoli]))
    sopra = cv2.warpPerspective(pagina, m, (larg, alt), flags=cv2.INTER_AREA) * 0.8
    maschera = cv2.warpPerspective(np.ones((h, w), np.float32), m, (larg, alt))[:, :, None]
    img = (sfondo * (1 - maschera) + sopra * maschera) * np.linspace(1, 0.7, larg)[None, :, None]
    return Image.fromarray(img.clip(0, 255).astype(np.uint8))


@pytest.mark.parametrize("angoli", [DRITTO, STORTO, PROSPETTIVA])
@pytest.mark.parametrize("tipo", ["tappeto", "granito", "tovaglia"])
def test_trova_il_foglio_su_sfondi_difficili(tipo, angoli):
    trovati = ps.trova_foglio(_foto_difficile(tipo, angoli))
    assert trovati is not None and errore(trovati, angoli) < (0.045 if tipo == "tovaglia" else 0.03)


@pytest.mark.parametrize("tipo", ["tappeto", "granito", "tovaglia"])
def test_sfondo_difficile_senza_foglio(tipo):
    assert ps.trova_foglio(Image.fromarray(_tavolo_difficile(tipo).clip(0, 255).astype(np.uint8))) is None


def test_foglio_intero_con_ombra_e_figure():
    for grigia in (False, True):
        assert ps.trova_foglio(_pagina_con_figure(grigia)[0]) is None
