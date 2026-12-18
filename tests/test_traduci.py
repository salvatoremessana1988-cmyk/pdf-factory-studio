"""Test di Traduci PDF (pdf_traduci.py) con un traduttore finto: non servono i modelli scaricati.
Il test con i modelli veri parte solo se sono già presenti sul computer."""
import io
import os
import sys

import pymupdf
import pytest
from PIL import Image

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import pdf_engine as pe  # noqa: E402
import pdf_traduci as pt  # noqa: E402
import lingue_traduzione as lt  # noqa: E402


class _ModelloFinto:
    """'Traduce' mettendo il testo in maiuscolo e segnando la direzione."""
    def __init__(self, da, a):
        self.da, self.a = da, a

    def traduci(self, frasi):
        return [f"{f.upper()} [{self.a}]" for f in frasi]


@pytest.fixture
def finto(monkeypatch):
    usati = []

    def carica(da, a):
        usati.append((da, a))
        return _ModelloFinto(da, a)
    monkeypatch.setattr(pt._Modello, "carica", staticmethod(carica))
    monkeypatch.setattr(pt, "modelli_mancanti", lambda da, a: [])
    return usati


def _pdf_prova(path):
    img = Image.new("RGB", (200, 120), (40, 120, 200))
    buf = io.BytesIO()
    img.save(buf, "PNG")
    doc = pymupdf.open()
    p = doc.new_page()
    p.draw_rect(pymupdf.Rect(0, 0, 595, 80), fill=(0.1, 0.2, 0.4), color=None)
    p.insert_text((40, 50), "Annual report", fontsize=24, color=(1, 1, 1))
    p.insert_textbox(pymupdf.Rect(40, 100, 300, 200),
                     "Our company had an excellent year. Sales grew a lot and the team worked hard.",
                     fontsize=11)
    p.insert_image(pymupdf.Rect(320, 100, 520, 220), stream=buf.getvalue())
    p.insert_text((40, 260), "Revenue", fontsize=11)
    p.insert_text((300, 260), "12,500", fontsize=11)
    doc.save(path)
    doc.close()
    return path


def test_percorso_passa_dall_inglese():
    assert pt.percorso("it", "en") == [("it", "en")]
    assert pt.percorso("en", "zh") == [("en", "zh")]
    assert pt.percorso("it", "fr") == [("it", "en"), ("en", "fr")]
    for da in lt.CODICI:
        for a in lt.CODICI:
            for coppia in pt.percorso(da, a):
                assert pt._url_modello(*coppia)


def test_lingue_e_modelli_italiano_opus():
    assert lt.CODICI == ["it", "en", "zh", "fr"]
    assert os.path.basename(pt._cartella_modello("en", "it")) == "opus_en_it"
    assert os.path.basename(pt._cartella_modello("en", "fr")) == "en_fr"
    assert pt._url_modello("it", "en").endswith("/modelli-traduzione/opus_it_en.zip")
    assert "github.com/salvatoremessana1988-cmyk/pdf-factory-studio/" in pt._url_modello("en", "it")
    assert pt._url_modello("en", "hi") is None and pt._url_modello("es", "en") is None


def test_modello_formato_opus(tmp_path, monkeypatch):
    """Formato OPUS-MT: source.spm/target.spm separati e "</s>" in fondo alla frase."""
    import types
    cartella = tmp_path / "opus_en_it"
    (cartella / "model").mkdir(parents=True)
    (cartella / "metadata.json").write_text("{}", encoding="utf-8")
    (cartella / "source.spm").write_text("x")
    (cartella / "target.spm").write_text("x")
    monkeypatch.setattr(pt, "_cartella_modello", lambda da, a: str(cartella))
    ricevuti = []

    class SP:
        def __init__(self, model_file):
            self.lato = os.path.basename(model_file)

        def encode(self, testo, out_type=str):
            return ["▁" + p for p in testo.split()]

        def decode(self, pezzi):
            assert self.lato == "target.spm"
            return "".join(pezzi).replace("▁", " ").strip()

    class Traduttore:
        def __init__(self, *a, **k):
            pass

        def translate_batch(self, token, **k):
            ricevuti.extend(token)
            return [types.SimpleNamespace(hypotheses=[["▁ciao", "▁mondo", "</s>"]]) for _ in token]

    monkeypatch.setitem(sys.modules, "sentencepiece", types.SimpleNamespace(SentencePieceProcessor=SP))
    monkeypatch.setitem(sys.modules, "ctranslate2", types.SimpleNamespace(Translator=Traduttore))
    m = pt._Modello("en", "it")
    assert m.traduci(["hello world"]) == ["ciao mondo"]
    assert ricevuti == [["▁hello", "▁world", "</s>"]]


def test_rileva_lingua():
    assert pt.rileva_lingua(["The company and the team are in the office"]) == "en"
    assert pt.rileva_lingua(["La società è cresciuta e il team non si è fermato per la crisi"]) == "it"
    assert pt.rileva_lingua(["Les clients de la société sont dans le bureau avec le directeur"]) == "fr"
    assert pt.rileva_lingua(["我们的公司今年表现很好"]) == "zh"


def test_frasi_e_numeri():
    assert pt._frasi("Prima frase. Seconda frase!") == ["Prima frase.", "Seconda frase!"]
    assert not pt._da_tradurre("12,500 €")
    assert pt._da_tradurre("Totale 12")


def test_mantieni_layout(tmp_path, finto):
    src = _pdf_prova(str(tmp_path / "in.pdf"))
    out = str(tmp_path / "out.pdf")
    esito = pt.translate_pdf(src, out, da="en", a="it", layout="mantieni")
    assert esito["paragrafi"] >= 3
    doc = pymupdf.open(out)
    testo = doc[0].get_text()
    assert "OUR COMPANY HAD" in testo and "[it]" in testo
    assert "Our company had" not in testo           # il testo originale è stato tolto
    assert "12,500" in testo                        # i numeri restano
    assert doc[0].get_images()                      # l'immagine resta
    # la colonna dei numeri non si è mossa
    assert abs(doc[0].search_for("12,500")[0].x0 - 300) < 3
    doc.close()


def test_passaggio_dall_inglese(tmp_path, finto):
    src = _pdf_prova(str(tmp_path / "in.pdf"))
    pt.translate_pdf(src, str(tmp_path / "out.pdf"), da="it", a="fr")
    assert finto == [("it", "en"), ("en", "fr")]


def test_solo_testo(tmp_path, finto):
    src = _pdf_prova(str(tmp_path / "in.pdf"))
    out = str(tmp_path / "out.pdf")
    pt.translate_pdf(src, out, da="auto", a="it", layout="solo_testo")
    doc = pymupdf.open(out)
    assert doc[0].rect.width == pytest.approx(595, abs=1)
    assert "ANNUAL REPORT [it]" in doc[0].get_text()
    assert not doc[0].get_images()
    doc.close()


def test_stessa_lingua_e_pdf_vuoto(tmp_path, finto):
    src = _pdf_prova(str(tmp_path / "in.pdf"))
    with pytest.raises(pe.PdfSuiteError):
        pt.translate_pdf(src, str(tmp_path / "a.pdf"), da="it", a="it")
    with pytest.raises(pe.PdfSuiteError):
        pt.translate_pdf(src, str(tmp_path / "b.pdf"), da="auto", a="en")   # già in inglese
    vuoto = pymupdf.open()
    vuoto.new_page()
    vuoto.save(str(tmp_path / "vuoto.pdf"))
    with pytest.raises(pe.PdfSuiteError):
        pt.translate_pdf(str(tmp_path / "vuoto.pdf"), str(tmp_path / "c.pdf"), da="en", a="it")


def test_annulla(tmp_path, finto):
    src = _pdf_prova(str(tmp_path / "in.pdf"))
    out = str(tmp_path / "out.pdf")

    def annulla(valore, messaggio):
        if valore > 0.3:
            raise pe.OperazioneAnnullata()
    with pytest.raises(pe.OperazioneAnnullata):
        pt.translate_pdf(src, out, da="en", a="it", progress_callback=annulla)
    assert not os.path.exists(out)


@pytest.mark.skipif(not pt._modello_presente("en", "it"), reason="modello en->it non scaricato")
def test_modello_vero(tmp_path):
    src = _pdf_prova(str(tmp_path / "in.pdf"))
    out = str(tmp_path / "out.pdf")
    pt.translate_pdf(src, out, da="en", a="it")
    testo = pymupdf.open(out)[0].get_text().lower()
    assert "azienda" in testo or "società" in testo


def test_pulizia_traduzione():
    assert pt._pulisci_traduzione("▁这是 一个 句子") == "这是一个句子"
    assert pt._pulisci_traduzione("Ciao▁mondo") == "Ciao mondo"
    assert pt._togli_aggiunte("October", "10月(半天会议)") == "10月"
    assert pt._togli_aggiunte("Room (A)", "Sala (A)") == "Sala (A)"


def test_segno_elenco_resta(tmp_path, finto):
    doc = pymupdf.open()
    p = doc.new_page()
    font = pymupdf.Font("cjk")   # font con il carattere "•"
    p.insert_font(fontname="F0", fontbuffer=font.buffer)
    p.insert_text((40, 80), "• Improve customer support", fontsize=11, fontname="F0")
    src = str(tmp_path / "in.pdf")
    doc.save(src)
    out = str(tmp_path / "out.pdf")
    pt.translate_pdf(src, out, da="en", a="it")
    assert "• IMPROVE CUSTOMER SUPPORT [it]" in pymupdf.open(out)[0].get_text()
