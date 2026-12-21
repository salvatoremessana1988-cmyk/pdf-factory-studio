"""Test della lingua dell'interfaccia (italiano / inglese)."""
import ast
import os
import string
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import lingua  # noqa: E402
import pdf_engine as pe  # noqa: E402
from traduzioni_en import EN  # noqa: E402

CARTELLA = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FILE_INTERFACCIA = ["pdf_suite.py", "pdf_editor.py", "pdf_organizza.py", "pdf_engine.py", "pdf_traduci.py", "pdf_office.py",
                    "pdf_scansiona.py", "pdf_scansiona_ui.py", "pdf_firma.py", "pdf_firma_ui.py"]


@pytest.fixture
def inglese():
    lingua.imposta_lingua("en")
    yield
    lingua.imposta_lingua("it")


def _testi_tradotti_nel_codice():
    """Tutti i testi scritti direttamente dentro tr("...") nel codice."""
    testi = set()
    for nome in FILE_INTERFACCIA:
        with open(os.path.join(CARTELLA, nome), encoding="utf-8") as f:
            albero = ast.parse(f.read())
        for nodo in ast.walk(albero):
            if (isinstance(nodo, ast.Call) and getattr(nodo.func, "id", None) == "tr" and nodo.args
                    and isinstance(nodo.args[0], ast.Constant)):
                testi.add(nodo.args[0].value)
    return testi


def test_ogni_testo_ha_la_traduzione():
    mancanti = sorted(t for t in _testi_tradotti_nel_codice() if t not in EN)
    assert not mancanti, mancanti


def test_tabelle_tradotte():
    import pdf_suite
    for s in pdf_suite.STRUMENTI.values():
        for campo in ("nome", "badge", "desc", "titolo", "sottotitolo", "testo_tasto", "nota",
                      "titolo_sidebar", "testo_azione", "titolo_successo"):
            if s.get(campo):
                assert s[campo] in EN, s[campo]
    for _, nome in pe.LINGUE_OCR:
        assert nome in EN, nome


def test_stessi_segnaposto():
    for it, en in EN.items():
        a = {c[1] for c in string.Formatter().parse(it) if c[1]}
        b = {c[1] for c in string.Formatter().parse(en) if c[1]}
        assert a == b, it


def test_tr_italiano_e_inglese(inglese):
    assert lingua.tr("Unisci PDF") == "Merge PDF"
    assert lingua.tr("Pagina {n} di {tot}...", n=2, tot=5) == "Page 2 of 5..."
    assert lingua.originale("Fit to image") == "Adatta all'immagine"
    lingua.imposta_lingua("it")
    assert lingua.tr("Unisci PDF") == "Unisci PDF"
    assert lingua.tr("Pagina {n} di {tot}...", n=2, tot=5) == "Pagina 2 di 5..."


def test_scelta_ricordata(tmp_path, monkeypatch):
    monkeypatch.setattr(lingua, "PERCORSO_IMPOSTAZIONI", str(tmp_path / "PDFSuite" / "impostazioni.json"))
    monkeypatch.setattr(lingua, "lingua_di_sistema", lambda: "it")
    assert lingua.inizializza() == "it"          # primo avvio: lingua del sistema
    lingua.salva_lingua("en")
    lingua.imposta_lingua("it")
    assert lingua.inizializza() == "en"          # avvio successivo: la scelta salvata
    lingua.imposta_lingua("it")


def test_errori_del_motore_in_inglese(tmp_path, inglese):
    with pytest.raises(pe.PdfSuiteError, match="Select at least two PDFs"):
        pe.merge_pdfs([], str(tmp_path / "x.pdf"))
