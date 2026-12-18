# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
"""Test di PDF in PowerPoint, PDF in Excel e Word/PowerPoint/Excel in PDF (v6.4)."""
import os
import sys

import pymupdf
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pdf_office  # noqa: E402
from pdf_engine import PdfSuiteError  # noqa: E402


@pytest.mark.parametrize("testo, valore, formato", [
    ("1.234,56", 1234.56, "#,##0.00"),
    ("1,234.56", 1234.56, "#,##0.00"),
    ("12%", 0.12, "0%"),
    ("€ 1.234,50", 1234.5, "#,##0.00 €"),
    ("(50)", -50, "0"),
    ("-4,5", -4.5, "0.0"),
    ("1.500", 1500, "#,##0"),
    ("2026", 2026, "0"),
])
def test_numeri_riconosciuti(testo, valore, formato):
    v, f = pdf_office.valore_cella(testo)
    assert v == pytest.approx(valore) and f == formato


@pytest.mark.parametrize("testo", ["007", "abc 12", "IT60X0542811101000000123456", "12/05/2026", "3 + 4"])
def test_testi_restano_testi(testo):
    assert pdf_office.valore_cella(testo) == (testo, None)


def _pdf_con_tabella(percorso):
    doc = pymupdf.open()
    p = doc.new_page()
    p.insert_text((72, 60), "Elenco prodotti", fontsize=16)
    righe = [("Prodotto", "Quantità", "Prezzo"), ("Mele", "10", "1,50"), ("Pere", "4", "2.300,00")]
    for r, riga in enumerate(righe):
        for c, testo in enumerate(riga):
            rect = pymupdf.Rect(72 + c * 120, 90 + r * 20, 192 + c * 120, 110 + r * 20)
            p.draw_rect(rect, color=(0, 0, 0), width=0.8)
            p.insert_text((rect.x0 + 4, rect.y1 - 6), testo, fontsize=10)
    doc.save(percorso)


def test_pdf_in_excel(tmp_path):
    import openpyxl
    pdf, xlsx = str(tmp_path / "t.pdf"), str(tmp_path / "t.xlsx")
    _pdf_con_tabella(pdf)
    esito = pdf_office.pdf_to_excel(pdf, xlsx)
    assert esito["celle"] >= 10 and esito["ocr"] == 0
    valori = [v for r in openpyxl.load_workbook(xlsx).active.iter_rows(values_only=True) for v in r if v is not None]
    assert "Elenco prodotti" in valori and "Prodotto" in valori
    assert 10 in valori and 1.5 in valori and 2300 in valori


def test_pdf_in_powerpoint(tmp_path):
    from pptx import Presentation
    pdf, pptx = str(tmp_path / "t.pdf"), str(tmp_path / "t.pptx")
    _pdf_con_tabella(pdf)
    esito = pdf_office.pdf_to_pptx(pdf, pptx)
    assert esito["pagine"] == 1 and esito["caselle"] >= 10
    prs = Presentation(pptx)
    testi = [sh.text_frame.text for sh in prs.slides[0].shapes if sh.has_text_frame]
    assert "Elenco prodotti" in testi and "Mele" in testi
    assert abs(prs.slide_width - int(595 * 12700)) < 12700


def _crea_documenti(cartella):
    import docx
    import openpyxl
    from pptx import Presentation
    d = docx.Document()
    d.add_heading("Titolo di prova", 1)
    d.add_paragraph("Paragrafo con testo normale.")
    d.add_paragraph("Punto elenco", style="List Bullet")
    t = d.add_table(rows=2, cols=2)
    t.style = "Table Grid"
    t.cell(0, 0).text = "Cella A"
    d.save(os.path.join(cartella, "doc.docx"))
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Mese", "Totale"])
    ws.append(["Gennaio", 1234.5])
    ws["B2"].number_format = "#,##0.00"
    wb.save(os.path.join(cartella, "foglio.xlsx"))
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "Diapositiva di prova"
    s.placeholders[1].text = "Primo punto"
    prs.save(os.path.join(cartella, "pres.pptx"))


@pytest.mark.parametrize("nome, attesi", [
    ("doc.docx", ["Titolo di prova", "Paragrafo con testo normale", "Punto elenco", "Cella A"]),
    ("foglio.xlsx", ["Mese", "Gennaio", "1.234,50"]),
    ("pres.pptx", ["Diapositiva di prova", "Primo punto"]),
])
def test_office_in_pdf_convertitore_interno(tmp_path, nome, attesi):
    _crea_documenti(str(tmp_path))
    uscita = str(tmp_path / (nome + ".pdf"))
    esito = pdf_office.office_to_pdf(str(tmp_path / nome), uscita, motori=("interno",))
    assert esito["motore"] == "interno" and esito["pagine"] >= 1
    with pymupdf.open(uscita) as d:
        testo = " ".join(p.get_text() for p in d)
    for a in attesi:
        assert a in testo, a


def test_formato_vecchio_senza_office(tmp_path):
    vecchio = tmp_path / "vecchio.ppt"
    vecchio.write_bytes(b"non e' un vero ppt")
    with pytest.raises(PdfSuiteError):
        pdf_office.office_to_pdf(str(vecchio), str(tmp_path / "x.pdf"), motori=("interno",))


def test_tipo_documento():
    assert pdf_office.tipo_documento("a.PPTX") == "powerpoint"
    assert pdf_office.tipo_documento("a.xls") == "excel"
    assert pdf_office.tipo_documento("a.docx") == "word"
    assert pdf_office.tipo_documento("a.pdf") is None


@pytest.mark.parametrize("nome", ["doc.docx", "foglio.xlsx", "pres.pptx"])
def test_anteprima_documenti_office(tmp_path, nome):
    # File salvati senza miniatura interna (come quelli fatti da altri programmi):
    # l'anteprima va comunque disegnata dall'app, non resta l'icona generica.
    _crea_documenti(str(tmp_path))
    img = pdf_office.miniatura_documento(str(tmp_path / nome), max_size=(150, 160))
    assert img is not None and max(img.size) >= 100
    assert img.convert("L").getextrema()[0] < 200   # c'è qualcosa di disegnato, non è bianca


def test_anteprima_csv(tmp_path):
    csv = tmp_path / "dati.csv"
    csv.write_text("Nome;Totale\nMario;12,5\n", encoding="utf-8")
    assert pdf_office.miniatura_documento(str(csv)) is not None
