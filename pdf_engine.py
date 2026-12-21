# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
import os
import sys
import io
import re
import contextlib
import shutil
import secrets
import logging
import tempfile
import urllib.request
import docx
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from PIL import Image, ImageOps
import pymupdf

try:
    import pillow_heif
    pillow_heif.register_heif_opener()      # foto HEIC degli iPhone
except Exception:
    pillow_heif = None

from lingua import tr

# Directory per i file linguistici di Tesseract (compatibile con PyInstaller e sorgente)
if getattr(sys, "frozen", False):
    BUNDLE_DIR = getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
    EXE_DIR = os.path.dirname(sys.executable)
    bundle_tess = os.path.join(BUNDLE_DIR, "tessdata")
    exe_tess = os.path.join(EXE_DIR, "tessdata")
    if os.path.exists(bundle_tess):
        TESSDATA_DIR = bundle_tess
    else:
        TESSDATA_DIR = exe_tess
    APP_DIR = EXE_DIR
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
    TESSDATA_DIR = os.path.join(APP_DIR, "tessdata")

try:
    os.makedirs(TESSDATA_DIR, exist_ok=True)
except OSError:
    pass  # cartella non scrivibile (es. dentro l'app su Mac): le lingue sono già incluse

# =========================================================================
# LOG, ERRORI E ANNULLAMENTO
# =========================================================================

logger = logging.getLogger("pdf_suite")


def _cartella_dati_utente():
    """Cartella del log: %LOCALAPPDATA%\\PDFSuite su Windows, ~/Library/Logs/PDFSuite su Mac."""
    if sys.platform == "darwin":
        return os.path.join(os.path.expanduser("~"), "Library", "Logs", "PDFSuite")
    base = os.environ.get("LOCALAPPDATA")
    if base:
        return os.path.join(base, "PDFSuite")
    return os.path.join(os.path.expanduser("~"), ".pdfsuite")


LOG_PATH = os.path.join(_cartella_dati_utente(), "pdf_suite.log")


def setup_logging():
    """Scrive il log su file (l'exe non ha console, quindi senza log gli errori sparirebbero)."""
    if logger.handlers:
        return LOG_PATH
    try:
        from logging.handlers import RotatingFileHandler
        os.makedirs(os.path.dirname(LOG_PATH), exist_ok=True)
        handler = RotatingFileHandler(LOG_PATH, maxBytes=1_000_000, backupCount=2, encoding="utf-8")
        handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
        logger.addHandler(handler)
    except Exception:
        logger.addHandler(logging.StreamHandler())
    logger.setLevel(logging.INFO)
    return LOG_PATH


class PdfSuiteError(Exception):
    """Errore con un messaggio già comprensibile da mostrare all'utente."""


class OperazioneAnnullata(Exception):
    """Sollevata dal callback di avanzamento quando l'utente preme Annulla."""


def _avanza(progress_callback, valore, messaggio):
    if progress_callback:
        progress_callback(valore, messaggio)


def _scrive_in_sicurezza(argomento="output_path", salta=None):
    """
    Decoratore: la funzione scrive in un file temporaneo nella stessa cartella della destinazione,
    che sostituisce la destinazione solo a lavoro finito. Così:
    - si può salvare sopra il file di partenza (PyMuPDF non può riscrivere il file che ha aperto);
    - se c'è un errore o si annulla a metà, un file che esisteva già resta intatto.
    'salta(argomenti)' -> True quando la destinazione è una cartella (es. "Dividi" pagina per pagina).
    """
    import functools
    import inspect

    def decoratore(funzione):
        firma = inspect.signature(funzione)

        @functools.wraps(funzione)
        def avvolta(*args, **kwargs):
            legati = firma.bind(*args, **kwargs)
            legati.apply_defaults()
            if salta and salta(legati.arguments):
                return funzione(*legati.args, **legati.kwargs)
            finale = os.path.abspath(legati.arguments[argomento])
            cartella = os.path.dirname(finale)
            os.makedirs(cartella, exist_ok=True)
            estensione = os.path.splitext(finale)[1] or ".tmp"
            fd, temporaneo = tempfile.mkstemp(prefix=".~pdfsuite_", suffix=estensione, dir=cartella)
            os.close(fd)
            legati.arguments[argomento] = temporaneo
            try:
                risultato = funzione(*legati.args, **legati.kwargs)
                os.replace(temporaneo, finale)
            except BaseException:
                try:
                    os.remove(temporaneo)
                except OSError:
                    pass
                raise
            return risultato
        return avvolta
    return decoratore


TESSDATA_URLS = {
    "ita": "https://raw.githubusercontent.com/tesseract-ocr/tessdata_fast/main/ita.traineddata",
    "eng": "https://raw.githubusercontent.com/tesseract-ocr/tessdata_fast/main/eng.traineddata",
    "spa": "https://raw.githubusercontent.com/tesseract-ocr/tessdata_fast/main/spa.traineddata",
    "fra": "https://raw.githubusercontent.com/tesseract-ocr/tessdata_fast/main/fra.traineddata",
    "deu": "https://raw.githubusercontent.com/tesseract-ocr/tessdata_fast/main/deu.traineddata",
    "osd": "https://raw.githubusercontent.com/tesseract-ocr/tessdata_fast/main/osd.traineddata",
}

def ensure_tessdata(lang="ita", progress_callback=None):
    """Verifica che il modello di lingua per OCR sia presente; se assente prova a scaricarlo."""
    dest_path = os.path.join(TESSDATA_DIR, f"{lang}.traineddata")
    if os.path.exists(dest_path) and os.path.getsize(dest_path) > 1000:
        return dest_path

    url = TESSDATA_URLS.get(lang)
    if not url:
        raise PdfSuiteError(tr("Lingua OCR non supportata: {lingua}", lingua=lang))

    try:
        if progress_callback:
            progress_callback(0.05, tr("Download dati OCR ({lingua})...", lingua=lang.upper()))
        os.makedirs(TESSDATA_DIR, exist_ok=True)
        urllib.request.urlretrieve(url, dest_path)
    except OperazioneAnnullata:
        raise
    except Exception as e:
        logger.warning("Impossibile scaricare %s.traineddata: %s", lang, e)
        if os.path.exists(dest_path) and os.path.getsize(dest_path) <= 1000:
            try:
                os.remove(dest_path)
            except Exception:
                pass
        raise PdfSuiteError(
            tr("Manca il file della lingua OCR '{lingua}' e non è stato possibile scaricarlo "
               "(controlla la connessione a Internet).\n\nCartella: {cartella}", lingua=lang, cartella=TESSDATA_DIR)
        )

    return dest_path


# =========================================================================
# PDF PROTETTI DA PASSWORD
# =========================================================================

def pdf_apribile(pdf_path):
    """False se il file non è un PDF leggibile (danneggiato, vuoto o con un'altra estensione)."""
    try:
        with pymupdf.open(pdf_path) as doc:
            return bool(doc.is_pdf) and (bool(doc.needs_pass) or len(doc) > 0)
    except Exception:
        return False


def pdf_needs_password(pdf_path):
    """True se il PDF è cifrato e serve una password per aprirlo."""
    try:
        with pymupdf.open(pdf_path) as doc:
            return bool(doc.needs_pass)
    except Exception:
        return False


def decrypt_pdf_to_temp(pdf_path, password):
    """
    Apre un PDF protetto con la password e ne salva una copia senza protezione in una
    cartella temporanea, con lo stesso nome del file originale. Restituisce il nuovo percorso.
    """
    doc = pymupdf.open(pdf_path)
    try:
        if doc.needs_pass and not doc.authenticate(password or ""):
            raise PdfSuiteError(tr("Password errata."))
        temp_dir = tempfile.mkdtemp(prefix="pdfsuite_")
        _segna_proprietario(temp_dir)
        out_path = os.path.join(temp_dir, os.path.basename(pdf_path))
        doc.save(out_path, encryption=pymupdf.PDF_ENCRYPT_NONE)
        return out_path
    finally:
        doc.close()


# Le copie sbloccate dei PDF con password stanno in cartelle temporanee "pdfsuite_*" che l'app
# cancella alla chiusura. Se l'app si chiude male, al prossimo avvio si cancellano quelle rimaste.
_FILE_PROPRIETARIO = ".pid"


def _segna_proprietario(cartella):
    try:
        with open(os.path.join(cartella, _FILE_PROPRIETARIO), "w") as f:
            f.write(str(os.getpid()))
    except OSError:
        pass


def _processo_attivo(pid):
    if pid == os.getpid():
        return True
    try:
        if sys.platform == "win32":
            import ctypes
            kernel32 = ctypes.windll.kernel32
            handle = kernel32.OpenProcess(0x1000, False, pid)   # PROCESS_QUERY_LIMITED_INFORMATION
            if not handle:
                return False
            try:
                codice = ctypes.c_ulong()
                kernel32.GetExitCodeProcess(handle, ctypes.byref(codice))
                return codice.value == 259                     # STILL_ACTIVE
            finally:
                kernel32.CloseHandle(handle)
        os.kill(pid, 0)
        return True
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    except Exception:
        return True    # nel dubbio non si cancella nulla


def pulisci_temporanei_orfani(eta_minima_s=3600):
    """Cancella le cartelle temporanee dell'app lasciate da avvii chiusi male.
    Con il file .pid: solo se quel processo non c'è più. Senza: solo se più vecchie di un'ora."""
    import time
    base = tempfile.gettempdir()
    try:
        nomi = os.listdir(base)
    except OSError:
        return 0
    tolte = 0
    for nome in nomi:
        if not nome.startswith("pdfsuite_"):
            continue
        percorso = os.path.join(base, nome)
        if not os.path.isdir(percorso):
            continue
        try:
            marcatore = os.path.join(percorso, _FILE_PROPRIETARIO)
            if os.path.exists(marcatore):
                with open(marcatore) as f:
                    orfana = not _processo_attivo(int(f.read().strip() or 0))
            else:
                orfana = time.time() - os.path.getmtime(percorso) > eta_minima_s
            if orfana:
                shutil.rmtree(percorso, ignore_errors=True)
                tolte += 1
        except Exception:
            continue
    return tolte


# Permessi di un PDF che "Proteggi PDF" può togliere e "Sblocca PDF" sa riconoscere
_PERMESSI_TUTTI = (pymupdf.PDF_PERM_PRINT | pymupdf.PDF_PERM_PRINT_HQ | pymupdf.PDF_PERM_COPY
                   | pymupdf.PDF_PERM_MODIFY | pymupdf.PDF_PERM_ANNOTATE | pymupdf.PDF_PERM_FORM
                   | pymupdf.PDF_PERM_ACCESSIBILITY | pymupdf.PDF_PERM_ASSEMBLE)


def info_protezione(pdf_path, password=None):
    """
    Descrive le protezioni di un PDF:
    - password_apertura: serve una password per aprirlo
    - cifrato: il file è cifrato (con o senza password di apertura)
    - blocchi: limiti attivi tra "stampa", "copia", "modifica" (vuoto se non si conoscono)
    """
    esito = {"password_apertura": False, "cifrato": False, "blocchi": []}
    with pymupdf.open(pdf_path) as doc:
        if doc.needs_pass:
            esito["password_apertura"] = True
            esito["cifrato"] = True
            if not password or not doc.authenticate(password):
                return esito
        esito["cifrato"] = esito["cifrato"] or bool((doc.metadata or {}).get("encryption"))
        if esito["cifrato"]:
            permessi = doc.permissions
            if not permessi & pymupdf.PDF_PERM_PRINT:
                esito["blocchi"].append("stampa")
            if not permessi & pymupdf.PDF_PERM_COPY:
                esito["blocchi"].append("copia")
            if not permessi & (pymupdf.PDF_PERM_MODIFY | pymupdf.PDF_PERM_ANNOTATE | pymupdf.PDF_PERM_ASSEMBLE):
                esito["blocchi"].append("modifica")
    return esito


@_scrive_in_sicurezza()
def unlock_pdf(input_path, output_path, password=None, progress_callback=None):
    """
    Salva una copia del PDF senza password di apertura e senza limiti su stampa, copia
    e modifica. I limiti si tolgono senza password; per la password di apertura serve
    quella giusta (non si tenta di indovinarla). Restituisce le protezioni trovate.
    """
    _avanza(progress_callback, 0.1, tr("Lettura delle protezioni..."))
    esito = info_protezione(input_path, password)
    doc = pymupdf.open(input_path)
    try:
        if doc.needs_pass:
            if not password:
                raise PdfSuiteError(tr("'{nome}' è protetto da password.", nome=os.path.basename(input_path)))
            if not doc.authenticate(password):
                raise PdfSuiteError(tr("Password errata."))
        _avanza(progress_callback, 0.5, tr("Rimozione delle protezioni..."))
        doc.save(output_path, encryption=pymupdf.PDF_ENCRYPT_NONE, garbage=3, deflate=True)
    finally:
        doc.close()
    _avanza(progress_callback, 1.0, tr("PDF sbloccato!"))
    return esito


MAX_PASSWORD = 40        # oltre, la libreria PDF non la accetta


@_scrive_in_sicurezza()
def protect_pdf(input_path, output_path, password, blocca_stampa=False, blocca_copia=False,
                progress_callback=None):
    """
    Salva una copia del PDF che si apre solo con la password (crittografia AES a 256 bit).
    Se richiesto, blocca anche la stampa e/o la copia del testo.
    """
    if not password:
        raise PdfSuiteError(tr("Scrivi una password."))
    if len(password) > MAX_PASSWORD:
        raise PdfSuiteError(tr("La password può avere al massimo 40 caratteri."))
    permessi = _PERMESSI_TUTTI
    if blocca_stampa:
        permessi &= ~(pymupdf.PDF_PERM_PRINT | pymupdf.PDF_PERM_PRINT_HQ)
    if blocca_copia:
        permessi &= ~pymupdf.PDF_PERM_COPY
    # Con dei limiti la password "del proprietario" deve essere diversa, altrimenti chi apre
    # il file con la password avrebbe comunque tutti i permessi
    proprietario = secrets.token_urlsafe(24) if (blocca_stampa or blocca_copia) else password
    _avanza(progress_callback, 0.2, tr("Applicazione della password..."))
    doc = _open_pdf(input_path)
    try:
        doc.save(output_path, encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw=password,
                 owner_pw=proprietario, permissions=permessi, garbage=3, deflate=True)
    finally:
        doc.close()
    _avanza(progress_callback, 0.9, tr("Verifica del file protetto..."))
    with pymupdf.open(output_path) as controllo:
        if not controllo.needs_pass or not controllo.authenticate(password):
            raise PdfSuiteError(tr("Non è stato possibile proteggere il PDF."))
    _avanza(progress_callback, 1.0, tr("PDF protetto!"))


def _open_pdf(pdf_path):
    """Apre un PDF con PyMuPDF dando un messaggio chiaro se è protetto o danneggiato."""
    if isinstance(pdf_path, str) and not os.path.isfile(pdf_path):
        raise PdfSuiteError(tr("File non trovato: {nome}", nome=os.path.basename(pdf_path)))
    try:
        doc = pymupdf.open(pdf_path)
    except Exception as e:
        raise PdfSuiteError(tr("Impossibile aprire '{nome}': il file è danneggiato o non è un PDF.",
                               nome=os.path.basename(pdf_path)) + f"\n({e})")
    if doc.needs_pass:
        doc.close()
        raise PdfSuiteError(tr("'{nome}' è protetto da password.", nome=os.path.basename(pdf_path)))
    return doc


def get_pdf_info(pdf_path):
    """Restituisce informazioni di base sul PDF: pagine, dimensione, presenza scansione, grafica vettoriale."""
    try:
        doc = pymupdf.open(pdf_path)
        total_pages = len(doc)
        size_bytes = os.path.getsize(pdf_path)
        size_mb = size_bytes / (1024 * 1024)

        # Analizza le prime 3 pagine per determinare se è scansionato o un modulo complesso
        sample_pages = min(total_pages, 3)
        total_chars = 0
        total_drawings = 0
        con_testo = senza_testo = 0
        for i in range(sample_pages):
            p = doc[i]
            text = p.get_text()
            total_chars += len(text.strip())
            disegni = len(p.get_drawings())
            total_drawings += disegni
            if _pagina_ha_testo(p, _pagina_scansionata(p)):
                con_testo += 1
            elif disegni >= 25 or p.get_images():
                senza_testo += 1

        avg_chars = total_chars / max(sample_pages, 1)
        avg_drawings = total_drawings / max(sample_pages, 1)
        is_scanned = senza_testo > 0 and con_testo == 0   # solo immagini: poco testo vero non basta
        has_vectors = avg_drawings >= 25  # Più di 25 elementi vettoriali = modulo, tabella o form ufficiale

        doc.close()

        return {
            "pages": total_pages,
            "size_mb": size_mb,
            "is_scanned": is_scanned,
            "has_vectors": has_vectors,
            "avg_chars": avg_chars,
            "avg_drawings": avg_drawings
        }
    except Exception as e:
        return {"pages": 0, "size_mb": 0, "is_scanned": False, "has_vectors": False, "error": str(e)}


def generate_thumbnail(pdf_path, page_num=0, max_size=(160, 220)):
    """Genera una miniatura PIL.Image della pagina del PDF."""
    try:
        doc = pymupdf.open(pdf_path)
        if len(doc) == 0:
            doc.close()
            return None
        page = doc[min(page_num, len(doc) - 1)]
        # Render a 96 DPI per anteprima rapida e nitida
        pix = page.get_pixmap(dpi=96)
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        doc.close()
        img.thumbnail(max_size, Image.Resampling.LANCZOS)
        return img
    except Exception:
        return None


def generate_image_thumbnail(image_path, max_size=(160, 220)):
    """Genera una miniatura PIL.Image per un file immagine, come apparirà nel PDF:
    raddrizzata secondo i dati EXIF del telefono e con la trasparenza su sfondo bianco."""
    try:
        img = _carica_immagine_corretta(image_path)
        img.thumbnail(max_size, Image.Resampling.LANCZOS)
        return img
    except Exception:
        return None


# =========================================================================
# MOTORE DI CONVERSIONE PDF IN WORD CON OCR AVANZATO
# =========================================================================

def _clean_ocr_paragraph(text):
    """Pulisce il testo OCR ricomponendo parole spezzate e a capo."""
    if not text:
        return ""
    # Ricongiungi parole con trattino a fine riga: es. "impor-\ntante" -> "importante"
    cleaned = re.sub(r'(\w+)-\n(\w+)', r'\1\2', text)
    # Sostituisci singoli ritorni a capo con spazio, ma conserva doppi a capo
    paragraphs = cleaned.split("\n\n")
    cleaned_paras = []
    for p in paragraphs:
        lines = [line.strip() for line in p.split("\n") if line.strip()]
        if lines:
            cleaned_paras.append(" ".join(lines))
    return "\n".join(cleaned_paras)


def convert_pdf_to_word_ocr(input_pdf, output_docx, lang="ita", progress_callback=None):
    """
    Converte un PDF scansionato o basato su immagini in un file Word (.docx)
    completamente editabile tramite OCR di Tesseract/MuPDF, preservando paragrafi e tabelle.
    """
    ensure_tessdata(lang, progress_callback)
    
    doc_word = docx.Document()
    # Imposta margini standard (2 cm)
    for section in doc_word.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    pdf = _open_pdf(input_pdf)
    total_pages = len(pdf)
    tessdata = os.path.abspath(TESSDATA_DIR)
    ocr_doc = None

    try:
        for page_idx in range(total_pages):
            percent = (page_idx / total_pages) * 0.85
            messaggio = tr("Riconoscimento OCR pagina {n} di {tot}...", n=page_idx + 1, tot=total_pages)
            _avanza(progress_callback, percent, messaggio)

            page = pdf[page_idx]
            if page_idx > 0:
                doc_word.add_page_break()

            # Pagine messe di traverso o sottosopra: si girano prima del riconoscimento
            try:
                giro = rileva_rotazione(page, lang, tessdata, progress_callback, percent, messaggio)
            except OperazioneAnnullata:
                raise
            except Exception as e:
                logger.warning("Verso della pagina %d non rilevato: %s", page_idx + 1, e)
                giro = 0
            if giro:
                page.set_rotation((page.rotation + giro) % 360)
            if _pagina_scansionata(page):
                _raddrizza_pagina(page)
                angolo = rileva_inclinazione(page)
                if angolo:
                    _ridisegna_scansione(page, angolo)
            _avanza(progress_callback, percent, messaggio)

            # Render pagina a 200 DPI per ottima precisione OCR
            pix, linee = _senza_griglie(page.get_pixmap(dpi=200), 200)
            pix.set_dpi(200, 200)
            if ocr_doc is not None:
                ocr_doc.close()
                ocr_doc = None
            try:
                ocr_pdf_bytes = pix.pdfocr_tobytes(language=lang, tessdata=tessdata)
                ocr_doc = pymupdf.open("pdf", ocr_pdf_bytes)
                active_page = ocr_doc[0]
                _disegna_griglia(active_page, linee)
            except Exception as e:
                # Fallback alla pagina corrente se OCR fallisce
                logger.warning("OCR non riuscito a pagina %d: %s", page_idx + 1, e)
                active_page = page

            # Rileva eventuali tabelle sulla pagina
            tables = []
            try:
                tab_finder = active_page.find_tables()
                tables = list(tab_finder.tables)
            except Exception:
                tables = []

            table_rects = [t.bbox for t in tables]

            # Estrai i blocchi di testo
            blocks = active_page.get_text("blocks")
            non_table_blocks = []
            for b in blocks:
                # b: (x0, y0, x1, y1, text, block_no, block_type)
                if b[6] != 0:  # non testo
                    continue
                b_rect = pymupdf.Rect(b[:4])
                in_table = False
                for t_rect in table_rects:
                    if pymupdf.Rect(t_rect).intersects(b_rect):
                        in_table = True
                        break
                if not in_table and b[4].strip():
                    non_table_blocks.append(b)

            # Unisci blocchi e tabelle ordinati per coordinata verticale Y (dall'alto in basso)
            items = []
            for b in non_table_blocks:
                items.append(("text", b[1], b))
            for t in tables:
                items.append(("table", t.bbox[1], t))
            items.sort(key=lambda x: x[1])

            # Se non sono stati trovati blocchi strutturati, estrai testo raw
            if not items:
                raw_text = active_page.get_text()
                if raw_text.strip():
                    for paragraph_text in raw_text.split("\n\n"):
                        p_clean = paragraph_text.strip()
                        if p_clean:
                            p = doc_word.add_paragraph(p_clean)
                            p.paragraph_format.space_after = Pt(6)
                continue

            for item_type, y0, data in items:
                if item_type == "text":
                    raw_text = data[4].strip()
                    if not raw_text:
                        continue
                    cleaned = _clean_ocr_paragraph(raw_text)
                    for paragraph_str in cleaned.split("\n"):
                        if not paragraph_str.strip():
                            continue
                        p = doc_word.add_paragraph()
                        p.paragraph_format.space_after = Pt(5)
                        p.paragraph_format.space_before = Pt(2)
                        p.paragraph_format.line_spacing = 1.15

                        run = p.add_run(paragraph_str)
                        box_height = data[3] - data[1]
                        lines_count = max(len(paragraph_str) // 80 + 1, 1)
                        avg_h = box_height / lines_count

                        # Riconosci titoli in base all'altezza o testo in maiuscolo
                        if avg_h > 18 or (len(paragraph_str) < 60 and paragraph_str.isupper()):
                            run.bold = True
                            run.font.size = Pt(13)
                        elif avg_h > 14:
                            run.bold = True
                            run.font.size = Pt(11.5)
                        else:
                            run.font.size = Pt(10.5)
                        run.font.name = "Calibri"

                elif item_type == "table":
                    matrix = data.extract()
                    if not matrix or len(matrix) == 0:
                        continue
                    num_rows = len(matrix)
                    num_cols = max(len(row) for row in matrix)

                    word_tbl = doc_word.add_table(rows=num_rows, cols=num_cols)
                    word_tbl.style = "Table Grid"
                    word_tbl.autofit = True

                    for r_idx, row in enumerate(matrix):
                        for c_idx in range(num_cols):
                            val = row[c_idx] if c_idx < len(row) else ""
                            cell = word_tbl.cell(r_idx, c_idx)
                            cell.text = str(val).strip() if val else ""

                            # Stile per riga intestazione
                            if r_idx == 0:
                                try:
                                    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F1F3F5"/>')
                                    cell._tc.get_or_add_tcPr().append(shd)
                                except Exception:
                                    pass
                                for cp in cell.paragraphs:
                                    for cr in cp.runs:
                                        cr.bold = True
                                        cr.font.size = Pt(10)
                                        cr.font.name = "Calibri"
                            else:
                                for cp in cell.paragraphs:
                                    for cr in cp.runs:
                                        cr.font.size = Pt(9.5)
                                        cr.font.name = "Calibri"

                    p_spacer = doc_word.add_paragraph()
                    p_spacer.paragraph_format.space_before = Pt(0)
                    p_spacer.paragraph_format.space_after = Pt(4)

        _avanza(progress_callback, 0.92, tr("Salvataggio file Word..."))
        doc_word.save(output_docx)
    finally:
        if ocr_doc is not None:
            ocr_doc.close()
        pdf.close()

    if progress_callback:
        progress_callback(1.0, tr("Conversione completata!"))


def clean_xml_string(s):
    """Rimuove caratteri di controllo non validi in XML 1.0 ed effettua l'escape dei caratteri speciali."""
    if not s:
        return ""
    cleaned = "".join(ch for ch in s if ch in "\t\n\r" or 0x20 <= ord(ch) <= 0x10FFFF)
    return cleaned.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def int_to_hex_color(c):
    """Converte un intero RGB di PyMuPDF in esadecimale RRGGBB."""
    if not c:
        return "000000"
    r = (c >> 16) & 0xFF
    g = (c >> 8) & 0xFF
    b = c & 0xFF
    return f"{r:02X}{g:02X}{b:02X}"


# =========================================================================
# MOTORE "ALTA FEDELTA'" (sfondo originale + caselle di testo modificabili)
# =========================================================================

# Font Word usati per ricreare il testo e relativi file per misurarne la larghezza.
# Su Windows si usano i font di sistema; altrove i font Liberation, che hanno le stesse metriche.
_FONT_FILES = {
    ("Arial", False): [r"C:\Windows\Fonts\arial.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"],
    ("Arial", True): [r"C:\Windows\Fonts\arialbd.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"],
    ("Courier New", False): [r"C:\Windows\Fonts\cour.ttf", "/usr/share/fonts/truetype/liberation/LiberationMono-Regular.ttf"],
    ("Courier New", True): [r"C:\Windows\Fonts\courbd.ttf", "/usr/share/fonts/truetype/liberation/LiberationMono-Bold.ttf"],
    ("Times New Roman", False): [r"C:\Windows\Fonts\times.ttf", "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf"],
    ("Times New Roman", True): [r"C:\Windows\Fonts\timesbd.ttf", "/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf"],
}

# Su Mac i font Microsoft stanno in Supplemental (o in /Library/Fonts se c'è Office)
for _chiave, _percorsi in {
    ('Arial', False): ['/System/Library/Fonts/Supplemental/Arial.ttf', '/Library/Fonts/Arial.ttf'],
    ('Arial', True): ['/System/Library/Fonts/Supplemental/Arial Bold.ttf', '/Library/Fonts/Arial Bold.ttf'],
    ('Courier New', False): ['/System/Library/Fonts/Supplemental/Courier New.ttf', '/Library/Fonts/Courier New.ttf'],
    ('Courier New', True): ['/System/Library/Fonts/Supplemental/Courier New Bold.ttf', '/Library/Fonts/Courier New Bold.ttf'],
    ('Times New Roman', False): ['/System/Library/Fonts/Supplemental/Times New Roman.ttf', '/Library/Fonts/Times New Roman.ttf'],
    ('Times New Roman', True): ['/System/Library/Fonts/Supplemental/Times New Roman Bold.ttf', '/Library/Fonts/Times New Roman Bold.ttf'],
}.items():
    _FONT_FILES[_chiave] = _FONT_FILES[_chiave][:1] + _percorsi + _FONT_FILES[_chiave][1:]

# Distanza tra il bordo superiore della casella e la linea di base del testo in Word,
# in multipli della dimensione del carattere (interlinea singola, calibrata esportando da Word).
_BASELINE_OFFSET = {"Arial": 0.945, "Courier New": 0.873, "Times New Roman": 0.931}

_measure_font_cache = {}


def _word_font_family(pdf_font_name):
    """Sceglie il font Word più simile a quello usato nel PDF."""
    f = (pdf_font_name or "").lower()
    if "courier" in f or "mono" in f or "consol" in f or "ocr" in f:
        return "Courier New"
    if "times" in f or ("serif" in f and "sans" not in f) or "garamond" in f or "georgia" in f:
        return "Times New Roman"
    return "Arial"


def _span_is_bold(s):
    name = s["font"].lower()
    return bool(s["flags"] & 16) or "bold" in name or "black" in name or "heavy" in name


def _span_is_italic(s):
    name = s["font"].lower()
    return bool(s["flags"] & 2) or "italic" in name or "oblique" in name


def _measure_text_width(text, size_pt, family, bold):
    """Larghezza (in punti) che il testo occuperà in Word con il font scelto."""
    key = (family, bold)
    if key not in _measure_font_cache:
        font = None
        try:
            from PIL import ImageFont
            for path in _FONT_FILES.get(key, []):
                if os.path.exists(path):
                    font = ImageFont.truetype(path, size=100)
                    break
        except Exception:
            font = None
        _measure_font_cache[key] = font
    font = _measure_font_cache[key]
    if font is None:
        factor = 0.6 if family == "Courier New" else 0.52
        return len(text) * size_pt * factor
    return font.getlength(text) * size_pt / 100.0


def _group_line_spans(spans):
    """
    Divide una riga del PDF in pezzi da mettere in caselle separate:
    si spezza quando cambia la linea di base (apici, pedici) o quando c'è un grande
    spazio orizzontale (campi diversi di un modulo sulla stessa riga).
    """
    groups = []
    current = []
    for s in spans:
        if not s["text"]:
            continue
        if current:
            prev = current[-1]
            same_baseline = abs(s["origin"][1] - prev["origin"][1]) <= 0.5
            gap = s["bbox"][0] - prev["bbox"][2]
            big_gap = gap > max(s["size"], prev["size"]) * 2.5
            if not same_baseline or big_gap:
                groups.append(current)
                current = []
        current.append(s)
    if current:
        groups.append(current)

    result = []
    for g in groups:
        # Togli gli spazi vuoti all'inizio e alla fine del gruppo
        idx = [i for i, s in enumerate(g) if s["text"].strip()]
        if idx:
            result.append(g[idx[0]: idx[-1] + 1])
    return result


def _is_line_reproducible(line):
    """Le righe ruotate o con caratteri non decodificabili restano nello sfondo come immagine."""
    dx, dy = line.get("dir", (1, 0))
    if abs(dy) > 0.01 or dx < 0:
        return False
    text = "".join(s["text"] for s in line["spans"])
    if "\ufffd" in text:
        return False
    return True


def _render_background_without_text(doc_pdf, page_idx, lines_to_remove, dpi=200):
    """
    Renderizza la pagina originale togliendo solo il testo che verrà ricreato in Word.
    Grafica, sfumature, loghi e immagini restano identici all'originale.
    """
    temp_pdf = pymupdf.open()
    temp_pdf.insert_pdf(doc_pdf, from_page=page_idx, to_page=page_idx)
    clean_page = temp_pdf[0]
    for bbox in lines_to_remove:
        clean_page.add_redact_annot(pymupdf.Rect(bbox), fill=False)
    clean_page.apply_redactions(
        images=pymupdf.PDF_REDACT_IMAGE_NONE,
        graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
        text=pymupdf.PDF_REDACT_TEXT_REMOVE,
    )
    pix = clean_page.get_pixmap(dpi=dpi)
    temp_pdf.close()
    return pix


def _raddrizza_pagina(page):
    """Toglie la rotazione lasciando la pagina come la si vede, anche se è ritagliata (CropBox)."""
    if not page.rotation:
        return
    cb, mb = page.cropbox, page.mediabox
    if abs(cb.width - mb.width) > 0.01 or abs(cb.height - mb.height) > 0.01:
        # remove_rotation ragiona solo sul foglio intero: la parte visibile diventa il foglio
        page.set_mediabox(pymupdf.Rect(cb.x0, mb.y1 - cb.y1, cb.x1, mb.y1 - cb.y0))
    page.remove_rotation()


def _pdf_senza_rotazioni(doc):
    """
    Applica la rotazione alle pagine ruotate (pagine diritte, rotazione 0): così testo, sfondo
    e pagina Word usano tutti le stesse coordinate della pagina come la si vede. Cambia solo
    il documento in memoria.
    """
    for pno in range(len(doc)):
        if doc[pno].rotation:
            _raddrizza_pagina(doc[pno])
    return doc


def convert_pdf_to_word_high_fidelity(input_pdf, output_docx, progress_callback=None):
    """
    Converte un PDF complesso (modelli fiscali come 730/Unico, fatture, moduli, tabelle dense)
    in un documento Word (.docx) il più possibile identico all'originale:
    1. Lo sfondo è la pagina originale renderizzata a 200 DPI senza il testo (grafica, loghi,
       sfumature e colori restano quelli veri), ancorato dietro al testo.
    2. Ogni riga di testo è in una casella di testo trasparente posizionata rispetto alla pagina,
       con la linea di base allineata a quella del PDF e la larghezza adattata al font Word.
    3. Il testo è selezionabile e modificabile in Word, senza testo duplicato sotto.
    """
    doc_pdf = _pdf_senza_rotazioni(_open_pdf(input_pdf))
    total_pages = len(doc_pdf)

    doc_word = docx.Document()

    # Cartella temporanea di sistema (non sporca la cartella di destinazione, es. OneDrive)
    temp_dir = tempfile.mkdtemp(prefix="pdfsuite_bg_")
    created_images = []
    shape_id = 0

    try:
        for page_idx in range(total_pages):
            if progress_callback:
                progress_callback(page_idx / total_pages * 0.9, tr("Elaborazione fedele pagina {n} di {tot}...", n=page_idx + 1, tot=total_pages))

            page = doc_pdf[page_idx]
            w_pt = page.rect.width
            h_pt = page.rect.height

            # 1. Raccogli le righe di testo da ricreare in Word
            d = page.get_text("dict")
            text_lines = []
            for b in d["blocks"]:
                if b["type"] != 0:
                    continue
                for line in b["lines"]:
                    if not any(s["text"].strip() for s in line["spans"]):
                        continue
                    if not _is_line_reproducible(line):
                        continue
                    text_lines.append(line)

            # 2. Sfondo: pagina originale senza il testo che ricreiamo
            pix = _render_background_without_text(
                doc_pdf, page_idx,
                [s["bbox"] for line in text_lines for s in line["spans"] if s["text"].strip()],
            )
            img_path = os.path.join(temp_dir, f"bg_page_{page_idx + 1}.png")
            pix.save(img_path)
            created_images.append(img_path)

            # 3. Sezione Word con le stesse dimensioni della pagina e margini a zero
            if page_idx == 0:
                sec = doc_word.sections[0]
            else:
                sec = doc_word.add_section()
                sec.header.is_linked_to_previous = False

            sec.page_width = Inches(w_pt / 72.0)
            sec.page_height = Inches(h_pt / 72.0)
            sec.top_margin = Inches(0)
            sec.bottom_margin = Inches(0)
            sec.left_margin = Inches(0)
            sec.right_margin = Inches(0)
            sec.header_distance = Inches(0)
            sec.footer_distance = Inches(0)

            # Sfondo nell'intestazione, ancorato all'angolo della pagina e dietro al testo
            header = sec.header
            p_head = header.paragraphs[0]
            p_head.paragraph_format.space_before = Pt(0)
            p_head.paragraph_format.space_after = Pt(0)
            p_head.paragraph_format.line_spacing = Pt(1)

            run_img = p_head.add_run()
            inline_pic = run_img.add_picture(img_path, width=Inches(w_pt / 72.0), height=Inches(h_pt / 72.0))
            drawing = inline_pic._inline.getparent()
            pic_xml = inline_pic._inline.graphic.graphicData.xpath('.//pic:pic')[0]

            anchor_xml = f'''
            <wp:anchor xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                       xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                       distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="0" behindDoc="1" locked="1" layoutInCell="0" allowOverlap="1">
              <wp:simplePos x="0" y="0"/>
              <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
              <wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
              <wp:extent cx="{int(w_pt * 12700)}" cy="{int(h_pt * 12700)}"/>
              <wp:effectExtent l="0" t="0" r="0" b="0"/>
              <wp:wrapNone/>
              <wp:docPr id="{page_idx + 1}" name="PageBackground_{page_idx + 1}"/>
              <wp:cNvGraphicFramePr/>
              <a:graphic>
                <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"/>
              </a:graphic>
            </wp:anchor>
            '''
            anchor_el = parse_xml(anchor_xml)
            anchor_el.xpath('.//a:graphicData')[0].append(pic_xml)
            drawing.replace(inline_pic._inline, anchor_el)

            # 4. Caselle di testo posizionate rispetto alla PAGINA (non al paragrafo)
            p_body = doc_word.add_paragraph()
            p_body.paragraph_format.space_before = Pt(0)
            p_body.paragraph_format.space_after = Pt(0)
            p_body.paragraph_format.line_spacing = Pt(1)

            for line in text_lines:
                for group in _group_line_spans(line["spans"]):
                    shape_id += 1
                    max_sz = max(s["size"] for s in group)
                    baseline_y = group[0]["origin"][1]
                    x0 = group[0]["origin"][0]
                    x1 = max(s["bbox"][2] for s in group)
                    pdf_w = max(x1 - x0, 1.0)

                    families = [_word_font_family(s["font"]) for s in group]
                    main_family = max(set(families), key=families.count)

                    # Larghezza che il testo avrà in Word: se è più largo dell'originale lo stringiamo
                    word_w = sum(
                        _measure_text_width(s["text"], s["size"], fam, _span_is_bold(s))
                        for s, fam in zip(group, families)
                    )
                    scale_w = 100
                    if word_w > pdf_w * 1.01:
                        scale_w = max(50, int(round(pdf_w / word_w * 100)))

                    # Il segno di paragrafo ha la stessa dimensione del testo, così non allarga la riga
                    top_pt = baseline_y - _BASELINE_OFFSET[main_family] * max_sz
                    w_box = max(pdf_w + 14, word_w * scale_w / 100.0 + 12, 16)
                    # Altezza abbondante: la casella non deve mai tagliare il testo
                    h_box = max(max_sz * 1.6 + 8, 12)

                    runs_xml = []
                    for s, fam in zip(group, families):
                        safe_text = clean_xml_string(s["text"])
                        if not safe_text:
                            continue
                        font_size = max(round(s["size"] * 2), 2)
                        color_hex = int_to_hex_color(s["color"])
                        runs_xml.append(f'''
                            <w:r>
                              <w:rPr>
                                <w:rFonts w:ascii="{fam}" w:hAnsi="{fam}" w:cs="{fam}"/>
                                {'<w:b/>' if _span_is_bold(s) else ''}
                                {'<w:i/>' if _span_is_italic(s) else ''}
                                <w:color w:val="{color_hex}"/>
                                {f'<w:w w:val="{scale_w}"/>' if scale_w < 100 else ''}
                                <w:sz w:val="{font_size}"/>
                                <w:szCs w:val="{font_size}"/>
                              </w:rPr>
                              <w:t xml:space="preserve">{safe_text}</w:t>
                            </w:r>
                            ''')

                    vml_tb = f'''
                    <w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                         xmlns:v="urn:schemas-microsoft-com:vml"
                         xmlns:o="urn:schemas-microsoft-com:office:office">
                      <w:pict>
                        <v:shape id="tb_p{page_idx + 1}_{shape_id}" type="#_x0000_t202"
                                 style="position:absolute;margin-left:{x0:.2f}pt;margin-top:{top_pt:.2f}pt;width:{w_box:.2f}pt;height:{h_box:.2f}pt;z-index:{shape_id};mso-position-horizontal:absolute;mso-position-horizontal-relative:page;mso-position-vertical:absolute;mso-position-vertical-relative:page;mso-wrap-style:none;"
                                 filled="f" stroked="f">
                          <v:textbox inset="0,0,0,0">
                            <w:txbxContent>
                              <w:p>
                                <w:pPr>
                                  <w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>
                                  <w:ind w:left="0" w:right="0" w:firstLine="0"/>
                                  <w:rPr>
                                    <w:rFonts w:ascii="{main_family}" w:hAnsi="{main_family}" w:cs="{main_family}"/>
                                    <w:sz w:val="{max(round(max_sz * 2), 2)}"/>
                                    <w:szCs w:val="{max(round(max_sz * 2), 2)}"/>
                                  </w:rPr>
                                </w:pPr>
                                {"".join(runs_xml)}
                              </w:p>
                            </w:txbxContent>
                          </v:textbox>
                        </v:shape>
                      </w:pict>
                    </w:r>
                    '''
                    p_body._p.append(parse_xml(vml_tb))

        if progress_callback:
            progress_callback(0.95, tr("Salvataggio file Word..."))
        doc_word.save(output_docx)

        if progress_callback:
            progress_callback(1.0, tr("Conversione completata con successo!"))

    finally:
        doc_pdf.close()
        for f in created_images:
            try:
                if os.path.exists(f):
                    os.remove(f)
            except Exception:
                pass
        try:
            if os.path.exists(temp_dir):
                os.rmdir(temp_dir)
        except Exception:
            pass


def convert_pdf_to_word_standard(input_pdf, output_docx, progress_callback=None):
    """Converte un PDF digitale in Word tramite pdf2docx preservando vettori e tabelle.
    Le pagine si convertono una alla volta: la barra avanza davvero e Annulla interrompe subito."""
    from pdf2docx import Converter

    _avanza(progress_callback, 0.05, tr("Apertura documento e analisi struttura..."))
    cv = Converter(input_pdf)
    try:
        impostazioni = cv.default_settings
        pagine_interne = getattr(cv, "_pages", None)
        if pagine_interne is None or not all(hasattr(cv, m) for m in ("load_pages", "parse_document", "make_docx")):
            # versione di pdf2docx diversa da quella prevista: conversione in un colpo solo
            _avanza(progress_callback, 0.5, tr("Conversione layout e tabelle in Word..."))
            cv.convert(output_docx, start=0, end=None)
        else:
            cv.load_pages(0, None, None)
            cv.parse_document(**impostazioni)
            pagine = [p for p in cv._pages if not getattr(p, "skip_parsing", False)]
            totale = max(len(pagine), 1)
            for i, pagina in enumerate(pagine):
                _avanza(progress_callback, 0.1 + 0.75 * i / totale,
                        tr("Conversione pagina {n} di {tot}...", n=i + 1, tot=len(pagine)))
                try:
                    pagina.parse(**impostazioni)
                except Exception as e:
                    logger.warning("Pagina %d non convertita: %s", pagina.id + 1, e)
            _avanza(progress_callback, 0.88, tr("Salvataggio file Word..."))
            cv.make_docx(output_docx, **impostazioni)
    finally:
        cv.close()

    _avanza(progress_callback, 1.0, tr("Conversione completata!"))


def _pagine_senza_testo(doc):
    """(pagine con testo vero, pagine fatte solo di immagini o disegni) come liste di indici da 0."""
    con, senza = [], []
    for p in doc:
        if _pagina_ha_testo(p, _pagina_scansionata(p)):
            con.append(p.number)
        elif p.get_images() or len(p.get_drawings()) >= 25:
            senza.append(p.number)
    return con, senza


def _scansioni_in_testo(input_pdf, pagine, output_pdf, lang, progress_callback=None, fine=0.5):
    """Copia del PDF in cui le pagine scansionate indicate sono riscritte con il testo letto dall'OCR,
    nella stessa posizione. Le altre pagine, e quelle dove non si legge quasi nulla (foto), restano uguali."""
    tessdata = os.path.abspath(prepara_lingue_ocr([lang], progress_callback))
    file_font = next((f for f in _FONT_FILES[("Arial", False)] if os.path.isfile(f)), None)
    font = pymupdf.Font(fontfile=file_font) if file_font else pymupdf.Font("helv")
    doc = _open_pdf(input_pdf)
    try:
        for i, pno in enumerate(pagine):
            valore = fine * i / len(pagine)
            messaggio = tr("Riconoscimento OCR pagina {n} di {tot}...", n=pno + 1, tot=len(doc))
            _avanza(progress_callback, valore, messaggio)
            page = doc[pno]
            _raddrizza_pagina(page)
            giro = rileva_rotazione(page, lang, tessdata, progress_callback, valore, messaggio)
            if giro:
                page.set_rotation(giro)
                _raddrizza_pagina(page)
            angolo = rileva_inclinazione(page)
            if angolo:
                _ridisegna_scansione(page, angolo)
            _avanza(progress_callback, valore, messaggio)
            ocr = _strato_testo_ocr(page, lang, tessdata)
            try:
                if len(ocr[0].get_text("words")) < 10:
                    continue
                nuova = doc.new_page(pno, width=page.rect.width, height=page.rect.height)
                scrittore = pymupdf.TextWriter(nuova.rect)
                for b in ocr[0].get_text("dict")["blocks"]:
                    for riga in b.get("lines", []):
                        for gruppo in _group_line_spans(riga["spans"]):
                            testo = "".join(sp["text"] for sp in gruppo).strip()
                            x0, x1 = gruppo[0]["bbox"][0], gruppo[-1]["bbox"][2]
                            if not testo or abs(riga["dir"][1]) > 0.1:
                                continue
                            dim = max(sp["size"] for sp in gruppo)
                            naturale = font.text_length(testo, fontsize=dim) or 1
                            dim = max(4.0, min(dim, dim * (x1 - x0) / naturale))
                            scrittore.append(pymupdf.Point(x0, gruppo[0]["origin"][1]), testo, font=font, fontsize=dim)
                scrittore.write_text(nuova)
                doc.delete_page(pno + 1)
            finally:
                ocr.close()
        doc.save(output_pdf, garbage=3, deflate=True)
    finally:
        doc.close()


@_scrive_in_sicurezza("output_docx")
def convert_pdf_to_word(input_pdf, output_docx, mode="auto", lang="ita", progress_callback=None):
    """
    Funzione principale di conversione PDF in Word:
    - mode="auto": rileva automaticamente il miglior motore (OCR per scansioni, High Fidelity per moduli/730/tabelle, Standard per testo semplice)
    - mode="high_fidelity" o "form": riproduce fedelmente grafica, sfondi e moduli con caselle di testo 100% editabili
    - mode="ocr": forza OCR per estrarre testo editabile da immagini/scansioni
    - mode="standard": usa pdf2docx per documenti a flusso semplice
    """
    _open_pdf(input_pdf).close()   # file rovinato o con password: messaggio chiaro subito
    if mode in ("high_fidelity", "form", "modulo"):
        convert_pdf_to_word_high_fidelity(input_pdf, output_docx, progress_callback=progress_callback)
    elif mode == "ocr":
        convert_pdf_to_word_ocr(input_pdf, output_docx, lang=lang, progress_callback=progress_callback)
    elif mode == "standard":
        convert_pdf_to_word_standard(input_pdf, output_docx, progress_callback=progress_callback)
    else:  # auto
        info = get_pdf_info(input_pdf)
        with _open_pdf(input_pdf) as doc:
            con_testo, senza_testo = _pagine_senza_testo(doc)
        if senza_testo and con_testo:
            # Documento misto: prima si leggono le pagine scansionate, poi si converte tutto insieme
            temporanea = tempfile.mkdtemp(prefix="pdfsuite_misto_")
            try:
                letto = os.path.join(temporanea, "letto.pdf")
                _scansioni_in_testo(input_pdf, senza_testo, letto, lang, progress_callback)

                def seconda_parte(valore, messaggio):
                    _avanza(progress_callback, 0.5 + 0.5 * valore, messaggio)
                motore = convert_pdf_to_word_high_fidelity if info.get("has_vectors") else convert_pdf_to_word_standard
                motore(letto, output_docx, progress_callback=seconda_parte)
            finally:
                shutil.rmtree(temporanea, ignore_errors=True)
        elif senza_testo:
            if progress_callback:
                progress_callback(0.05, tr("Rilevato PDF scansionato/immagine: avvio motore OCR..."))
            convert_pdf_to_word_ocr(input_pdf, output_docx, lang=lang, progress_callback=progress_callback)
        elif info.get("has_vectors", False):
            if progress_callback:
                progress_callback(0.05, tr("Rilevato Modulo/Tabella complessa: attivazione motore Fedeltà 100% + Testo Editabile..."))
            convert_pdf_to_word_high_fidelity(input_pdf, output_docx, progress_callback=progress_callback)
        else:
            if progress_callback:
                progress_callback(0.05, tr("Rilevato documento di testo digitale: conversione standard..."))
            convert_pdf_to_word_standard(input_pdf, output_docx, progress_callback=progress_callback)



# =========================================================================
# GLI ALTRI STRUMENTI DELLA SUITE
# =========================================================================

def parse_page_ranges(testo, totale_pagine):
    """
    Converte un testo come "1, 3, 5-8" in una lista ordinata di pagine (numerate da 1),
    controllando che esistano tutte. Solleva PdfSuiteError con un messaggio chiaro.
    """
    if not testo or not testo.strip():
        raise PdfSuiteError(tr("Indica almeno una pagina (es: 1, 3, 5-8)."))
    pagine = set()
    for parte in testo.replace(";", ",").split(","):
        parte = parte.strip()
        if not parte:
            continue
        m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", parte)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a > b:
                raise PdfSuiteError(tr("Intervallo non valido: '{parte}' (la prima pagina è maggiore dell'ultima).", parte=parte))
            pagine.update(range(a, b + 1))
        elif parte.isdigit():
            pagine.add(int(parte))
        else:
            raise PdfSuiteError(tr("'{parte}' non è una pagina valida. Usa numeri e intervalli, es: 1, 3, 5-8.", parte=parte))
    fuori = sorted(p for p in pagine if p < 1 or p > totale_pagine)
    if fuori:
        raise PdfSuiteError(
            tr("Il documento ha {n} pagine: queste non esistono: {elenco}.", n=totale_pagine,
               elenco=', '.join(map(str, fuori[:10])))
        )
    return sorted(pagine)


def _safe_stem(path):
    return os.path.splitext(os.path.basename(path))[0]


def _segnalibri(src, posizioni):
    """Segnalibri di 'src' per un nuovo documento: posizioni = {pagina di src: pagina nuova}, da 0.
    Restano solo quelli delle pagine tenute; un capitolo senza la sua pagina resta se ha voci dentro."""
    try:
        voci = src.get_toc(simple=False)
    except Exception as e:
        logger.warning("Segnalibri non leggibili: %s", e)
        return []
    tenuti, serve = [], 0          # si legge dal fondo: così si sa se sotto un capitolo è rimasto qualcosa
    for livello, titolo, pagina, dest in reversed(voci):
        nuova = posizioni.get(pagina - 1) if pagina > 0 else None
        if nuova is not None:
            punto = dest.get("to")
            arrivo = {"kind": pymupdf.LINK_GOTO, "page": nuova, "zoom": dest.get("zoom") or 0}
            if isinstance(punto, pymupdf.Point) and not src[pagina - 1].rotation:
                arrivo["to"] = punto
            for chiave in ("bold", "italic", "color"):
                if dest.get(chiave):
                    arrivo[chiave] = dest[chiave]
            tenuti.append([livello, titolo, nuova + 1, arrivo])
        elif serve > livello and tenuti:
            tenuti.append([livello, titolo, tenuti[-1][2], dict(tenuti[-1][3])])
        else:
            continue
        serve = livello
    tenuti.reverse()
    precedente = 0
    for v in tenuti:               # niente salti di livello: il PDF non li accetta
        v[0] = precedente = min(v[0], precedente + 1)
    return tenuti


def _metti_segnalibri(out, voci):
    if not voci:
        return
    try:
        out.set_toc(voci)
    except Exception as e:
        logger.warning("Segnalibri non riportati: %s", e)


def _ripara_collegamenti(out, src, posizioni):
    """Rimette i collegamenti tra pagine diverse, persi copiando le pagine una alla volta.
    posizioni: [(pagina di src, pagina nuova)]."""
    prima = {}
    for vecchia, nuova in posizioni:
        prima.setdefault(vecchia, nuova)
    for vecchia, nuova in posizioni:
        try:
            for c in src[vecchia].get_links():
                arrivo = c.get("page", -1)
                if c["kind"] not in (pymupdf.LINK_GOTO, pymupdf.LINK_NAMED) or not isinstance(arrivo, int):
                    continue
                if arrivo == vecchia or arrivo not in prima:
                    continue
                voce = {"kind": pymupdf.LINK_GOTO, "from": c["from"], "page": prima[arrivo]}
                if isinstance(c.get("to"), pymupdf.Point):
                    voce["to"] = c["to"]
                out[nuova].insert_link(voce)
        except Exception as e:
            logger.warning("Collegamenti della pagina %d non riportati: %s", vecchia + 1, e)


@_scrive_in_sicurezza()
def merge_pdfs(file_list, output_path, progress_callback=None):
    """Unisce una lista di file PDF, nell'ordine dato, in un unico documento."""
    if len(file_list) < 2:
        raise PdfSuiteError(tr("Seleziona almeno due PDF da unire."))
    out = pymupdf.open()
    total = len(file_list)
    segnalibri = []
    try:
        for idx, path in enumerate(file_list):
            _avanza(progress_callback, idx / total * 0.9, tr("Aggiunta file {n} di {tot}...", n=idx + 1, tot=total))
            src = _open_pdf(path)
            try:
                inizio = len(out)
                out.insert_pdf(src)
                segnalibri += _segnalibri(src, {p: inizio + p for p in range(len(src))})
            finally:
                src.close()
        _avanza(progress_callback, 0.92, tr("Scrittura documento unificato..."))
        _metti_segnalibri(out, segnalibri)
        out.save(output_path, garbage=3, deflate=True)
    finally:
        out.close()
    _avanza(progress_callback, 1.0, tr("Unione completata!"))


def nomi_pagine(input_path, pagine, estensione):
    """Nomi dei file prodotti, uno per pagina ("doc_pagina_1.pdf"...)."""
    return [f"{_safe_stem(input_path)}_{tr('pagina')}_{i + 1}.{estensione}" for i in range(pagine)]


def file_gia_presenti(input_path, cartella, estensione):
    """Quali file di Dividi (pagina per pagina) o PDF in Immagini ci sono già nella cartella."""
    with _open_pdf(input_path) as doc:
        nomi = nomi_pagine(input_path, len(doc), estensione)
    return [n for n in nomi if os.path.exists(os.path.join(cartella, n))]


@contextlib.contextmanager
def _cartella_in_sicurezza(destinazione):
    """I file nascono in una cartella provvisoria e vanno in 'destinazione' solo quando ci sono tutti:
    con un errore o con Annulla non resta niente a metà e i file di prima non si toccano."""
    esisteva = os.path.isdir(destinazione)
    os.makedirs(destinazione, exist_ok=True)
    provvisoria = tempfile.mkdtemp(prefix=".~pdfsuite_", dir=destinazione)
    try:
        yield provvisoria
        for nome in sorted(os.listdir(provvisoria)):
            os.replace(os.path.join(provvisoria, nome), os.path.join(destinazione, nome))
    finally:
        shutil.rmtree(provvisoria, ignore_errors=True)
        if not esisteva:
            try:
                os.rmdir(destinazione)        # solo se è rimasta vuota
            except OSError:
                pass


@_scrive_in_sicurezza("output_target", salta=lambda a: a.get("mode") == "all")
def split_pdf(input_path, mode, data, output_target, progress_callback=None):
    """
    Divide un PDF:
    - mode="range": data=(start, end), output_target=file
    - mode="custom": data="1, 3, 5-8" (testo) oppure lista di pagine, output_target=file
    - mode="all": data=None, output_target=cartella di destinazione
    """
    src = _open_pdf(input_path)
    try:
        total_pages = len(src)

        if mode == "range":
            try:
                start, end = int(data[0]), int(data[1])
            except Exception:
                raise PdfSuiteError(tr("Inserisci numeri di pagina validi in 'Da' e 'A'."))
            if start < 1 or end > total_pages:
                raise PdfSuiteError(tr("Il documento ha {n} pagine: scegli un intervallo tra 1 e {n}.", n=total_pages))
            if start > end:
                raise PdfSuiteError(tr("La pagina iniziale deve essere minore o uguale a quella finale."))
            pagine = list(range(start, end + 1))
        elif mode == "custom":
            pagine = parse_page_ranges(data, total_pages) if isinstance(data, str) else parse_page_ranges(
                ",".join(map(str, data or [])), total_pages)
        elif mode == "all":
            pagine = None
        else:
            raise PdfSuiteError(tr("Modalità di divisione sconosciuta: {modo}", modo=mode))

        if pagine is not None:
            out = pymupdf.open()
            try:
                for i, p in enumerate(pagine):
                    _avanza(progress_callback, i / len(pagine) * 0.9, tr("Estrazione pagina {n}...", n=p))
                    out.insert_pdf(src, from_page=p - 1, to_page=p - 1)
                posizioni = [(p - 1, i) for i, p in enumerate(pagine)]
                _ripara_collegamenti(out, src, posizioni)
                _metti_segnalibri(out, _segnalibri(src, dict(posizioni)))
                out.save(output_target, garbage=3, deflate=True)
            finally:
                out.close()
        else:
            with _cartella_in_sicurezza(output_target) as provvisoria:
                for i, nome in enumerate(nomi_pagine(input_path, total_pages, "pdf")):
                    _avanza(progress_callback, i / total_pages, tr("Salvataggio pagina {n} di {tot}...", n=i + 1, tot=total_pages))
                    out = pymupdf.open()
                    try:
                        out.insert_pdf(src, from_page=i, to_page=i)
                        _metti_segnalibri(out, _segnalibri(src, {i: 0}))
                        out.save(os.path.join(provvisoria, nome), garbage=3, deflate=True)
                    finally:
                        out.close()
    finally:
        src.close()

    _avanza(progress_callback, 1.0, tr("Divisione completata con successo!"))


# Impostazioni di compressione: le immagini sopra la soglia di DPI vengono ridotte
# alla risoluzione obiettivo e ricompresse in JPEG con la qualità indicata.
_LIVELLI_COMPRESSIONE = {
    "extreme": {"dpi_threshold": 100, "dpi_target": 72, "quality": 50},
    "recommended": {"dpi_threshold": 165, "dpi_target": 150, "quality": 75},
    "low": None,  # nessuna modifica alle immagini, solo ottimizzazione della struttura
}


@_scrive_in_sicurezza()
def compress_pdf(input_path, output_path, level="recommended", progress_callback=None):
    """
    Comprime un PDF lasciando intatti testo e grafica vettoriale:
    - riduce e ricomprime SOLO le immagini (livelli "recommended" ed "extreme");
    - rimuove oggetti inutilizzati, duplicati e comprime gli stream (tutti i livelli);
    - se il risultato non è più piccolo dell'originale, salva una copia dell'originale.
    Restituisce un dizionario con le dimensioni prima e dopo.
    """
    if level not in _LIVELLI_COMPRESSIONE:
        level = "recommended"
    size_before = os.path.getsize(input_path)

    _avanza(progress_callback, 0.05, tr("Analisi del documento..."))
    temp_dir = tempfile.mkdtemp(prefix="pdfsuite_comp_")
    try:
        doc = _open_pdf(input_path)
        try:
            impostazioni = _LIVELLI_COMPRESSIONE[level]
            if impostazioni:
                _avanza(progress_callback, 0.15, tr("Ottimizzazione immagini ({n} pagine)...", n=len(doc)))
                if hasattr(doc, "rewrite_images"):
                    doc.rewrite_images(
                        dpi_threshold=impostazioni["dpi_threshold"],
                        dpi_target=impostazioni["dpi_target"],
                        quality=impostazioni["quality"],
                        lossy=True,
                        lossless=True,
                        bitonal=False,
                        color=True,
                        gray=True,
                        set_to_gray=False,
                    )
                else:
                    _ricomprimi_immagini_manuale(doc, impostazioni, progress_callback)

            _avanza(progress_callback, 0.7, tr("Pulizia della struttura e compressione degli stream..."))
            try:
                doc.subset_fonts()
            except Exception as e:
                logger.info("Subset dei font non riuscito: %s", e)

            temp_out = os.path.join(temp_dir, "compresso.pdf")
            doc.save(temp_out, garbage=4, deflate=True, deflate_images=True, deflate_fonts=True,
                     clean=True, use_objstms=1)
        finally:
            doc.close()

        _avanza(progress_callback, 0.95, tr("Salvataggio..."))
        size_after = os.path.getsize(temp_out)
        if size_after < size_before:
            shutil.copyfile(temp_out, output_path)
        else:
            # Il file era già ottimizzato: non ha senso consegnarne uno più grande
            shutil.copyfile(input_path, output_path)
            size_after = size_before
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)

    risparmio = (1 - size_after / size_before) * 100 if size_before else 0
    _avanza(progress_callback, 1.0, tr("Compressione completata! Risparmio: {perc}%", perc=f"{risparmio:.0f}"))
    return {"prima": size_before, "dopo": size_after, "risparmio_percento": risparmio}


def _ricomprimi_immagini_manuale(doc, impostazioni, progress_callback=None):
    """Ripiego per versioni di PyMuPDF senza rewrite_images: ricomprime le immagini grandi."""
    import io
    fatte = set()
    total = len(doc)
    for pno, page in enumerate(doc):
        _avanza(progress_callback, 0.15 + pno / total * 0.5, tr("Ottimizzazione immagini pagina {n} di {tot}...", n=pno + 1, tot=total))
        for info in page.get_images(full=True):
            xref, smask = info[0], info[1]
            if xref in fatte or smask:
                continue
            fatte.add(xref)
            try:
                rects = page.get_image_rects(xref)
                if not rects:
                    continue
                w_in = max(r.width for r in rects) / 72.0
                pix = pymupdf.Pixmap(doc, xref)
                if pix.n - pix.alpha >= 4:
                    pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
                dpi = pix.width / w_in if w_in else 0
                if dpi <= impostazioni["dpi_threshold"]:
                    continue
                img = Image.frombytes("RGB" if pix.n >= 3 else "L", (pix.width, pix.height), pix.samples if not pix.alpha else pymupdf.Pixmap(pix, 0).samples)
                scala = impostazioni["dpi_target"] / dpi
                img = img.resize((max(1, int(img.width * scala)), max(1, int(img.height * scala))), Image.Resampling.LANCZOS)
                buf = io.BytesIO()
                img.save(buf, "JPEG", quality=impostazioni["quality"], optimize=True)
                page.replace_image(xref, stream=buf.getvalue())
            except Exception as e:
                logger.info("Immagine %s non ricompressa: %s", xref, e)


# Formati pagina in punti (1 pt = 1/72 di pollice)
FORMATI_PAGINA = {
    "A4": (595.28, 841.89),
    "Lettera": (612.0, 792.0),
}


def a_8_bit(img):
    """Le immagini a 16 o 32 bit per punto riportate a 8: Pillow da solo le taglierebbe, e vengono bianche."""
    if img.mode not in ("I", "F") and not img.mode.startswith("I;16"):
        return img
    import numpy as np
    a = np.asarray(img, dtype=np.float64)
    minimo, massimo = (float(a.min()), float(a.max())) if a.size else (0.0, 0.0)
    if img.mode == "F" and massimo <= 1.0 and minimo >= 0:
        a = a * 255
    elif minimo >= 0 and massimo <= 255 and not img.mode.startswith("I;16"):
        pass
    elif minimo >= 0 and massimo <= 65535:
        a = a / 257
    else:
        a = (a - minimo) * 255 / ((massimo - minimo) or 1)
    return Image.fromarray(a.round().clip(0, 255).astype(np.uint8))


def pagine_immagine(path):
    """Quante pagine ha un'immagine: più di una solo per i TIFF (fax, scanner)."""
    with Image.open(path) as img:
        return getattr(img, "n_frames", 1) if img.format == "TIFF" else 1


def _carica_immagine_corretta(path, pagina=0):
    """Apre un'immagine applicando la rotazione salvata dalla fotocamera (EXIF) e
    appiattendo la trasparenza su sfondo bianco."""
    img = Image.open(path)
    if pagina:
        img.seek(pagina)
    img = a_8_bit(ImageOps.exif_transpose(img))
    if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
        img = img.convert("RGBA")
        sfondo = Image.new("RGB", img.size, (255, 255, 255))
        sfondo.paste(img, mask=img.split()[-1])
        img = sfondo
    elif img.mode != "RGB":
        img = img.convert("RGB")
    return img


@_scrive_in_sicurezza()
def images_to_pdf(image_paths, output_path, orientation="auto", margin=0, page_size="A4",
                  progress_callback=None):
    """
    Converte una o più immagini in un unico PDF, nell'ordine dato.
    - page_size: "A4", "Lettera" oppure "adatta" (pagina grande quanto l'immagine)
    - orientation: "auto" (segue l'immagine), "portrait" o "landscape"
    - margin: margine in millimetri attorno all'immagine
    L'immagine è centrata e ridimensionata senza deformarla. Le foto del telefono
    vengono raddrizzate in base ai dati EXIF.
    """
    import io
    if not image_paths:
        raise PdfSuiteError(tr("Seleziona almeno un'immagine."))
    margine_pt = max(0.0, float(margin or 0)) * 72.0 / 25.4
    pagine = []
    for path in image_paths:
        if not os.path.isfile(path):
            raise PdfSuiteError(tr("File non trovato: {nome}", nome=os.path.basename(path)))
        try:
            pagine += [(path, n) for n in range(pagine_immagine(path))]
        except Exception as e:
            raise PdfSuiteError(tr("Impossibile leggere l'immagine '{nome}'.", nome=os.path.basename(path)) + f"\n({e})")
    total = len(pagine)
    doc = pymupdf.open()
    try:
        for idx, (path, numero) in enumerate(pagine):
            _avanza(progress_callback, idx / total * 0.9, tr("Inserimento immagine {n} di {tot}...", n=idx + 1, tot=total))
            try:
                img = _carica_immagine_corretta(path, numero)
            except Exception as e:
                raise PdfSuiteError(tr("Impossibile leggere l'immagine '{nome}'.", nome=os.path.basename(path)) + f"\n({e})")

            orizzontale_img = img.width > img.height
            if page_size in FORMATI_PAGINA:
                w, h = FORMATI_PAGINA[page_size]
                if orientation == "landscape" or (orientation == "auto" and orizzontale_img):
                    w, h = max(w, h), min(w, h)
                else:
                    w, h = min(w, h), max(w, h)
            else:
                # Pagina adattata all'immagine (96 DPI) più i margini
                w = img.width * 72.0 / 96.0 + 2 * margine_pt
                h = img.height * 72.0 / 96.0 + 2 * margine_pt

            page = doc.new_page(width=w, height=h)
            area = pymupdf.Rect(margine_pt, margine_pt, w - margine_pt, h - margine_pt)
            if area.is_empty:
                raise PdfSuiteError(tr("Il margine è troppo grande per la pagina."))

            buf = io.BytesIO()
            if path.lower().endswith((".jpg", ".jpeg", ".heic", ".heif")):
                img.save(buf, "JPEG", quality=92)
            else:
                img.save(buf, "PNG", optimize=True)
            page.insert_image(area, stream=buf.getvalue(), keep_proportion=True)

        _avanza(progress_callback, 0.95, tr("Salvataggio PDF..."))
        doc.save(output_path, garbage=3, deflate=True)
    finally:
        doc.close()
    _avanza(progress_callback, 1.0, tr("Conversione in PDF completata!"))


def pdf_to_images(input_path, output_dir, img_format="png", dpi=150, progress_callback=None):
    """Estrae tutte le pagine di un PDF come immagini PNG o JPG."""
    doc = _open_pdf(input_path)
    try:
        total_pages = len(doc)
        ext = "jpg" if img_format.lower() in ("jpg", "jpeg") else "png"
        with _cartella_in_sicurezza(output_dir) as provvisoria:
            for idx, nome in enumerate(nomi_pagine(input_path, total_pages, ext)):
                _avanza(progress_callback, idx / total_pages, tr("Estrazione pagina {n} di {tot}...", n=idx + 1, tot=total_pages))
                pix = doc[idx].get_pixmap(dpi=dpi)
                if ext == "jpg":
                    pix.save(os.path.join(provvisoria, nome), jpg_quality=90)
                else:
                    pix.save(os.path.join(provvisoria, nome))
    finally:
        doc.close()
    _avanza(progress_callback, 1.0, tr("Estratte {n} pagine!", n=total_pages))


@_scrive_in_sicurezza()
def rotate_pdf(input_path, output_path, angle=90, pages=None, progress_callback=None):
    """
    Ruota le pagine del PDF dell'angolo indicato (90, 180, 270).
    - pages: None per tutte, oppure testo tipo "1, 3, 5-8" o lista di numeri (da 1).
    """
    doc = _open_pdf(input_path)
    try:
        total = len(doc)
        if pages is None or (isinstance(pages, str) and not pages.strip()):
            da_ruotare = list(range(1, total + 1))
        elif isinstance(pages, str):
            da_ruotare = parse_page_ranges(pages, total)
        else:
            da_ruotare = parse_page_ranges(",".join(map(str, pages)), total)
        for i, p in enumerate(da_ruotare):
            _avanza(progress_callback, i / len(da_ruotare) * 0.9, tr("Rotazione pagina {n}...", n=p))
            page = doc[p - 1]
            page.set_rotation((page.rotation + int(angle)) % 360)
        doc.save(output_path, garbage=3, deflate=True)
    finally:
        doc.close()
    _avanza(progress_callback, 1.0, tr("Rotazione completata!"))



# =========================================================================
# ORGANIZZA PDF: riordina, ruota, elimina pagine e aggiunge pagine bianche
# =========================================================================
A4_PT = (595.28, 841.89)


def miniature_pagine(pdf_path, max_size=(130, 170), dpi=60):
    """Restituisce una lista di miniature PIL (una per pagina) aprendo il PDF una volta sola."""
    doc = _open_pdf(pdf_path)
    try:
        immagini = []
        for page in doc:
            pix = page.get_pixmap(dpi=dpi)
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            img.thumbnail(max_size, Image.Resampling.LANCZOS)
            immagini.append(img)
        return immagini
    finally:
        doc.close()


def dimensioni_pagine(pdf_path):
    """[(larghezza, altezza)] in punti di ogni pagina, così come appare (rotazione compresa)."""
    doc = _open_pdf(pdf_path)
    try:
        return [(p.rect.width, p.rect.height) for p in doc]
    finally:
        doc.close()


@_scrive_in_sicurezza()
def organize_pdf(pagine, output_path, progress_callback=None):
    """
    Crea un nuovo PDF con le pagine nell'ordine dato.
    Ogni elemento di 'pagine' è un dizionario:
      {"file": percorso, "pagina": indice da 0, "rotazione": 0/90/180/270}   pagina di un PDF
      {"bianca": True, "larghezza": pt, "altezza": pt}                         pagina bianca
    La rotazione si somma a quella che la pagina ha già. Una pagina bianca senza misure
    prende quelle della pagina precedente (A4 se è la prima).
    """
    if not pagine:
        raise PdfSuiteError(tr("Non è rimasta nessuna pagina: aggiungi almeno una pagina."))
    if all(p.get("bianca") for p in pagine):
        raise PdfSuiteError(tr("Il documento conterrebbe solo pagine bianche: aggiungi almeno una pagina di un PDF."))
    out = pymupdf.open()
    sorgenti = {}
    posizioni = {}          # {percorso: [(pagina di partenza, pagina nuova)]}
    totale = len(pagine)
    try:
        ultima = A4_PT
        for i, voce in enumerate(pagine):
            _avanza(progress_callback, i / totale * 0.9, tr("Pagina {n} di {tot}...", n=i + 1, tot=totale))
            if voce.get("bianca"):
                w = voce.get("larghezza") or ultima[0]
                h = voce.get("altezza") or ultima[1]
                out.new_page(width=w, height=h)
            else:
                percorso = voce["file"]
                if percorso not in sorgenti:
                    sorgenti[percorso] = _open_pdf(percorso)
                src = sorgenti[percorso]
                n = int(voce["pagina"])
                if not 0 <= n < len(src):
                    raise PdfSuiteError(tr("La pagina {n} di '{nome}' non esiste.", n=n + 1, nome=os.path.basename(percorso)))
                out.insert_pdf(src, from_page=n, to_page=n)
                posizioni.setdefault(percorso, []).append((n, len(out) - 1))
                rot = int(voce.get("rotazione", 0)) % 360
                if rot:
                    pagina = out[-1]
                    pagina.set_rotation((pagina.rotation + rot) % 360)
            ultima = (out[-1].rect.width, out[-1].rect.height)
        _avanza(progress_callback, 0.93, tr("Scrittura del documento..."))
        segnalibri = []
        for percorso, coppie in posizioni.items():
            _ripara_collegamenti(out, sorgenti[percorso], coppie)
            segnalibri += _segnalibri(sorgenti[percorso], dict(reversed(coppie)))
        _metti_segnalibri(out, segnalibri)
        out.save(output_path, garbage=3, deflate=True)
    finally:
        out.close()
        for src in sorgenti.values():
            src.close()
    _avanza(progress_callback, 1.0, tr("Documento organizzato!"))


# =========================================================================
# MODIFICA PDF: applica testo, immagini, forme e disegni alle pagine
# =========================================================================

# Font PDF di base (sempre disponibili, nessun file da incorporare)
_FONT_PDF = {
    ("Helvetica", False, False): "helv", ("Helvetica", True, False): "hebo",
    ("Helvetica", False, True): "heit", ("Helvetica", True, True): "hebi",
    ("Times", False, False): "tiro", ("Times", True, False): "tibo",
    ("Times", False, True): "tiit", ("Times", True, True): "tibi",
    ("Courier", False, False): "cour", ("Courier", True, False): "cobo",
    ("Courier", False, True): "coit", ("Courier", True, True): "cobi",
}


def _colore_pdf(hex_color):
    """'#RRGGBB' -> (r, g, b) con valori da 0 a 1."""
    if not hex_color:
        return None
    h = hex_color.lstrip("#")
    return tuple(int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4))


def _freccia(shape, p1, p2, larghezza):
    """Disegna la punta di una freccia in p2."""
    import math
    ang = math.atan2(p2.y - p1.y, p2.x - p1.x)
    lung = max(8.0, larghezza * 4)
    apertura = math.radians(28)
    a = pymupdf.Point(p2.x - lung * math.cos(ang - apertura), p2.y - lung * math.sin(ang - apertura))
    b = pymupdf.Point(p2.x - lung * math.cos(ang + apertura), p2.y - lung * math.sin(ang + apertura))
    shape.draw_polyline([a, p2, b])


# Metriche dei font (in multipli della dimensione): distanza della linea di base dal bordo
# superiore della riga e interlinea. Sono quelle di Arial / Times New Roman / Courier New,
# gli stessi font che l'editor usa per mostrare il testo, così anteprima e PDF coincidono.
_METRICHE_FONT = {
    "Helvetica": (0.905, 1.149),
    "Times": (0.891, 1.150),
    "Courier": (0.833, 1.133),
}


def font_base_per(nome_font_pdf):
    """
    Sceglie il font base (Helvetica/Times/Courier) più simile a un font del PDF.
    Restituisce (famiglia, esatto): esatto è False quando il font originale è diverso
    e verrà sostituito con uno simile.
    """
    f = (nome_font_pdf or "").lower()
    if "courier" in f or "mono" in f:
        return "Courier", "courier" in f
    if "times" in f:
        return "Times", True
    if "serif" in f and "sans" not in f or "garamond" in f or "georgia" in f or "cambria" in f or "roman" in f:
        return "Times", False
    if "arial" in f or "helvetica" in f:
        return "Helvetica", True
    return "Helvetica", False


# ---------------------------------------------------------------- font per l'editor
# Nomi mostrati all'utente per i tre font base del PDF (non serve incorporarli)
NOMI_FONT_BASE = {"Helvetica": "Arial", "Times": "Times New Roman", "Courier": "Courier New"}
_BASE_DA_NOME = {"arial": "Helvetica", "helvetica": "Helvetica", "timesnewroman": "Times", "times": "Times",
                 "timesroman": "Times",
                 "couriernew": "Courier", "courier": "Courier"}
# Font da proporre nel menu dell'editor, se installati
FONT_PROPOSTI = ["Arial", "Calibri", "Cambria", "Times New Roman", "Courier New", "Verdana", "Georgia",
                 "Tahoma", "Segoe UI", "Trebuchet MS", "Garamond", "Century Gothic", "Aptos"]
_PAROLE_STILE = ("bolditalic", "boldoblique", "semibold", "bold", "italic", "oblique", "regular",
                 "book", "normal", "psmt", "mt", "ps")  # "roman" no: TimesNewRoman

_indice_font = None
_indice_lock = __import__("threading").Lock()
_cache_font_obj = {}


def _chiave_font(nome):
    return re.sub(r"[^a-z0-9]", "", (nome or "").lower())


def famiglia_da_nome_pdf(nome_pdf):
    """'ABCDEF+Calibri-Bold' -> 'calibri' ; 'TimesNewRomanPS-BoldMT' -> 'timesnewroman'."""
    fam = _chiave_font(re.sub(r"^[A-Z]{6}\+", "", nome_pdf or ""))
    cambiato = True
    while cambiato:
        cambiato = False
        for suff in _PAROLE_STILE:
            if fam.endswith(suff) and len(fam) > len(suff) + 2:
                fam = fam[: -len(suff)]
                cambiato = True
                break
    return fam


def _cartelle_font():
    cartelle = [os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")]
    if os.environ.get("LOCALAPPDATA"):
        cartelle.append(os.path.join(os.environ["LOCALAPPDATA"], "Microsoft", "Windows", "Fonts"))
    cartelle += ["/usr/share/fonts", "/usr/local/share/fonts", os.path.expanduser("~/.fonts"),
                 "/Library/Fonts", "/System/Library/Fonts", os.path.expanduser("~/Library/Fonts")]
    return [c for c in cartelle if os.path.isdir(c)]


def indice_font():
    """
    Font installati sul computer: {chiave: {"nome": "Calibri", "file": {(grassetto, corsivo): percorso}}}.
    Costruito una volta sola (in genere in un thread all'apertura dell'editor).
    """
    global _indice_font
    with _indice_lock:
        if _indice_font is not None:
            return _indice_font
        from PIL import ImageFont
        indice = {}
        for cartella in _cartelle_font():
            for radice, _, files in os.walk(cartella):
                for f in files:
                    if not f.lower().endswith((".ttf", ".otf", ".ttc")):
                        continue
                    percorso = os.path.join(radice, f)
                    try:
                        famiglia, stile = ImageFont.truetype(percorso, 10).getname()
                    except Exception:
                        continue
                    if not famiglia:
                        continue
                    s = (stile or "").lower()
                    chiave_stile = ("bold" in s or "black" in s or "heavy" in s, "italic" in s or "oblique" in s)
                    if "light" in s or "semibold" in s or "condensed" in s or "narrow" in s:
                        # varianti particolari: si registrano come famiglia a parte ("Calibri Light")
                        extra = " ".join(w for w in (stile or "").split()
                                         if w.lower() not in ("bold", "italic", "oblique", "regular"))
                        famiglia = f"{famiglia} {extra}".strip()
                    voce = indice.setdefault(_chiave_font(famiglia), {"nome": famiglia, "file": {}})
                    voce["file"].setdefault(chiave_stile, percorso)
        _indice_font = indice
        return indice


def font_disponibili():
    """Nomi dei font da proporre nel menu (base + quelli installati della lista FONT_PROPOSTI)."""
    try:
        indice = indice_font()
    except Exception:
        indice = {}
    nomi = []
    for nome in FONT_PROPOSTI:
        if _chiave_font(nome) in _BASE_DA_NOME or _chiave_font(nome) in indice:
            nomi.append(nome if _chiave_font(nome) in _BASE_DA_NOME else indice[_chiave_font(nome)]["nome"])
    return nomi


def _font_obj(chiave):
    if chiave not in _cache_font_obj:
        _cache_font_obj[chiave] = (pymupdf.Font(chiave) if len(chiave) == 4 and "." not in chiave
                                   else pymupdf.Font(fontfile=chiave))
    return _cache_font_obj[chiave]


# Font installati con le stesse misure dei tre font base: servono quando il testo contiene
# caratteri che i font base del PDF non hanno (€, lettere greche, cirilliche...)
_FONT_VERI_BASE = {
    "Helvetica": ("arial", "liberationsans", "arimo", "helvetica"),
    "Times": ("timesnewroman", "liberationserif", "tinos", "times"),
    "Courier": ("couriernew", "liberationmono", "cousine", "courier"),
}


def _solo_latin1(testo):
    """True se tutti i caratteri esistono nei font base del PDF (codifica Latin-1)."""
    return all(ord(ch) < 256 for ch in testo or "")


def _voce_indice(chiavi):
    try:
        indice = indice_font()
    except Exception:
        return None
    for chiave in chiavi:
        if indice.get(chiave):
            return indice[chiave]
    return None


def _file_da_voce(voce, g, c):
    f = voce["file"]
    return f.get((g, c)) or f.get((g, False)) or f.get((False, c)) or f.get((False, False)) \
        or next(iter(f.values()))


def risolvi_font(el):
    """
    Font da usare per un elemento di testo -> (nome_risorsa_pdf, file_font o None, pymupdf.Font).
    Arial, Times New Roman e Courier New usano i font base del PDF (niente da incorporare) finché
    il testo contiene solo caratteri Latin-1; con €, greco, cirillico ecc. si incorpora il font
    vero installato sul computer. Gli altri font si prendono sempre da quelli installati.
    """
    nome = el.get("font", "Helvetica")
    g, c = bool(el.get("grassetto")), bool(el.get("corsivo"))
    base = _BASE_DA_NOME.get(_chiave_font(nome))
    if base is None:
        voce = _voce_indice([_chiave_font(nome)])
        base = font_base_per(nome)[0]
    elif not _solo_latin1(el.get("testo", "")):
        voce = _voce_indice(_FONT_VERI_BASE[base])
    else:
        voce = None
    scelto = None
    if voce:
        percorso = _file_da_voce(voce, g, c)
        try:
            risorsa = "F" + re.sub(r"\W", "", os.path.splitext(os.path.basename(percorso))[0])[:24]
            scelto = (risorsa, percorso, _font_obj(percorso))
        except Exception:
            scelto = None
    if scelto is None:
        codice = _FONT_PDF[(base, g, c)]
        scelto = (codice, None, _font_obj(codice))
    # Caratteri che il font scelto non ha (es. cinese con Arial): si usa il font CJK di MuPDF
    testo = el.get("testo", "")
    if not _solo_latin1(testo):
        f = scelto[2]
        if scelto[1] is None or any(not f.has_glyph(ord(ch)) for ch in testo if not ch.isspace()):
            cjk = _file_font_cjk()
            if cjk:
                return "Fcjk", cjk, _font_obj(cjk)
    return scelto


_percorso_cjk = None


def _file_font_cjk():
    """Font di riserva per cinese, giapponese e coreano (incluso in PyMuPDF), salvato una volta su disco."""
    global _percorso_cjk
    if _percorso_cjk and os.path.exists(_percorso_cjk):
        return _percorso_cjk
    try:
        dati = pymupdf.Font("cjk").buffer
        percorso = os.path.join(tempfile.gettempdir(), "pdfsuite_font_cjk.ttf")
        if not os.path.exists(percorso) or os.path.getsize(percorso) != len(dati):
            with open(percorso, "wb") as fh:
                fh.write(dati)
        _percorso_cjk = percorso
    except Exception:
        logger.warning("Font CJK non disponibile", exc_info=True)
        _percorso_cjk = None
    return _percorso_cjk


def metriche_testo(el):
    """(ascent, interlinea) in multipli della dimensione del carattere."""
    if el.get("ascent"):
        return float(el["ascent"]), float(el.get("interlinea") or 1.2)
    base = _BASE_DA_NOME.get(_chiave_font(el.get("font", "Helvetica")))
    if base:
        return _METRICHE_FONT[base]
    _, file_font, f = risolvi_font(el)
    if file_font is None:
        return _METRICHE_FONT[font_base_per(el.get("font"))[0]]
    asc = max(0.6, min(1.2, float(f.ascender)))
    return asc, max(1.15, (float(f.ascender) - float(f.descender)) * 1.15)


def larghezza_testo(el, testo):
    return _font_obj_el(el).text_length(testo, fontsize=float(el.get("size", 14)))


def _font_obj_el(el):
    return risolvi_font(el)[2]


def righe_testo(el):
    """Righe del testo, andando a capo alla larghezza del riquadro (se "a_capo")."""
    testo = el.get("testo", "")
    if not el.get("a_capo") or not el.get("w"):
        return testo.split("\n")
    larg = max(float(el["w"]), 1.0)
    f, size = _font_obj_el(el), float(el.get("size", 14))
    misura = lambda t: f.text_length(t, fontsize=size)
    risultato = []
    for paragrafo in testo.split("\n"):
        riga = ""
        for parola in paragrafo.split(" "):
            prova = parola if not riga else riga + " " + parola
            if not riga or misura(prova) <= larg:
                riga = prova
            else:
                risultato.append(riga)
                riga = parola
            # parola più lunga del riquadro: la si spezza
            while misura(riga) > larg and len(riga) > 1:
                n = len(riga) - 1
                while n > 1 and misura(riga[:n]) > larg:
                    n -= 1
                risultato.append(riga[:n])
                riga = riga[n:]
        risultato.append(riga)
    return risultato


def ingombro_testo(el):
    """(larghezza, altezza) in punti del riquadro di un testo."""
    righe = righe_testo(el)
    size = float(el.get("size", 14))
    _, interlinea = metriche_testo(el)
    larg = max([larghezza_testo(el, r) for r in righe] + [0.0])
    if el.get("a_capo") and el.get("w"):
        larg = float(el["w"])
    else:
        larg = max(larg, float(el.get("w_min") or 0))
    alt = max(interlinea * size * max(len(righe), 1), float(el.get("h_min") or 0))
    return larg, alt


_RE_MAPPA_NBSP = re.compile(rb"(?m)^([ \t]*<[0-9A-Fa-f]{4}>[ \t]+)<00[aA]0>(?=[ \t]*\r?$)")


def _spazi_normali_nei_font(doc, font_inseriti):
    """
    Nei font come Arial lo spazio e lo spazio non separabile usano lo stesso glifo e MuPDF,
    nella tabella ToUnicode, lo associa a U+00A0: copiando o cercando il testo nel PDF gli
    spazi risulterebbero "strani". Qui il glifo torna a valere uno spazio normale (U+0020),
    solo nei font aggiunti dall'editor.
    """
    nomi_per_pagina = {}
    for numero, risorsa in font_inseriti:
        nomi_per_pagina.setdefault(numero, set()).add(risorsa)
    fatti = set()
    for numero, nomi in nomi_per_pagina.items():
        for info in doc[numero].get_fonts(full=True):
            xref, nome = info[0], info[4]
            if nome not in nomi or xref in fatti:
                continue
            fatti.add(xref)
            # Font Type0: la ToUnicode è nel dizionario del font principale
            tipo, valore = doc.xref_get_key(xref, "ToUnicode")
            if tipo != "xref":
                continue
            xref_mappa = int(valore.split()[0])
            mappa = doc.xref_stream(xref_mappa)
            nuova = _RE_MAPPA_NBSP.sub(rb"\1<0020>", mappa)
            if nuova != mappa:
                doc.update_stream(xref_mappa, nuova)


def _scrivi_testo(page, el, m, font_inseriti=None, rotazione=0):
    """Scrive un testo (anche su più righe) con linea di base, allineamento, sottolineato e opacità."""
    risorsa, file_font, f = risolvi_font(el)
    if file_font and font_inseriti is not None and (page.number, risorsa) not in font_inseriti:
        page.insert_font(fontname=risorsa, fontfile=file_font)
        font_inseriti.add((page.number, risorsa))
    size = float(el.get("size", 14))
    colore = _colore_pdf(el.get("colore", "#000000"))
    opacita = float(el.get("opacita", 1.0))
    ascent, interlinea = metriche_testo(el)
    righe = righe_testo(el)
    larghezze = [f.text_length(r, fontsize=size) for r in righe]
    blocco, altezza = ingombro_testo(el)
    blocco = max([blocco] + larghezze)
    allinea = {"centro": 0.5, "destra": 1.0}.get(el.get("allinea", "sinistra"), 0.0)

    if el.get("sfondo"):
        r = pymupdf.Rect(el["x"] - 1, el["y"], el["x"] + blocco + 1, el["y"] + altezza) * m
        r.normalize()
        page.draw_rect(r, color=None, fill=_colore_pdf(el["sfondo"]), fill_opacity=opacita, overlay=True)

    for n, (riga, larg) in enumerate(zip(righe, larghezze)):
        if not riga.strip():
            continue
        x = el["x"] + (blocco - larg) * allinea
        base_y = el["y"] + ascent * size + n * interlinea * size
        page.insert_text(pymupdf.Point(x, base_y) * m, riga, fontname=risorsa, fontsize=size, color=colore,
                         rotate=rotazione, fill_opacity=opacita, stroke_opacity=opacita)
        if el.get("sottolineato"):
            y_u = base_y + size * 0.12
            page.draw_line(pymupdf.Point(x, y_u) * m, pymupdf.Point(x + larg, y_u) * m, color=colore,
                           width=max(0.5, size / 16), stroke_opacity=opacita)


def area_da_togliere(el):
    """Rettangolo (pagina come la si vede) da cui togliere il testo originale di un elemento "sostituisci".
    Si usa una fascia stretta attorno al centro dei caratteri, così le righe vicine non vengono toccate."""
    x0, y0, x1, y1 = el["orig_bbox"]
    if el.get("orig_base") is not None and el.get("orig_size"):
        b, s = float(el["orig_base"]), float(el["orig_size"])
        return pymupdf.Rect(x0 + 0.5, b - 0.45 * s, x1 - 0.5, b - 0.15 * s)
    return pymupdf.Rect(x0, y0, x1, y1)


def _immagine_con_opacita(percorso, opacita):
    """Restituisce i byte PNG dell'immagine (raddrizzata con EXIF) con l'opacità richiesta."""
    import io
    img = a_8_bit(ImageOps.exif_transpose(Image.open(percorso))).convert("RGBA")
    if opacita < 1:
        alpha = img.getchannel("A").point(lambda a: int(a * opacita))
        img.putalpha(alpha)
    buf = io.BytesIO()
    img.save(buf, "PNG")
    return buf.getvalue()


def apply_edits(input_path, output_path, elementi, progress_callback=None):
    """
    Applica le modifiche dell'editor al PDF e salva il risultato.
    `elementi` è una lista di dizionari, con coordinate in punti PDF riferite alla pagina
    come la si vede (già ruotata). Tipi supportati:
      - testo:       page, x, y (angolo in alto a sinistra), testo, font ("Helvetica"/"Times"/"Courier"),
                     size, colore, grassetto, corsivo, sottolineato, allinea, sfondo, opacita
      - sostituisci: come testo, più orig_bbox=[x0, y0, x1, y1]: il testo originale in quel riquadro
                     viene tolto davvero dal PDF (non solo coperto) e al suo posto si scrive il nuovo
      - immagine:    page, x, y, w, h, percorso, opacita
      - rettangolo / ellisse: page, x, y, w, h, colore, riempimento, spessore, opacita
      - cancella:    page, x, y, w, h (riquadro bianco che copre)
      - linea / freccia: page, punti=[(x1, y1), (x2, y2)], colore, spessore, opacita
      - disegno / evidenzia: page, punti=[(x, y), ...], colore, spessore, opacita
    """
    doc = _open_pdf(input_path)
    try:
        # Mentre si lavora le pagine stanno a rotazione 0 (su quelle anche ritagliate PyMuPDF metterebbe
        # gli elementi nel posto sbagliato); la rotazione si rimette prima di salvare.
        matrici, rotazioni = {}, {}
        for pno in {int(el["page"]) for el in elementi}:
            if 0 <= pno < len(doc):
                page = doc[pno]
                matrici[pno], rotazioni[pno] = pymupdf.Matrix(page.derotation_matrix), page.rotation
                if page.rotation:
                    page.set_rotation(0)

        # 1) Prima si tolgono i testi originali da sostituire (redazione: solo il testo,
        #    grafica e immagini restano), pagina per pagina.
        da_sostituire = {}
        for el in elementi:
            if el["tipo"] == "sostituisci" and 0 <= int(el["page"]) < len(doc):
                da_sostituire.setdefault(int(el["page"]), []).append(el)
        for pno, lista in da_sostituire.items():
            page = doc[pno]
            m = matrici[pno]
            for el in lista:
                r = area_da_togliere(el) * m
                r.normalize()
                page.add_redact_annot(r, fill=False)
            page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE,
                                  graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                                  text=pymupdf.PDF_REDACT_TEXT_REMOVE)

        # 2) Poi si aggiungono tutti gli elementi, nell'ordine in cui sono stati creati
        totale = max(len(elementi), 1)
        font_inseriti = set()
        for i, el in enumerate(elementi):
            _avanza(progress_callback, i / totale * 0.9, tr("Applicazione modifica {n} di {tot}...", n=i + 1, tot=totale))
            pno = int(el["page"])
            if not 0 <= pno < len(doc):
                continue
            page = doc[pno]
            m, rotazione = matrici[pno], rotazioni[pno]
            tipo = el["tipo"]
            colore = _colore_pdf(el.get("colore", "#000000"))
            spessore = float(el.get("spessore", 2))
            opacita = float(el.get("opacita", 1.0))

            if tipo in ("testo", "sostituisci"):
                if el.get("testo", "").strip():
                    _scrivi_testo(page, el, m, font_inseriti, rotazione)
                continue

            if tipo in ("immagine", "rettangolo", "ellisse", "cancella"):
                rect = pymupdf.Rect(el["x"], el["y"], el["x"] + el["w"], el["y"] + el["h"]) * m
                rect.normalize()

            if tipo == "immagine":
                page.insert_image(rect, stream=_immagine_con_opacita(el["percorso"], opacita),
                                  keep_proportion=False, rotate=rotazione)

            elif tipo in ("rettangolo", "ellisse", "cancella"):
                shape = page.new_shape()
                if tipo == "ellisse":
                    shape.draw_oval(rect)
                else:
                    shape.draw_rect(rect)
                if tipo == "cancella":
                    shape.finish(color=None, fill=(1, 1, 1), width=0)
                else:
                    riemp = _colore_pdf(el.get("riempimento")) if el.get("riempimento") else None
                    shape.finish(color=colore, fill=riemp, width=spessore,
                                 stroke_opacity=opacita, fill_opacity=opacita)
                shape.commit()

            elif tipo in ("linea", "freccia", "disegno", "evidenzia"):
                punti = [pymupdf.Point(x, y) * m for x, y in el.get("punti", [])]
                if len(punti) < 2:
                    continue
                shape = page.new_shape()
                if tipo in ("linea", "freccia"):
                    shape.draw_line(punti[0], punti[-1])
                    if tipo == "freccia":
                        _freccia(shape, punti[0], punti[-1], spessore)
                else:
                    shape.draw_polyline(punti)
                if tipo == "evidenzia":
                    opacita = min(opacita, 0.35)
                shape.finish(color=colore, width=spessore, closePath=False, lineCap=1, lineJoin=1,
                             stroke_opacity=opacita)
                shape.commit()

        for pno, rotazione in rotazioni.items():
            if rotazione:
                doc[pno].set_rotation(rotazione)
        if font_inseriti:
            try:
                doc.subset_fonts()  # incorpora solo i caratteri usati: file più piccolo
            except Exception:
                logger.warning("Riduzione dei font non riuscita", exc_info=True)
            try:
                _spazi_normali_nei_font(doc, font_inseriti)
            except Exception:
                logger.warning("Correzione degli spazi nei font non riuscita", exc_info=True)
        _avanza(progress_callback, 0.95, tr("Salvataggio PDF..."))
        # Salva prima in un file temporaneo: così si può anche sovrascrivere il PDF di partenza
        cartella = os.path.dirname(os.path.abspath(output_path))
        fd, temp_out = tempfile.mkstemp(suffix=".pdf", dir=cartella)
        os.close(fd)
        try:
            doc.save(temp_out, garbage=3, deflate=True)
        except Exception:
            os.remove(temp_out)
            raise
    finally:
        doc.close()
    os.replace(temp_out, output_path)
    _avanza(progress_callback, 1.0, tr("Modifiche salvate!"))


def righe_di_testo(pdf_path_o_doc, pno):
    """
    Righe di testo di una pagina, per la modalità "Modifica" dell'editor.
    Coordinate in punti sulla pagina come la si vede. Ogni riga:
    {bbox, testo, size, colore, font_pdf, font, esatto, grassetto, corsivo}
    """
    doc = pymupdf.open(pdf_path_o_doc) if isinstance(pdf_path_o_doc, str) else pdf_path_o_doc
    try:
        page = doc[pno]
        rot = page.rotation_matrix
        righe = []
        for b in page.get_text("dict")["blocks"]:
            if b["type"] != 0:
                continue
            for line in b["lines"]:
                spans = [s for s in line["spans"] if s["text"].strip()]
                # solo le righe orizzontali come le si vede (anche nelle pagine ruotate)
                direzione = pymupdf.Point(line["dir"]) * pymupdf.Matrix(rot.a, rot.b, rot.c, rot.d, 0, 0)
                if not spans or abs(direzione.y) > 0.01 or direzione.x <= 0:
                    continue
                testo = "".join(s["text"] for s in line["spans"]).strip()
                if "\ufffd" in testo:
                    continue
                principale = max(spans, key=lambda s: len(s["text"]))
                famiglia, esatto = font_base_per(principale["font"])
                nome_visibile = NOMI_FONT_BASE[famiglia]
                chiave = famiglia_da_nome_pdf(principale["font"])
                if chiave in _BASE_DA_NOME:
                    nome_visibile, esatto = NOMI_FONT_BASE[_BASE_DA_NOME[chiave]], True
                else:
                    try:
                        voce = indice_font().get(chiave)
                    except Exception:
                        voce = None
                    if voce:
                        nome_visibile, esatto = voce["nome"], True
                bbox = pymupdf.Rect(line["bbox"]) * rot
                bbox.normalize()
                size = principale["size"] or 1
                origine_y = (pymupdf.Point(principale["origin"]) * rot).y
                sb = pymupdf.Rect(principale["bbox"]) * rot
                sb.normalize()
                ascent = min(1.2, max(0.6, (origine_y - sb.y0) / size))
                interlinea = min(1.6, max(0.9, sb.height / size))
                righe.append({
                    "bbox": [bbox.x0, bbox.y0, bbox.x1, bbox.y1],
                    "testo": testo,
                    "size": round(principale["size"], 1),
                    "colore": "#" + int_to_hex_color(principale["color"]),
                    "font_pdf": principale["font"],
                    "font": nome_visibile,
                    "esatto": esatto,
                    "grassetto": _span_is_bold(principale),
                    "corsivo": _span_is_italic(principale),
                    "origine_y": origine_y,
                    "ascent": round(ascent, 3),
                    "interlinea": round(interlinea, 3),
                })
        return righe
    finally:
        if isinstance(pdf_path_o_doc, str):
            doc.close()


# =========================================================================
# OCR PDF: rende ricercabile un PDF scansionato (stile iLovePDF "OCR PDF")
# Il PDF resta identico all'originale: sotto ogni pagina viene aggiunto uno
# strato di testo invisibile riconosciuto da Tesseract (incluso in PyMuPDF).
# =========================================================================

# Lingue offerte nell'interfaccia (codice Tesseract, nome in italiano).
LINGUE_OCR = [
    ("ita", "Italiano"), ("eng", "Inglese"), ("fra", "Francese"), ("deu", "Tedesco"),
    ("spa", "Spagnolo"), ("por", "Portoghese"), ("nld", "Olandese"), ("lat", "Latino"),
    ("cat", "Catalano"), ("glg", "Galiziano"), ("eus", "Basco"), ("ron", "Rumeno"),
    ("pol", "Polacco"), ("ces", "Ceco"), ("slk", "Slovacco"), ("slv", "Sloveno"),
    ("hrv", "Croato"), ("srp_latn", "Serbo (latino)"), ("bos", "Bosniaco"), ("sqi", "Albanese"),
    ("hun", "Ungherese"), ("fin", "Finlandese"), ("swe", "Svedese"), ("dan", "Danese"),
    ("nor", "Norvegese"), ("isl", "Islandese"), ("est", "Estone"), ("lav", "Lettone"),
    ("lit", "Lituano"), ("mlt", "Maltese"), ("ell", "Greco"), ("rus", "Russo"),
    ("ukr", "Ucraino"), ("bul", "Bulgaro"), ("srp", "Serbo (cirillico)"), ("bel", "Bielorusso"),
    ("tur", "Turco"), ("ara", "Arabo"), ("heb", "Ebraico"), ("fas", "Persiano"),
    ("hin", "Hindi"), ("chi_sim", "Cinese semplificato"), ("chi_tra", "Cinese tradizionale"),
    ("jpn", "Giapponese"), ("kor", "Coreano"), ("vie", "Vietnamita"), ("tha", "Thailandese"),
    ("ind", "Indonesiano"), ("msa", "Malese"),
]
NOMI_LINGUE_OCR = dict(LINGUE_OCR)
URL_TESSDATA_FAST = "https://raw.githubusercontent.com/tesseract-ocr/tessdata_fast/main/{}.traineddata"


def _cartella_lingue_utente():
    """Dove salvare le lingue scaricate: fuori dall'exe, così restano tra un avvio e l'altro."""
    if sys.platform == "darwin":
        return os.path.join(os.path.expanduser("~"), "Library", "Application Support", "PDFSuite", "tessdata")
    return os.path.join(_cartella_dati_utente(), "tessdata")


def _lingua_presente(cartella, lang):
    p = os.path.join(cartella, f"{lang}.traineddata")
    return os.path.exists(p) and os.path.getsize(p) > 1000


def lingue_ocr_installate():
    """Codici delle lingue già disponibili senza scaricare nulla."""
    trovate = set()
    for cartella in (TESSDATA_DIR, _cartella_lingue_utente()):
        try:
            for nome in os.listdir(cartella):
                if nome.endswith(".traineddata") and _lingua_presente(cartella, nome[:-12]):
                    trovate.add(nome[:-12])
        except OSError:
            pass
    return trovate


def prepara_lingue_ocr(lingue, progress_callback=None):
    """Restituisce una cartella tessdata che contiene TUTTE le lingue richieste.
    Tesseract vuole una sola cartella: se qualche lingua manca in quella dell'app,
    si usa la cartella utente, copiandovi le lingue incluse e scaricando le altre."""
    lingue = [l for l in dict.fromkeys(lingue) if l]
    if not lingue:
        raise PdfSuiteError(tr("Seleziona almeno una lingua del documento."))
    for l in lingue:
        if not re.fullmatch(r"[a-z_]+", l):
            raise PdfSuiteError(tr("Lingua OCR non valida: {lingua}", lingua=l))
    if all(_lingua_presente(TESSDATA_DIR, l) for l in lingue):
        return TESSDATA_DIR

    dest = _cartella_lingue_utente()
    os.makedirs(dest, exist_ok=True)
    for l in lingue:
        if _lingua_presente(dest, l):
            continue
        if _lingua_presente(TESSDATA_DIR, l):
            shutil.copy2(os.path.join(TESSDATA_DIR, f"{l}.traineddata"), dest)
            continue
        nome = tr(NOMI_LINGUE_OCR.get(l, l))
        _avanza(progress_callback, 0.02, tr("Download della lingua {nome}...", nome=nome))
        finale = os.path.join(dest, f"{l}.traineddata")
        parziale = finale + ".part"
        try:
            urllib.request.urlretrieve(URL_TESSDATA_FAST.format(l), parziale)
            os.replace(parziale, finale)
        except Exception as e:
            logger.warning("Download lingua %s fallito: %s", l, e)
            try:
                os.remove(parziale)
            except OSError:
                pass
            raise PdfSuiteError(
                tr("Non è stato possibile scaricare la lingua {nome}.\n"
                   "Controlla la connessione a Internet e riprova.", nome=nome))
    return dest


def _pagina_ha_testo(page, scansione):
    """True se la pagina contiene già testo vero (non serve l'OCR).
    Su una scansione qualche carattere (es. un numero di pagina timbrato) non basta."""
    caratteri = len("".join(page.get_text("text").split()))
    return caratteri >= (50 if scansione else 5)


def _pagina_scansionata(page):
    """True se la pagina è (quasi) solo un'immagine che copre gran parte del foglio."""
    area_pagina = abs(page.rect) or 1
    coperta = 0.0
    try:
        for info in page.get_image_info():
            r = pymupdf.Rect(info["bbox"]) & page.rect
            coperta += abs(r)
    except Exception:
        return False
    return coperta / area_pagina >= 0.5


_VOCALI = "aeiouyàèéìòùáíóúâêîôûäëïöüåæøœ"


def _parola_plausibile(parola):
    """Una parola "vera": solo lettere, con almeno una vocale, maiuscole/minuscole normali
    (tutto minuscolo, tutto maiuscolo o con l'iniziale maiuscola) e senza 5 consonanti di fila.
    Il testo letto al contrario dà parole come "aUoISUEIS" o "ejjap" che qui vengono scartate."""
    p = parola.strip(".,:;!?()[]\"'«»“”‘’")
    if len(p) < 3 or not p.isalpha():
        return False
    if not (p.islower() or p.isupper() or (p[0].isupper() and p[1:].islower())):
        return False
    minuscola = p.lower()
    if not any(c in _VOCALI for c in minuscola):
        return False
    return not re.search(r"[^" + _VOCALI + r"]{5,}", minuscola)


def _parole_plausibili(page, lingua, tessdata):
    """(parole plausibili, parole lette) con un OCR veloce: serve a capire il verso giusto."""
    tp = page.get_textpage_ocr(dpi=150, full=True, language=lingua, tessdata=tessdata)
    parole = [w[4] for w in page.get_text("words", textpage=tp)]
    return sum(1 for w in parole if _parola_plausibile(w)), len(parole)


def rileva_rotazione(page, lingua, tessdata, progress_callback=None, valore=0.0, messaggio=""):
    """Gradi (0, 90, 180, 270) da aggiungere alla rotazione della pagina perché il testo sia dritto.
    Si prova il verso attuale; se le parole lette non sono quasi tutte plausibili si prova il verso
    capovolto e, se nessuno dei due convince, anche i due di traverso. Vince il verso con più
    parole plausibili."""
    r0 = page.rotation
    try:
        buone, lette = _parole_plausibili(page, lingua, tessdata)
        punteggi, quote = {0: buone}, {0: buone / max(lette, 1)}
        if buone >= 15 and quote[0] >= 0.8:
            return 0          # pagina già leggibile: niente prove inutili
        for r in (180, 90, 270):
            _avanza(progress_callback, valore, messaggio)   # permette di annullare tra una prova e l'altra
            page.set_rotation((r0 + r) % 360)
            buone, lette = _parole_plausibili(page, lingua, tessdata)
            punteggi[r], quote[r] = buone, buone / max(lette, 1)
            if r == 180:
                meglio = max((0, 180), key=punteggi.get)
                altro = 180 if meglio == 0 else 0
                if punteggi[meglio] >= 15 and quote[meglio] >= 0.6 and \
                        punteggi[meglio] >= punteggi[altro] * 1.2 + 3:
                    break      # testo orizzontale (dritto o capovolto): inutile provare di traverso
    finally:
        page.set_rotation(r0)
    migliore = max(punteggi, key=punteggi.get)
    # Si gira solo se nel verso scelto si legge testo vero (la maggior parte delle parole
    # plausibili): le tabelle con scritte piccole, lette di traverso, danno tante parole
    # "quasi vere" ma in mezzo a molte di più senza senso, e non devono far girare la pagina.
    if migliore != 0 and punteggi[migliore] >= max(8, punteggi[0] * 1.2 + 3) and quote[migliore] >= 0.5:
        return migliore
    return 0


def rileva_inclinazione(page, limite=8.0):
    """Angolo (gradi, antiorario) per raddrizzare una scansione storta.
    Metodo del profilo orizzontale: le righe di testo dritte danno il profilo più 'a gradini'."""
    pix = page.get_pixmap(dpi=72, colorspace=pymupdf.csGRAY, annots=False)
    return inclinazione_immagine(Image.frombytes("L", (pix.width, pix.height), pix.samples), limite)


def inclinazione_immagine(img, limite=8.0):
    """Come rileva_inclinazione, per un'immagine in scala di grigi (circa 72 DPI)."""
    import numpy as np
    inv = ImageOps.invert(img)

    def nitidezza(angolo):
        righe = np.asarray(inv.rotate(angolo, resample=Image.BILINEAR), dtype=np.float32).sum(axis=1)
        return float(np.var(np.diff(righe)))

    base = nitidezza(0.0)
    if base == 0:
        return 0.0
    grossa = max(np.arange(-limite, limite + 0.01, 0.5), key=nitidezza)
    fine = max(np.arange(grossa - 0.5, grossa + 0.51, 0.1), key=nitidezza)
    # solo se il miglioramento è netto, per non "storcere" pagine già dritte
    if abs(fine) < 0.3 or nitidezza(fine) < base * 1.15:
        return 0.0
    return round(float(fine), 1)


def _soglia_otsu(img_l):
    """Soglia automatica per il bianco e nero (metodo di Otsu)."""
    hist = img_l.histogram()
    totale = sum(hist)
    somma = sum(i * h for i, h in enumerate(hist))
    sb, wb, migliore, soglia = 0.0, 0, -1.0, 128
    for t in range(256):
        wb += hist[t]
        if wb == 0:
            continue
        wf = totale - wb
        if wf == 0:
            break
        sb += t * hist[t]
        mb, mf = sb / wb, (somma - sb) / wf
        var = wb * wf * (mb - mf) ** 2
        if var > migliore:
            migliore, soglia = var, t
    return soglia


def _dpi_scansione(page):
    """Risoluzione dell'immagine più grande della pagina, limitata tra 150 e 300 DPI."""
    dpi = 0
    try:
        for info in page.get_image_info():
            larg = pymupdf.Rect(info["bbox"]).width
            if larg > 0 and info.get("width"):
                dpi = max(dpi, info["width"] / larg * 72)
    except Exception:
        pass
    return int(min(300, max(150, dpi or 200)))


def _ridisegna_scansione(page, angolo=0.0, colore="originale"):
    """Sostituisce il contenuto di una pagina scansionata con la sua immagine
    raddrizzata e/o convertita in bianco e nero / scala di grigi."""
    dpi = _dpi_scansione(page)
    cs = pymupdf.csRGB if colore == "originale" else pymupdf.csGRAY
    pix = page.get_pixmap(dpi=dpi, colorspace=cs, annots=False)
    modo = "RGB" if cs == pymupdf.csRGB else "L"
    img = Image.frombytes(modo, (pix.width, pix.height), pix.samples)
    if angolo:
        bianco = (255, 255, 255) if modo == "RGB" else 255
        img = img.rotate(angolo, resample=Image.BICUBIC, expand=False, fillcolor=bianco)
    buf = io.BytesIO()
    if colore == "bn":
        soglia = _soglia_otsu(img)
        img = img.point(lambda v: 255 if v > soglia else 0).convert("1")
        img.save(buf, "PNG", optimize=True)
    else:
        img.save(buf, "JPEG", quality=85, optimize=True)

    doc = page.parent
    for xref in page.get_contents():
        doc.update_stream(xref, b" ")
    doc.xref_set_key(page.xref, "Resources", "<<>>")
    page.insert_image(page.rect, stream=buf.getvalue())


def _senza_griglie(pix, dpi):
    """
    Tesseract salta quasi per intero le tabelle con le linee, scambiandole per figure. Qui le linee delle
    griglie si cancellano dall'immagine da leggere (la pagina non cambia).
    Restituisce (immagine, linee): le linee sono (x0, y0, x1, y1) in punti.
    """
    import cv2
    import numpy as np
    try:
        if pix.alpha or pix.colorspace is None or pix.colorspace.n not in (1, 3):
            return pix, []
        img = np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width, pix.n).copy()
        grigio = img[:, :, 0] if pix.n == 1 else cv2.cvtColor(img, cv2.COLOR_RGB2GRAY)
        scuro = cv2.adaptiveThreshold(grigio, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV,
                                      int(dpi / 12) * 2 + 1, 12)
        spesso = max(5, round(dpi / 25))           # oltre 3 punti circa è una fascia, non una linea

        def cerca(nucleo, nucleo_spesso):
            lunghe = cv2.morphologyEx(scuro, cv2.MORPH_OPEN, np.ones(nucleo, np.uint8))
            return cv2.subtract(lunghe, cv2.morphologyEx(lunghe, cv2.MORPH_OPEN, np.ones(nucleo_spesso, np.uint8)))

        orizzontali = cerca((1, int(dpi * 0.5)), (spesso, 1))
        verticali = cerca((int(dpi * 0.15), 1), (1, spesso))
        insieme = cv2.dilate(cv2.bitwise_or(orizzontali, verticali), np.ones((5, 5), np.uint8))
        quanti, zone, misure, _ = cv2.connectedComponentsWithStats(insieme)
        maschera = np.zeros_like(scuro)
        linee = []
        for n in range(1, quanti):
            x, y, w, h = misure[n][:4]
            if w < dpi * 0.5 or h < dpi * 0.15:
                continue
            zona = zone[y:y + h, x:x + w] == n
            pezzi = []
            for strato, lungo in ((orizzontali, 2), (verticali, 3)):
                parte = np.where(zona, strato[y:y + h, x:x + w], 0).astype(np.uint8)
                # i tratti interrotti della stessa linea si riuniscono
                parte = cv2.morphologyEx(parte, cv2.MORPH_CLOSE, np.ones((1, 9) if lungo == 2 else (9, 1), np.uint8))
                _, _, st, _ = cv2.connectedComponentsWithStats(parte)
                pezzi.append([tuple(int(v) for v in s[:4]) for s in st[1:]
                              if s[lungo] >= (dpi * 0.5 if lungo == 2 else dpi * 0.15)])
            # una griglia ha almeno due linee per verso: così non si toccano le lettere e le sottolineature
            if len(pezzi[0]) < 2 or len(pezzi[1]) < 2:
                continue
            maschera[y:y + h, x:x + w][zona & (insieme[y:y + h, x:x + w] > 0)] = 255
            if len(pezzi[0]) + len(pezzi[1]) < 5:
                continue                      # un riquadro solo: si legge dentro, ma non è una tabella
            k = 72 / dpi
            linee += [((x + a) * k, (y + b + d / 2) * k, (x + a + c) * k, (y + b + d / 2) * k) for a, b, c, d in pezzi[0]]
            linee += [((x + a + c / 2) * k, (y + b) * k, (x + a + c / 2) * k, (y + b + d) * k) for a, b, c, d in pezzi[1]]
        if not maschera.any():
            return pix, []
        # ogni punto cancellato prende il colore più chiaro lì intorno, cioè quello del foglio
        fondo = cv2.dilate(img, np.ones((spesso * 2 + 1, spesso * 2 + 1), np.uint8)).reshape(img.shape)
        img[maschera > 0] = fondo[maschera > 0]
        return pymupdf.Pixmap(pix.colorspace, pix.width, pix.height, img.tobytes(), False), linee
    except Exception:
        logger.warning("Linee delle tabelle non tolte", exc_info=True)
        return pix, []


def _disegna_griglia(page, linee):
    """Rimette sulla pagina le linee delle tabelle, come disegno: così find_tables le riconosce."""
    for x0, y0, x1, y1 in linee:
        page.draw_line(pymupdf.Point(x0, y0), pymupdf.Point(x1, y1), width=0.5)


def _strato_testo_ocr(page, lingua, tessdata, dpi=300, linee=None):
    """Esegue l'OCR della pagina e restituisce un PDF di una pagina che contiene SOLO
    il testo invisibile (l'immagine creata da Tesseract viene tolta).
    Se 'linee' è una lista, ci aggiunge le linee delle tabelle trovate (vedi _senza_griglie)."""
    pix, trovate = _senza_griglie(page.get_pixmap(dpi=dpi, annots=False), dpi)
    if linee is not None:
        linee += trovate
    pix.set_dpi(dpi, dpi)
    dati = pix.pdfocr_tobytes(compress=True, language=lingua, tessdata=tessdata)
    ocr = pymupdf.open("pdf", dati)
    pag = ocr[0]
    for xref in pag.get_contents():
        stream = ocr.xref_stream(xref)
        ocr.update_stream(xref, re.sub(rb"/[A-Za-z]\w*\s+Do\b", b"", stream))
    ocr.xref_set_key(pag.xref, "Resources/XObject", "null")
    return ocr


@_scrive_in_sicurezza()
def ocr_pdf(input_path, output_path, lingue=("ita",), rotazione_auto=True, raddrizza=True,
            colore="originale", progress_callback=None, griglie=False):
    """
    Rende ricercabile e selezionabile un PDF scansionato, lasciandolo identico all'originale.
    - lingue: codici Tesseract (es. ["ita", "eng"]), usati insieme;
    - rotazione_auto: gira le pagine messe di traverso o sottosopra;
    - raddrizza: corregge le scansioni inclinate (solo pagine scansionate);
    - colore: "originale", "bn" (bianco e nero) o "grigi" (solo pagine scansionate);
    - griglie: ridisegna le linee delle tabelle, per chi poi deve riconoscerle (PDF in Excel).
    Le pagine che contengono già testo vengono lasciate come sono.
    Restituisce un dizionario con il riepilogo.
    """
    if colore not in ("originale", "bn", "grigi"):
        colore = "originale"
    _avanza(progress_callback, 0.01, tr("Preparazione delle lingue..."))
    tessdata = os.path.abspath(prepara_lingue_ocr(list(lingue), progress_callback))
    lingua = "+".join(dict.fromkeys(lingue))

    doc = _open_pdf(input_path)
    esito = {"pagine": len(doc), "riconosciute": 0, "gia_testo": 0, "ruotate": 0, "raddrizzate": 0,
             "parole": 0}
    try:
        totale = len(doc)
        for i, page in enumerate(doc):
            base = 0.03 + 0.92 * i / totale
            _avanza(progress_callback, base, tr("Riconoscimento del testo: pagina {n} di {tot}...", n=i + 1, tot=totale))
            scansione = _pagina_scansionata(page)
            if _pagina_ha_testo(page, scansione):
                esito["gia_testo"] += 1
                continue
            if not scansione and not page.get_drawings() and not page.get_images():
                continue  # pagina bianca: niente da riconoscere

            messaggio = tr("Riconoscimento del testo: pagina {n} di {tot}...", n=i + 1, tot=totale)
            _raddrizza_pagina(page)
            if rotazione_auto:
                giro = rileva_rotazione(page, lingua, tessdata, progress_callback, base, messaggio)
                if giro:
                    page.set_rotation(giro)
                    _raddrizza_pagina(page)
                    esito["ruotate"] += 1
            _avanza(progress_callback, base, messaggio)   # qui si può annullare
            if scansione:
                angolo = rileva_inclinazione(page) if raddrizza else 0.0
                _avanza(progress_callback, base, messaggio)
                if angolo:
                    _ridisegna_scansione(page, angolo)
                    esito["raddrizzate"] += 1

            _avanza(progress_callback, base + 0.5 * 0.92 / totale,
                    tr("Riconoscimento del testo: pagina {n} di {tot}...", n=i + 1, tot=totale))
            linee = []
            ocr = _strato_testo_ocr(page, lingua, tessdata, linee=linee)      # sui colori veri: in bianco e nero si perde testo
            if scansione and colore != "originale":
                _ridisegna_scansione(page, 0.0, colore)
            try:
                parole = len(ocr[0].get_text("words"))
                if parole:
                    page.show_pdf_page(page.rect, ocr, 0, overlay=True)
                    if griglie:
                        _disegna_griglia(page, linee)
                    esito["riconosciute"] += 1
                    esito["parole"] += parole
            finally:
                ocr.close()

        _avanza(progress_callback, 0.97, tr("Salvataggio del PDF ricercabile..."))
        doc.save(output_path, garbage=3, deflate=True)
    finally:
        doc.close()
    _avanza(progress_callback, 1.0, tr("OCR completato!"))
    return esito
