# PDF Factory Studio (v6.7)

App desktop per Windows e Mac (Python + CustomTkinter) per lavorare con i PDF: PDF in Word (anche con OCR),
unisci, dividi, comprimi, immagini in PDF, PDF in immagini, ruota, organizza, modifica PDF, OCR PDF (rende ricercabili i PDF scansionati), sblocca PDF (toglie password e blocchi su stampa e copia), proteggi PDF (password con crittografia AES a 256 bit), PDF in PowerPoint, PDF in Excel, Word/PowerPoint/Excel in PDF, traduci PDF (italiano, inglese, cinese e francese, tutto sul computer) scansiona PDF (dal telefono o dallo scanner) e firma PDF.

## Struttura
- `pdf_suite.py`: interfaccia grafica. La tabella `STRUMENTI` in cima descrive tutti gli strumenti.
- `pdf_engine.py`: tutta la logica sui PDF, senza interfaccia.
- `pdf_editor.py`: l'editor di "Modifica PDF" (annotazioni e modifica del testo esistente).
- `pdf_organizza.py`: la griglia di "Organizza PDF" (trascina, ruota, elimina e aggiungi pagine).
- `pdf_traduci.py` e `lingue_traduzione.py`: "Traduci PDF". Traduzione offline con i modelli open source OPUS-MT dell'Università di Helsinki (italiano, Apache 2.0, convertiti per CTranslate2 e pubblicati nella Release `modelli-traduzione` del repo pubblico) e di Argos Translate (cinese e francese), eseguiti con CTranslate2 + SentencePiece e scaricati al primo uso in `%LOCALAPPDATA%\PDFSuite\traduzione` (circa 100 MB per direzione, da/verso l'inglese; le altre coppie passano dall'inglese). Impaginazione: il testo originale si toglie e la traduzione si scrive nello stesso punto, con lo stesso stile.
- `pdf_office.py`: conversioni con Office (v6.4). PDF in PowerPoint (sfondo della pagina + caselle di testo modificabili, python-pptx) e PDF in Excel (tabelle di PyMuPDF + testo in colonne, numeri veri, OCR per le scansioni, openpyxl). Word/PowerPoint/Excel in PDF: usa Microsoft Office se è installato (PowerShell + COM, il PDF è identico a "Salva come PDF"), altrimenti LibreOffice, altrimenti il convertitore interno (solo .docx/.pptx/.xlsx, impaginazione con MuPDF e i font del computer).
- `pdf_scansiona.py` (motore) e `pdf_scansiona_ui.py` (schermate): "Scansiona PDF" (v6.5). Dal telefono: il PC apre una piccola pagina web sulla rete di casa, solo finché lo strumento è aperto, con un codice segreto nel QR; le foto vanno direttamente al PC, senza Internet. Dallo scanner: Windows WIA con PowerShell (solo Windows), piano o alimentatore. Ritaglio del foglio, prospettiva e filtri (Magico, Schiarisci, bianco e nero, grigi) con OpenCV; OCR facoltativo. Con più schede di rete si può forzare l'indirizzo con la variabile `PDFSUITE_INDIRIZZO`.
- `pdf_firma.py` (motore) e `pdf_firma_ui.py` (schermate): "Firma PDF" (v6.6). Firma scritta con 6 caratteri calligrafici (`assets/firme/`, licenze OFL e Apache), disegnata o presa da una foto (lo sfondo del foglio si toglie con OpenCV), più iniziali, data, nome, testo e timbro. Le schermate si basano sull'editor di `pdf_editor.py`. Le firme da ricordare sono in `%LOCALAPPDATA%\PDFSuite\firme`. È una firma semplice (un'immagine sulla pagina), non una firma digitale con certificato.
- `lingua.py` e `traduzioni_en.py`: lingua dell'interfaccia (italiano e inglese). Al primo avvio vale la lingua del sistema, poi si cambia dall'ingranaggio in alto a destra; la scelta è salvata in `impostazioni.json` (`%LOCALAPPDATA%\PDFSuite` su Windows, `~/Library/Application Support/PDFSuite` su Mac). Ogni testo passa da `tr("testo italiano")`: un testo nuovo va aggiunto anche in `traduzioni_en.py` (un test lo controlla).
- `pop_stile.py` e `assets/`: la grafica "Pop" della v6 (colori, font Space Grotesk e Archivo Black con licenza OFL, icone, tema CustomTkinter, schede e pulsanti disegnati).
- `LICENSE`, `THIRD_PARTY_LICENSES.txt`, `licenze/` e `strumenti_sviluppo/genera_licenze.py`: licenza del programma e licenze dei componenti di terze parti (vedi in fondo).
- `tests/`: test automatici del motore.
- `tessdata/`: lingue per l'OCR incluse nell'exe (le altre si scaricano al primo uso in `%LOCALAPPDATA%\PDFSuite\tessdata`).
- `pdf_factory_studio_v6.7.spec` (e le vecchie spec, dalla v6 alla v6.6): ricetta di PyInstaller per creare l'exe di Windows.
- `pdf_suite_mac.spec` e `.github/workflows/build-mac.yml`: versione per Mac, compilata da GitHub.

## Avvio da sorgente
```
pip install -r requirements.txt
python pdf_suite.py
```

## Test
```
python -m pytest tests
```

## Creare l'exe
```
py -m PyInstaller --noconfirm pdf_factory_studio_v6.7.spec
```
L'exe esce in `dist\PDF Factory Studio v6.7.exe`. Le DLL di SentencePiece (cartella `sentencepiece.libs`) sono incluse dalla spec: senza, Traduci PDF si ferma con "DLL load failed while importing _sentencepiece".

## Versione per Mac
Un exe di Windows non funziona su Mac, e l'app per Mac va compilata su un Mac. Lo fa GitHub:
a ogni invio (push) sul ramo `main` il workflow "Build Mac" esegue i test, crea `PDF Factory Studio.app`
per Mac Apple (M1-M4) e per Mac Intel e la mette in `PDF-Factory-Studio-Mac-Apple-Silicon.dmg` e `PDF-Factory-Studio-Mac-Intel.dmg`, scaricabile dalla pagina **Actions** del repository
(ultima esecuzione, sezione *Artifacts*).

L'app non è firmata da Apple: la prima volta, sul Mac, clic destro sull'app > **Apri** > **Apri**
(oppure Impostazioni di Sistema > Privacy e sicurezza > "Apri comunque").

## Versioni
Ogni versione ha un'etichetta (tag) nel repository, a partire da `v6`.

## Log
Gli errori vengono scritti in `%LOCALAPPDATA%\PDFSuite\pdf_suite.log` (Windows)
o in `~/Library/Logs/PDFSuite/pdf_suite.log` (Mac).

## Crediti dei modelli di traduzione
Traduci PDF usa i modelli OPUS-MT dell'Università di Helsinki; cinese e francese arrivano dai pacchetti di [Argos Translate](https://github.com/argosopentech/argos-translate) (codice MIT/CC0).
I modelli inglese↔francese e inglese↔cinese derivano da OPUS-MT (Jörg Tiedemann e Santhosh Thottingal, licenza CC-BY 4.0).
I modelli italiano↔inglese sono OPUS-MT dell'Università di Helsinki ([opus-mt-en-it](https://huggingface.co/Helsinki-NLP/opus-mt-en-it), [opus-mt-it-en](https://huggingface.co/Helsinki-NLP/opus-mt-it-en), licenza Apache 2.0), convertiti per CTranslate2).

## Licenza / License
Copyright (C) 2026 Salvatore Messana

PDF Factory Studio è software libero: puoi ridistribuirlo e/o modificarlo secondo i termini della
**GNU Affero General Public License v3.0** o (a tua scelta) di una versione successiva, pubblicata dalla
Free Software Foundation. È distribuito senza alcuna garanzia. Il testo completo è nel file [`LICENSE`](LICENSE).

PDF Factory Studio is free software: you can redistribute it and/or modify it under the terms of the
**GNU Affero General Public License v3.0** or (at your option) any later version, as published by the
Free Software Foundation. It comes with ABSOLUTELY NO WARRANTY. See [`LICENSE`](LICENSE).

L'app usa PyMuPDF/MuPDF (Artifex Software, AGPL v3) e altri componenti di terze parti, ognuno con la propria
licenza: l'elenco completo, con i testi, è in [`THIRD_PARTY_LICENSES.txt`](THIRD_PARTY_LICENSES.txt), e si
legge anche dentro l'app (ingranaggio in alto a destra → *Licenze e codice sorgente*).
Per rigenerarlo dopo aver cambiato le librerie: `py strumenti_sviluppo/genera_licenze.py`.

Codice sorgente / Source code: https://github.com/salvatoremessana1988-cmyk/pdf-factory-studio

## Sito e privacy
- Pagina dell'app: https://salvatoremessana1988-cmyk.github.io/pdf-factory-studio/
- Privacy policy: https://salvatoremessana1988-cmyk.github.io/pdf-factory-studio/privacy.html (file in `docs/`)
