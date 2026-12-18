# PDF Factory Studio - Copyright (C) 2026 Salvatore Messana
# SPDX-License-Identifier: AGPL-3.0-or-later
"""
Motore di "Scansiona PDF" (v6.5), senza interfaccia:

  1. SCANNER   scansione da uno scanner collegato al PC con Windows WIA (PowerShell + COM, come
               per Office in pdf_office.py: nessuna libreria in più);
  2. TELEFONO  una piccola pagina web servita dal PC sulla rete di casa: il telefono inquadra il
               QR, scatta le foto e le manda al PC. Niente passa da Internet;
  3. IMMAGINI  ritaglio automatico del foglio, raddrizzamento, bianco e nero (OpenCV);
  4. PDF       le pagine in un unico PDF, se serve ricercabile con l'OCR di pdf_engine.

Ogni pagina è un dizionario:
  {"id": n, "file": percorso, "rotazione": 0/90/180/270, "dpi": dello scanner o None per le foto,
   "angoli": None (ritaglio automatico) oppure i 4 angoli scelti a mano}
Gli angoli sono frazioni (0-1) di larghezza e altezza, nell'ordine: alto-sinistra, alto-destra,
basso-destra, basso-sinistra.
"""
import hmac
import html
import io
import json
import math
import os
import secrets
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from PIL import Image, ImageOps

import lingua
import pdf_engine
from lingua import tr
from pdf_engine import PdfSuiteError, OperazioneAnnullata, _avanza, logger

INTERA = ((0.0, 0.0), (1.0, 0.0), (1.0, 1.0), (0.0, 1.0))     # nessun ritaglio

# =========================================================================
# 1. SCANNER COLLEGATO AL PC (WINDOWS WIA)
# =========================================================================
SCANNER_DISPONIBILE = sys.platform == "win32"

# Una riga per scanner: id <tab> nome <tab> capacità (1 = alimentatore, 2 = piano, 4 = fronte/retro)
_SCRIPT_ELENCO = r"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$wia = New-Object -ComObject WIA.DeviceManager
foreach ($info in $wia.DeviceInfos) {
  if ($info.Type -ne 1) { continue }
  $nome = 'Scanner'
  foreach ($p in $info.Properties) { if ($p.PropertyID -eq 7) { $nome = $p.Value } }
  $cap = 2
  try { foreach ($p in $info.Connect().Properties) { if ($p.PropertyID -eq 3086) { $cap = $p.Value } } } catch { }
  [Console]::WriteLine("SCANNER`t$($info.DeviceID)`t$nome`t$cap")
}
"""

# Scansiona e salva le pagine in PFS_DIR. Scrive "PAGINA <percorso>" a ogni foglio, o "ERRORE <codice>".
_SCRIPT_SCANSIONE = r"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
function Leggi($oggetto, $id) {
  foreach ($p in $oggetto.Properties) { if ($p.PropertyID -eq $id) { return $p.Value } }
  return $null
}
function Imposta($oggetto, $id, $valore) {
  foreach ($p in $oggetto.Properties) { if ($p.PropertyID -eq $id) { try { $p.Value = $valore } catch { }; return } }
}
try {
  $wia = New-Object -ComObject WIA.DeviceManager
  $dev = $null
  foreach ($info in $wia.DeviceInfos) { if ($info.DeviceID -eq $env:PFS_DEV) { $dev = $info.Connect() } }
  if ($null -eq $dev) { [Console]::WriteLine('ERRORE 80210015'); exit 1 }
  $dpi = [int]$env:PFS_DPI
  $alimentatore = $env:PFS_FONTE -eq 'alimentatore'
  if ($alimentatore) {
    Imposta $dev 3088 1
    Imposta $dev 3096 1
    $largo = Leggi $dev 3076; $alto = Leggi $dev 3077
    if ($alto -gt 11700) { $alto = 11700 }
  } else {
    Imposta $dev 3088 2
    $largo = Leggi $dev 3074; $alto = Leggi $dev 3075
  }
  $item = $null
  foreach ($i in $dev.Items) { $item = $i; break }
  Imposta $item 6146 ([int]$env:PFS_INTENTO)
  Imposta $item 6147 $dpi
  Imposta $item 6148 $dpi
  Imposta $item 6149 0
  Imposta $item 6150 0
  if ($largo -gt 0 -and $alto -gt 0) {
    Imposta $item 6151 ([int][math]::Floor($largo * $dpi / 1000))
    Imposta $item 6152 ([int][math]::Floor($alto * $dpi / 1000))
  }
  $n = 0
  while ($true) {
    try { $img = $item.Transfer('{B96B3CAB-0728-11D3-9D7B-0000F81EF32E}') }
    catch {
      $codice = '{0:X8}' -f $_.Exception.GetBaseException().HResult
      if ($n -gt 0 -and $codice -eq '80210003') { break }
      throw
    }
    $n++
    $file = Join-Path $env:PFS_DIR ('scanner_{0}_{1:000}.bmp' -f $env:PFS_SERIE, $n)
    $img.SaveFile($file)
    [Console]::WriteLine("PAGINA $(Leggi $item 6147) $file")
    if (-not $alimentatore) { break }
  }
} catch {
  [Console]::WriteLine('ERRORE ' + ('{0:X8}' -f $_.Exception.GetBaseException().HResult))
  [Console]::Error.WriteLine($_.Exception.Message)
  exit 1
}
"""


def _messaggio_errore_wia(codice):
    messaggi = {
        "80210002": tr("La carta si è inceppata nello scanner."),
        "80210003": tr("Non ci sono fogli nell'alimentatore dello scanner."),
        "80210005": tr("Lo scanner è spento o non collegato."),
        "80210006": tr("Lo scanner è occupato: chiudi gli altri programmi che lo usano e riprova."),
        "80210015": tr("Lo scanner non è più collegato. Controlla il cavo o la rete e riprova."),
        "80210016": tr("Il coperchio dello scanner è aperto."),
    }
    return messaggi.get(codice) or tr("Lo scanner ha dato un errore ({codice}). Controlla che sia acceso e riprova.",
                                      codice=codice or "?")


def _avvia_powershell(script, **ambiente):
    return subprocess.Popen(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Sta", "-ExecutionPolicy", "Bypass", "-Command", script],
        env=dict(os.environ, **ambiente), stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
        stderr=subprocess.PIPE, encoding="utf-8", errors="replace", creationflags=0x08000000)   # nessuna finestra


def elenca_scanner(timeout=25):
    """Scanner collegati: [{"id", "nome", "alimentatore": bool, "piano": bool}]."""
    if not SCANNER_DISPONIBILE:
        return []
    proc = _avvia_powershell(_SCRIPT_ELENCO)
    try:
        out, err = proc.communicate(timeout=timeout)
    except subprocess.TimeoutExpired:
        proc.kill()
        proc.communicate()
        logger.warning("Ricerca degli scanner: nessuna risposta in %s secondi", timeout)
        return []
    if proc.returncode:
        logger.warning("Ricerca degli scanner non riuscita: %s", err.strip()[:500])
    trovati = []
    for riga in out.splitlines():
        campi = riga.split("\t")
        if campi[0] == "SCANNER" and len(campi) == 4:
            capacita = int(campi[3]) if campi[3].strip().isdigit() else 2
            trovati.append({"id": campi[1], "nome": campi[2].strip() or "Scanner",
                            "alimentatore": bool(capacita & 1), "piano": bool(capacita & 2) or not capacita & 1})
    return trovati


def scansiona(id_scanner, cartella, dpi=300, colore=True, alimentatore=False, su_pagina=None, annulla=None):
    """
    Scansiona un foglio dal piano, o tutti i fogli dell'alimentatore, e restituisce [(percorso, dpi)].
    su_pagina(percorso, dpi) viene chiamata a ogni foglio; 'annulla' è un threading.Event.
    """
    proc = _avvia_powershell(_SCRIPT_SCANSIONE, PFS_DEV=id_scanner, PFS_DPI=str(int(dpi)), PFS_DIR=cartella,
                             PFS_INTENTO="1" if colore else "2", PFS_SERIE=secrets.token_hex(4),
                             PFS_FONTE="alimentatore" if alimentatore else "piano")
    finito = threading.Event()

    def sorveglia():
        while not finito.wait(0.2):
            if annulla is not None and annulla.is_set():
                proc.kill()
                return
    threading.Thread(target=sorveglia, daemon=True).start()

    pagine, codice = [], None
    try:
        for riga in proc.stdout:
            riga = riga.strip()
            if riga.startswith("PAGINA "):
                _, dpi_vero, bmp = riga.split(" ", 2)
                dpi_vero = int(dpi_vero) if dpi_vero.isdigit() else int(dpi)
                percorso = os.path.splitext(bmp)[0] + ".png"
                with Image.open(bmp) as img:      # il BMP di un A4 a 300 dpi pesa 26 MB
                    img.convert("RGB" if colore else "L").save(percorso, "PNG", compress_level=3)
                os.remove(bmp)
                pagine.append((percorso, dpi_vero))
                if su_pagina:
                    su_pagina(percorso, dpi_vero)
            elif riga.startswith("ERRORE "):
                codice = riga[7:].strip()
        errore = proc.stderr.read()
        proc.wait()
    except BaseException:
        proc.kill()
        proc.wait()
        raise
    finally:
        finito.set()
        proc.stdout.close()
        proc.stderr.close()
    if annulla is not None and annulla.is_set():
        raise OperazioneAnnullata()
    if codice or (proc.returncode and not pagine):
        logger.warning("Scansione non riuscita (%s): %s", codice, errore.strip()[:500])
        raise PdfSuiteError(_messaggio_errore_wia(codice))
    return pagine


# =========================================================================
# 2. TELEFONO: PAGINA WEB SULLA RETE DI CASA
# =========================================================================
MAX_BYTE_FOTO = 40 * 1024 * 1024
MAX_PIXEL_FOTO = 120_000_000
MAX_FOTO = 300


def indirizzo_locale():
    """Indirizzo IPv4 del PC sulla rete di casa, o None se non è collegato a nessuna rete."""
    forzato = os.environ.get("PDFSUITE_INDIRIZZO")     # per i PC con più schede di rete (e per le prove)
    if forzato:
        return forzato
    candidati = []
    try:
        # Non spedisce nulla: chiede solo a Windows quale scheda userebbe
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("192.0.2.1", 9))
            candidati.append(s.getsockname()[0])
    except OSError:
        pass
    try:
        candidati += socket.gethostbyname_ex(socket.gethostname())[2]
    except OSError:
        pass
    buoni = [ip for ip in candidati if not ip.startswith(("127.", "169.254.", "0."))]
    privati = [ip for ip in buoni if ip.startswith(("192.168.", "10."))
               or (ip.startswith("172.") and 16 <= int(ip.split(".")[1]) <= 31)]
    return (privati or buoni or [None])[0]


def qr_pil(testo, lato=220):
    """QR del testo come immagine PIL nera su bianco, con moduli di un numero intero di pixel."""
    import cv2
    matrice = cv2.QRCodeEncoder.create().encode(testo)
    img = Image.fromarray(matrice).convert("L")
    nero = ImageOps.invert(img).getbbox()              # si toglie il bordo e se ne rimette uno di 3 moduli
    img = ImageOps.expand(img.crop(nero), 3, 255)
    modulo = max(1, lato // img.width)
    return img.resize((img.width * modulo, img.width * modulo), Image.Resampling.NEAREST)


class ServerTelefono:
    """
    Pagina web per il telefono. L'indirizzo contiene un codice segreto casuale, diverso ogni volta:
    chi non inquadra il QR non può né vedere la pagina né mandare file. Accetta solo immagini vere.
    I callback arrivano da altri thread: l'interfaccia deve passare da una coda.
    """

    def __init__(self, cartella, su_foto, su_collegato=None, indirizzo=None):
        self.cartella = cartella
        self.su_foto = su_foto
        self.su_collegato = su_collegato
        self.ricevute = 0
        self._blocco = threading.Lock()
        self._codice = secrets.token_urlsafe(9)
        ip = indirizzo or indirizzo_locale()
        if not ip:
            raise PdfSuiteError(tr("Il computer non è collegato a nessuna rete. Collegalo al Wi-Fi di casa e riprova."))
        server = self

        class Gestore(_Gestore):
            telefono = server

        try:
            self._httpd = ThreadingHTTPServer((ip, 0), Gestore)
        except OSError as e:
            raise PdfSuiteError(tr("Non è stato possibile aprire il collegamento con il telefono.") + f"\n({e})")
        self._httpd.daemon_threads = True
        self._httpd.block_on_close = False
        self.url = f"http://{ip}:{self._httpd.server_address[1]}/{self._codice}/"
        threading.Thread(target=self._httpd.serve_forever, kwargs={"poll_interval": 0.2}, daemon=True).start()

    def ferma(self):
        httpd, self._httpd = self._httpd, None
        if httpd is not None:
            httpd.shutdown()
            httpd.server_close()

    def risorsa(self, percorso):
        """'' per la pagina, 'foto' per l'invio, None se il codice segreto non è giusto."""
        parti = percorso.split("?", 1)[0].split("/")
        if len(parti) == 3 and not parti[0] and hmac.compare_digest(parti[1].encode(), self._codice.encode()):
            return parti[2]
        return None

    def salva_foto(self, dati):
        try:
            with Image.open(io.BytesIO(dati)) as img:
                formato, (larg, alt) = img.format, img.size
                img.verify()
        except Exception:
            formato = None
        if formato not in ("JPEG", "PNG", "WEBP", "MPO") or larg * alt > MAX_PIXEL_FOTO:
            return None
        with self._blocco:
            if self._httpd is None or self.ricevute >= MAX_FOTO:
                return None
            self.ricevute += 1
            n = self.ricevute
        estensione = {"PNG": ".png", "WEBP": ".webp"}.get(formato, ".jpg")
        percorso = os.path.join(self.cartella, f"telefono_{self._codice[:4].strip('-_')}{n:03d}{estensione}")
        with open(percorso, "wb") as f:
            f.write(dati)
        self.su_foto(percorso)
        return n


class _Gestore(BaseHTTPRequestHandler):
    telefono = None
    timeout = 60
    server_version = "PDFFactoryStudio"
    sys_version = ""

    def log_message(self, *args):
        pass                      # l'indirizzo contiene il codice segreto: non va nel log

    def _rispondi(self, stato, corpo, tipo="application/json"):
        self.send_response(stato)
        self.send_header("Content-Type", tipo + "; charset=utf-8")
        self.send_header("Content-Length", str(len(corpo)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("Content-Security-Policy", "default-src 'none'; style-src 'unsafe-inline'; "
                         "script-src 'unsafe-inline'; img-src blob: data:; connect-src 'self'; form-action 'none'")
        self.send_header("Connection", "close")
        self.end_headers()
        self.wfile.write(corpo)
        self.close_connection = True

    def do_GET(self):
        if self.telefono.risorsa(self.path) != "":
            self._rispondi(404, b"404", "text/plain")
            return
        if self.telefono.su_collegato:
            self.telefono.su_collegato()
        self._rispondi(200, pagina_telefono().encode("utf-8"), "text/html")

    def do_POST(self):
        if self.telefono.risorsa(self.path) != "foto":
            self._rispondi(404, b"{}")
            return
        try:
            quanti = int(self.headers.get("Content-Length", ""))
        except ValueError:
            quanti = 0
        if not 0 < quanti <= MAX_BYTE_FOTO:
            self._rispondi(413, b"{}")
            return
        dati = self.rfile.read(quanti)
        n = self.telefono.salva_foto(dati) if len(dati) == quanti else None
        if n is None:
            self._rispondi(415, b"{}")
        else:
            self._rispondi(200, json.dumps({"n": n}).encode())


_PAGINA_TELEFONO = """<!DOCTYPE html>
<html lang="@LINGUA@"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>PDF Factory Studio</title>
<style>
*{box-sizing:border-box}
body{margin:0;background:#FFF3D1;color:#111;font:700 17px/1.35 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;
 padding:20px 18px 40px;max-width:520px;margin:0 auto}
header{display:flex;align-items:center;gap:8px;font-size:20px;font-weight:900}
header span{background:#C6F432;border:2px solid #111;border-radius:99px;padding:1px 11px;font-size:13px}
h1{font-size:29px;line-height:1.1;font-weight:900;margin:24px 0 8px}
p{margin:0 0 20px;font-weight:500}
label{display:flex;align-items:center;justify-content:center;min-height:72px;border:3px solid #111;border-radius:18px;
 background:#C6F432;box-shadow:5px 5px 0 #111;font-size:21px;font-weight:900;margin:0 5px 18px 0;text-align:center;cursor:pointer}
label:active{transform:translate(5px,5px);box-shadow:none}
label.due{background:#FFD43B;min-height:56px;font-size:17px}
label:focus-within{outline:3px solid #6EA8FF;outline-offset:3px}
input{position:absolute;opacity:0;width:1px;height:1px}
#stato{border:3px solid #111;border-radius:16px;background:#fff;padding:14px 16px;margin:8px 5px 0 0}
#stato.ok{background:#DFF9C4}#stato.no{background:#FFD9D4}
#foto{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin:16px 5px 0 0}
#foto img{width:100%;aspect-ratio:3/4;object-fit:cover;border:2px solid #111;border-radius:10px;background:#fff}
</style></head><body>
<header>PDF Factory <span>Studio</span></header>
<h1>@TITOLO@</h1><p>@AIUTO@</p>
<label>@SCATTA@<input id="a" type="file" accept="image/*" capture="environment"></label>
<label class="due">@GALLERIA@<input id="b" type="file" accept="image/*" multiple></label>
<div id="stato" role="status" aria-live="polite">@PRONTO@</div><div id="foto"></div>
<script>
const T=@TESTI@,stato=document.getElementById('stato'),foto=document.getElementById('foto');
let coda=[],attivo=false,inviate=0,errori=0,ultimo='';
function dici(t,c){stato.textContent=t;stato.className=c||''}
// Il telefono gira e rimpicciolisce la foto prima di mandarla: arriva prima, e i formati come HEIC diventano JPEG
function prepara(f){return new Promise(r=>{const u=URL.createObjectURL(f),i=new Image();
 i.onload=()=>{try{const s=Math.min(1,3500/Math.max(i.naturalWidth,i.naturalHeight)),c=document.createElement('canvas');
  c.width=Math.round(i.naturalWidth*s);c.height=Math.round(i.naturalHeight*s);
  c.getContext('2d').drawImage(i,0,0,c.width,c.height);
  c.toBlob(b=>{c.width=c.height=0;URL.revokeObjectURL(u);r(b||f)},'image/jpeg',.92)}catch(e){r(f)}};
 i.onerror=()=>{URL.revokeObjectURL(u);r(f)};i.src=u})}
async function invia(){if(attivo)return;attivo=true;errori=0;
 while(coda.length){const f=coda.shift();dici(T.invio.replace('%',inviate+1));
  try{const b=await prepara(f),r=await fetch('foto',{method:'POST',body:b});
   if(r.ok){inviate++;const i=new Image();i.alt='';i.src=URL.createObjectURL(b);foto.prepend(i);
    while(foto.children.length>12){URL.revokeObjectURL(foto.lastChild.src);foto.lastChild.remove()}}
   else{errori++;ultimo=T.formato}}
  catch(e){errori+=1+coda.length;coda=[];ultimo=T.rete}}
 attivo=false;
 if(errori)dici(ultimo,'no');else dici(inviate==1?T.una:T.tante.replace('%',inviate),'ok')}
for(const id of ['a','b'])document.getElementById(id).onchange=e=>{coda.push(...e.target.files);e.target.value='';if(coda.length)invia()};
</script></body></html>"""


def pagina_telefono():
    testi = {
        "invio": tr("Invio della foto {n} al computer...", n="%"),
        "una": tr("1 foto arrivata al computer. Scattane un'altra o continua sul PC."),
        "tante": tr("{n} foto arrivate al computer. Scattane un'altra o continua sul PC.", n="%"),
        "formato": tr("Il computer non riesce ad aprire questa foto. Prova a scattarla di nuovo."),
        "rete": tr("Il computer non risponde. Controlla che il telefono sia sullo stesso Wi-Fi e che il QR sia "
                   "ancora aperto sul PC, poi riprova."),
    }
    sostituzioni = {
        "@LINGUA@": lingua.LINGUA,
        "@TITOLO@": html.escape(tr("Scansiona con il telefono")),
        "@AIUTO@": html.escape(tr("Fotografa un foglio alla volta, su un piano più scuro della carta: il ritaglio lo fa il PC.")),
        "@SCATTA@": html.escape(tr("Scatta una foto")),
        "@GALLERIA@": html.escape(tr("Scegli dalla galleria")),
        "@PRONTO@": html.escape(tr("Pronto: le foto vanno direttamente al tuo computer.")),
        "@TESTI@": json.dumps(testi).replace("<", "\\u003c"),
    }
    pagina = _PAGINA_TELEFONO
    for segno, testo in sostituzioni.items():
        pagina = pagina.replace(segno, testo)
    return pagina


# =========================================================================
# 3. RITAGLIO, RADDRIZZAMENTO, COLORE
# =========================================================================
def carica_immagine(percorso, lato_massimo=None):
    """Immagine RGB dritta secondo i dati della fotocamera; con lato_massimo la legge già ridotta (più veloce)."""
    if lato_massimo:
        with Image.open(percorso) as img:
            img.draft("RGB", (lato_massimo, lato_massimo))     # solo per i JPEG: decodifica parziale
            img = ImageOps.exif_transpose(img).convert("RGB")
        img.thumbnail((lato_massimo, lato_massimo), Image.Resampling.LANCZOS)
        return img
    return pdf_engine._carica_immagine_corretta(percorso)


def _ordina_angoli(punti):
    """Alto-sinistra, alto-destra, basso-destra, basso-sinistra."""
    cx = sum(p[0] for p in punti) / 4
    cy = sum(p[1] for p in punti) / 4
    giro = sorted(punti, key=lambda p: math.atan2(p[1] - cy, p[0] - cx))      # senso orario sullo schermo
    primo = min(range(4), key=lambda i: giro[i][0] + giro[i][1])
    return giro[primo:] + giro[:primo]


def _angoli_regolari(q):
    for i in range(4):
        ax, ay = q[i - 1][0] - q[i][0], q[i - 1][1] - q[i][1]
        bx, by = q[(i + 1) % 4][0] - q[i][0], q[(i + 1) % 4][1] - q[i][1]
        norma = math.hypot(ax, ay) * math.hypot(bx, by)
        if norma < 1 or abs(ax * bx + ay * by) / norma > 0.57:       # tra 55° e 125°
            return False
    lati = [math.dist(q[i], q[(i + 1) % 4]) for i in range(4)]
    # un lato lungo meno di metà di quello opposto non è un foglio visto di sbieco, è un'ombra o una figura
    return all(min(lati[i], lati[i + 2]) > 0.53 * max(lati[i], lati[i + 2]) for i in (0, 1))


def _bordo_di_foglio(luce, q):
    """Quanto il contorno è davvero il bordo di un foglio (0-1): dentro dev'essere più chiaro che fuori.
    Così il riquadro di una tabella (bianco dentro e fuori) o una figura scura non vengono scambiati per il foglio."""
    import numpy as np
    alt, larg = luce.shape
    passo = max(3.0, 0.012 * math.hypot(larg, alt))
    cx, cy = sum(p[0] for p in q) / 4, sum(p[1] for p in q) / 4
    quote = []
    for i in range(4):
        (x0, y0), (x1, y1) = q[i], q[(i + 1) % 4]
        lungo = math.hypot(x1 - x0, y1 - y0)
        nx, ny = (y1 - y0) / lungo, -(x1 - x0) / lungo
        if nx * ((x0 + x1) / 2 - cx) + ny * ((y0 + y1) / 2 - cy) < 0:
            nx, ny = -nx, -ny                                          # verso l'esterno
        t = np.linspace(0.06, 0.94, 40)
        px, py = x0 + (x1 - x0) * t, y0 + (y1 - y0) * t
        fx, fy = px + nx * passo, py + ny * passo
        visibile = (fx >= 0) & (fx < larg) & (fy >= 0) & (fy < alt)
        if visibile.mean() < 0.5:
            quote.append(None)                                         # il foglio esce dall'inquadratura
            continue
        dx = np.clip(px - nx * passo, 0, larg - 1).astype(int)
        dy = np.clip(py - ny * passo, 0, alt - 1).astype(int)
        fuori = luce[fy[visibile].astype(int), fx[visibile].astype(int)].astype(int)
        dentro = luce[dy[visibile], dx[visibile]].astype(int)
        quote.append(float((dentro - fuori >= 10).mean()))
    visti = [v for v in quote if v is not None]
    if len(visti) < 2 or min(visti) < (0.8 if len(visti) == 2 else 0.5):
        return 0.0
    return sum(visti) / len(visti) * (0.97 ** (4 - len(visti)))


def _lati_aderenti(contorno, quad, larg, alt):
    """Sposta i 4 lati sulla retta che segue meglio il contorno: i fogli piegati hanno i bordi un po' curvi."""
    import cv2
    import numpy as np
    punti = contorno.reshape(-1, 2).astype(np.float32)
    dentro = (punti[:, 0] > 2) & (punti[:, 1] > 2) & (punti[:, 0] < larg - 3) & (punti[:, 1] < alt - 3)
    rette = []
    for i in range(4):
        a, b = np.array(quad[i], np.float32), np.array(quad[(i + 1) % 4], np.float32)
        lungo = float(np.linalg.norm(b - a))
        verso = (b - a) / max(lungo, 1e-6)
        lungo_lato = (punti - a) @ verso / max(lungo, 1e-6)
        distanza = np.abs((punti - a) @ np.array([-verso[1], verso[0]], np.float32))
        vicini = punti[dentro & (lungo_lato > 0.06) & (lungo_lato < 0.94) & (distanza < 0.05 * max(larg, alt))]
        if len(vicini) < 0.4 * lungo:
            rette.append((a, verso))
            continue
        vx, vy, x0, y0 = cv2.fitLine(vicini, cv2.DIST_HUBER, 0, 0.01, 0.01).ravel()
        rette.append((np.array([x0, y0]), np.array([vx, vy])))
    nuovi = []
    for i in range(4):
        (p, u), (q, v) = rette[i - 1], rette[i]
        incrocio = u[0] * v[1] - u[1] * v[0]
        if abs(incrocio) < 0.3:
            return quad
        t = ((q[0] - p[0]) * v[1] - (q[1] - p[1]) * v[0]) / incrocio
        nuovo = p + u * t
        if math.dist(nuovo, quad[i]) > 0.08 * max(larg, alt):
            return quad
        nuovi.append((float(min(larg - 1, max(0, nuovo[0]))), float(min(alt - 1, max(0, nuovo[1])))))
    return nuovi


def _foglio_per_colore(rgb):
    """Cerca il foglio separando due "materiali", quello al centro e quello lungo i bordi della foto (GrabCut): funziona
    anche se lo sfondo è chiaro quanto la carta, a trama o a macchie. -> 4 angoli in pixel, oppure None."""
    import cv2
    import numpy as np
    k = min(1.0, 360 / max(rgb.shape[:2]))
    a = cv2.resize(rgb, None, fx=k, fy=k, interpolation=cv2.INTER_AREA)
    alt, larg = a.shape[:2]
    lab = cv2.cvtColor(a, cv2.COLOR_RGB2LAB).astype(np.float32)
    sfumato = cv2.GaussianBlur(lab, (0, 0), 2.5)
    luce = cv2.morphologyEx(cv2.GaussianBlur(lab[:, :, 0], (0, 0), 0.9), cv2.MORPH_CLOSE,       # carta senza scritte
                            cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (9, 9)))
    luce = cv2.GaussianBlur(luce, (0, 0), 1.6)
    aspetto = np.dstack([luce, (sfumato[:, :, 2] - 128) * 4 + 128, (sfumato[:, :, 1] - 128) * 4 + 128])
    aspetto = aspetto.clip(0, 255).astype(np.uint8)
    valori = aspetto.astype(np.float32)

    migliore, punteggio = None, 0.0
    # Più partenze, vince la migliore: bordi della foto "di sicuro sfondo", oppure solo "forse" (foglio che esce)
    for margine, bordo in ((0.02, cv2.GC_BGD), (0.03, cv2.GC_PR_BGD), (0.1, cv2.GC_PR_BGD)):
        maschera = np.full((alt, larg), bordo, np.uint8)
        m = max(2, int(margine * max(alt, larg)))
        maschera[m:-m, m:-m] = cv2.GC_PR_FGD
        cv2.setRNGSeed(1)
        try:
            cv2.grabCut(aspetto, maschera, None, np.zeros((1, 65)), np.zeros((1, 65)), 4, cv2.GC_INIT_WITH_MASK)
        except cv2.error:                              # immagine tutta uguale
            continue
        piena = cv2.morphologyEx(maschera & 1, cv2.MORPH_OPEN, np.ones((9, 9), np.uint8))
        contorni, _ = cv2.findContours(piena, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_NONE)
        if not contorni:
            continue
        contorno = max(contorni, key=cv2.contourArea)
        guscio = cv2.convexHull(contorno)
        quad = None
        for eps in (0.015, 0.025, 0.035, 0.05, 0.065):
            approssimato = cv2.approxPolyDP(guscio, eps * cv2.arcLength(guscio, True), True)
            if len(approssimato) <= 4:
                quad = [(float(p[0][0]), float(p[0][1])) for p in approssimato]
                break
        if not quad or len(quad) != 4:
            continue
        quad = _ordina_angoli(_lati_aderenti(contorno, _ordina_angoli(quad), larg, alt))
        dentro = cv2.fillConvexPoly(np.zeros((alt, larg), np.uint8), np.array(quad).round().astype(np.int32), 1)
        sagoma = cv2.drawContours(np.zeros((alt, larg), np.uint8), [contorno], -1, 1, -1)
        somiglianza = (dentro & sagoma).sum() / max(1, (dentro | sagoma).sum())
        area = dentro.mean()
        if not 0.12 <= area <= 0.97 or somiglianza < 0.88 or not _angoli_regolari(quad):
            continue
        # Dentro ci dev'essere carta: non più scura di ciò che sta fuori (altrimenti è una figura su una pagina)
        if np.percentile(luce[dentro == 1], 75) < np.median(luce[dentro == 0]) - 4:
            continue
        stacco = _stacco_dei_lati(valori, quad)
        voto = somiglianza * stacco
        if stacco and voto > punteggio:
            migliore, punteggio = [(x / k, y / k) for x, y in quad], voto
    return migliore


def _stacco_dei_lati(valori, q):
    """Quota dei punti lungo il contorno in cui il colore cambia davvero da dentro a fuori (0 se i lati non bastano)."""
    import numpy as np
    alt, larg = valori.shape[:2]
    cx, cy = sum(p[0] for p in q) / 4, sum(p[1] for p in q) / 4
    quote = []
    for i in range(4):
        (x0, y0), (x1, y1) = q[i], q[(i + 1) % 4]
        lungo = max(1.0, math.hypot(x1 - x0, y1 - y0))
        nx, ny = (y1 - y0) / lungo, -(x1 - x0) / lungo
        if nx * ((x0 + x1) / 2 - cx) + ny * ((y0 + y1) / 2 - cy) < 0:
            nx, ny = -nx, -ny
        t = np.linspace(0.06, 0.94, 40)
        px, py = x0 + (x1 - x0) * t, y0 + (y1 - y0) * t
        fx, fy = px + nx * 8, py + ny * 8
        visibile = (fx >= 0) & (fx < larg) & (fy >= 0) & (fy < alt)
        if visibile.mean() < 0.5:
            continue                                                   # il foglio esce dall'inquadratura

        def a_distanza(d):
            x = np.clip(px[visibile] + nx * d, 0, larg - 1).astype(int)
            return valori[np.clip(py[visibile] + ny * d, 0, alt - 1).astype(int), x]
        dentro, fuori = a_distanza(-8), a_distanza(8)
        # un'ombra cambia piano anche prima e dopo il lato, il bordo di un foglio no
        pendenza = (np.abs(np.median(dentro - a_distanza(-20), axis=0))
                    + np.abs(np.median(a_distanza(20) - fuori, axis=0))) * 16 / 24
        salto = (np.abs(dentro - fuori) - np.minimum(pendenza, 20)).max(1)
        quote.append(float((salto >= 5).mean()))
    if len(quote) < 2 or min(quote) < (0.75 if len(quote) == 2 else 0.5):
        return 0.0
    return sum(quote) / len(quote) * 0.9 ** (4 - len(quote))


def trova_foglio(img):
    """I 4 angoli (frazioni) del foglio fotografato, oppure None se non si riconosce: allora non si ritaglia."""
    import cv2
    import numpy as np
    piccola = img.copy()
    piccola.thumbnail((720, 720), Image.Resampling.LANCZOS)
    rgb = np.asarray(piccola.convert("RGB"))
    alt, larg = rgb.shape[:2]
    lab = cv2.cvtColor(rgb, cv2.COLOR_RGB2LAB)
    luce = cv2.medianBlur(lab[:, :, 0], 5)
    saturazione = cv2.medianBlur(cv2.cvtColor(rgb, cv2.COLOR_RGB2HSV)[:, :, 1], 5)
    nucleo = cv2.getStructuringElement(cv2.MORPH_RECT, (5, 5))
    grande = cv2.getStructuringElement(cv2.MORPH_RECT, (15, 15))

    maschere = []
    soglia, chiara = cv2.threshold(luce, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    maschere.append(chiara)
    for s in (soglia + 20, soglia + 40, soglia - 20):
        if 20 < s < 245:
            maschere.append(cv2.threshold(luce, s, 255, cv2.THRESH_BINARY)[1])
    maschere.append(cv2.threshold(saturazione, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)[1])
    maschere = [cv2.morphologyEx(cv2.morphologyEx(m, cv2.MORPH_CLOSE, grande), cv2.MORPH_OPEN, grande)
                for m in maschere]
    for canale in (luce, saturazione, cv2.medianBlur(lab[:, :, 2], 5)):
        for basso, alto in ((20, 60), (50, 150)):
            maschere.append(cv2.dilate(cv2.Canny(canale, basso, alto), nucleo))

    migliore, punteggio = None, 0.0
    for m in maschere:
        contorni, _ = cv2.findContours(m, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)
        for c in sorted(contorni, key=cv2.contourArea, reverse=True)[:6]:
            guscio = cv2.convexHull(c)
            area = cv2.contourArea(guscio) / (larg * alt)
            if not 0.12 <= area <= 0.99:
                continue
            quad = None
            for eps in (0.015, 0.025, 0.04, 0.06):
                approssimato = cv2.approxPolyDP(guscio, eps * cv2.arcLength(guscio, True), True)
                if len(approssimato) == 4:
                    quad = [(float(p[0][0]), float(p[0][1])) for p in approssimato]
                    break
                if len(approssimato) < 4:
                    break
            if quad is None:
                continue
            quad = _ordina_angoli(quad)
            area_quad = cv2.contourArea(np.array(quad, dtype=np.float32)) / (larg * alt)
            if area_quad <= punteggio or not _angoli_regolari(quad):
                continue
            voto = area_quad * _bordo_di_foglio(luce, quad) ** 2
            if voto > punteggio:
                migliore, punteggio = quad, voto
    # La ricerca per colore vede anche sfondi difficili e testate colorate: se trova di più, vale lei
    per_colore = _foglio_per_colore(rgb)
    if per_colore and migliore:
        def superficie(q):
            return cv2.contourArea(np.array(q, dtype=np.float32))
        comune, _ = cv2.intersectConvexConvex(np.array(migliore, np.float32), np.array(per_colore, np.float32))
        stesso = comune > 0.97 * max(superficie(migliore), superficie(per_colore))
        contenuto = comune > 0.95 * superficie(migliore)
        if not stesso and (contenuto or _bordo_di_foglio(luce, migliore) < 0.93):
            migliore = per_colore
    migliore = migliore or per_colore
    if migliore is None:
        return None
    # Un filo verso l'interno, così non resta una riga di tavolo lungo i bordi
    cx, cy = sum(p[0] for p in migliore) / 4, sum(p[1] for p in migliore) / 4
    migliore = [(cx + (x - cx) * 0.988, cy + (y - cy) * 0.988) for x, y in migliore]
    return tuple((min(1.0, max(0.0, x / (larg - 1))), min(1.0, max(0.0, y / (alt - 1)))) for x, y in migliore)


def ritaglio_possibile(angoli):
    """False se i 4 angoli scelti a mano sono quasi sovrapposti o allineati."""
    doppia_area = sum(angoli[i][0] * angoli[(i + 1) % 4][1] - angoli[(i + 1) % 4][0] * angoli[i][1] for i in range(4))
    lati = [math.dist(angoli[i], angoli[(i + 1) % 4]) for i in range(4)]
    return abs(doppia_area) / 2 > 0.01 and min(lati) > 0.03


def _proporzione(q, larg, alt):
    """Larghezza/altezza vera del foglio, corretta per la prospettiva (Zhang e He, "Whiteboard scanning")."""
    import numpy as np
    lati = [math.dist(q[i], q[(i + 1) % 4]) for i in range(4)]
    semplice = (lati[0] + lati[2]) / max(1.0, lati[1] + lati[3])
    m1, m2, m4, m3 = (np.array([x - larg / 2, y - alt / 2, 1.0]) for x, y in q)   # as, ad, bs(m3), bd(m4)
    k2 = np.dot(np.cross(m1, m4), m3) / (np.dot(np.cross(m2, m4), m3) or 1e-9)
    k3 = np.dot(np.cross(m1, m4), m2) / (np.dot(np.cross(m3, m4), m2) or 1e-9)
    n2, n3 = k2 * m2 - m1, k3 * m3 - m1
    diagonale = math.hypot(larg, alt)
    f2 = (0.63 * diagonale) ** 2                # fotocamera tipica di un telefono, se la foto non basta a ricavarla
    if abs(n2[2]) > 0.02 and abs(n3[2]) > 0.02:
        stimata = -(n2[0] * n3[0] + n2[1] * n3[1]) / (n2[2] * n3[2])
        if (0.45 * diagonale) ** 2 < stimata < (2 * diagonale) ** 2:
            f2 = stimata
    peso = np.array([1 / f2, 1 / f2, 1.0])
    vera = math.sqrt(float((n2 * n2 * peso).sum() / (n3 * n3 * peso).sum()))
    return vera if 0.75 < vera / semplice < 1.33 else semplice


def ritaglia(img, angoli):
    """Estrae il foglio dai 4 angoli e lo raddrizza togliendo la prospettiva."""
    import cv2
    import numpy as np
    larg, alt = img.size
    if not angoli or all(math.dist(a, b) < 0.004 for a, b in zip(angoli, INTERA)):
        return img
    q = [(x * (larg - 1), y * (alt - 1)) for x, y in angoli]
    w = max(math.dist(q[0], q[1]), math.dist(q[3], q[2]))
    h = max(math.dist(q[0], q[3]), math.dist(q[1], q[2]))
    proporzione = _proporzione(q, larg, alt)
    if w / max(h, 1) > proporzione:
        h = w / proporzione
    else:
        w = h * proporzione
    w, h = max(8, round(w)), max(8, round(h))
    matrice = cv2.getPerspectiveTransform(np.array(q, dtype=np.float32),
                                          np.array([(0, 0), (w - 1, 0), (w - 1, h - 1), (0, h - 1)], dtype=np.float32))
    foglio = cv2.warpPerspective(np.asarray(img), matrice, (w, h), flags=cv2.INTER_CUBIC,
                                 borderMode=cv2.BORDER_REPLICATE)
    return Image.fromarray(foglio)


def _luce_carta(a):
    """Colore della carta illuminata, punto per punto (stessa misura di 'a', RGB), oppure None se di carta se ne
    vede troppo poca (tessere, foto a tutta pagina). Segue ombre e luce gialla, ma non si fa ingannare da fotografie
    e fasce colorate: hanno bordi netti e stanno dentro il foglio, mentre le ombre sfumano o arrivano fino al bordo."""
    import cv2
    import numpy as np
    k = min(1.0, 600 / max(a.shape[:2]))
    piccolo = cv2.resize(a, None, fx=k, fy=k, interpolation=cv2.INTER_AREA)

    def disco(lato):
        return cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (lato, lato))
    chiuso = cv2.morphologyEx(piccolo, cv2.MORPH_CLOSE, disco(max(9, int(max(piccolo.shape[:2]) / 28) | 1)))
    lum = np.maximum(chiuso.mean(2), 1).astype(np.float32)
    tinta = np.log(np.maximum(chiuso, 1) / lum[..., None])
    chiari = lum >= np.median(lum)
    scarto = np.abs(tinta - np.median(tinta[chiari], axis=0)).max(2)        # quanto il colore è lontano dalla carta
    vicina = cv2.morphologyEx(lum, cv2.MORPH_CLOSE, cv2.getStructuringElement(cv2.MORPH_RECT, (201, 201)))
    possibile = (scarto < 0.35) & (lum > 0.35 * vicina)

    logaritmo = np.log(np.maximum(cv2.GaussianBlur(chiuso.astype(np.float32), (0, 0), 0.8), 8))
    salti = cv2.morphologyEx(logaritmo, cv2.MORPH_GRADIENT, np.ones((3, 3), np.uint8)).max(2)     # anche solo di colore
    netti = cv2.morphologyEx((salti > 0.11).astype(np.uint8), cv2.MORPH_CLOSE, disco(15))
    n, zone, misure, _ = cv2.connectedComponentsWithStats(1 - netti, connectivity=4)
    alt, larg = lum.shape
    sicura, dubbie = np.zeros(lum.shape, bool), []
    for i in range(1, n):
        x, y, w, h, area = misure[i]
        if area < 60:
            continue
        zona = zone == i
        if x <= 2 or y <= 2 or x + w >= larg - 2 or y + h >= alt - 2:
            sicura |= zona
        else:
            dubbie.append(zona)
    sicura &= possibile

    def stima(maschera):
        peso = cv2.erode(maschera.astype(np.uint8), disco(5), borderValue=1).astype(np.float32)
        somma, totale = np.zeros(chiuso.shape, np.float32), np.zeros(lum.shape, np.float32)
        for sigma, conta in ((6, 1.0), (25, 1e-3), (90, 1e-6)):           # vicino se c'è carta, altrimenti più lontano
            somma += conta * cv2.GaussianBlur(chiuso * peso[..., None], (0, 0), sigma)
            totale += conta * cv2.GaussianBlur(peso, (0, 0), sigma)
        return somma / np.maximum(totale, 1e-12)[..., None], peso.mean(), totale
    if sicura.mean() < 0.12:
        return None
    luce, quanta, _ = stima(sicura)
    # zone chiuse da un bordo netto: carta solo se chiare e dello stesso colore di quella intorno (riquadri, moduli)
    for zona in dubbie:
        rapporto = chiuso[zona] / np.maximum(luce[zona], 1)
        if np.median(rapporto.mean(1)) > 0.85 and np.abs(np.median(rapporto, axis=0) - np.median(rapporto)).max() < 0.06:
            sicura |= zona & possibile
    luce, quanta, totale = stima(sicura)
    if quanta < 0.12 or totale.min() < 1e-11:
        return None
    return cv2.resize(luce, (a.shape[1], a.shape[0]), interpolation=cv2.INTER_LINEAR)


def _togli_ombre(img, bianco=250):
    """Foglio illuminato in modo uniforme e senza dominanti: si divide per il colore della carta."""
    import cv2
    import numpy as np
    a = np.asarray(img.convert("RGB"))
    luce = _luce_carta(a)
    if luce is None:                              # niente carta da prendere a modello: si schiarisce tutto allo stesso modo
        punto = float(np.percentile(cv2.resize(a, (300, 300), interpolation=cv2.INTER_AREA).max(2), 98))
        luce = np.full(a.shape, max(punto, 60), np.uint8)
    else:
        luce = np.clip(luce, 12, 255).astype(np.uint8)
    return Image.fromarray(cv2.divide(a, luce, scale=bianco))


def _magico(img):
    """Carta bianca, neri pieni, colori vivi e testo più nitido."""
    import cv2
    import numpy as np
    a = np.asarray(_togli_ombre(img, 255))
    livelli = np.clip((np.arange(256) / 255 - 0.10) / (0.91 - 0.10), 0, 1) * 255
    a = cv2.LUT(a, livelli.round().astype(np.uint8))
    grigio = cv2.cvtColor(cv2.cvtColor(a, cv2.COLOR_RGB2GRAY), cv2.COLOR_GRAY2RGB)
    a = cv2.addWeighted(a, 1.25, grigio, -0.25, 0)
    sfocata = cv2.GaussianBlur(a, (0, 0), max(0.6, max(a.shape) / 1600))
    return Image.fromarray(cv2.addWeighted(a, 1.5, sfocata, -0.5, 0))


def applica_colore(img, colore, da_telefono=True):
    """'originale', 'magico', 'schiarisci', 'grigi' oppure 'bn' (per 'bn' il passo finale è _bianco_nero)."""
    if colore == "magico":
        return _magico(img)
    if colore == "schiarisci":
        return _togli_ombre(img)
    if colore == "grigi":
        return (_togli_ombre(img) if da_telefono else img).convert("L")
    if colore == "bn":
        return _togli_ombre(img).convert("L")
    return img


def _bianco_nero(grigio):
    """Immagine a 1 bit."""
    soglia = min(200, max(130, pdf_engine._soglia_otsu(grigio)))
    return grigio.point(lambda v: 255 if v > soglia else 0).convert("1", dither=Image.Dither.NONE)


def elabora(img, voce, auto=None, raddrizza=True, colore="originale"):
    """Pagina finita, pronta per il PDF o per l'anteprima (il risultato è lo stesso a ogni misura).
    'auto' sono gli angoli trovati da trova_foglio, usati se non ce ne sono di scelti a mano."""
    img = ritaglia(img, voce.get("angoli") or auto)
    if voce.get("rotazione", 0) % 360:
        img = img.rotate(-voce["rotazione"], expand=True)
    angolo = None
    if raddrizza:
        prova = img.convert("L")
        prova.thumbnail((842, 842), Image.Resampling.LANCZOS)
        angolo = pdf_engine.inclinazione_immagine(prova)
    img = applica_colore(img, colore, da_telefono=not voce.get("dpi"))      # prima di ruotare: gli angoli aggiunti sono bianchi
    if angolo:
        img = img.rotate(angolo, resample=Image.Resampling.BICUBIC, fillcolor=(255,) * len(img.getbands()))
    return _bianco_nero(img) if colore == "bn" else img


# =========================================================================
# 4. PDF FINALE
# =========================================================================
_LETTERA_PT = (612.0, 792.0)


def misura_pagina(img, dpi=None):
    """(larghezza, altezza) in punti. Dallo scanner: misura reale. Dal telefono: A4 o Lettera se il foglio
    ha quelle proporzioni, altrimenti (scontrini, tessere...) la sua forma, grande al massimo come un A4."""
    if dpi:
        return img.width * 72.0 / dpi, img.height * 72.0 / dpi
    lungo, corto = max(img.size), min(img.size)
    rapporto = lungo / corto
    formati = [pdf_engine.A4_PT] + ([_LETTERA_PT] if lingua.LINGUA == "en" else [])    # Lettera: solo fuori dall'Italia
    scelta = min(formati, key=lambda m: abs(rapporto - m[1] / m[0]))
    if abs(rapporto / (scelta[1] / scelta[0]) - 1) <= 0.07:
        w, h = scelta
    else:
        fattore = min(pdf_engine.A4_PT[1] / lungo, pdf_engine.A4_PT[0] / corto)
        w, h = corto * fattore, lungo * fattore
    return (w, h) if img.height >= img.width else (h, w)


@pdf_engine._scrive_in_sicurezza()
def crea_pdf(pagine, output_path, ritaglio=True, raddrizza=True, colore="originale", lingue_ocr=None,
             progress_callback=None):
    """
    Crea il PDF con le pagine scansionate, nell'ordine dato.
    - ritaglio: cerca il foglio in ogni pagina (gli angoli scelti a mano valgono sempre);
    - colore: "originale", "magico", "schiarisci", "grigi" o "bn"; lingue_ocr: es. ["ita"] per avere il testo ricercabile.
    Restituisce {"pagine": n, "ritagliate": n, "ocr": riepilogo di pdf_engine.ocr_pdf o None}.
    """
    import pymupdf
    if not pagine:
        raise PdfSuiteError(tr("Non c'è nessuna pagina da salvare."))
    quota = 0.45 if lingue_ocr else 0.92
    esito = {"pagine": len(pagine), "ritagliate": 0, "ocr": None}
    doc = pymupdf.open()
    temporanea = None
    try:
        for i, voce in enumerate(pagine):
            _avanza(progress_callback, quota * i / len(pagine),
                    tr("Preparazione della pagina {n} di {tot}...", n=i + 1, tot=len(pagine)))
            try:
                img = carica_immagine(voce["file"])
            except Exception as e:
                raise PdfSuiteError(tr("Impossibile leggere l'immagine '{nome}'.", nome=os.path.basename(voce["file"]))
                                    + f"\n({e})")
            auto = trova_foglio(img) if ritaglio and not voce.get("angoli") else None
            if auto or voce.get("angoli"):
                esito["ritagliate"] += 1
            img = elabora(img, voce, auto, raddrizza, colore)
            w, h = misura_pagina(img, voce.get("dpi"))
            massimo = 300 / 72 * max(w, h)                        # oltre 300 DPI il file pesa di più e basta
            if max(img.size) > massimo * 1.05 and img.mode != "1":
                img.thumbnail((massimo, massimo), Image.Resampling.LANCZOS)
            buf = io.BytesIO()
            if img.mode == "1":
                img.save(buf, "PNG", optimize=True)
            else:
                img.save(buf, "JPEG", quality=88, optimize=True)
            pagina = doc.new_page(width=w, height=h)
            pagina.insert_image(pagina.rect, stream=buf.getvalue(), keep_proportion=False)
        if not lingue_ocr:
            _avanza(progress_callback, 0.95, tr("Salvataggio PDF..."))
            doc.save(output_path, garbage=3, deflate=True)
        else:
            temporanea = tempfile.mkdtemp(prefix="pdfsuite_")
            pdf_engine._segna_proprietario(temporanea)
            grezzo = os.path.join(temporanea, "scansione.pdf")
            doc.save(grezzo, garbage=3, deflate=True)

            def avanza_ocr(valore, messaggio):
                _avanza(progress_callback, quota + (1 - quota) * valore, messaggio)
            esito["ocr"] = pdf_engine.ocr_pdf(grezzo, output_path, lingue=lingue_ocr, rotazione_auto=True,
                                              raddrizza=False, progress_callback=avanza_ocr)
    finally:
        doc.close()
        if temporanea:
            shutil.rmtree(temporanea, ignore_errors=True)
    _avanza(progress_callback, 1.0, tr("Scansione completata!"))
    return esito
