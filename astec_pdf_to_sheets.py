"""
ASTEC Quote PDF → Google Sheets (AUTOMÁTICO)
============================================
Vigila la carpeta 'Cotizaciones'. Cada vez que entra un PDF nuevo,
lo procesa automáticamente y sube los datos a Google Sheets.

USO:
  - Deja el script corriendo en una terminal: python astec_pdf_to_sheets.py
"""

import re
import sys
import os
import time
import ctypes
import pdfplumber
import pandas as pd
from datetime import date
from pathlib import Path
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler

# ── CONFIGURACIÓN ─────────────────────────────────────────────────────────────
CREDENTIALS_PATH = r'C:\Users\backofficemineria\Documents\PHYTON\credentials.json'

SHEET_ID  = '1bfQL9jxcvGzvDqKhYuYerekwRaGZCp1c1nIQet7NL_0'
SHEET_TAB = 'Cotizaciones'

# Carpeta que vamos a vigilar y donde se procesan los PDFs
CARPETA_COTIZACIONES = Path(r'C:\Users\backofficemineria\Documents\PHYTON\Cot_Astec_Pdf\Cotizaciones')
# ──────────────────────────────────────────────────────────────────────────────

HEADER_SHEETS = [
    'Quote#', 'Fecha', 'Quote Date', 'Expires',
    'Line', 'Part', 'Description',
    'Expected Qty', 'Unit Price', 'Ext. Price',
    'Lead Time', 'Notes'
]

ITEM_RE_B = re.compile(r'^(\d+)\s+(\S+)$')
QTY_PRICE_RE = re.compile(r'^(\d+\.\d+)\s+([\d,]+\.\d+)\s+([\d,]+\.\d+)')
ITEM_RE = re.compile(
    r'^(\d+)\s+(\S+)\s+(\d+\.\d+)[A-Z]+\s+([\d,]+\.\d+)\s+([\d,]+\.\d+)'
)
LEAD_TIME_LINE_RE = re.compile(r'^LEAD\s+TIME\b', re.IGNORECASE)


# ── Extracción ─────────────────────────────────────────────────────────────────

def extraer_header(texto):
    qn  = re.search(r'Quote\s+Number[:\s]+(\S+)',       texto, re.IGNORECASE)
    dt  = re.search(r'Date:\s*(\d{1,2}/\d{1,2}/\d{4})', texto)
    ex  = re.search(r'Expires:\s*(\d{1,2}/\d{1,2}/\d{4})', texto)
    lt  = re.search(r'LEAD\s+TIME[^\n]*',               texto, re.IGNORECASE)
    return {
        'quote':            qn.group(1)  if qn  else 'DESCONOCIDO',
        'quote_date':       dt.group(1)  if dt  else '',
        'expires':          ex.group(1)  if ex  else '',
        'lead_time_global': lt.group(0).strip() if lt else '',
    }


def parsear_pdf(ruta_pdf):
    header_info = {}
    items = []

    with pdfplumber.open(ruta_pdf) as pdf:
        for pg_num, page in enumerate(pdf.pages):
            texto  = page.extract_text() or ''
            lineas = texto.splitlines()

            if pg_num == 0:
                header_info = extraer_header(texto)
                print(f"  Quote Number : {header_info['quote']}")
                print(f"  Fecha        : {header_info['quote_date']}")
                print(f"  Expira       : {header_info['expires']}")
                print(f"  Lead Time    : {header_info['lead_time_global'] or '(no indicado)'}")

            if 'TERMS AND CONDITIONS' in texto:
                break

            i = 0
            while i < len(lineas):
                linea = lineas[i].strip()
                m = ITEM_RE.match(linea)

                if m:
                    line_num   = m.group(1)
                    part       = m.group(2)
                    qty        = float(m.group(3))
                    unit_price = float(m.group(4).replace(',', ''))
                    ext_price  = float(m.group(5).replace(',', ''))
                    j = i + 1
                else:
                    mb = ITEM_RE_B.match(linea)
                    if mb:
                        qp = None
                        j = i + 1
                        while j < len(lineas) and qp is None:
                            qp = QTY_PRICE_RE.match(lineas[j].strip())
                            if qp is None:
                                j += 1
                        if qp is None:
                            i += 1
                            continue
                        line_num   = mb.group(1)
                        part       = mb.group(2)
                        qty        = float(qp.group(1))
                        unit_price = float(qp.group(2).replace(',', ''))
                        ext_price  = float(qp.group(3).replace(',', ''))
                        j += 1
                    else:
                        i += 1
                        continue

                desc_parts = []
                lt_item = header_info.get('lead_time_global', '')
                while j < len(lineas):
                    ln = lineas[j].strip()
                    if ITEM_RE.match(ln) or ITEM_RE_B.match(ln):
                        break
                    if ln == '':
                        j += 1
                        continue
                    ln_clean = re.sub(r'\s+Discount\s+-[\d,.]+', '', ln).strip()
                    if not ln_clean or re.match(r'^Discount\s', ln_clean):
                        j += 1
                        continue
                    if LEAD_TIME_LINE_RE.match(ln_clean):
                        lt_item = re.sub(r'^LEAD\s+TIME\s*', '', ln_clean,
                                         flags=re.IGNORECASE).strip()
                    else:
                        desc_parts.append(ln_clean)
                    j += 1

                lt_item = header_info.get('lead_time_global', '')
                for dp in desc_parts:
                    lm = re.search(r'Lead\s+time[:\s]+(.+)', dp, re.IGNORECASE)
                    if lm:
                        lt_item = lm.group(1).strip()

                items.append({
                    'Line':         line_num,
                    'Part':         part,
                    'Expected Qty': qty,
                    'Unit Price':   unit_price,
                    'Ext. Price':   ext_price,
                    'Description':  ' '.join(desc_parts).strip(),
                    'Lead Time':    lt_item,
                })
                i = j

    return header_info, items


# ── Google Sheets ──────────────────────────────────────────────────────────────

def get_sheets_client():
    import gspread
    from google.oauth2.service_account import Credentials
    scopes = ['https://www.googleapis.com/auth/spreadsheets']
    creds  = Credentials.from_service_account_file(CREDENTIALS_PATH, scopes=scopes)
    return gspread.authorize(creds)


def ensure_header(worksheet):
    primera = worksheet.row_values(1)
    if not primera:
        worksheet.append_row(HEADER_SHEETS)
        print("  Header creado en Google Sheets.")


def subir_a_sheets(header_info, items):
    try:
        gc = get_sheets_client()
        sh = gc.open_by_key(SHEET_ID)
        ws = sh.worksheet(SHEET_TAB)
        ensure_header(ws)

        fecha_hoy = date.today().isoformat()
        filas = []
        for d in items:
            filas.append([
                header_info['quote'],
                fecha_hoy,
                header_info.get('quote_date', ''),
                header_info.get('expires', ''),
                d['Line'],
                f"'{d['Part']}",
                d['Description'],
                d['Expected Qty'] if d['Expected Qty'] is not None else '',
                d['Unit Price']   if d['Unit Price']   is not None else '',
                round(d['Unit Price'] * 0.8, 2) if d['Unit Price'] is not None else '',
                d['Lead Time']    or '',
                '',
            ])

        ws.append_rows(filas, value_input_option='USER_ENTERED')
        print(f"  [OK] {len(filas)} filas añadidas al Google Sheet (Quote# {header_info['quote']})")

    except Exception as e:
        import traceback
        print("  [ERROR] No se pudo escribir en Google Sheets")
        print(f"  Tipo    : {type(e).__name__}")
        print(f"  Repr    : {repr(e)}")
        traceback.print_exc()


# ── Notificación Windows ───────────────────────────────────────────────────────

def notificar(titulo, mensaje, es_error=False):
    icono = 0x10 if es_error else 0x40
    ctypes.windll.user32.MessageBoxW(0, mensaje, titulo, icono)


def esperar_archivo_estable(ruta_archivo, espera_max=15, intervalo=0.5):
    ruta_archivo = Path(ruta_archivo)
    ultimo_tamano = -1
    ultima_mtime = -1.0
    inicio = time.time()

    while True:
        if not ruta_archivo.exists():
            time.sleep(intervalo)
            if time.time() - inicio > espera_max:
                raise FileNotFoundError(f"El archivo no aparece: {ruta_archivo}")
            continue

        info = ruta_archivo.stat()
        tamano = info.st_size
        mtime = info.st_mtime

        if tamano == ultimo_tamano and mtime == ultima_mtime:
            return

        ultimo_tamano = tamano
        ultima_mtime = mtime
        time.sleep(intervalo)


# ── Función Principal de Procesamiento ─────────────────────────────────────────

def procesar_cotizacion(pdf_origen):
    """Ejecuta la lógica de extracción y subida para un PDF específico."""
    pdf_origen = Path(pdf_origen)
    
    print(f"\n{'─'*55}")
    print(f"  Procesando automáticamente: {pdf_origen.name}")
    print(f"{'─'*55}")

    try:
        esperar_archivo_estable(pdf_origen)
        
        header_info, items = parsear_pdf(str(pdf_origen))
        print(f"  Ítems extraídos: {len(items)}")

        quote_num = header_info.get('quote', 'SIN_NUMERO')

        # Subir a Google Sheets
        subir_a_sheets(header_info, items)
        print(f"{'─'*55}\n")

        # Notificación de éxito
        notificar(
            "Astec — Cotización procesada ✓",
            f"Quote#   {quote_num}\n"
            f"Ítems    {len(items)}\n\n"
            f"Archivo: {pdf_origen.name}"
        )
    except Exception as e:
        print(f"  [ERROR] Falló el procesamiento de {pdf_origen.name}: {e}")
        notificar("Error — Astec Automático", f"No se pudo procesar {pdf_origen.name}\nError: {e}", es_error=True)


# ── Watchdog (Vigilante de la carpeta) ─────────────────────────────────────────

class AnalizadorCarpetaHandler(FileSystemEventHandler):
    def __init__(self):
        super().__init__()
        self._procesados_recientes = {}

    def _debe_procesar(self, ruta_archivo):
        ahora = time.time()
        ultima = self._procesados_recientes.get(ruta_archivo)
        if ultima and ahora - ultima < 30:
            return False
        self._procesados_recientes[ruta_archivo] = ahora
        return True

    def _procesar_evento(self, ruta_archivo):
        if ruta_archivo.suffix.lower() != '.pdf':
            return
        if not self._debe_procesar(ruta_archivo):
            return
        procesar_cotizacion(ruta_archivo)

    def on_created(self, event):
        if event.is_directory:
            return
        self._procesar_evento(Path(event.src_path))

    def on_modified(self, event):
        if event.is_directory:
            return
        self._procesar_evento(Path(event.src_path))


# ── Main ───────────────────────────────────────────────────────────────────────

if __name__ == '__main__':
    # Asegurar que la carpeta existe
    CARPETA_COTIZACIONES.mkdir(parents=True, exist_ok=True)
    
    # Configurar el observador de carpetas
    event_handler = AnalizadorCarpetaHandler()
    observer = Observer()
    observer.schedule(event_handler, path=str(CARPETA_COTIZACIONES), recursive=False)
    
    print(f"\n=======================================================")
    print(f"👁️  SISTEMA ACTIVO: Vigilando carpeta de Cotizaciones")
    print(f"📍 Ruta: {CARPETA_COTIZACIONES}")
    print(f"=======================================================\n")
    
    observer.start()

    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        print("\nDeteniendo el guardián de carpetas...")
        observer.stop()
        
    observer.join()