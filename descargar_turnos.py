"""
Descarga el "Reporte Turnos SMG" (Google Sheet) como CSV a Downloads.
====================================================================
IMPORTANTE: este script SOLO LEE. Usa la URL de export de Google Sheets
(un GET de solo lectura); no modifica ni puede modificar el sheet.

Uso:
  - Importado:  from descargar_turnos import descargar ; ruta = descargar()
  - Standalone: python descargar_turnos.py  [--salida RUTA]

Si la descarga falla (proxy, permisos, el sheet dejo de ser publico),
el mensaje de error explica que hacer. Fallback manual: abrir el link,
Archivo > Descargar > CSV, y guardarlo en Downloads con el nombre
reporte_turnos_smg_<lo que sea>.csv — procesar_disponibilidad.py lo levanta igual.
"""

import os
import sys
import ssl
import time
import argparse
import urllib.request
import urllib.error
from datetime import datetime

# Forzar UTF-8 en la salida para que los emojis no rompan el log
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding='utf-8')
    except (AttributeError, ValueError):
        pass

# ============================================================
# CONFIGURACIÓN
# ============================================================
SHEET_ID = '1_0fuuEiq1AgbLvzw25jph1BTwRYALZlRtIF3mBGi7Sw'
GID = '1118644089'   # pestaña del reporte de turnos
URL_EXPORT = f'https://docs.google.com/spreadsheets/d/{SHEET_ID}/export?format=csv&gid={GID}'

USUARIO = os.environ.get('USERNAME', 'lununez')
DOWNLOADS_DIR = rf'C:\Users\{USUARIO}\Downloads'

REINTENTOS = 3
ESPERA_BASE = 5      # segundos; se duplica en cada reintento (5, 10, 20)
TIMEOUT = 120        # segundos por request


def log(msg):
    ts = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    print(f"[{ts}] {msg}")


def _parece_html(primeros_bytes):
    """True si la respuesta es una pagina HTML (login/permisos) y no un CSV."""
    inicio = primeros_bytes.lstrip()[:200].lower()
    return inicio.startswith(b'<!doctype') or inicio.startswith(b'<html')


def descargar(salida=None, url=URL_EXPORT):
    """Baja el CSV del sheet. Devuelve la ruta del archivo guardado o None si fallo."""
    if salida is None:
        os.makedirs(DOWNLOADS_DIR, exist_ok=True)
        stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        salida = os.path.join(DOWNLOADS_DIR, f'reporte_turnos_smg_{stamp}.csv')

    # En Windows, el contexto SSL por defecto usa el almacen de certificados
    # del sistema, asi que la inspeccion SSL del proxy corporativo no molesta
    # (la CA de la empresa ya esta instalada en la maquina).
    contexto = ssl.create_default_context()

    log(f"Descargando reporte de turnos (solo lectura)...")
    log(f"  URL: {url}")

    for intento in range(1, REINTENTOS + 1):
        try:
            req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
            with urllib.request.urlopen(req, timeout=TIMEOUT, context=contexto) as resp:
                datos = resp.read()

            if _parece_html(datos):
                log("❌ ERROR: Google devolvio una pagina web en lugar del CSV.")
                log("   El sheet dejo de ser publico o ahora pide login.")
                log("   Solucion: abrir el link en el navegador, verificar acceso,")
                log("   o descargarlo a mano (Archivo > Descargar > CSV) a Downloads.")
                return None

            if len(datos) < 100:
                log(f"❌ ERROR: la descarga vino casi vacia ({len(datos)} bytes).")
                return None

            with open(salida, 'wb') as f:
                f.write(datos)

            filas = datos.count(b'\n')
            log(f"✅ Descargado: {os.path.basename(salida)} ({len(datos):,} bytes, ~{filas:,} filas)")
            return salida

        except (urllib.error.URLError, urllib.error.HTTPError, TimeoutError, OSError) as e:
            log(f"  ⚠️  Intento {intento}/{REINTENTOS} fallo: {e}")
            if intento < REINTENTOS:
                espera = ESPERA_BASE * (2 ** (intento - 1))
                log(f"  Reintentando en {espera}s...")
                time.sleep(espera)

    log("❌ ERROR: no se pudo descargar tras varios intentos.")
    log("   Posibles causas: sin internet, proxy bloqueando docs.google.com,")
    log("   o el sheet cambio de permisos.")
    log("   Fallback: descargalo a mano (Archivo > Descargar > CSV) a Downloads")
    log("   con nombre que empiece con 'reporte_turnos_smg' y corre el procesador.")
    return None


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='Descarga el Reporte Turnos SMG como CSV (solo lectura).')
    parser.add_argument('--salida', help='Ruta del CSV de salida (default: Downloads con timestamp)')
    args = parser.parse_args()

    ruta = descargar(salida=args.salida)
    sys.exit(0 if ruta else 1)
