"""
Procesador de DISPONIBILIDAD - Medical Point
============================================
Toma el CSV del "Reporte Turnos SMG" (bajado por descargar_turnos.py o a mano),
lo limpia igual que el Office Script de Excel, valida la fecha y pega las filas
al final del ultimo "BASE - DISPONIBILIDAD N.xlsx". Si no entra, crea el N+1
copiando la estructura (misma tabla, mismo nombre de tabla, mismos formatos).

Limpieza (portada del Script 1 de Office Scripts, con correcciones):
  - brand y brand_paciente (I, J)      -> vacio
  - estado_turno (N)                   -> "Disponible"
  - tipo_consulta (O)                  -> "Programada"
  - paciente (E)                       -> vacio si es "-", "," o similar
  - fecha_turno (P)                    -> fecha REAL de Excel (no texto)
  - hora_turno (Q)                     -> hora REAL de Excel, sin ".000000"
  - modalidad_paciente (R) vacia       -> "Virtual/Presencial"
  - agrega "Fecha de descarga" (Y)     -> fecha de hoy

Validacion (portada del Script 2, robusta a formato):
  - la primera fecha_turno del reporte debe ser HOY; si no, aborta
    (se puede saltear con --sin-validar-fecha).

Uso:
  - Importado:  from procesar_disponibilidad import procesar
  - Standalone: python procesar_disponibilidad.py [--archivo RUTA] [--sin-validar-fecha]
"""

import os
import re
import sys
import glob
import shutil
import argparse
from datetime import datetime, date, time as dt_time

import pandas as pd
from openpyxl import load_workbook

# Forzar UTF-8 en la salida para que los emojis no rompan el log
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding='utf-8')
    except (AttributeError, ValueError):
        pass

# ============================================================
# CONFIGURACIÓN — rutas absolutas (no dependen del cwd)
# ============================================================
USUARIO = os.environ.get('USERNAME', 'lununez')
DOWNLOADS_DIR = rf'C:\Users\{USUARIO}\Downloads'
CARPETA_BASE = rf'C:\Users\{USUARIO}\Swiss Medical S.A\Analisis - Adm. Op. de Prestadores - Bases de datos\Monitores\Monitor Medical Point'
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROCESADOS_DIR = os.path.join(SCRIPT_DIR, 'procesados', datetime.now().strftime('%Y-%m-%d'))

# Patrones de entrada: lo que baja descargar_turnos.py y descargas manuales del sheet
PATRONES_ENTRADA = ('reporte_turnos_smg*.csv', 'Reporte Turnos SMG*.csv')

# Limite de filas de datos de un xlsx (1.048.576 filas menos el encabezado)
LIMITE_FILAS = 1048576 - 1

# Columnas esperadas del reporte (en orden). El pegado en la BASE es POSICIONAL
# (A->A ... X->X): la BASE tiene estos mismos campos con otros nombres de
# encabezado (telefono, Columna1, consultorio_ubicacion_*, etc.) + "Fecha de
# descarga" en la columna Y.
COLUMNAS_REPORTE = [
    'id_turno', 'id_consulta_virtual', 'id_atencion', 'id_invitacion',
    'paciente', 'valor_identificacion', 'telefono_paciente', 'email_paciente',
    'brand', 'brand_paciente', 'profesional', 'especialidad',
    'estado_consulta', 'estado_turno', 'tipo_consulta', 'fecha_turno',
    'hora_turno', 'modalidad_paciente', 'cancelado_profesional',
    'perfil_usuario_cancelacion', 'telefonos', 'provincia', 'localidad',
    'domicilio',
]
IDX_PACIENTE = 4
IDX_BRAND = 8
IDX_BRAND_PACIENTE = 9
IDX_ESTADO_TURNO = 13
IDX_TIPO_CONSULTA = 14
IDX_FECHA_TURNO = 15
IDX_HORA_TURNO = 16
IDX_MODALIDAD = 17
COLUMNAS_ENTERAS = [0, 1, 2, 3, 18]  # ids y cancelado_profesional -> numero, no texto

# Formatos de celda, iguales a los de las filas historicas de la BASE
FMT_FECHA = 'mm-dd-yy'   # formato builtin 14: Excel lo muestra como fecha corta local (dd/mm/yyyy)
FMT_HORA = 'h:mm:ss'


def log(msg):
    ts = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    print(f"[{ts}] {msg}")


# ============================================================
# ENTRADA
# ============================================================

def buscar_csv_entrada(downloads):
    """Busca el CSV del reporte mas reciente en Downloads."""
    candidatos = []
    for patron in PATRONES_ENTRADA:
        candidatos.extend(glob.glob(os.path.join(downloads, patron)))
    if not candidatos:
        return None
    return max(candidatos, key=os.path.getmtime)


def leer_reporte(ruta):
    """Lee el CSV del sheet (export de Google: UTF-8, separado por coma)."""
    df = pd.read_csv(ruta, dtype=str, keep_default_na=False, encoding='utf-8-sig')
    df.columns = [str(c).strip() for c in df.columns]
    return df


def validar_estructura(df):
    """Verifica que el reporte tenga las columnas esperadas, en orden."""
    actuales = [c.strip().lower() for c in df.columns]
    esperadas = COLUMNAS_REPORTE
    if len(actuales) != len(esperadas):
        log(f"❌ ERROR: el reporte tiene {len(actuales)} columnas y se esperaban {len(esperadas)}.")
        log(f"   Columnas del reporte: {list(df.columns)}")
        log("   Si cambiaron el sheet, hay que actualizar COLUMNAS_REPORTE en este script.")
        return False
    distintas = [(i, a, e) for i, (a, e) in enumerate(zip(actuales, esperadas)) if a != e]
    if distintas:
        log("❌ ERROR: los encabezados del reporte no coinciden con lo esperado:")
        for i, a, e in distintas:
            log(f"   Columna {i + 1}: vino '{a}', se esperaba '{e}'")
        return False
    return True


# ============================================================
# LIMPIEZA (port del Office Script 1, corregido)
# ============================================================

def _parsear_fecha(valor):
    """Acepta '2026-07-12', '12/07/2026', '12-07-2026'... Devuelve datetime o None."""
    valor = (valor or '').strip()
    if not valor:
        return None
    for fmt in ('%Y-%m-%d', '%d/%m/%Y', '%d-%m-%Y', '%Y/%m/%d'):
        try:
            return datetime.strptime(valor[:10], fmt)
        except ValueError:
            continue
    return None


def _parsear_hora(valor):
    """'08:30:00.000000' o '08:30:00' -> datetime.time. Devuelve time o None."""
    valor = (valor or '').strip()
    if not valor:
        return None
    valor = valor.split('.')[0]  # saca los microsegundos ".000000"
    for fmt in ('%H:%M:%S', '%H:%M'):
        try:
            return datetime.strptime(valor, fmt).time()
        except ValueError:
            continue
    return None


def limpiar(df):
    """Aplica la limpieza del Office Script 1 sobre el DataFrame (columnas por posicion)."""
    df = df.copy()
    cols = list(df.columns)

    # Todo string: strip general
    for c in cols:
        df[c] = df[c].astype(str).str.strip()

    # I, J (brand, brand_paciente) -> vacio
    df[cols[IDX_BRAND]] = ''
    df[cols[IDX_BRAND_PACIENTE]] = ''

    # N -> "Disponible" ; O -> "Programada"
    df[cols[IDX_ESTADO_TURNO]] = 'Disponible'
    df[cols[IDX_TIPO_CONSULTA]] = 'Programada'

    # E (paciente): "-", "," o restos de "apellido, nombre" vacios -> vacio
    col_pac = cols[IDX_PACIENTE]
    df[col_pac] = df[col_pac].apply(lambda v: '' if re.fullmatch(r'[-,\s]*', v) else v)

    # P (fecha_turno): a fecha real
    col_fecha = cols[IDX_FECHA_TURNO]
    df[col_fecha] = df[col_fecha].apply(_parsear_fecha)

    # Q (hora_turno): saca ".000000" y pasa a hora real
    col_hora = cols[IDX_HORA_TURNO]
    df[col_hora] = df[col_hora].apply(_parsear_hora)

    # R (modalidad_paciente): vacia -> "Virtual/Presencial"
    col_mod = cols[IDX_MODALIDAD]
    df[col_mod] = df[col_mod].apply(lambda v: v if v else 'Virtual/Presencial')

    # ids -> enteros (si son solo digitos); lo demas queda texto
    for idx in COLUMNAS_ENTERAS:
        c = cols[idx]
        df[c] = df[c].apply(lambda v: int(v) if v.isdigit() else (v or None))

    return df


# ============================================================
# VALIDACIÓN (port del Office Script 2, robusta a formato)
# ============================================================

def validar_fecha(df, hoy):
    """La primera fecha_turno del reporte debe ser HOY. Loguea min/max como referencia."""
    col_fecha = list(df.columns)[IDX_FECHA_TURNO]
    fechas = [f for f in df[col_fecha] if f is not None]
    if not fechas:
        log("❌ ERROR: ninguna fila tiene fecha_turno parseable.")
        return False

    sin_fecha = len(df) - len(fechas)
    if sin_fecha:
        log(f"  ⚠️  {sin_fecha} filas sin fecha_turno parseable")

    primera = fechas[0].date()
    log(f"  Primera fecha: {primera}  |  Min: {min(fechas).date()}  Max: {max(fechas).date()}  |  Hoy: {hoy}")

    if primera != hoy:
        log(f"❌ ERROR: la primera fecha del reporte ({primera}) NO es hoy ({hoy}).")
        log("   El sheet puede estar desactualizado. Si igual queres procesarlo,")
        log("   corre de nuevo con --sin-validar-fecha.")
        return False

    log("  ✅ Validacion de fecha OK.")
    return True


# ============================================================
# BASE - DISPONIBILIDAD (destino)
# ============================================================

def obtener_numero_archivo(nombre_archivo):
    match = re.search(r'BASE - DISPONIBILIDAD (\d+)\.xlsx', os.path.basename(nombre_archivo), re.IGNORECASE)
    return int(match.group(1)) if match else None


def buscar_ultima_base(carpeta_base):
    """Devuelve (ruta, numero) del BASE - DISPONIBILIDAD con numero mas alto."""
    patron = os.path.join(carpeta_base, 'BASE - DISPONIBILIDAD *.xlsx')
    con_numero = [(f, obtener_numero_archivo(f)) for f in glob.glob(patron)]
    con_numero = [(f, n) for f, n in con_numero if n is not None]
    if not con_numero:
        return None, None
    con_numero.sort(key=lambda x: x[1])
    return con_numero[-1]


def ultima_fila_con_datos(ws):
    """Ultima fila con algo en la columna A (mas confiable que max_row si la
    tabla quedo con filas vacias colgadas)."""
    fila = ws.max_row
    while fila > 1 and ws.cell(row=fila, column=1).value in (None, ''):
        fila -= 1
    return fila


def crear_archivo_nuevo(archivo_origen, carpeta_base, numero_nuevo):
    """Crea el BASE - DISPONIBILIDAD siguiente copiando el actual y vaciando los
    datos: conserva formato, encabezados y el NOMBRE de la tabla (Tabla1)."""
    nombre_nuevo = f'BASE - DISPONIBILIDAD {numero_nuevo}.xlsx'
    ruta_nueva = os.path.join(carpeta_base, nombre_nuevo)

    log(f"  Copiando estructura desde {os.path.basename(archivo_origen)}...")
    shutil.copy2(archivo_origen, ruta_nueva)

    wb = load_workbook(ruta_nueva)
    try:
        ws = wb.active
        if ws.max_row >= 2:
            ws.delete_rows(2, ws.max_row - 1)
        if ws.tables:
            tabla = list(ws.tables.values())[0]
            col_final = ws.cell(row=1, column=ws.max_column).column_letter
            tabla.ref = f"A1:{col_final}1"
        wb.save(ruta_nueva)
    finally:
        wb.close()
    log(f"  ✓ Creado {nombre_nuevo} (estructura y tabla conservadas)")
    return ruta_nueva


def pegar_en_base(df, archivo_destino, fila_inicial, fecha_descarga):
    """Pega el DataFrame (24 columnas) de forma POSICIONAL desde fila_inicial y
    completa 'Fecha de descarga' en la ultima columna. Extiende la tabla."""
    wb = load_workbook(archivo_destino)
    try:
        ws = wb.active
        ncols_base = ws.max_column

        if ncols_base != len(COLUMNAS_REPORTE) + 1:
            log(f"❌ ERROR: la BASE tiene {ncols_base} columnas y se esperaban "
                f"{len(COLUMNAS_REPORTE) + 1} (24 del reporte + 'Fecha de descarga').")
            return False

        encabezado_y = str(ws.cell(row=1, column=ncols_base).value or '').strip().lower()
        if encabezado_y != 'fecha de descarga':
            log(f"❌ ERROR: la ultima columna de la BASE es '{encabezado_y}', "
                "se esperaba 'Fecha de descarga'.")
            return False

        col_fecha_turno = IDX_FECHA_TURNO + 1
        col_hora_turno = IDX_HORA_TURNO + 1

        for i, valores in enumerate(df.itertuples(index=False, name=None)):
            fila = fila_inicial + i
            for col_idx, valor in enumerate(valores, start=1):
                celda = ws.cell(row=fila, column=col_idx)
                if valor is None or valor == '' or (isinstance(valor, float) and pd.isna(valor)):
                    celda.value = None
                    continue
                celda.value = valor
                if col_idx == col_fecha_turno:
                    celda.number_format = FMT_FECHA
                elif col_idx == col_hora_turno:
                    celda.number_format = FMT_HORA
            celda_fd = ws.cell(row=fila, column=ncols_base)
            celda_fd.value = fecha_descarga
            celda_fd.number_format = FMT_FECHA

        ultima_fila = fila_inicial + len(df) - 1
        if ws.tables:
            tabla = list(ws.tables.values())[0]
            col_final = ws.cell(row=1, column=ncols_base).column_letter
            tabla.ref = f"A1:{col_final}{ultima_fila}"

        wb.save(archivo_destino)
    except PermissionError:
        log("❌ ERROR: el archivo esta abierto en Excel. Cerralo y reintenta.")
        return False
    finally:
        wb.close()
    return True


def mover_procesado(archivo, procesados_dir):
    os.makedirs(procesados_dir, exist_ok=True)
    destino = os.path.join(procesados_dir, os.path.basename(archivo))
    if os.path.exists(destino):
        base, ext = os.path.splitext(destino)
        destino = f"{base}_{datetime.now().strftime('%H%M%S')}{ext}"
    try:
        shutil.move(archivo, destino)
        log(f"  ✓ CSV movido a {destino}")
    except Exception as e:
        log(f"  ⚠️  No pude mover {os.path.basename(archivo)}: {e}")


# ============================================================
# ORQUESTACIÓN
# ============================================================

def procesar(archivo=None, carpeta_base=CARPETA_BASE, downloads=DOWNLOADS_DIR,
             chequear_fecha=True, limite_filas=LIMITE_FILAS, hoy=None,
             procesados_dir=None):
    """Pipeline completo. Devuelve True si todo salio bien."""
    hoy = hoy or date.today()
    procesados_dir = procesados_dir or PROCESADOS_DIR

    log("=" * 70)
    log("PROCESADOR DE DISPONIBILIDAD - MEDICAL POINT")
    log("=" * 70)

    # ---- [1/5] Entrada ----
    log("[1/5] Buscando CSV del reporte de turnos...")
    if archivo is None:
        archivo = buscar_csv_entrada(downloads)
    if not archivo or not os.path.exists(archivo):
        log(f"❌ ERROR: no encontre ningun CSV del reporte en {downloads}")
        log("   (patrones buscados: " + ", ".join(PATRONES_ENTRADA) + ")")
        log("   Corre primero descargar_turnos.py o baja el sheet a mano.")
        return False
    log(f"  ✓ {os.path.basename(archivo)}")

    df = leer_reporte(archivo)
    log(f"  ✓ Leido: {len(df):,} filas x {len(df.columns)} columnas")

    if not validar_estructura(df):
        return False

    if len(df) == 0:
        log("❌ ERROR: el reporte no tiene filas de datos.")
        return False

    # ---- [2/5] Limpieza ----
    log("[2/5] Limpiando datos (port del Office Script)...")
    df = limpiar(df)
    log("  ✓ brand/brand_paciente vaciadas, Disponible/Programada seteadas,")
    log("    pacientes placeholder vaciados, fecha y hora convertidas a tipos reales.")

    # ---- [3/5] Validacion de fecha ----
    log("[3/5] Validando fecha del reporte...")
    if chequear_fecha:
        if not validar_fecha(df, hoy):
            return False
    else:
        log("  ⚠️  Validacion salteada (--sin-validar-fecha).")

    # ---- [4/5] Destino: BASE - DISPONIBILIDAD ----
    log("[4/5] Buscando ultimo BASE - DISPONIBILIDAD...")
    if not os.path.isdir(carpeta_base):
        log(f"❌ ERROR: no existe la carpeta {carpeta_base}")
        return False
    archivo_base, numero = buscar_ultima_base(carpeta_base)
    if archivo_base is None:
        log(f"❌ ERROR: no hay archivos 'BASE - DISPONIBILIDAD N.xlsx' en {carpeta_base}")
        return False
    log(f"  ✓ {os.path.basename(archivo_base)} (N° {numero})")

    try:
        wb = load_workbook(archivo_base, read_only=True)
        ws = wb.active
        fila_ultimo_dato = ultima_fila_con_datos(ws)
        wb.close()
    except PermissionError:
        log("❌ ERROR: el BASE esta abierto en Excel. Cerralo y reintenta.")
        return False

    filas_actuales = fila_ultimo_dato - 1  # sin encabezado
    log(f"  Filas con datos: {filas_actuales:,}  |  Nuevas: {len(df):,}  |  Limite: {limite_filas:,}")

    rollover = (filas_actuales + len(df)) > limite_filas
    if rollover:
        log(f"  ⚠️  No entran. Creando BASE - DISPONIBILIDAD {numero + 1}...")
        archivo_destino = crear_archivo_nuevo(archivo_base, carpeta_base, numero + 1)
        fila_inicial = 2
    else:
        archivo_destino = archivo_base
        fila_inicial = fila_ultimo_dato + 1

    # ---- [5/5] Pegar ----
    log(f"[5/5] Pegando {len(df):,} filas en {os.path.basename(archivo_destino)} "
        f"desde la fila {fila_inicial}...")
    fecha_descarga = datetime(hoy.year, hoy.month, hoy.day)
    if not pegar_en_base(df, archivo_destino, fila_inicial, fecha_descarga):
        return False
    log(f"  ✅ {len(df):,} filas pegadas (filas {fila_inicial} a {fila_inicial + len(df) - 1}).")

    mover_procesado(archivo, procesados_dir)

    log("=" * 70)
    log("✅ DISPONIBILIDAD COMPLETADO")
    log("=" * 70)
    return True


def _cli():
    parser = argparse.ArgumentParser(description='Limpia y pega el reporte de turnos en BASE - DISPONIBILIDAD.')
    parser.add_argument('--archivo', help='CSV de entrada (default: el mas nuevo en Downloads)')
    parser.add_argument('--sin-validar-fecha', action='store_true',
                        help='No abortar si la primera fecha del reporte no es hoy')
    parser.add_argument('--carpeta-base', default=CARPETA_BASE, help=argparse.SUPPRESS)
    parser.add_argument('--downloads', default=DOWNLOADS_DIR, help=argparse.SUPPRESS)
    parser.add_argument('--limite-filas', type=int, default=LIMITE_FILAS, help=argparse.SUPPRESS)
    parser.add_argument('--hoy', help=argparse.SUPPRESS)  # YYYY-MM-DD, solo para pruebas
    parser.add_argument('--procesados-dir', default=None, help=argparse.SUPPRESS)
    args = parser.parse_args()

    hoy = datetime.strptime(args.hoy, '%Y-%m-%d').date() if args.hoy else None
    ok = procesar(archivo=args.archivo, carpeta_base=args.carpeta_base,
                  downloads=args.downloads, chequear_fecha=not args.sin_validar_fecha,
                  limite_filas=args.limite_filas, hoy=hoy,
                  procesados_dir=args.procesados_dir)
    sys.exit(0 if ok else 1)


if __name__ == '__main__':
    try:
        _cli()
    except KeyboardInterrupt:
        log("⚠️  Interrumpido por el usuario")
        sys.exit(130)
    except Exception as e:
        log(f"❌ ERROR CRÍTICO: {e}")
        import traceback
        log(traceback.format_exc())
        sys.exit(1)
