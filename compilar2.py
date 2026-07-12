import pandas as pd
import os
import re
import shutil
import sys
from datetime import datetime
import glob
from openpyxl import load_workbook

# tqdm es opcional: solo se usa para la barra de progreso en modo interactivo.
# Si no está instalado, seguimos sin barra (no es una dependencia dura).
try:
    from tqdm import tqdm
except ImportError:
    tqdm = None

# Forzar UTF-8 en la salida para que los emojis (✓ ✅ ❌ ⚠️) no rompan el log
# cuando el .bat redirige stdout a log.txt (Windows usa cp1252 por defecto).
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding='utf-8')
    except (AttributeError, ValueError):
        pass


# ============================================================
# CONFIGURACIÓN — rutas absolutas (no dependen del cwd)
# ============================================================
USUARIO = os.environ.get('USERNAME', 'lununez')
DOWNLOADS_DIR = rf'C:\Users\{USUARIO}\Downloads'
CARPETA_BASE = rf'C:\Users\{USUARIO}\Swiss Medical S.A\Analisis - Adm. Op. de Prestadores - Bases de datos\Monitores\Monitor Medical Point'
# Carpeta donde vive este script (para mover procesados, escribir log, etc.)
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROCESADOS_DIR = os.path.join(SCRIPT_DIR, 'procesados', datetime.now().strftime('%Y-%m-%d'))

# Detecta si corre interactivo o desatendido
INTERACTIVO = sys.stdin.isatty() if hasattr(sys.stdin, 'isatty') else False


def log(msg):
    """Print con timestamp para que el log.txt quede legible."""
    ts = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    print(f"[{ts}] {msg}")


def obtener_numero_archivo(nombre_archivo):
    """Extrae el número del nombre del archivo BASE - DISPONIBILIDAD N.xlsx"""
    match = re.search(r'BASE - DISPONIBILIDAD (\d+)\.xlsx', os.path.basename(nombre_archivo), re.IGNORECASE)
    if match:
        return int(match.group(1))
    return None


def crear_archivo_nuevo(archivo_origen, ruta_destino, numero_nuevo):
    """Crea un nuevo archivo BASE - DISPONIBILIDAD copiando estructura sin datos."""
    nombre_nuevo = f'BASE - DISPONIBILIDAD {numero_nuevo}.xlsx'
    ruta_nuevo = os.path.join(ruta_destino, nombre_nuevo)

    log(f"  Copiando estructura desde: {os.path.basename(archivo_origen)}")
    shutil.copy2(archivo_origen, ruta_nuevo)

    log(f"  Limpiando datos del nuevo archivo...")
    wb = load_workbook(ruta_nuevo)
    ws = wb.active
    max_row = ws.max_row
    if max_row >= 2:
        ws.delete_rows(2, max_row - 1)
    if ws.tables:
        tabla = list(ws.tables.values())[0]
        num_cols = ws.max_column
        col_final = ws.cell(row=1, column=num_cols).column_letter
        tabla.ref = f"A1:{col_final}1"
    wb.save(ruta_nuevo)
    wb.close()
    log(f"  ✓ Estructura creada")
    return ruta_nuevo


def mover_procesados(archivos):
    """Mueve los CSVs procesados a procesados/YYYY-MM-DD/ para no re-procesar."""
    os.makedirs(PROCESADOS_DIR, exist_ok=True)
    movidos = 0
    for archivo in archivos:
        if os.path.exists(archivo):
            try:
                destino = os.path.join(PROCESADOS_DIR, os.path.basename(archivo))
                # Si ya existe en procesados (corrida del mismo día), agregar timestamp
                if os.path.exists(destino):
                    base, ext = os.path.splitext(destino)
                    destino = f"{base}_{datetime.now().strftime('%H%M%S')}{ext}"
                shutil.move(archivo, destino)
                movidos += 1
            except Exception as e:
                log(f"  ⚠️  No pude mover {os.path.basename(archivo)}: {e}")
    log(f"  ✓ {movidos} archivos movidos a procesados/")
    return movidos


def compilar_turnos():
    log("=" * 80)
    log("COMPILADOR DE TURNOS - MEDICAL POINT")
    log("=" * 80)

    # ========== PASO 1: BUSCAR ÚLTIMO ARCHIVO BASE - DISPONIBILIDAD ==========
    log("[1/8] Buscando último archivo BASE - DISPONIBILIDAD...")

    if not os.path.exists(CARPETA_BASE):
        log(f"❌ ERROR: No existe la ruta {CARPETA_BASE}")
        return False

    patron = os.path.join(CARPETA_BASE, 'BASE - DISPONIBILIDAD *.xlsx')
    archivos_base = glob.glob(patron)

    if not archivos_base:
        log(f"❌ ERROR: No se encontraron archivos BASE - DISPONIBILIDAD en {CARPETA_BASE}")
        return False

    archivos_con_numero = [(f, obtener_numero_archivo(f)) for f in archivos_base]
    archivos_con_numero = [(f, n) for f, n in archivos_con_numero if n is not None]

    if not archivos_con_numero:
        log("❌ ERROR: No se pudo extraer el número de ningún archivo BASE - DISPONIBILIDAD")
        return False

    archivos_con_numero.sort(key=lambda x: x[1])
    archivo_base, numero_actual = archivos_con_numero[-1]

    log(f"  ✓ Archivo: {os.path.basename(archivo_base)} (N° {numero_actual})")

    # ========== PASO 2: LEER ESTRUCTURA ==========
    log("[2/8] Leyendo estructura de BASE - DISPONIBILIDAD...")

    try:
        df_base_info = pd.read_excel(archivo_base)
        filas_actuales = len(df_base_info)
        columnas_base = [col for col in df_base_info.columns if col != 'Fecha de descarga']
        log(f"  ✓ Filas: {filas_actuales:,}  Columnas: {len(columnas_base)}")
        del df_base_info
    except Exception as e:
        log(f"❌ ERROR leyendo BASE: {e}")
        return False

    # ========== PASO 3: LEER CSVs DE TURNOS DESDE DOWNLOADS ==========
    log(f"[3/8] Leyendo archivos de turnos desde {DOWNLOADS_DIR}...")

    # Glob en lugar de lista hardcodeada: agarra turnos.csv y turnos (N).csv
    patron_turnos = os.path.join(DOWNLOADS_DIR, 'turnos*.csv')
    archivos_turnos_encontrados = sorted(glob.glob(patron_turnos))

    if not archivos_turnos_encontrados:
        log(f"❌ ERROR: No se encontraron archivos turnos*.csv en {DOWNLOADS_DIR}")
        return False

    log(f"  Encontrados {len(archivos_turnos_encontrados)} archivos")

    dataframes = []
    iterador = tqdm(archivos_turnos_encontrados, desc="  Leyendo", unit="csv", ncols=80) if (INTERACTIVO and tqdm) else archivos_turnos_encontrados

    for archivo in iterador:
        try:
            df = pd.read_csv(archivo, sep=';', encoding='latin-1')
            dataframes.append(df)
            if not INTERACTIVO:
                log(f"  ✓ {os.path.basename(archivo)}: {len(df)} filas")
        except Exception as e:
            log(f"  ✗ Error leyendo {os.path.basename(archivo)}: {e}")

    if not dataframes:
        log("❌ ERROR: No se pudo leer ningún CSV")
        return False

    log(f"  ✓ Archivos leídos: {len(dataframes)}")

    # ========== PASO 4: COMBINAR Y MAPEAR ==========
    log("[4/8] Combinando datos y mapeando columnas...")

    df_compilado = pd.concat(dataframes, ignore_index=True)
    log(f"  ✓ Concatenado: {len(df_compilado):,} filas")

    if 'consultorio_ubicacion_telefonos' in df_compilado.columns:
        df_compilado = df_compilado.rename(columns={'consultorio_ubicacion_telefonos': 'Columna1'})

    if 'confirmado_paciente' in df_compilado.columns:
        df_compilado = df_compilado.drop(columns=['confirmado_paciente'])

    columnas_disponibles = [col for col in columnas_base if col in df_compilado.columns]
    columnas_faltantes = [col for col in columnas_base if col not in df_compilado.columns]

    log(f"  ✓ Columnas coincidentes: {len(columnas_disponibles)}/{len(columnas_base)}")
    if columnas_faltantes:
        log(f"  ⚠️  Faltantes (vacías): {', '.join(columnas_faltantes)}")
        for col in columnas_faltantes:
            df_compilado[col] = ''

    df_compilado = df_compilado[columnas_base]

    # ========== PASO 5: VERIFICAR ESPACIO ==========
    log("[5/8] Verificando espacio disponible...")

    filas_nuevas = len(df_compilado)
    filas_totales_si_pega = filas_actuales + filas_nuevas
    limite_datos = 1048576 - 1

    log(f"  Actuales: {filas_actuales:,}  Nuevas: {filas_nuevas:,}  Total: {filas_totales_si_pega:,}")

    crear_archivo_nuevo_flag = filas_totales_si_pega > limite_datos
    if crear_archivo_nuevo_flag:
        log(f"  ⚠️  Sin espacio. Se creará BASE - DISPONIBILIDAD {numero_actual + 1}.xlsx")
    else:
        log(f"  ✓ Espacio OK ({limite_datos - filas_totales_si_pega:,} filas libres)")

    # ========== PASO 6: FECHA DE DESCARGA ==========
    log("[6/8] Agregando fecha de descarga...")
    fecha_actual = datetime.now()
    df_compilado['Fecha de descarga'] = fecha_actual
    log(f"  ✓ {fecha_actual.strftime('%d/%m/%Y')}")

    # ========== PASO 7: ABRIR/CREAR DESTINO ==========
    log("[7/8] Preparando archivo destino...")

    try:
        if crear_archivo_nuevo_flag:
            numero_nuevo = numero_actual + 1
            archivo_destino = crear_archivo_nuevo(archivo_base, CARPETA_BASE, numero_nuevo)
            filas_en_destino = 0
        else:
            archivo_destino = archivo_base
            filas_en_destino = filas_actuales

        wb = load_workbook(archivo_destino)
        ws = wb.active
        log(f"  ✓ Abierto: {os.path.basename(archivo_destino)}")

    except PermissionError:
        log(f"❌ ERROR: Archivo abierto en Excel. Cerralo y reintentá.")
        return False
    except Exception as e:
        log(f"❌ ERROR abriendo destino: {e}")
        return False

    # ========== PASO 8: INSERTAR ==========
    log("[8/8] Insertando filas...")

    try:
        fila_inicial = filas_en_destino + 2
        ncols = len(columnas_base) + 1  # columnas base + 'Fecha de descarga' (última)

        # itertuples es mucho más rápido que iterrows (no crea una Series por fila).
        filas_iter = enumerate(df_compilado.itertuples(index=False, name=None))
        if INTERACTIVO and tqdm:
            filas_iter = tqdm(filas_iter, total=len(df_compilado),
                              desc="  Insertando", unit="fila", ncols=80)

        for idx, valores in filas_iter:
            fila_actual = fila_inicial + idx
            for col_idx, valor in enumerate(valores, start=1):
                cell = ws.cell(row=fila_actual, column=col_idx)
                if col_idx == ncols:  # Fecha de descarga
                    cell.value = valor
                    cell.number_format = 'DD/MM/YYYY'
                else:
                    cell.value = '' if pd.isna(valor) else valor

        # Extender tabla
        if ws.tables:
            tabla = list(ws.tables.values())[0]
            ultima_fila = fila_inicial + len(df_compilado) - 1
            ultima_col = ws.cell(row=1, column=len(columnas_base) + 1).column_letter
            tabla.ref = f"A1:{ultima_col}{ultima_fila}"

        wb.save(archivo_destino)
        wb.close()

        log(f"✅ {len(df_compilado):,} filas insertadas en {os.path.basename(archivo_destino)}")

    except PermissionError:
        log(f"❌ ERROR: Archivo bloqueado durante la escritura.")
        wb.close()
        return False
    except Exception as e:
        log(f"❌ ERROR insertando: {e}")
        import traceback
        log(traceback.format_exc())
        wb.close()
        return False

    # ========== MOVER PROCESADOS ==========
    log("Moviendo CSVs procesados...")
    mover_procesados(archivos_turnos_encontrados)

    log("=" * 80)
    log("✅ COMPILAR2 COMPLETADO")
    log("=" * 80)
    return True


if __name__ == "__main__":
    try:
        exito = compilar_turnos()
        if exito:
            if INTERACTIVO:
                input("\nPresiona ENTER para cerrar...")
            sys.exit(0)
        else:
            if INTERACTIVO:
                input("\n❌ Falló. Presiona ENTER para cerrar...")
            sys.exit(1)

    except KeyboardInterrupt:
        log("⚠️  Proceso interrumpido por el usuario")
        sys.exit(130)

    except Exception as e:
        log(f"❌ ERROR CRÍTICO: {e}")
        import traceback
        log(traceback.format_exc())
        if INTERACTIVO:
            input("\nPresiona ENTER para cerrar...")
        sys.exit(1)
