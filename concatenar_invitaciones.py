import os
import csv
import sys
import glob
import shutil
import pandas as pd
from openpyxl import load_workbook
from datetime import date, datetime, timedelta

# Forzar UTF-8 en la salida para que los emojis (✓ ✅ ❌ ⚠️) no rompan el log
# cuando el .bat redirige stdout a log.txt (Windows usa cp1252 por defecto).
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding='utf-8')
    except (AttributeError, ValueError):
        pass


# ============================================================
# CONFIGURACIÓN — rutas absolutas
# ============================================================
USUARIO = os.environ.get('USERNAME', 'lununez')
DOWNLOADS_DIR = rf'C:\Users\{USUARIO}\Downloads'
CARPETA_BASE = rf'C:\Users\{USUARIO}\Swiss Medical S.A\Analisis - Adm. Op. de Prestadores - Bases de datos\Monitores\Monitor Medical Point'
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PROCESADOS_DIR = os.path.join(SCRIPT_DIR, 'procesados', datetime.now().strftime('%Y-%m-%d'))

archivo_csv     = os.path.join(SCRIPT_DIR, "invitaciones_2026_completo.csv")
archivo_base    = os.path.join(CARPETA_BASE, "BASE - MEDICAL POINT 2026.xlsx")
archivo_presmed = os.path.join(CARPETA_BASE, "Base de prestadores - presmed - nro de prest.xlsx")

INTERACTIVO = sys.stdin.isatty() if hasattr(sys.stdin, 'isatty') else False


def log(msg):
    ts = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    print(f"[{ts}] {msg}")


def buscar_columna(df, nombre):
    for c in df.columns:
        if c.strip().lower().replace(" ", "").replace(".", "_") == nombre.lower().replace(" ", "").replace(".", "_"):
            return c
    return None


def buscar_col_idx(ws, nombre):
    nombre_norm = nombre.strip().lower().replace(" ", "").replace(".", "_")
    for col_idx in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=col_idx).value
        if val and str(val).strip().lower().replace(" ", "").replace(".", "_") == nombre_norm:
            return col_idx
    return None


# ============================================================
# CODIGO_PRESTADOR — regla del instructivo:
#   1) BUSCARV contra presmed por nombre (insensible a mayusculas,
#      igual que el BUSCARV de Excel). Presmed es la fuente autoritativa.
#   2) Solo si el prestador NO esta en presmed (N/D): derivar el codigo
#      de id_lugar sacandole el primer digito, y AGREGARLO a presmed.
#   Nunca se pisan codigos ya cargados (solo se completan vacios).
#
# Verificado contra los datos reales (2026-07): derivar SIEMPRE de id_lugar
# difiere de presmed en ~2% de los profesionales (hay id_lugar sin digito
# de prefijo), por eso presmed manda y la derivacion es solo fallback.
# ============================================================

def construir_mapa_presmed(df_presmed, col_mp, col_nro):
    """Devuelve (mapa, presentes):
    mapa: nombre.lower() -> nro prestador (primer match con nro, como BUSCARV)
    presentes: set de nombres.lower() que existen en presmed (aunque sin nro)."""
    mapa = {}
    presentes = set()
    for nombre, nro in zip(df_presmed[col_mp], df_presmed[col_nro]):
        nombre = str(nombre).strip() if pd.notna(nombre) else ""
        if not nombre or nombre.lower() in ("nan", "none"):
            continue
        clave = nombre.lower()
        presentes.add(clave)
        if pd.isna(nro):
            continue
        # pandas lee la columna como float si hay vacios: 285084.0 -> '285084'
        if isinstance(nro, float) and nro.is_integer():
            nro = int(nro)
        nro = str(nro).strip()
        if nro and nro.lower() not in ("nan", "none") and clave not in mapa:
            mapa[clave] = nro
    return mapa, presentes


def completar_codigos_prestador(ws, col_prof_idx, col_cod_idx, col_id_idx, mapa, presentes):
    """Completa los codigo_prestador VACIOS de la hoja BASE.
    Devuelve (stats, nuevos): nuevos = [(nombre, codigo_derivado)] para agregar a presmed."""
    stats = {"ya_tenian": 0, "por_presmed": 0, "derivados": 0,
             "sin_datos": 0, "en_presmed_sin_nro": 0}
    nuevos = {}
    avisados_sin_nro = set()

    for row_idx in range(2, ws.max_row + 1):
        cod_actual = str(ws.cell(row=row_idx, column=col_cod_idx).value or "").strip()
        if cod_actual not in ("", "nan", "None"):
            stats["ya_tenian"] += 1
            continue

        nombre = str(ws.cell(row=row_idx, column=col_prof_idx).value or "").strip()
        clave = nombre.lower()
        nro = mapa.get(clave) if nombre else None

        if nro:
            ws.cell(row=row_idx, column=col_cod_idx).value = int(nro) if nro.isdigit() else nro
            stats["por_presmed"] += 1
            continue

        id_lugar = str(ws.cell(row=row_idx, column=col_id_idx).value or "").strip()
        if id_lugar in ("", "nan", "None") or len(id_lugar) < 2:
            stats["sin_datos"] += 1
            continue

        derivado = id_lugar[1:]
        ws.cell(row=row_idx, column=col_cod_idx).value = int(derivado) if derivado.isdigit() else derivado
        stats["derivados"] += 1

        if nombre and clave in presentes:
            # Existe en presmed pero sin numero cargado: derivamos para la BASE
            # pero NO lo duplicamos en presmed; queda avisado para arreglar a mano.
            stats["en_presmed_sin_nro"] += 1
            if clave not in avisados_sin_nro:
                avisados_sin_nro.add(clave)
                log(f"  ⚠️  '{nombre}' esta en presmed SIN nro; use id_lugar ({derivado}). Revisar presmed.")
        elif nombre and clave not in nuevos:
            nuevos[clave] = (nombre, derivado)

    return stats, list(nuevos.values())


def parsear_fechas_link(serie):
    """Parsea fecha_link tolerando ambos formatos. MicroStrategy exporta ISO
    ('2026-07-01 00:00:01'); parsearlo con dayfirst=True lo malinterpreta
    (leeria 7 de enero), por eso ISO se intenta PRIMERO."""
    s = serie.astype(str).str.strip()
    fechas = pd.to_datetime(s, format='%Y-%m-%d %H:%M:%S', errors='coerce')
    fechas = fechas.fillna(pd.to_datetime(s, format='%Y-%m-%d', errors='coerce'))
    if fechas.notna().mean() >= 0.9:
        return fechas
    return pd.to_datetime(s, dayfirst=True, errors='coerce')


def cargar_csv_completo(path):
    with open(path, "r", encoding="utf-8-sig") as f:
        primera_linea = f.readline()
    sep = ";" if primera_linea.count(";") >= primera_linea.count(",") else ","

    df = pd.read_csv(
        path, encoding="utf-8-sig", sep=sep,
        quoting=csv.QUOTE_NONE, on_bad_lines="skip", low_memory=False
    )
    df.columns = [c.strip().strip('"').strip("'") for c in df.columns]
    for col in df.select_dtypes(include=["object", "string"]).columns:
        df[col] = df[col].str.strip().str.strip('"').str.strip("'")
    return df, sep


def mover_procesados(archivos):
    os.makedirs(PROCESADOS_DIR, exist_ok=True)
    movidos = 0
    for archivo in archivos:
        if os.path.exists(archivo):
            try:
                destino = os.path.join(PROCESADOS_DIR, os.path.basename(archivo))
                if os.path.exists(destino):
                    base, ext = os.path.splitext(destino)
                    destino = f"{base}_{datetime.now().strftime('%H%M%S')}{ext}"
                shutil.move(archivo, destino)
                movidos += 1
            except Exception as e:
                log(f"  ⚠️  No pude mover {os.path.basename(archivo)}: {e}")
    log(f"  ✓ {movidos} archivos movidos a procesados/")
    return movidos


def procesar():
    log("=" * 60)
    log("CONCATENAR INVITACIONES - MEDICAL POINT")
    log("=" * 60)

    # ─────────────────────────────────────────────────────────
    # PASO 1-2: Concatenar CSVs y revisar fechas
    # ─────────────────────────────────────────────────────────
    if os.path.exists(archivo_csv):
        log("invitaciones_2026_completo.csv ya existe — usando ese.")
        df_completo, separador = cargar_csv_completo(archivo_csv)
        log(f"Cargado: {len(df_completo)} filas, {len(df_completo.columns)} columnas")
        archivos_invitaciones_a_mover = []  # nada para mover si usamos el cache
    else:
        # Glob en lugar de nombres hardcodeados.
        # ORDEN: por fecha de descarga (mtime), NO alfabetico. El navegador
        # nombra "x.csv", "x (2).csv", "x (3).csv" y alfabeticamente
        # " (2)" queda ANTES que "x.csv" -> el compilado arrancaria por el
        # mes equivocado y la superposicion en la BASE se corre de lugar.
        patron_inv = os.path.join(DOWNLOADS_DIR, 'invitaciones_*.csv')
        archivos_invitaciones = sorted(glob.glob(patron_inv), key=os.path.getmtime)

        if not archivos_invitaciones:
            log(f"❌ ERROR: No se encontraron invitaciones_*.csv en {DOWNLOADS_DIR}")
            return False

        log(f"PASO 1 - Encontrados {len(archivos_invitaciones)} archivos (en orden de descarga):")
        for f in archivos_invitaciones:
            log(f"  • {os.path.basename(f)}")

        def leer_lineas(path):
            with open(path, "rb") as f:
                contenido = f.read()
            return contenido.decode("latin-1", errors="replace").splitlines()

        def get_celda1(linea, sep):
            return linea.split(sep)[0].strip().strip('"')

        # Leer todos los archivos
        lineas_todos = [leer_lineas(a) for a in archivos_invitaciones]

        separador = ";" if lineas_todos[0][0].count(";") >= lineas_todos[0][0].count(",") else ","
        encabezado = lineas_todos[0][0]
        log(f"  Separador: '{separador}'")

        # Primer archivo CON encabezado, el resto SIN
        todas = lineas_todos[0][:]
        for lineas in lineas_todos[1:]:
            todas.extend(lineas[1:])

        filas_finales = []
        duplicados = 0
        for i, linea in enumerate(todas):
            if i == 0:
                filas_finales.append(linea)
                continue
            if linea.strip() == "":
                continue
            if linea.strip() == encabezado.strip():
                duplicados += 1
                continue
            filas_finales.append(linea)

        log(f"  Encabezados duplicados eliminados: {duplicados}")
        log(f"  Total filas concatenadas: {len(filas_finales)} (incluye encabezado)")

        with open(archivo_csv, "w", encoding="utf-8-sig", newline="") as f:
            f.write("\n".join(filas_finales))
        log(f"✅ CSV guardado: {os.path.basename(archivo_csv)}")

        archivos_invitaciones_a_mover = archivos_invitaciones

        # ── PASO 2: Cargar y revisar fechas ──
        log("PASO 2 - Revisando fechas...")
        df_completo, separador = cargar_csv_completo(archivo_csv)
        log(f"  Filas en pandas: {len(df_completo)}")

        col_fecha = buscar_columna(df_completo, "fecha_link")
        if col_fecha is None:
            log("  ⚠️  Columna 'fecha_link' no encontrada.")
        else:
            if col_fecha != "fecha_link":
                df_completo.rename(columns={col_fecha: "fecha_link"}, inplace=True)

            ayer    = pd.Timestamp(date.today() - timedelta(days=1))
            hace_3m = pd.Timestamp(date.today() - timedelta(days=91))
            log(f"  Rango esperado: {hace_3m.date()} → {ayer.date()}")

            df_completo["_fecha_parsed"] = parsear_fechas_link(df_completo["fecha_link"])
            nulas = df_completo["_fecha_parsed"].isna().sum()
            if nulas > 0:
                log(f"  ⚠️  {nulas} filas con fecha no parseable")

            fuera = df_completo[
                df_completo["_fecha_parsed"].notna() &
                ((df_completo["_fecha_parsed"] < hace_3m) | (df_completo["_fecha_parsed"] > ayer))
            ]
            if len(fuera) == 0:
                log("  ✅ Todas las fechas en rango.")
            else:
                log(f"  ⚠️  {len(fuera)} filas FUERA del rango")
                log(f"     Min: {df_completo['_fecha_parsed'].min().date()}  Max: {df_completo['_fecha_parsed'].max().date()}")

            df_completo.drop(columns=["_fecha_parsed"], inplace=True)

    # ─────────────────────────────────────────────────────────
    # PASO 2b: Validar el ancla de la superposicion
    #   La primera fila del compilado define DESDE DONDE se sobreescribe la
    #   BASE. Si los archivos se unieron en el orden equivocado, la primera
    #   fila no es la mas vieja y el pegado quedaria corrido -> abortar.
    # ─────────────────────────────────────────────────────────
    log("PASO 2b - Validando orden del compilado (ancla de superposicion)...")
    col_fecha_v = buscar_columna(df_completo, "fecha_link")
    if col_fecha_v is None:
        log("  ⚠️  Sin columna fecha_link; no puedo validar el orden.")
    else:
        fechas_v = parsear_fechas_link(df_completo[col_fecha_v])
        if fechas_v.notna().any():
            primera_v, minima_v = fechas_v.iloc[0], fechas_v.min()
            if pd.notna(primera_v) and primera_v != minima_v:
                log(f"❌ ERROR: la primera fila del compilado ({primera_v}) no es la mas vieja ({minima_v}).")
                log("   Los archivos se unieron en el orden equivocado y la superposicion")
                log("   en la BASE quedaria corrida. Volve a bajar los invitaciones_*.csv")
                log("   en orden (del mes mas viejo al mas nuevo) y reintenta.")
                return False
            log(f"  ✅ El compilado arranca en la fecha mas vieja ({minima_v}).")
        else:
            log("  ⚠️  No pude parsear ninguna fecha_link; sigo sin validar.")

    # ─────────────────────────────────────────────────────────
    # PASO 3: Eliminar columna valor_identificacion_secundario_paciente
    # ─────────────────────────────────────────────────────────
    log("PASO 3 - Limpiando columna sobrante del CSV...")
    col_sec = buscar_columna(df_completo, "valor_identificacion_secundario_paciente")
    if col_sec:
        df_completo.drop(columns=[col_sec], inplace=True)
        df_completo.to_csv(archivo_csv, index=False, sep=separador, encoding="utf-8-sig")
        log(f"  ✅ Columna '{col_sec}' eliminada.")
    else:
        log("  Columna ya estaba eliminada.")

    log(f"  Filas: {len(df_completo)} | Columnas: {len(df_completo.columns)}")

    # ─────────────────────────────────────────────────────────
    # PASO 4: Actualizar BASE - MEDICAL POINT 2026.xlsx
    # ─────────────────────────────────────────────────────────
    log("PASO 4 - Actualizando BASE - MEDICAL POINT 2026.xlsx...")

    if not os.path.exists(archivo_base):
        log(f"❌ ERROR: No se encontró {archivo_base}")
        return False

    try:
        wb_base = load_workbook(archivo_base)
    except PermissionError:
        log(f"❌ ERROR: BASE - MEDICAL POINT 2026.xlsx abierto en Excel. Cerralo.")
        return False

    # try/finally garantiza que wb_base siempre se cierre, sin importar por
    # qué rama salgamos (antes había un .close() repetido en cada return).
    try:
        ws = wb_base.active

        log(f"  Filas en BASE antes : {ws.max_row - 1}")
        log(f"  Columnas en BASE    : {ws.max_column}")
        log(f"  Columnas en CSV     : {len(df_completo.columns)}")

        n_cols_inv = len(df_completo.columns)
        valor_a1 = str(df_completo.iloc[0].iloc[0]).strip()
        log(f"  Valor A1 a buscar   : '{valor_a1}'")

        fila_inicio = None
        for row_idx in range(2, ws.max_row + 1):
            celda = ws.cell(row=row_idx, column=1).value
            if str(celda).strip() == valor_a1:
                fila_inicio = row_idx
                break

        if fila_inicio is None:
            log(f"❌ ERROR: No se encontró '{valor_a1}' en columna A de BASE.")
            return False

        fila_fin = fila_inicio + len(df_completo) - 1
        log(f"  Pegando {len(df_completo)} filas: {fila_inicio} → {fila_fin}")

        for i, fila_inv in enumerate(df_completo.itertuples(index=False, name=None)):
            fila_excel = fila_inicio + i
            for col_idx in range(1, n_cols_inv + 1):
                valor = fila_inv[col_idx - 1]
                if pd.isna(valor):
                    valor = None
                ws.cell(row=fila_excel, column=col_idx).value = valor

        log("  ✅ Datos pegados.")

        # ─────────────────────────────────────────────────────────
        # PASO 5: Completar codigo_prestador (BUSCARV presmed → fallback id_lugar)
        # ─────────────────────────────────────────────────────────
        log("PASO 5 - Completando codigo_prestador (presmed primero, id_lugar si N/D)...")

        col_cod_idx  = buscar_col_idx(ws, "codigo_prestador")
        col_id_idx   = buscar_col_idx(ws, "id_lugar")
        col_prof_idx = buscar_col_idx(ws, "profesional_turno")

        df_presmed = None
        col_mp = col_pres = col_nro = None
        nuevos = []

        if col_cod_idx is None or col_id_idx is None or col_prof_idx is None:
            log("  ❌ Columnas no encontradas en BASE: "
                f"codigo_prestador={'OK' if col_cod_idx else 'NO'}, "
                f"id_lugar={'OK' if col_id_idx else 'NO'}, "
                f"profesional_turno={'OK' if col_prof_idx else 'NO'}")
        else:
            mapa, presentes = {}, set()
            if not os.path.exists(archivo_presmed):
                log(f"  ⚠️  No se encontró presmed — se completa solo con id_lugar (fallback).")
            else:
                try:
                    df_presmed = pd.read_excel(archivo_presmed, engine="openpyxl")
                except PermissionError:
                    log("❌ ERROR: presmed abierto en Excel. Cerralo.")
                    return False

                col_mp   = buscar_columna(df_presmed, "medical point")
                col_pres = buscar_columna(df_presmed, "presmed")
                col_nro  = buscar_columna(df_presmed, "nro_prestador")
                if col_nro is None:
                    col_nro = next((c for c in df_presmed.columns if "prestador" in c.strip().lower()), None)

                if col_mp is None or col_nro is None:
                    log(f"  ❌ Columnas no encontradas en presmed (MEDICAL POINT='{col_mp}', NRO='{col_nro}').")
                    df_presmed = None
                else:
                    mapa, presentes = construir_mapa_presmed(df_presmed, col_mp, col_nro)
                    log(f"  Presmed: {len(mapa):,} prestadores con nro (de {len(presentes):,} nombres)")

            stats, nuevos = completar_codigos_prestador(
                ws, col_prof_idx, col_cod_idx, col_id_idx, mapa, presentes)

            log(f"  Ya tenían código: {stats['ya_tenian']:,}")
            log(f"  Completados por presmed (BUSCARV): {stats['por_presmed']:,}")
            log(f"  Derivados de id_lugar (N/D): {stats['derivados']:,} "
                f"(de los cuales {stats['en_presmed_sin_nro']} están en presmed sin nro)")
            log(f"  Sin nombre ni id_lugar: {stats['sin_datos']:,}")

        # Guardar BASE
        try:
            wb_base.save(archivo_base)
            log(f"✅ BASE guardada.")
        except PermissionError:
            log(f"❌ ERROR: No pude guardar BASE (archivo bloqueado).")
            return False

        # ─────────────────────────────────────────────────────────
        # PASO 6: Agregar prestadores nuevos (N/D) a presmed
        # ─────────────────────────────────────────────────────────
        log("PASO 6 - Actualizando Base de prestadores - presmed...")

        if df_presmed is None:
            log("  ⚠️  Sin presmed utilizable — paso salteado.")
        elif not nuevos:
            log("  ✅ No hay prestadores nuevos para agregar.")
        else:
            filas_nuevas = []
            for nombre, codigo in nuevos:
                fila = {col_mp: nombre, col_nro: codigo}
                if col_pres is not None:
                    fila[col_pres] = nombre
                filas_nuevas.append(fila)
                log(f"  + {nombre} -> {codigo}")

            df_presmed = pd.concat([df_presmed, pd.DataFrame(filas_nuevas)],
                                   ignore_index=True)
            try:
                df_presmed.to_excel(archivo_presmed, index=False, engine="openpyxl")
                log(f"  ✅ Presmed actualizado ({len(nuevos)} prestadores nuevos).")
            except PermissionError:
                log(f"  ❌ ERROR: No pude guardar presmed (bloqueado).")
                return False
    finally:
        wb_base.close()

    # ─────────────────────────────────────────────────────────
    # MOVER PROCESADOS
    # ─────────────────────────────────────────────────────────
    if archivos_invitaciones_a_mover:
        log("Moviendo CSVs procesados...")
        mover_procesados(archivos_invitaciones_a_mover)
        # Mover también el _completo
        if os.path.exists(archivo_csv):
            try:
                destino_completo = os.path.join(PROCESADOS_DIR, os.path.basename(archivo_csv))
                shutil.move(archivo_csv, destino_completo)
                log(f"  ✓ {os.path.basename(archivo_csv)} movido")
            except Exception as e:
                log(f"  ⚠️  No pude mover {os.path.basename(archivo_csv)}: {e}")

    log("=" * 60)
    log("✅ CONCATENAR INVITACIONES COMPLETADO")
    log("=" * 60)
    return True


if __name__ == "__main__":
    try:
        exito = procesar()
        if exito:
            if INTERACTIVO:
                input("\nPresiona ENTER para cerrar...")
            sys.exit(0)
        else:
            if INTERACTIVO:
                input("\n❌ Falló. Presiona ENTER para cerrar...")
            sys.exit(1)
    except KeyboardInterrupt:
        log("⚠️  Interrumpido por usuario")
        sys.exit(130)
    except Exception as e:
        log(f"❌ ERROR CRÍTICO: {e}")
        import traceback
        log(traceback.format_exc())
        if INTERACTIVO:
            input("\nPresiona ENTER para cerrar...")
        sys.exit(1)
