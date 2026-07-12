"""
Prueba end-to-end de concatenar_invitaciones.py — NO toca las bases reales.
===========================================================================
Arma en una carpeta temporal:
  - 2 CSVs de invitaciones estilo MicroStrategy (latin-1, ';', con comillas,
    con la columna sobrante valor_identificacion_secundario_paciente)
  - una BASE - MEDICAL POINT chica con filas viejas (una con codigo ya
    cargado que NO debe pisarse) y la ventana donde se superpone
  - una presmed chica con: un nombre con mayusculas distintas (BUSCARV
    case-insensitive), un nombre sin nro, y nombres normales
y corre procesar() completo. Verifica:
  1. Concatenado + eliminacion de encabezados duplicados y columna sobrante.
  2. Superposicion: pega desde la fila donde A coincide con el primer
     id_shared_vc del compilado (sobreescribe) y extiende hacia abajo.
  3. codigo_prestador: presmed manda (aunque difiera de id_lugar[1:]),
     case-insensitive, derivacion solo para N/D, no pisa codigos existentes.
  4. presmed: agrega SOLO los N/D derivados (una vez), con nombre en
     MEDICAL POINT y PRESMED; no duplica los "sin nro".

Correr:  python pruebas/probar_invitaciones.py
"""

import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pandas as pd
from openpyxl import Workbook, load_workbook
import concatenar_invitaciones as ci

fallas = []


def check(cond, msg):
    tag = 'OK ' if cond else 'FALLO'
    print(f"  [{tag}] {msg}")
    if not cond:
        fallas.append(msg)


COLUMNAS = ["id_shared_vc", "usuario_invitacion", "fecha_link",
            "valor_identificacion_secundario_paciente",
            "profesional_turno", "codigo_prestador", "id_lugar"]
COLUMNAS_BASE = [c for c in COLUMNAS if c != "valor_identificacion_secundario_paciente"]


def csv_linea(valores):
    return ";".join(f'"{v}"' for v in valores)


def armar_entorno(tmp):
    downloads = os.path.join(tmp, "downloads")
    os.makedirs(downloads)

    # --- CSVs de invitaciones (como los baja MicroStrategy) ---
    enc = csv_linea(COLUMNAS)
    csv1 = [
        enc,
        # nombre igual a presmed pero con otras mayusculas; presmed dice 280288
        # y id_lugar[1:] daria 273395 -> tiene que ganar presmed
        csv_linea(["VC100", "user1", "01/07/2026", "SEC1", "KINENOR, CENTRO", "", "1273395"]),
        # nombre normal en presmed
        csv_linea(["VC101", "user2", "01/07/2026", "SEC2", "Almada, Ariel M.", "", "1115516"]),
    ]
    csv2 = [
        enc,  # encabezado duplicado: se tiene que eliminar
        # N/D: no esta en presmed -> deriva de id_lugar y se agrega a presmed
        csv_linea(["VC102", "user3", "02/07/2026", "SEC3", "Nueva, Doctora", "", "3209699"]),
        # N/D repetido: no debe duplicarse en presmed
        csv_linea(["VC103", "user4", "02/07/2026", "SEC4", "Nueva, Doctora", "", "3209699"]),
        # en presmed pero SIN nro -> deriva pero NO se agrega a presmed
        csv_linea(["VC104", "user5", "02/07/2026", "SEC5", "Curti, Paola R.", "", "186568"]),
        # sin id_lugar y sin presmed -> queda vacio
        csv_linea(["VC105", "user6", "02/07/2026", "SEC6", "Fantasma, Doctor", "", ""]),
    ]
    # nombres reales del navegador: "x.csv" y "x (2).csv". Alfabeticamente
    # " (2)" queda primero (bug que arreglamos); el orden correcto es por
    # fecha de descarga -> fijamos mtimes explicitos.
    ruta1 = os.path.join(downloads, "invitaciones_2026-7(239_1).csv")
    ruta2 = os.path.join(downloads, "invitaciones_2026-7(239_1) (2).csv")
    with open(ruta1, "w", encoding="latin-1", newline="") as f:
        f.write("\n".join(csv1) + "\n")
    with open(ruta2, "w", encoding="latin-1", newline="") as f:
        f.write("\n".join(csv2) + "\n")
    os.utime(ruta1, (1000000000, 1000000000))  # descargado primero
    os.utime(ruta2, (1000000100, 1000000100))  # descargado despues

    # --- BASE - MEDICAL POINT ---
    wb = Workbook()
    ws = wb.active
    ws.append(COLUMNAS_BASE)
    # fila vieja FUERA de la ventana: su codigo 99999 NO debe tocarse
    ws.append(["VC001", "old1", "01/04/2026", "Vieja, Doctora", 99999, "188888"])
    # ventana a sobreescribir: arranca donde A == "VC100"
    ws.append(["VC100", "stale", "30/06/2026", "Kinenor, Centro", "", "1273395"])
    ws.append(["VC101", "stale", "30/06/2026", "Almada, Ariel M.", "", "1115516"])
    base = os.path.join(tmp, "BASE - MEDICAL POINT 2026.xlsx")
    wb.save(base)

    # --- presmed ---
    df = pd.DataFrame({
        "MEDICAL POINT": ["Kinenor, Centro", "Almada, Ariel M.", "Curti, Paola R."],
        "PRESMED": ["Kinenor, Centro", "Almada, Ariel M.", "Curti, Paola R."],
        "NRO. PRESTADOR": [280288, 115516, None],
    })
    presmed = os.path.join(tmp, "presmed.xlsx")
    df.to_excel(presmed, index=False)

    return downloads, base, presmed


def correr(tmp):
    downloads, base, presmed = armar_entorno(tmp)
    # Redirigir las rutas del modulo al entorno de prueba
    ci.DOWNLOADS_DIR = downloads
    ci.PROCESADOS_DIR = os.path.join(tmp, "procesados")
    ci.archivo_csv = os.path.join(tmp, "invitaciones_2026_completo.csv")
    ci.archivo_base = base
    ci.archivo_presmed = presmed
    ok = ci.procesar()
    return ok, base, presmed, downloads


def prueba_completa():
    print("\n=== PRUEBA: flujo completo de invitaciones ===")
    with tempfile.TemporaryDirectory() as tmp:
        ok, base, presmed, downloads = correr(tmp)
        check(ok, "el pipeline termina OK")

        wb = load_workbook(base)
        ws = wb.active
        filas = {str(ws.cell(row=r, column=1).value): r for r in range(2, ws.max_row + 1)}

        # superposicion: VC100 sigue en su fila y la ventana crecio hasta VC105
        check(ws.max_row == 8, f"BASE con 7 filas de datos (max_row={ws.max_row})")
        check(filas.get("VC100") == 3, "la ventana arranco en la fila de VC100")
        check(ws.cell(row=3, column=2).value == "user1", "VC100 sobreescrito con datos nuevos")
        check("VC105" in filas, "las filas extra se agregaron abajo")
        ncols = ws.max_column
        check(ncols == len(COLUMNAS_BASE), f"columna sobrante eliminada ({ncols} cols)")

        col_cod = COLUMNAS_BASE.index("codigo_prestador") + 1
        # fila vieja fuera de la ventana: intacta
        check(ws.cell(row=2, column=col_cod).value == 99999, "codigo preexistente NO se piso")
        # presmed manda sobre id_lugar[1:]
        check(ws.cell(row=filas["VC100"], column=col_cod).value == 280288,
              f"Kinenor: gana presmed 280288, no id_lugar 273395 (dio {ws.cell(row=filas['VC100'], column=col_cod).value})")
        check(ws.cell(row=filas["VC101"], column=col_cod).value == 115516, "Almada por presmed")
        # N/D derivado
        check(ws.cell(row=filas["VC102"], column=col_cod).value == 209699, "N/D derivado de id_lugar")
        # en presmed sin nro: deriva
        check(ws.cell(row=filas["VC104"], column=col_cod).value == 86568, "sin-nro deriva de id_lugar")
        # sin datos: vacio
        check(ws.cell(row=filas["VC105"], column=col_cod).value in (None, ""), "sin datos queda vacio")
        wb.close()

        dfp = pd.read_excel(presmed)
        nombres = dfp["MEDICAL POINT"].astype(str).tolist()
        check(nombres.count("Nueva, Doctora") == 1, "N/D agregado a presmed UNA sola vez")
        fila_nueva = dfp[dfp["MEDICAL POINT"] == "Nueva, Doctora"].iloc[0]
        check(str(fila_nueva["PRESMED"]) == "Nueva, Doctora", "nombre tambien en columna PRESMED")
        check(str(fila_nueva["NRO. PRESTADOR"]).split(".")[0] == "209699", "nro derivado correcto en presmed")
        check(nombres.count("Curti, Paola R.") == 1, "el 'sin nro' NO se duplico en presmed")
        check(len(dfp) == 4, f"presmed quedo con 4 filas (tiene {len(dfp)})")

        check(len([f for f in os.listdir(downloads) if f.endswith('.csv')]) == 0,
              "los CSV se movieron de Downloads")


def prueba_orden_equivocado():
    print("\n=== PRUEBA: archivos unidos en orden equivocado -> aborta ===")
    with tempfile.TemporaryDirectory() as tmp:
        downloads, base, presmed = armar_entorno(tmp)
        # invierto los mtimes: el archivo con fechas MAS NUEVAS queda "primero"
        os.utime(os.path.join(downloads, "invitaciones_2026-7(239_1).csv"), (1000000200, 1000000200))
        ci.DOWNLOADS_DIR = downloads
        ci.PROCESADOS_DIR = os.path.join(tmp, "procesados")
        ci.archivo_csv = os.path.join(tmp, "invitaciones_2026_completo.csv")
        ci.archivo_base = base
        ci.archivo_presmed = presmed
        ok = ci.procesar()
        check(not ok, "con el compilado en orden equivocado el pipeline aborta")

        wb = load_workbook(base)
        check(wb.active.max_row == 4, "la BASE quedo intacta")
        wb.close()


if __name__ == "__main__":
    prueba_completa()
    prueba_orden_equivocado()
    print("\n" + "=" * 50)
    if fallas:
        print(f"❌ {len(fallas)} chequeos fallaron:")
        for f in fallas:
            print(f"   - {f}")
        sys.exit(1)
    print("✅ TODAS LAS PRUEBAS PASARON")
    sys.exit(0)
