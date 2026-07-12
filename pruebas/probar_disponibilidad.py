"""
Prueba end-to-end de procesar_disponibilidad.py — NO toca las BASES reales.
===========================================================================
Arma un entorno de mentira en una carpeta temporal:
  - un CSV como el que exporta el Google Sheet (con los casos borde reales:
    paciente ",", brand 239, hora con ".000000", modalidad vacia)
  - una copia de muestras/ejemplo_base_disponibilidad.xlsx como
    "BASE - DISPONIBILIDAD 27.xlsx"
y corre el pipeline completo tres veces:
  1. Pegado normal -> verifica valores, tipos, formatos y ref de la tabla.
  2. Rollover (limite chico) -> verifica que crea el 28 con la misma Tabla1.
  3. Fecha vieja -> verifica que aborta, y que --sin-validar-fecha lo deja pasar.

Correr:  python pruebas/probar_disponibilidad.py
"""

import os
import sys
import shutil
import tempfile
from datetime import datetime, time as dt_time

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import load_workbook
import procesar_disponibilidad as pdisp

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MUESTRA_BASE = os.path.join(REPO, 'muestras', 'ejemplo_base_disponibilidad.xlsx')

HOY_PRUEBA = '2026-07-12'

ENCABEZADO = ','.join(pdisp.COLUMNAS_REPORTE)

# Filas calcadas de lo que exporta el sheet real (mismos formatos crudos)
FILAS_CSV = [
    # normal: paciente ",", brand 239, modalidad vacia, hora con microsegundos
    '234014963,,,,"’,’",,,,239,,"Napoli Llobera, Ramiro I.",Ginecología,,D,,2026-07-12,08:30:00.000000,,0,,4262-6019 / (15)5634-6426,BUENOS AIRES,LANUS OESTE,HUMBERTO PRIMO 2540',
    '230503846,,,,"’,’",,,,239,,"Reichbach, Débora S.",Pediatría,,D,,2026-07-12,09:00:00.000000,,0,,4704-6516 / (15)4927-7059,CAPITAL FEDERAL,CIUDAD AUTONOMA BUENOS AIRES,AVDA CABILDO 3011 Piso: 4 Dpto: C',
    # con invitacion + telefono + email (turno con datos de paciente)
    '234014976,,,17488124,"’,’",,+1124576832,naiara.malena@gmail.com,239,239,"Napoli Llobera, Ramiro I.",Ginecología,,D,,2026-07-12,11:45:00.000000,,0,,4262-6019 / (15)5634-6426,BUENOS AIRES,LANUS OESTE,HUMBERTO PRIMO 2540',
    # paciente "-" (placeholder viejo) y modalidad ya cargada
    '230591531,,,,-,,,,239,,"Aspica, María Alejandra",Pediatría,,D,,2026-07-12,10:00:00.000000,Virtual,0,,(15)6442-2169,BUENOS AIRES,GENERAL SAN MARTIN,CALLE 75 2020',
    # dia siguiente
    '233877552,,,,"’,’",,,,239,,"Melamed, Irene N.",Pediatría,,D,,2026-07-13,09:00:00.000000,,0,,4832-3382,CAPITAL FEDERAL,CIUDAD AUTONOMA BUENOS AIRES,MALABIA 2137 Piso: 5 Dpto: G',
]
# el CSV real trae la coma del paciente como celda con coma adentro -> comillas.
# Aca uso ’,’ como marcador y lo reemplazo por la coma real al escribir.
FILAS_CSV = [f.replace('"’,’"', '","') for f in FILAS_CSV]

fallas = []


def check(cond, msg):
    tag = 'OK ' if cond else 'FALLO'
    print(f"  [{tag}] {msg}")
    if not cond:
        fallas.append(msg)


def armar_entorno(tmp):
    downloads = os.path.join(tmp, 'downloads')
    carpeta_base = os.path.join(tmp, 'base')
    procesados = os.path.join(tmp, 'procesados')
    os.makedirs(downloads)
    os.makedirs(carpeta_base)
    shutil.copy2(MUESTRA_BASE, os.path.join(carpeta_base, 'BASE - DISPONIBILIDAD 27.xlsx'))
    csv = os.path.join(downloads, 'reporte_turnos_smg_prueba.csv')
    with open(csv, 'w', encoding='utf-8', newline='') as f:
        f.write(ENCABEZADO + '\n' + '\n'.join(FILAS_CSV) + '\n')
    return downloads, carpeta_base, procesados, csv


def correr(downloads, carpeta_base, procesados, **kw):
    kw.setdefault('hoy', datetime.strptime(HOY_PRUEBA, '%Y-%m-%d').date())
    return pdisp.procesar(carpeta_base=carpeta_base, downloads=downloads,
                          procesados_dir=procesados, **kw)


def prueba_pegado_normal():
    print("\n=== PRUEBA 1: pegado normal ===")
    with tempfile.TemporaryDirectory() as tmp:
        downloads, carpeta_base, procesados, csv = armar_entorno(tmp)
        ok = correr(downloads, carpeta_base, procesados)
        check(ok, "el pipeline termina OK")

        destino = os.path.join(carpeta_base, 'BASE - DISPONIBILIDAD 27.xlsx')
        wb = load_workbook(destino)
        ws = wb.active

        # la muestra tenia 5 filas de datos (filas 2-6); las nuevas van de 7 a 11
        check(ws.max_row == 11, f"quedan 10 filas de datos (max_row={ws.max_row})")
        check(ws.cell(row=7, column=1).value == 234014963, "fila 7 col A: id_turno pegado")
        check(ws.cell(row=7, column=5).value is None, "paciente ',' quedo vacio")
        check(ws.cell(row=10, column=5).value is None, "paciente '-' quedo vacio")
        check(ws.cell(row=7, column=9).value is None, "brand quedo vacia")
        check(ws.cell(row=9, column=10).value is None, "brand_paciente quedo vacia")
        check(ws.cell(row=7, column=14).value == 'Disponible', "estado_turno = Disponible")
        check(ws.cell(row=7, column=15).value == 'Programada', "tipo_consulta = Programada")
        check(isinstance(ws.cell(row=7, column=16).value, datetime), "fecha_turno es fecha real")
        check(ws.cell(row=7, column=16).number_format == pdisp.FMT_FECHA, "formato de fecha_turno")
        v_hora = ws.cell(row=7, column=17).value
        check(isinstance(v_hora, dt_time) and v_hora == dt_time(8, 30), f"hora_turno real sin .000000 ({v_hora})")
        check(ws.cell(row=7, column=18).value == 'Virtual/Presencial', "modalidad vacia -> Virtual/Presencial")
        check(ws.cell(row=10, column=18).value == 'Virtual', "modalidad ya cargada se respeta")
        check(ws.cell(row=9, column=7).value == '+1124576832', "telefono_paciente se conserva")
        check(ws.cell(row=9, column=4).value == 17488124, "id_invitacion como numero")
        fd = ws.cell(row=7, column=25).value
        check(isinstance(fd, datetime) and fd.date().isoformat() == HOY_PRUEBA, "Fecha de descarga = hoy")

        tabla = list(ws.tables.values())[0]
        check(tabla.name == 'Tabla1', f"la tabla sigue siendo Tabla1 ({tabla.name})")
        check(str(tabla.ref) == 'A1:Y11', f"ref de tabla extendida (ref={tabla.ref})")
        wb.close()

        check(not os.path.exists(csv), "el CSV procesado se movio de Downloads")
        check(os.path.exists(os.path.join(procesados, 'reporte_turnos_smg_prueba.csv')),
              "el CSV quedo en procesados/")


def prueba_rollover():
    print("\n=== PRUEBA 2: rollover (limite chico) ===")
    with tempfile.TemporaryDirectory() as tmp:
        downloads, carpeta_base, procesados, csv = armar_entorno(tmp)
        # 5 filas existentes + 5 nuevas > limite 8 -> tiene que crear el 28
        ok = correr(downloads, carpeta_base, procesados, limite_filas=8)
        check(ok, "el pipeline termina OK")

        nuevo = os.path.join(carpeta_base, 'BASE - DISPONIBILIDAD 28.xlsx')
        check(os.path.exists(nuevo), "se creo BASE - DISPONIBILIDAD 28.xlsx")

        wb = load_workbook(nuevo)
        ws = wb.active
        check(ws.max_row == 6, f"el 28 tiene solo las 5 filas nuevas (max_row={ws.max_row})")
        check(ws.cell(row=1, column=1).value == 'id_turno', "encabezados conservados")
        check(ws.cell(row=1, column=25).value == 'Fecha de descarga', "columna Y conservada")
        check(ws.cell(row=2, column=1).value == 234014963, "datos nuevos arrancan en fila 2")
        tabla = list(ws.tables.values())[0]
        check(tabla.name == 'Tabla1', f"tabla del 28 se llama Tabla1 ({tabla.name})")
        check(str(tabla.ref) == 'A1:Y6', f"ref de tabla del 28 (ref={tabla.ref})")
        wb.close()

        # el 27 no tiene que haber cambiado
        wb = load_workbook(os.path.join(carpeta_base, 'BASE - DISPONIBILIDAD 27.xlsx'))
        check(wb.active.max_row == 6, "el 27 quedo intacto")
        wb.close()


def prueba_validacion_fecha():
    print("\n=== PRUEBA 3: validacion de fecha ===")
    with tempfile.TemporaryDirectory() as tmp:
        downloads, carpeta_base, procesados, csv = armar_entorno(tmp)
        # simulo que hoy es otro dia -> el reporte (12/07) queda "viejo"
        hoy_falso = datetime.strptime('2026-07-14', '%Y-%m-%d').date()
        ok = correr(downloads, carpeta_base, procesados, hoy=hoy_falso)
        check(not ok, "con fecha vieja el pipeline aborta")
        check(os.path.exists(csv), "el CSV NO se movio (no se proceso)")

        ok = correr(downloads, carpeta_base, procesados, hoy=hoy_falso, chequear_fecha=False)
        check(ok, "con chequear_fecha=False (--sin-validar-fecha) procesa igual")


if __name__ == '__main__':
    prueba_pegado_normal()
    prueba_rollover()
    prueba_validacion_fecha()
    print("\n" + "=" * 50)
    if fallas:
        print(f"❌ {len(fallas)} chequeos fallaron:")
        for f in fallas:
            print(f"   - {f}")
        sys.exit(1)
    print("✅ TODAS LAS PRUEBAS PASARON")
    sys.exit(0)
