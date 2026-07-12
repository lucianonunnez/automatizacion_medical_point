"""
PRUEBA / DIAGNOSTICO - Medical Point
=====================================
NO procesa ni toca ninguna BASE. Solo:
  1. Dispara el flujo PAD (acceso directo .url).
  2. Vigila la carpeta Downloads durante unos minutos.
  3. Anota en progreso.md, con timestamp, TODO lo que aparece o cambia
     (archivos nuevos, parciales .crdownload, cambios de tamano).
  4. Al final da un veredicto: que descargo el flujo y hasta donde llego.

Objetivo: entender por que "abre MicroStrategy pero no descarga nada".
"""

import os
import sys
import time
import glob
from datetime import datetime

# UTF-8 en salida para que no rompa el log
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding='utf-8')
    except (AttributeError, ValueError):
        pass

# ============================================================
# CONFIGURACION (ajustable)
# ============================================================
USUARIO = os.environ.get('USERNAME', 'lununez')
DOWNLOADS = rf'C:\Users\{USUARIO}\Downloads'
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PAD_URL = rf'C:\Users\{USUARIO}\OneDrive - Swiss Medical S.A\Escritorio\Descarga_medical point - Power Automate.url'
PROGRESO = os.path.join(SCRIPT_DIR, 'progreso.md')

DURACION_MIN = 6        # cuantos minutos vigilar
INTERVALO = 10          # cada cuantos segundos chequear
CSVS_ESPERADOS = 20     # objetivo de turnos*.csv
DISPARAR_PAD = True     # True = el script abre el .url; False = lo abris vos a mano

# Extensiones que indican una descarga a medio bajar
PARCIALES = ('.crdownload', '.tmp', '.partial', '.part', '.opdownload')


def listar(carpeta):
    """Devuelve {nombre: tamano} de los archivos de la carpeta."""
    info = {}
    try:
        for nombre in os.listdir(carpeta):
            ruta = os.path.join(carpeta, nombre)
            if os.path.isfile(ruta):
                try:
                    info[nombre] = os.path.getsize(ruta)
                except OSError:
                    info[nombre] = -1
    except FileNotFoundError:
        pass
    return info


def contar_turnos():
    return len(glob.glob(os.path.join(DOWNLOADS, 'turnos*.csv')))


def main():
    f = open(PROGRESO, 'w', encoding='utf-8')

    def w(linea):
        """Escribe una linea de timeline en progreso.md y en consola."""
        ts = datetime.now().strftime('%H:%M:%S')
        f.write(f'- `{ts}`  {linea}\n')
        f.flush()
        print(f'[{ts}] {linea}')

    inicio = datetime.now()
    f.write('# Prueba Medical Point - diagnostico de descarga\n\n')
    f.write(f'**Inicio:** {inicio.strftime("%Y-%m-%d %H:%M:%S")}\n\n')
    f.write(f'**Carpeta vigilada:** `{DOWNLOADS}`\n\n')
    f.write(f'**PAD .url:** `{PAD_URL}`\n\n')
    f.write(f'**Parametros:** vigilar {DURACION_MIN} min, chequear cada {INTERVALO}s, objetivo {CSVS_ESPERADOS} turnos*.csv\n\n')
    f.write('## Linea de tiempo\n\n')
    f.flush()

    # ---- Chequeos previos ----
    if not os.path.isdir(DOWNLOADS):
        w(f'ERROR: la carpeta Downloads NO existe: {DOWNLOADS}')
        f.close()
        return
    w(f'Carpeta Downloads OK: {DOWNLOADS}')

    if not os.path.exists(PAD_URL):
        w(f'AVISO: no encontre el acceso directo .url en {PAD_URL}')
        w('  -> Si lo disparas vos a mano, no importa. Si esperabas que lo abra el script, revisa la ruta.')
    else:
        w('Acceso directo .url OK')

    # ---- Baseline ----
    base = listar(DOWNLOADS)
    csv_base = [n for n in base if n.lower().endswith('.csv')]
    turnos_base = contar_turnos()
    w(f'Baseline: {len(base)} archivos en Downloads ({len(csv_base)} son .csv). turnos*.csv ya presentes: {turnos_base}')
    if turnos_base > 0:
        w(f'  AVISO: ya habia {turnos_base} turnos*.csv antes de disparar (deberian limpiarse antes).')

    # ---- Disparar PAD ----
    if DISPARAR_PAD and os.path.exists(PAD_URL):
        try:
            os.startfile(PAD_URL)
            w('PAD DISPARADO (os.startfile del .url). Esperando el cartel "Ejecutar flujo"...')
        except Exception as e:
            w(f'ERROR al disparar PAD: {e}')

        # Auto-clic del cartel "Ejecutar flujo / Continuar"
        try:
            import clic_continuar
            clic_continuar.clickear(timeout=90, logfn=w)
        except Exception as e:
            w(f'auto-clic no disponible: {e}')
    else:
        w('NO disparo PAD (DISPARAR_PAD=False o falta .url). Disparalo vos ahora.')

    # ---- Loop de vigilancia ----
    prev = dict(base)
    fin = time.time() + DURACION_MIN * 60
    visto_nuevo = {}          # nombre -> ultimo tamano visto (archivos que NO estaban en baseline)
    completo = False
    ciclo = 0

    while time.time() < fin:
        time.sleep(INTERVALO)
        ciclo += 1
        actual = listar(DOWNLOADS)

        nuevos = [n for n in actual if n not in base]
        crecidos = [n for n in actual if n in base and actual[n] != base.get(n)]

        # Reportar nuevos
        for n in sorted(nuevos):
            tam = actual[n]
            parcial = n.lower().endswith(PARCIALES)
            etiqueta = ' [PARCIAL - bajando]' if parcial else ''
            if n not in visto_nuevo:
                w(f'NUEVO archivo: `{n}` ({tam:,} bytes){etiqueta}')
            elif visto_nuevo[n] != tam:
                w(f'  crece `{n}`: {visto_nuevo[n]:,} -> {tam:,} bytes{etiqueta}')
            visto_nuevo[n] = tam

        # Reportar archivos preexistentes que cambiaron de tamano
        for n in sorted(crecidos):
            w(f'CAMBIA (preexistente) `{n}`: {base[n]:,} -> {actual[n]:,} bytes')

        turnos = contar_turnos()
        total_csv = len([n for n in actual if n.lower().endswith('.csv')])
        w(f't={ciclo*INTERVALO}s | turnos*.csv: {turnos}/{CSVS_ESPERADOS} | total .csv: {total_csv} | nuevos detectados: {len(visto_nuevo)}')

        if turnos >= CSVS_ESPERADOS:
            w(f'OBJETIVO ALCANZADO: {turnos} turnos*.csv.')
            completo = True
            break

        prev = actual

    # ---- Resumen / veredicto ----
    f.write('\n## Resumen final\n\n')
    f.flush()

    actual = listar(DOWNLOADS)
    nuevos_finales = sorted(n for n in actual if n not in base)
    turnos_fin = contar_turnos()
    parciales = [n for n in nuevos_finales if n.lower().endswith(PARCIALES)]
    nuevos_csv = [n for n in nuevos_finales if n.lower().endswith('.csv')]
    nuevos_otros = [n for n in nuevos_finales if not n.lower().endswith('.csv') and not n.lower().endswith(PARCIALES)]

    def linea(texto):
        f.write(texto + '\n')
        print(texto)

    linea(f'- Duracion observada: {int((datetime.now()-inicio).total_seconds())}s')
    linea(f'- turnos*.csv al final: **{turnos_fin}** / {CSVS_ESPERADOS}')
    linea(f'- Archivos NUEVOS aparecidos: **{len(nuevos_finales)}**')
    if nuevos_finales:
        for n in nuevos_finales:
            linea(f'    - `{n}` ({actual.get(n, 0):,} bytes)')

    linea('')
    linea('### Veredicto')
    if completo:
        linea('- ✅ El flujo DESCARGO los 20 turnos*.csv. El problema no es la descarga.')
    elif turnos_fin > 0:
        linea(f'- ⚠️ El flujo descargo PARCIAL: solo {turnos_fin} de {CSVS_ESPERADOS} turnos*.csv (se colgo a mitad).')
    elif nuevos_csv:
        linea('- ⚠️ Aparecieron .csv NUEVOS pero NO se llaman turnos*.csv:')
        for n in nuevos_csv:
            linea(f'    - `{n}`')
        linea('  -> El flujo SI exporta, pero con otro nombre. Hay que ajustar el patron "turnos*.csv".')
    elif parciales:
        linea('- ⚠️ Hubo descargas PARCIALES que no terminaron:')
        for n in parciales:
            linea(f'    - `{n}`')
        linea('  -> El navegador empezo a bajar pero no completo (proxy, permisos o el flujo se corto).')
    elif nuevos_otros:
        linea('- ⚠️ Aparecieron archivos NUEVOS pero ninguno es .csv:')
        for n in nuevos_otros:
            linea(f'    - `{n}`')
        linea('  -> Quizas exporta .xlsx u otro formato, o a otra carpeta.')
    else:
        linea('- ❌ NO aparecio NADA nuevo en Downloads.')
        linea('  -> MicroStrategy se abre pero el flujo NO llega a exportar, o descarga a OTRA carpeta')
        linea('     (revisa la config de descargas del navegador / del flujo PAD).')

    linea('')
    linea(f'_Generado: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}_')
    f.close()
    print(f'\nListo. Abri el archivo: {PROGRESO}')


if __name__ == '__main__':
    try:
        main()
    except KeyboardInterrupt:
        print('\nInterrumpido. Revisa progreso.md igual.')
