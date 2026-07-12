# RETOMAR — Estado del trabajo (Medical Point)

> Documento para retomar después de reiniciar. Resume qué hicimos, dónde
> quedamos y qué falta. (No usar `progreso.md` para esto: lo sobrescribe
> el diagnóstico viejo cada vez que corre.)

_Última actualización: 2026-07-12_

---

## Qué es esta automatización (contexto actual)

Actualización diaria (lun–vie antes de las 11:00) del Monitor Medical Point.
Dos flujos de datos:

1. **Turnos disponibles** → ahora salen del Google Sheet **"Reporte Turnos SMG"**
   (link en `descargar_turnos.py`; el sheet es de solo lectura para nosotros y
   **jamás se modifica**, solo se descarga). Se limpia y se pega al final del
   último `BASE - DISPONIBILIDAD N.xlsx`, con rollover automático al N+1.
2. **Turnos tomados (invitaciones)** → se bajan a mano de MicroStrategy
   (3 archivos `invitaciones_*.csv`, ventana de 3 meses). Se compilan y se
   superponen en `BASE - MEDICAL POINT 2026.xlsx` (match por `id_shared_vc`
   en col. A) + se actualiza la base presmed.

⚰️ **El flujo viejo PAD → MicroStrategy para turnos está MUERTO** (el Google
Sheet lo reemplaza). El bloqueo del cartel "Ejecutar flujo / Continuar" ya no
importa. `compilar2.py`, `prueba_watch.py`, `clic_continuar.py` y `prueba.bat`
quedan como legado del flujo viejo.

## Estrategia acordada: dos caminos en paralelo

- **Camino 1 (Python, funcionando):** `run.bat` → `descargar_turnos.py` →
  `procesar_disponibilidad.py` → `concatenar_invitaciones.py` (si hay CSVs).
- **Camino 2 (Power Automate Desktop, pendiente):** replicar lo mismo con PAD
  porque desde el Escritorio/Explorador se llega al SharePoint. Los Office
  Scripts corregidos para ese camino están en `office_scripts/`.

## Lo que quedó hecho (2026-07-12)

- **`descargar_turnos.py`** (nuevo): baja el sheet como CSV a Downloads vía URL
  de export (GET, solo lectura). El sheet es accesible sin login (verificado).
  Reintentos con backoff, detección de "me devolvieron HTML/login", fallback
  manual documentado.
- **`procesar_disponibilidad.py`** (nuevo, reemplaza a `compilar2.py`):
  - Limpieza portada del Office Script 1 **con correcciones**: paciente vacío
    viene como `","` (no solo `"-"`); `fecha_turno`/`hora_turno` llegan como
    TEXTO y se convierten a fecha/hora reales de Excel (crítico para Power BI);
    valida la estructura (24 columnas en orden) antes de tocar nada.
  - Validación del Script 2: primera `fecha_turno` = hoy, si no aborta
    (`--sin-validar-fecha` para forzar).
  - Pegado **posicional** (A→A … X→X + `Fecha de descarga` en Y) debajo de la
    última fila con datos reales (escanea col. A de abajo hacia arriba).
  - Rollover: crea `BASE - DISPONIBILIDAD N+1` copiando el archivo (conserva
    formato, encabezados y el nombre `Tabla1`) y ajusta el ref de la tabla.
- **`run.bat` reescrito (v2)**: sin PAD. Descarga → procesa → invitaciones si
  hay. ASCII + CRLF (⚠️ recordar SIEMPRE al editarlo).
- **`pruebas/probar_disponibilidad.py`**: prueba end-to-end en carpeta temporal
  (no toca bases reales): pegado normal, rollover y validación de fecha.
  ✅ Todas pasan. La muestra está en `muestras/ejemplo_base_disponibilidad.xlsx`.
- **`office_scripts/`**: Script 1 y 2 corregidos (guard de tabla duplicada,
  hoja por índice, placeholders `","`, conversión texto→fecha/hora real,
  validación tolerante a formato ISO).
- **`LEEME.txt`** creado. Basura `python)` eliminada.

## Estructura de datos (referencia rápida)

- **Sheet "Reporte Turnos SMG"**: 24 columnas (A `id_turno` … X `domicilio`).
  `fecha_turno` viene `2026-07-12` (texto), `hora_turno` `08:30:00.000000`,
  brand `239`, paciente vacío = `","`.
- **BASE - DISPONIBILIDAD**: 25 columnas = las 24 del sheet en el mismo orden
  (encabezados renombrados: `telefono`, `email`, `estado`, `Columna1`,
  `consultorio_ubicacion_*`) + `Fecha de descarga` (Y). Tabla: **`Tabla1`**.
  Datos históricos: fecha/hora como tipos reales, formatos `mm-dd-yy` y `h:mm:ss`.

## ✅ RESUELTO (2026-07-12, segunda tanda): regla de `codigo_prestador`

Verificado contra los datos reales (CSV de julio + presmed completo):

- `codigo_prestador` y `profesional` vienen **100% vacíos** de MicroStrategy;
  el nombre útil es `profesional_turno`.
- **Regla implementada (la del instructivo): presmed manda.** BUSCARV por
  nombre contra presmed (insensible a mayúsculas, como Excel) y solo si es
  N/D se deriva de `id_lugar` sin el primer dígito y se agrega a presmed
  (nombre en MEDICAL POINT y PRESMED + nro).
- Derivar SIEMPRE de `id_lugar` (lo que hacía el script antes) difiere de
  presmed en ~2% de los profesionales — hay `id_lugar` sin dígito de prefijo
  (ej. Diaz Esteban: presmed `285084`, recortarlo daría `85084`). Eliminado.
- Los códigos ya cargados **no se pisan** (solo se completan vacíos).
- Con el CSV real: 17.565/17.566 filas resuelven por presmed; la única
  excepción es "Curti, Paola R." (está en presmed SIN nro → se deriva y se
  avisa; corregir presmed a mano).

**Bugs reales encontrados y corregidos en `concatenar_invitaciones.py`:**
1. El orden alfabético de `sorted()` ponía `"x (2).csv"` ANTES que `"x.csv"`
   → el compilado arrancaba por el mes equivocado y la superposición en la
   BASE quedaba corrida. Ahora se ordena por fecha de descarga (mtime) y hay
   una validación nueva (PASO 2b) que ABORTA si la primera fila del compilado
   no es la más vieja.
2. `fecha_link` viene en ISO (`2026-07-01 00:00:01`) y el parseo con
   `dayfirst=True` la malinterpretaba (leía 7 de enero). Ahora ISO primero.

Pruebas: `pruebas/probar_invitaciones.py` (flujo completo + orden equivocado).

## 🔜 PRÓXIMOS PASOS

1. **Probar `run.bat` end-to-end en la máquina real** (con los BASE cerrados).
   Primera corrida: verificar que la descarga automática pasa el proxy de la
   empresa; si no, queda el fallback manual (bajar CSV a Downloads).
2. **Confirmar columnas a borrar en invitaciones:** hoy se borra solo
   `valor_identificacion_secundario_paciente`; Luciano mencionó "algunas
   columnas" — confirmar si hay más.
3. **Arreglar presmed a mano:** "Curti, Paola R." está sin NRO. PRESTADOR.
4. **Camino 2 (PAD):** replicar descarga + limpieza + pegado con Power Automate
   Desktop. Piezas que ya sirven: los Office Scripts corregidos, y el patrón
   "copiar archivo plantilla" para el rollover.
5. **Seguridad:** el PDF instructivo del repo tiene usuario y contraseña reales
   del portal en texto plano (y quedó en el historial de git). Rotar esa
   contraseña y/o sacar el PDF.

## Archivos del proyecto

| Archivo | Qué es |
|---|---|
| `run.bat` | Orquestador v2 (sin PAD). |
| `descargar_turnos.py` | Baja el sheet de turnos (solo lectura). |
| `procesar_disponibilidad.py` | Limpia + valida + pega en DISPONIBILIDAD (con rollover). |
| `concatenar_invitaciones.py` | Motor de invitaciones (pendiente regla prestador). |
| `office_scripts/*.ts` | Scripts de Excel corregidos (camino PAD). |
| `pruebas/probar_disponibilidad.py` | Prueba end-to-end (no toca bases reales). |
| `muestras/` | Fragmento de BASE - DISPONIBILIDAD para pruebas. |
| `compilar2.py`, `prueba_watch.py`, `clic_continuar.py`, `prueba.bat` | LEGADO del flujo PAD/MicroStrategy muerto. |
| `RETOMAR.md` | Este documento. |
