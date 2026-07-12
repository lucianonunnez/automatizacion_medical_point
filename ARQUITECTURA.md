# Arquitectura de referencia — Automatización "Procesador de Débitos"

> **Para qué sirve este documento:** describe la **estructura, los archivos y las decisiones técnicas** de esta automatización.
> No explica la lógica de negocio (cómo se clasifican los débitos), sino el **molde reutilizable**: este patrón ya pasó los filtros de seguridad de la empresa y funciona en máquinas corporativas sin permisos de administrador.
> Subí este archivo cuando pidas una automatización nueva para que se replique lo que ya funciona.

---

## 1. Qué hace (en una línea)

Una herramienta de escritorio que toma un Excel, lo procesa con Python y devuelve otro Excel.
Tiene **dos modos de uso**: una interfaz web local (Streamlit) y un modo drag & drop por consola.

---

## 2. Estructura de archivos

```
ProcesadorDebitos/
├── 1 - Abrir Procesador.bat              ← Lanzador de la interfaz web (doble clic)
├── 2 - Procesar archivo (drag and drop).bat  ← Lanzador modo consola (arrastrar archivo)
├── app.py                                ← Interfaz web (Streamlit) — capa de presentación
├── procesar_debitos.py                   ← Motor de procesamiento — lógica + CLI
├── LEEME.txt                             ← Instrucciones para el usuario final
├── ARQUITECTURA.md                       ← Este documento
└── .venv/                                ← Entorno virtual (se crea solo en la 1ª ejecución)
```

**Regla de oro:** todo vive en **una sola carpeta autocontenida**. Se puede copiar/pegar, mandar por mail o poner en OneDrive y funciona igual. No hay instaladores, no hay `.exe`, no hay nada que escriba fuera de su propia carpeta (salvo un archivo de config de Streamlit, ver §5).

---

## 3. Capas y responsabilidades

La automatización separa **tres capas**, lo que permite reutilizar el motor en distintos contextos:

| Capa | Archivo | Responsabilidad |
|------|---------|-----------------|
| **Lanzadores** | `*.bat` | Detectar Python, preparar entorno, abrir la app. El usuario solo toca esto. |
| **Presentación** | `app.py` | Interfaz web: subir archivo, mostrar progreso, descargar resultado. NO contiene lógica de negocio. |
| **Motor** | `procesar_debitos.py` | Toda la lógica. Es **importable** (lo usa `app.py`) y **ejecutable por consola** (lo usa el `.bat` de drag & drop). |

### Patrón clave: el motor sirve para los dos modos

`procesar_debitos.py` expone:
- Una función pública `procesar_archivo(input_path, output_path, mes_etiqueta, progress_callback)` que devuelve un diccionario con resultados y estadísticas.
- Un bloque `if __name__ == "__main__": _cli()` con `argparse`, para correrlo desde la terminal.

Así el **mismo código** alimenta la web y la línea de comandos. La web le pasa un `progress_callback` que actualiza la barra de progreso; la CLI le pasa uno que imprime en pantalla. La lógica nunca se duplica.

```python
# app.py importa el motor directamente
from procesar_debitos import procesar_archivo, detectar_mes, VERSION
res = procesar_archivo(input_path, output_path=None, mes_etiqueta=mes, progress_callback=cb)
```

---

## 4. Cómo funcionan los lanzadores `.bat`

Los `.bat` son el corazón de por qué esto "simplemente funciona" en cualquier PC corporativa. Hacen, en orden:

1. **`chcp 65001`** → fuerza UTF-8 para que los acentos no se rompan en la consola.
2. **Detectar Python** sin asumir nada:
   - Primero prueba `py -3` (Python Launcher de Windows).
   - Si no, prueba `python` (del PATH).
   - Si no hay ninguno, muestra un mensaje claro con el link de descarga y termina. **No intenta instalar Python** (eso requeriría admin).
3. **Verificar dependencias en el Python del sistema** (`import streamlit, pandas, ...`). Si ya están, las usa directamente → arranque instantáneo.
4. **Si faltan, crear un `.venv` local** dentro de la carpeta e instalar ahí las dependencias. No toca el Python global del sistema → no rompe otras cosas y no necesita permisos elevados.
5. **Lanzar la app.**

### Detalle crítico para entornos corporativos: el SSL de pip

La instalación usa `--trusted-host` para esquivar la inspección SSL del proxy corporativo, que es la causa #1 de fallos de instalación en empresas:

```bat
"!PY_TO_USE!" -m pip install --quiet streamlit pandas openpyxl numpy ^
    --trusted-host pypi.org ^
    --trusted-host files.pythonhosted.org ^
    --trusted-host pypi.python.org
```

Si igual falla, el `.bat` muestra un mensaje accionable (pedir whitelist a IT o usar otra red) en vez de un stack trace.

---

## 5. Detalle importante de Streamlit (la trampa de la primera ejecución)

La primera vez que Streamlit corre en una PC nueva, **pide un email por consola y se queda esperando**, lo que congela el arranque. Para evitarlo, el lanzador crea el archivo de credenciales con email vacío **antes** de lanzar:

```bat
REM --- Evitar el prompt "Welcome to Streamlit! / Email:" en la primera ejecucion ---
if not exist "%USERPROFILE%\.streamlit" mkdir "%USERPROFILE%\.streamlit"
if not exist "%USERPROFILE%\.streamlit\credentials.toml" (
    > "%USERPROFILE%\.streamlit\credentials.toml" echo [general]
    >> "%USERPROFILE%\.streamlit\credentials.toml" echo email = ""
)
```

Además se lanza con `--browser.gatherUsageStats=false` para **apagar la telemetría** (importante en entornos corporativos por privacidad).

---

## 6. Manejo de datos (por qué es "seguro")

- Los archivos que sube el usuario en la web se guardan en un **directorio temporal** (`tempfile.TemporaryDirectory()`) que se borra solo al terminar. No quedan datos sensibles dando vueltas.
- Todo corre en **`localhost:8501`** — la app nunca sale a internet con los datos. Es 100% local.
- El resultado se ofrece como **descarga** (botón) o, opcionalmente, se guarda en la misma carpeta.
- No hay base de datos, ni telemetría, ni llamadas a servidores externos.

---

## 7. Stack tecnológico

| Componente | Uso |
|------------|-----|
| **Python 3.10+** | Lenguaje base. Detectado desde PATH, nunca instalado por el script. |
| **Streamlit** | Interfaz web local. Cero HTML/JS a mano. |
| **pandas + numpy** | Manipulación de datos tabulares. |
| **openpyxl** | Lectura/escritura de Excel, incluyendo fórmulas, tablas y formato. |
| **argparse** | Modo línea de comandos del motor. |
| **.bat (CMD)** | Lanzadores. Sin PowerShell para evitar bloqueos por política de ejecución. |

---

## 8. Checklist para replicar este patrón en una automatización nueva

Cuando pidas una automatización nueva, este es el molde que ya pasó seguridad:

- [ ] **Una sola carpeta autocontenida**, copiable y portable.
- [ ] **Sin `.exe`** ni instaladores → solo `.bat` + `.py` (los antivirus corporativos no los bloquean).
- [ ] **Lanzador `.bat`** que: detecta Python (`py -3` → `python`), usa el del sistema si ya tiene las deps, si no crea `.venv` local.
- [ ] **`--trusted-host`** en los `pip install` para el proxy SSL corporativo.
- [ ] **Mensajes de error accionables** en el `.bat` (no stack traces) cuando falta Python o falla la instalación.
- [ ] **Motor de lógica separado** y reutilizable: función pública importable + bloque CLI con `argparse`.
- [ ] **Datos siempre locales**: temporales que se autodestruyen, nada a internet, telemetría apagada.
- [ ] **`chcp 65001`** si la consola muestra texto en español (acentos).
- [ ] **Si usás Streamlit**: crear `credentials.toml` antes de lanzar + `--browser.gatherUsageStats=false`.
- [ ] **`LEEME.txt`** simple para el usuario final (requisitos, cómo usar, qué hacer si falla).

---

## 9. Cosas que NO se hicieron a propósito (y por qué)

- **No se compiló a `.exe`** (PyInstaller, etc.): los empaquetados suelen ser marcados por el antivirus corporativo y son difíciles de actualizar. El `.bat` + `.venv` es más transparente y editable.
- **No se usó un servidor central**: todo es local, así no hay que pedir infraestructura ni abrir puertos.
- **No se instaló nada globalmente**: el `.venv` aislado evita conflictos y permisos de admin.
- **No se usó PowerShell**: muchas empresas restringen la ejecución de scripts `.ps1` por política; `.bat` no tiene esa fricción.
