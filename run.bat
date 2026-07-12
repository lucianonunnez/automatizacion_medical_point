@echo off
chcp 65001 >nul
REM ============================================================
REM Orquestador Medical Point - v2 (sin Power Automate / PAD)
REM
REM 1. Descarga el Reporte Turnos SMG (Google Sheet) a Downloads
REM    (solo lectura; si falla se puede bajar a mano y reintentar)
REM 2. Ejecuta procesar_disponibilidad.py (limpia + valida + pega
REM    en BASE - DISPONIBILIDAD N, con rollover automatico)
REM 3. Si hay invitaciones_*.csv en Downloads, ejecuta
REM    concatenar_invitaciones.py; si no hay, saltea el paso.
REM
REM IMPORTANTE: editar siempre este archivo como ASCII + CRLF.
REM ============================================================

setlocal enabledelayedexpansion

REM Forzar UTF-8 en Python para que los emojis del log no rompan
set "PYTHONUTF8=1"

REM -- RUTAS --
set "SCRIPT_DIR=%~dp0"
set "SCRIPT_DIR=%SCRIPT_DIR:~0,-1%"
set "LOG=%SCRIPT_DIR%\log.txt"
set "ESTADO=%SCRIPT_DIR%\estado.txt"
set "DOWNLOADS=%USERPROFILE%\Downloads"
set "VENV_DIR=%SCRIPT_DIR%\.venv"

REM -- INICIO --
echo. > "%LOG%"
echo [%date% %time%] === INICIO MEDICAL POINT v2 === >> "%LOG%"
echo [%date% %time%] Carpeta: %SCRIPT_DIR% >> "%LOG%"
echo RUNNING > "%ESTADO%"
echo === INICIO MEDICAL POINT v2 ===
echo Carpeta: %SCRIPT_DIR%
echo.

REM ============================================================
REM PASO 0: DETECTAR PYTHON (py -3  ->  python)
REM ============================================================
set "PY_SYS="
py -3 --version >nul 2>&1 && set "PY_SYS=py -3"
if not defined PY_SYS (
    python --version >nul 2>&1 && set "PY_SYS=python"
)

if not defined PY_SYS (
    echo [%date% %time%] ERROR: Python no encontrado ^(py -3 / python^) >> "%LOG%"
    echo ERROR_PYTHON_NOT_FOUND > "%ESTADO%"
    echo ERROR: No se encontro Python en el sistema.
    echo Instalalo desde: https://www.python.org/downloads/
    echo ^(marca "Add python.exe to PATH" durante la instalacion^)
    pause
    exit /b 1
)
echo [%date% %time%] Python detectado: %PY_SYS% >> "%LOG%"

REM -- Verificar dependencias en el Python del sistema --
%PY_SYS% -c "import pandas, openpyxl" >nul 2>&1
if not errorlevel 1 (
    set "PYTHON_CMD=%PY_SYS%"
    echo [%date% %time%] Dependencias OK en Python del sistema >> "%LOG%"
    goto python_listo
)

REM -- Faltan deps: usar/crear .venv local e instalar ahi --
echo   Faltan dependencias. Preparando entorno local ^(.venv^)...
echo [%date% %time%] Dependencias faltantes, preparando .venv >> "%LOG%"

if not exist "%VENV_DIR%\Scripts\python.exe" (
    %PY_SYS% -m venv "%VENV_DIR%" >> "%LOG%" 2>&1
    if errorlevel 1 (
        echo [%date% %time%] ERROR: No se pudo crear .venv >> "%LOG%"
        echo ERROR_VENV > "%ESTADO%"
        echo ERROR: No se pudo crear el entorno virtual.
        pause
        exit /b 1
    )
)

set "PYTHON_CMD="%VENV_DIR%\Scripts\python.exe""

REM --trusted-host esquiva la inspeccion SSL del proxy corporativo
%PYTHON_CMD% -m pip install --quiet pandas openpyxl ^
    --trusted-host pypi.org ^
    --trusted-host files.pythonhosted.org ^
    --trusted-host pypi.python.org >> "%LOG%" 2>&1
if errorlevel 1 (
    echo [%date% %time%] ERROR: pip install fallo >> "%LOG%"
    echo ERROR_PIP > "%ESTADO%"
    echo ERROR: No se pudieron instalar las dependencias.
    echo Pedile a IT que habilite pypi.org en el proxy, o proba desde otra red.
    pause
    exit /b 1
)
echo [%date% %time%] Dependencias instaladas en .venv >> "%LOG%"

:python_listo
echo [%date% %time%] Python a usar: %PYTHON_CMD% >> "%LOG%"

REM ============================================================
REM PASO 1: DESCARGAR EL REPORTE DE TURNOS (Google Sheet)
REM ============================================================
echo.
echo [1/3] Descargando Reporte Turnos SMG...
echo [%date% %time%] [1/3] Descargando reporte >> "%LOG%"
%PYTHON_CMD% "%SCRIPT_DIR%\descargar_turnos.py" >> "%LOG%" 2>&1
if errorlevel 1 (
    echo [%date% %time%] AVISO: la descarga fallo; se intenta procesar igual >> "%LOG%"
    echo   AVISO: la descarga automatica fallo.
    echo   Si lo bajaste a mano a Downloads, el siguiente paso lo levanta igual.
) else (
    echo [1/3] Descarga OK
)

REM ============================================================
REM PASO 2: PROCESAR DISPONIBILIDAD
REM ============================================================
echo.
echo [2/3] Ejecutando procesar_disponibilidad.py
echo [%date% %time%] [2/3] Ejecutando procesar_disponibilidad.py >> "%LOG%"
%PYTHON_CMD% "%SCRIPT_DIR%\procesar_disponibilidad.py" >> "%LOG%" 2>&1
if errorlevel 1 (
    echo [%date% %time%] ERROR: procesar_disponibilidad.py codigo %errorlevel% >> "%LOG%"
    echo ERROR_DISPONIBILIDAD > "%ESTADO%"
    echo ERROR: procesar_disponibilidad.py fallo. Ver log.txt
    pause
    exit /b 1
)
echo [%date% %time%] [2/3] procesar_disponibilidad.py OK >> "%LOG%"
echo [2/3] procesar_disponibilidad.py OK

REM ============================================================
REM PASO 3: CONCATENAR INVITACIONES (TOLERANTE)
REM ============================================================
echo.
set "INVITACIONES_COUNT=0"
for %%F in ("%DOWNLOADS%\invitaciones_*.csv") do set /a INVITACIONES_COUNT+=1

if %INVITACIONES_COUNT% EQU 0 (
    echo [3/3] No hay invitaciones_*.csv en Downloads - paso salteado
    echo [%date% %time%] [3/3] SKIP: no hay invitaciones >> "%LOG%"
    echo OK_SIN_INVITACIONES > "%ESTADO%"
    goto fin_ok
)

echo [3/3] Encontradas %INVITACIONES_COUNT% invitaciones, ejecutando concatenar...
echo [%date% %time%] [3/3] Ejecutando concatenar_invitaciones.py (%INVITACIONES_COUNT% archivos) >> "%LOG%"
%PYTHON_CMD% "%SCRIPT_DIR%\concatenar_invitaciones.py" >> "%LOG%" 2>&1
if errorlevel 1 (
    echo [%date% %time%] ERROR: concatenar_invitaciones.py codigo %errorlevel% >> "%LOG%"
    echo ERROR_CONCATENAR > "%ESTADO%"
    echo ERROR: concatenar_invitaciones.py fallo. Ver log.txt
    pause
    exit /b 1
)
echo [%date% %time%] [3/3] concatenar_invitaciones.py OK >> "%LOG%"
echo [3/3] concatenar_invitaciones.py OK
echo OK > "%ESTADO%"

:fin_ok
echo.
echo [%date% %time%] === TODO OK === >> "%LOG%"
echo === TODO OK ===
echo.
pause
exit /b 0
