@echo off
chcp 65001 >nul
REM ============================================================
REM Orquestador Medical Point - Version final
REM
REM 0. Limpia turnos*.csv viejos de Downloads (los mueve a backup)
REM 1. Dispara PAD via acceso directo .url del Escritorio
REM 2. Espera hasta 10 min a que aparezcan 20 CSVs nuevos
REM    (aborta temprano si PAD no arranco en los primeros 90s)
REM 3. Ejecuta compilar2.py
REM 4. Ejecuta concatenar_invitaciones.py (si hay invitaciones; sino salta)
REM ============================================================

setlocal enabledelayedexpansion

REM Forzar UTF-8 en Python para que los emojis del log (   ) no rompan
set "PYTHONUTF8=1"

REM -- RUTAS --
set "SCRIPT_DIR=%~dp0"
set "SCRIPT_DIR=%SCRIPT_DIR:~0,-1%"
set "LOG=%SCRIPT_DIR%\log.txt"
set "ESTADO=%SCRIPT_DIR%\estado.txt"
set "DOWNLOADS=%USERPROFILE%\Downloads"
set "BACKUP_DIR=%SCRIPT_DIR%\backup_downloads"
set "VENV_DIR=%SCRIPT_DIR%\.venv"

REM -- ACCESO DIRECTO A PAD (.url en el Escritorio) --
set "PAD_URL=C:\Users\%USERNAME%\OneDrive - Swiss Medical S.A\Escritorio\Descarga_medical point - Power Automate.url"

REM -- PARAMETROS DE ESPERA Y REINTENTOS --
set "CSVS_ESPERADOS=20"
set "TIMEOUT_SEGUNDOS=600"
set "INTERVALO_CHEQUEO=20"
set "GRACIA_SEGUNDOS=90"
set "ESTANCADO_SEGUNDOS=120"
set "MAX_INTENTOS=3"
REM MATAR_PAD=1 cierra Power Automate Desktop (taskkill) entre reintentos.
REM Dejalo en 0 al principio; si los reintentos no levantan el flujo, ponelo en 1.
set "MATAR_PAD=0"

REM -- INICIO --
echo. > "%LOG%"
echo [%date% %time%] === INICIO MEDICAL POINT === >> "%LOG%"
echo [%date% %time%] Carpeta: %SCRIPT_DIR% >> "%LOG%"
echo [%date% %time%] Downloads: %DOWNLOADS% >> "%LOG%"
echo RUNNING > "%ESTADO%"
echo === INICIO MEDICAL POINT ===
echo Carpeta: %SCRIPT_DIR%
echo.

REM ============================================================
REM PASO -1: DETECTAR PYTHON (py -3  ->  python)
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

REM --trusted-host esquiva la inspeccion SSL del proxy corporativo (causa #1 de fallos)
%PYTHON_CMD% -m pip install --quiet pandas openpyxl numpy tqdm ^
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

REM -- VERIFICAR QUE EXISTE EL .URL --
if not exist "%PAD_URL%" (
    echo [%date% %time%] ERROR: No se encontro el acceso directo PAD en "%PAD_URL%" >> "%LOG%"
    echo ERROR_PAD_URL_NOT_FOUND > "%ESTADO%"
    echo ERROR: No se encontro el acceso directo de PAD.
    echo Buscado en: %PAD_URL%
    pause
    exit /b 1
)
echo [%date% %time%] Acceso directo PAD OK >> "%LOG%"

REM ============================================================
REM PASO 0+1+2: LOOP DE INTENTOS
REM   Por cada intento: limpiar Downloads -> disparar PAD -> esperar.
REM   Detecta 3 fallas: no arranco / colgado a mitad / timeout.
REM   Si falla, limpia lo parcial y reintenta (hasta MAX_INTENTOS).
REM ============================================================
set "INTENTO=0"

:intento_loop
set /a INTENTO+=1
echo.
echo ============================================================
echo [1/3] INTENTO !INTENTO! de %MAX_INTENTOS%
echo ============================================================
echo [%date% %time%] === INTENTO !INTENTO!/%MAX_INTENTOS% === >> "%LOG%"

REM -- (solo en reintentos) cerrar PAD para que arranque limpio --
if !INTENTO! GTR 1 if "%MATAR_PAD%"=="1" (
    echo   Cerrando Power Automate Desktop para reiniciar limpio...
    echo [%date% %time%] Reintento: taskkill PAD >> "%LOG%"
    taskkill /F /IM PAD.Console.Host.exe >nul 2>&1
    taskkill /F /IM PAD.Designer.exe >nul 2>&1
    timeout /t 3 /nobreak >nul
)

REM -- Limpiar turnos + invitaciones (viejos o parciales) a backup --
set "FECHA_BACKUP=%date:~6,4%-%date:~3,2%-%date:~0,2%_%time:~0,2%-%time:~3,2%-%time:~6,2%"
set "FECHA_BACKUP=!FECHA_BACKUP: =0!"
set "BACKUP_HOY=%BACKUP_DIR%\!FECHA_BACKUP!_int!INTENTO!"

echo [0/3] Limpiando turnos*.csv e invitaciones_*.csv de Downloads...
echo [%date% %time%] [0/3] Limpiando Downloads ^(intento !INTENTO!^) >> "%LOG%"

set "CSVS_MOVIDOS=0"
for %%F in ("%DOWNLOADS%\turnos*.csv" "%DOWNLOADS%\invitaciones_*.csv") do (
    if not exist "!BACKUP_HOY!" mkdir "!BACKUP_HOY!" >nul 2>&1
    move "%%F" "!BACKUP_HOY!\" >nul 2>&1
    if not errorlevel 1 set /a CSVS_MOVIDOS+=1
)
if !CSVS_MOVIDOS! GTR 0 (
    echo   !CSVS_MOVIDOS! CSVs movidos a backup
    echo [%date% %time%] !CSVS_MOVIDOS! CSVs movidos a !BACKUP_HOY! >> "%LOG%"
) else (
    echo   Downloads ya estaba limpio
    echo [%date% %time%] Downloads ya estaba limpio >> "%LOG%"
)

REM -- Disparar PAD --
echo [1/3] Disparando flujo PAD via acceso directo...
echo [%date% %time%] [1/3] Disparando PAD: %PAD_URL% >> "%LOG%"
start "" "%PAD_URL%"
echo PAD disparado. Esperando hasta %TIMEOUT_SEGUNDOS%s a que aparezcan %CSVS_ESPERADOS% CSVs...
echo.

REM -- Esperar con deteccion de estancamiento --
set "TIEMPO_TRANSCURRIDO=0"
set "CSVS_PREV=-1"
set "ESTANCADO=0"

:loop_espera
set "CSVS_ACTUALES=0"
for %%F in ("%DOWNLOADS%\turnos*.csv") do set /a CSVS_ACTUALES+=1

echo   [intento !INTENTO! t=!TIEMPO_TRANSCURRIDO!s] CSVs: !CSVS_ACTUALES! de %CSVS_ESPERADOS% ^(estancado !ESTANCADO!s^)

REM Exito: llegamos al objetivo
if !CSVS_ACTUALES! GEQ %CSVS_ESPERADOS% (
    echo [%date% %time%] PAD termino: !CSVS_ACTUALES! CSVs en intento !INTENTO! >> "%LOG%"
    echo PAD termino: !CSVS_ACTUALES! CSVs detectados.
    goto pad_ok
)

REM Actualizar contador de estancamiento
if !CSVS_ACTUALES! EQU !CSVS_PREV! (
    set /a ESTANCADO+=%INTERVALO_CHEQUEO%
) else (
    set "ESTANCADO=0"
    set "CSVS_PREV=!CSVS_ACTUALES!"
)

REM Falla A: colgado a mitad (bajo algo pero la cuenta no avanza)
if !CSVS_ACTUALES! GTR 0 if !ESTANCADO! GEQ %ESTANCADO_SEGUNDOS% (
    echo   Flujo ESTANCADO en !CSVS_ACTUALES! CSVs por !ESTANCADO!s.
    echo [%date% %time%] Intento !INTENTO!: estancado en !CSVS_ACTUALES! CSVs >> "%LOG%"
    goto intento_fallido
)

REM Falla B: no arranco (0 CSVs tras la gracia)
if !CSVS_ACTUALES! EQU 0 if !TIEMPO_TRANSCURRIDO! GEQ %GRACIA_SEGUNDOS% (
    echo   PAD no arranco ^(0 CSVs en !TIEMPO_TRANSCURRIDO!s^).
    echo [%date% %time%] Intento !INTENTO!: no arranco ^(0 CSVs^) >> "%LOG%"
    goto intento_fallido
)

REM Falla C: timeout del intento
if !TIEMPO_TRANSCURRIDO! GEQ %TIMEOUT_SEGUNDOS% (
    echo   Timeout del intento ^(!CSVS_ACTUALES!/%CSVS_ESPERADOS% CSVs^).
    echo [%date% %time%] Intento !INTENTO!: timeout %TIMEOUT_SEGUNDOS%s, !CSVS_ACTUALES! CSVs >> "%LOG%"
    goto intento_fallido
)

timeout /t %INTERVALO_CHEQUEO% /nobreak >nul
set /a TIEMPO_TRANSCURRIDO+=%INTERVALO_CHEQUEO%
goto loop_espera

:intento_fallido
if !INTENTO! GEQ %MAX_INTENTOS% (
    echo.
    echo [%date% %time%] ERROR: PAD fallo tras %MAX_INTENTOS% intentos >> "%LOG%"
    echo ERROR_PAD_REINTENTOS > "%ESTADO%"
    echo ERROR: PAD no completo tras %MAX_INTENTOS% intentos.
    echo Revisa Power Automate Desktop. Si los reintentos ni arrancan, proba con MATAR_PAD=1.
    pause
    exit /b 1
)
echo   Reintentando ^(limpiando lo parcial y volviendo a disparar^)...
echo.
goto intento_loop

:pad_ok
echo.
echo [1/3] PAD OK
echo [%date% %time%] [1/3] PAD OK >> "%LOG%"

REM Pausa extra para que termine de escribir el ultimo CSV
timeout /t 5 /nobreak >nul

REM ============================================================
REM PASO 3: COMPILAR2.PY (turnos)
REM ============================================================
echo.
echo [2/3] Ejecutando compilar2.py
echo [%date% %time%] [2/3] Ejecutando compilar2.py >> "%LOG%"
%PYTHON_CMD% "%SCRIPT_DIR%\compilar2.py" >> "%LOG%" 2>&1
if errorlevel 1 (
    echo [%date% %time%] ERROR: compilar2.py codigo %errorlevel% >> "%LOG%"
    echo ERROR_COMPILAR > "%ESTADO%"
    echo ERROR: compilar2.py fallo. Ver log.txt
    pause
    exit /b 1
)
echo [%date% %time%] [2/3] compilar2.py OK >> "%LOG%"
echo [2/3] compilar2.py OK

REM ============================================================
REM PASO 4: CONCATENAR INVITACIONES (TOLERANTE)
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
