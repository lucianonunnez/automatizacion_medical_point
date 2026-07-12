@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion
set "PYTHONUTF8=1"

set "SCRIPT_DIR=%~dp0"
set "SCRIPT_DIR=%SCRIPT_DIR:~0,-1%"

REM -- Detectar Python (py -3 -> python) --
set "PY_SYS="
py -3 --version >nul 2>&1 && set "PY_SYS=py -3"
if not defined PY_SYS (
    python --version >nul 2>&1 && set "PY_SYS=python"
)
if not defined PY_SYS (
    echo ERROR: No se encontro Python en el sistema.
    echo Instalalo desde https://www.python.org/downloads/
    pause
    exit /b 1
)

REM -- Asegurar uiautomation (para auto-clic del cartel Continuar) --
%PY_SYS% -c "import uiautomation" >nul 2>&1
if errorlevel 1 (
    echo Instalando uiautomation para el auto-clic ^(una sola vez^)...
    %PY_SYS% -m pip install --quiet uiautomation ^
        --trusted-host pypi.org ^
        --trusted-host files.pythonhosted.org ^
        --trusted-host pypi.python.org
    if errorlevel 1 echo AVISO: no se pudo instalar uiautomation. Tendras que clickear Continuar a mano.
)

echo ============================================================
echo  PRUEBA / DIAGNOSTICO Medical Point
echo  (NO procesa nada - dispara el flujo, clickea Continuar y vigila Downloads)
echo  Mira el avance en: progreso.md
echo ============================================================
echo.

%PY_SYS% "%SCRIPT_DIR%\prueba_watch.py"

echo.
echo Termino. Abri progreso.md para ver el detalle y el veredicto.
pause
exit /b 0
