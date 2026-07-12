"""
Auto-clic del boton "Continuar" del cartel "Ejecutar flujo" de Power Automate.

Usa UI Automation (paquete `uiautomation`) para encontrar el boton por su NOMBRE
y activarlo con el patron Invoke (sin mover el mouse ni depender de coordenadas).

Se puede usar de dos formas:
  - Importado:  from clic_continuar import clickear ; clickear(timeout=90, logfn=...)
  - Standalone: python clic_continuar.py   (busca y clickea, sale 0 si lo logro)
"""

import sys
import time

# UTF-8 en salida
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding='utf-8')
    except (AttributeError, ValueError):
        pass

try:
    import uiautomation as auto
    DISPONIBLE = True
except ImportError:
    DISPONIBLE = False

# Nombres posibles del boton (es/en)
TEXTOS_BOTON = ("Continuar", "Continue")


def clickear(timeout=90, intervalo=2, logfn=print):
    """Busca el boton 'Continuar' hasta `timeout` segundos y lo activa.
    Devuelve True si lo clickeo, False si no apareció / no esta disponible."""
    if not DISPONIBLE:
        logfn("uiautomation NO esta instalado: no puedo auto-clickear el cartel.")
        logfn("  Instalalo con: pip install uiautomation")
        return False

    logfn(f"Buscando el boton 'Continuar' del cartel (hasta {timeout}s)...")
    fin = time.time() + timeout
    while time.time() < fin:
        for texto in TEXTOS_BOTON:
            try:
                btn = auto.ButtonControl(Name=texto)
                if btn.Exists(maxSearchSeconds=1, searchIntervalSeconds=0.3):
                    # Invoke es preferible (no mueve el mouse); si no, Click normal.
                    try:
                        btn.GetInvokePattern().Invoke()
                    except Exception:
                        btn.Click(simulateMove=False)
                    logfn(f"CLIC realizado en el boton '{texto}'. El flujo deberia arrancar.")
                    return True
            except Exception as e:
                logfn(f"  (aviso buscando '{texto}': {e})")
        time.sleep(intervalo)

    logfn("No encontre el boton 'Continuar' en el tiempo dado.")
    logfn("  Posibles causas: el cartel no apareció, el navegador no expone accesibilidad,")
    logfn("  o el boton se llama distinto. Si lo ves en pantalla, clickealo a mano por ahora.")
    return False


if __name__ == "__main__":
    ok = clickear()
    sys.exit(0 if ok else 1)
