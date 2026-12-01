"""Contabilidad ICG como programa de escritorio: ventana propia, sin navegador ni consola.

Es el punto de entrada de "Contabilidad ICG.exe" (ver instalador\\). Desde el código fuente
también se puede probar con:  .venv\\Scripts\\python.exe escritorio.py

Qué hace:
  1. Si el programa ya está abierto, trae su ventana al frente y no abre otro.
  2. Levanta el servidor interno en un puerto libre de esta PC (127.0.0.1, no se expone a la red).
  3. Abre la ventana con el motor de Edge (WebView2) que ya trae Windows.
  4. Al cerrar la ventana, apaga todo.

Errores: se guardan en Documentos\\Contabilidad ICG\\registro.log.

Diagnóstico para soporte:  "Contabilidad ICG.exe" --diagnostico ["carpeta con los archivos de octubre"]
  Escribe diagnostico.txt en la carpeta de datos (y corre la prueba de octubre si se da la carpeta).
"""
from __future__ import annotations

import ctypes
import io
import logging
import logging.handlers
import os
import sys
import threading

from iva import __version__, rutas

TITULO = "Contabilidad ICG · Cálculo de IVA"
MUTEX = "Local\\ContabilidadICG-IVA"

_MB_ERROR, _MB_AVISO = 0x10, 0x30


def _mensaje(texto, icono=_MB_ERROR):
    ctypes.windll.user32.MessageBoxW(0, texto, rutas.NOMBRE_APP, icono)


def _carpeta_datos():
    d = rutas.carpeta_datos_por_omision()
    os.makedirs(d, exist_ok=True)
    return d


def _configurar_registro():
    ruta = os.path.join(_carpeta_datos(), "registro.log")
    manejador = logging.handlers.RotatingFileHandler(ruta, maxBytes=2_000_000, backupCount=3, encoding="utf-8")
    manejador.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(name)s: %(message)s"))
    raiz = logging.getLogger()
    raiz.addHandler(manejador)
    raiz.setLevel(logging.INFO)
    # Sin consola, stdout/stderr no existen (None): todo lo que se imprima va al registro.
    if sys.stdout is None or sys.stderr is None or rutas.congelado():
        flujo = open(ruta, "a", encoding="utf-8", buffering=1)
        sys.stdout = sys.stdout or flujo
        sys.stderr = flujo
    return ruta


def _ya_abierto() -> bool:
    """True si ya hay otra ventana del programa; en ese caso la trae al frente."""
    import win32api
    import win32event
    import winerror
    global _mutex
    _mutex = win32event.CreateMutex(None, False, MUTEX)  # se mantiene vivo mientras corre
    if win32api.GetLastError() != winerror.ERROR_ALREADY_EXISTS:
        return False
    try:
        import win32con
        import win32gui
        hwnd = win32gui.FindWindow(None, TITULO)
        if hwnd:
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
            win32gui.SetForegroundWindow(hwnd)
    except Exception:
        pass
    return True


def _diagnostico(args):
    """Escribe un reporte para soporte y lo abre en el Bloc de notas."""
    salida = os.path.join(_carpeta_datos(), "diagnostico.txt")
    buf = io.StringIO()
    p = lambda *a: print(*a, file=buf)  # noqa: E731
    p(f"{rutas.NOMBRE_APP} {__version__}")
    p(f"Python {sys.version.split()[0]} · instalado: {rutas.congelado()}")
    p(f"Recursos: {rutas.carpeta_recursos()}")
    p(f"Datos: {rutas.carpeta_datos_por_omision()}")
    try:
        import app as programa
        from iva import motor
        p(f"Plantilla: {programa.PLANTILLA} · existe: {os.path.exists(programa.PLANTILLA)}")
        p(f"Base de datos: {programa.BD_URL}")
        p(f"Motor de cálculo: {motor.motor_disponible()}")
    except Exception as e:
        p(f"ERROR al iniciar: {e!r}")
    try:
        from importlib.metadata import version
        try:
            p(f"pywebview {version('pywebview')}")
        except Exception:
            pass
        from webview.platforms.winforms import _is_chromium
        p(f"WebView2 (Edge) disponible: {_is_chromium()}")
    except Exception as e:
        p(f"WebView2: no se pudo revisar ({e!r})")
    if args:
        p("\n--- Prueba de octubre 2026 ---")
        from scripts import probar_octubre
        argv, stdout = sys.argv, sys.stdout
        sys.argv, sys.stdout = ["probar_octubre", args[0], "--motor", "excel"], buf
        try:
            codigo = probar_octubre.main()
        except Exception as e:
            codigo = 1
            p(f"ERROR: {e!r}")
        finally:
            sys.argv, sys.stdout = argv, stdout
        p(f"Código de salida: {codigo}")
    with open(salida, "w", encoding="utf-8") as f:
        f.write(buf.getvalue())
    if not os.environ.get("ICG_SIN_ABRIR"):
        os.startfile(salida)  # noqa: S606
    return 0


def main():
    registro = _configurar_registro()
    log = logging.getLogger("escritorio")

    if "--diagnostico" in sys.argv:
        i = sys.argv.index("--diagnostico")
        return _diagnostico(sys.argv[i + 1:])

    if _ya_abierto():
        return 0

    log.info("Iniciando %s %s", rutas.NOMBRE_APP, __version__)
    try:
        import app as programa
        from iva import motor
        from waitress import create_server
        import webview
    except Exception:
        log.exception("No se pudo iniciar")
        _mensaje("El programa no pudo iniciar. Avisa a sistemas y envía este archivo:\n\n" + registro)
        return 1

    if motor.motor_disponible() != "excel":
        _mensaje("No se encontró Microsoft Excel en esta computadora.\n\n"
                 "Puedes consultar el historial, pero para calcular el IVA se necesita Excel instalado.",
                 _MB_AVISO)

    # puerto 0 = Windows elige uno libre; solo escucha en esta misma PC
    servidor = create_server(programa.app, host="127.0.0.1", port=0, threads=4)
    url = f"http://127.0.0.1:{servidor.effective_port}/"
    threading.Thread(target=servidor.run, name="servidor", daemon=True).start()
    log.info("Servidor interno en %s · datos en %s", url, programa.CARPETA_DATOS)

    webview.settings["ALLOW_DOWNLOADS"] = True        # "Descargar PT IVA" abre "Guardar como"
    webview.settings["OPEN_DEVTOOLS_IN_DEBUG"] = False
    webview.create_window(TITULO, url, width=1280, height=880, min_size=(960, 640),
                          text_select=True, zoomable=True)
    try:
        webview.start(gui="edgechromium", private_mode=True,
                      icon=os.path.join(rutas.carpeta_recursos(), "static", "favicon.ico"))
    except Exception:
        log.exception("No se pudo abrir la ventana")
        _mensaje("No se pudo abrir la ventana del programa. Puede faltar el componente "
                 "Microsoft Edge WebView2 Runtime (se descarga gratis de microsoft.com).\n\n"
                 "Detalle en: " + registro)
        return 1
    finally:
        log.info("Ventana cerrada; apagando")
        try:
            servidor.close()
        except Exception:
            pass
    return 0


if __name__ == "__main__":
    codigo = main()
    logging.shutdown()
    os._exit(codigo or 0)   # cierra también los hilos del servidor
