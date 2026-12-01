"""Dónde están los archivos del programa y dónde se guardan los datos.

Funciona igual desde el código fuente (python app.py) que desde el programa instalado
(el .exe que arma PyInstaller):

  * recursos (plantilla, pantallas, estilos): junto al código, o dentro del .exe instalado.
  * datos (historial, meses calculados, registro de errores):
      - desde el código fuente: la carpeta datos\\ del proyecto, como siempre;
      - instalado: Documentos\\Contabilidad ICG\\ del usuario. Cada quien tiene el suyo y
        no se pierde al actualizar o desinstalar el programa.
"""
from __future__ import annotations

import os
import sys

NOMBRE_APP = "Contabilidad ICG"


def congelado() -> bool:
    """True cuando corre como programa instalado (.exe de PyInstaller)."""
    return bool(getattr(sys, "frozen", False))


def carpeta_codigo() -> str:
    """Carpeta del proyecto (la que tiene app.py) cuando se corre desde el código fuente."""
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def carpeta_recursos() -> str:
    """Donde están templates\\, static\\ y plantilla\\."""
    if congelado():
        return getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
    return carpeta_codigo()


def _documentos() -> str:
    """La carpeta Documentos real del usuario (aunque OneDrive la haya movido)."""
    if os.name == "nt":
        try:
            from win32com.shell import shell, shellcon
            return shell.SHGetKnownFolderPath(shellcon.FOLDERID_Documents)
        except Exception:
            pass
    return os.path.join(os.path.expanduser("~"), "Documents")


def carpeta_datos_por_omision() -> str:
    if congelado():
        return os.path.join(_documentos(), NOMBRE_APP)
    return os.path.join(carpeta_codigo(), "datos")


def archivo_configuracion() -> str:
    """El .env: junto al código en desarrollo; en la carpeta de datos si está instalado."""
    if congelado():
        return os.path.join(carpeta_datos_por_omision(), "configuracion.env")
    return os.path.join(carpeta_codigo(), ".env")
