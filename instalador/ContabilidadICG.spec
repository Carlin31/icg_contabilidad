# PyInstaller: arma la carpeta del programa (dist\Contabilidad ICG\) con su .exe.
# No se corre directo: usa instalador\construir.bat
import os

from PyInstaller.utils.hooks import copy_metadata

RAIZ = os.path.abspath(os.path.join(SPECPATH, ".."))

datos = [
    (os.path.join(RAIZ, "templates"), "templates"),
    (os.path.join(RAIZ, "static"), "static"),
    (os.path.join(RAIZ, "plantilla"), "plantilla"),
]
datos += copy_metadata("pywebview")
# cifras de referencia para el diagnóstico (archivo local, no está en el repositorio)
_ref = os.path.join(RAIZ, "scripts", "referencia_octubre.json")
if os.path.exists(_ref):
    datos.append((_ref, "scripts"))

a = Analysis(
    [os.path.join(RAIZ, "escritorio.py")],
    pathex=[RAIZ],
    datas=datos,
    hiddenimports=[
        "app",
        "scripts.probar_octubre",
        "waitress",
        "sqlalchemy.dialects.sqlite",
        "sqlalchemy.dialects.mssql.pyodbc",
        "pyodbc",
        "win32timezone",
        "win32com.shell.shell",
        "webview.platforms.edgechromium",
        "webview.platforms.winforms",
        "clr",
    ],
    excludes=["tkinter", "matplotlib", "numpy", "pandas", "PIL", "IPython", "pytest"],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="Contabilidad ICG",
    icon=os.path.join(SPECPATH, "icono.ico"),
    console=False,          # sin ventana de consola
    upx=False,              # UPX hace que los antivirus desconfíen
    version=os.path.join(SPECPATH, "version.txt"),
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name="Contabilidad ICG",
)
