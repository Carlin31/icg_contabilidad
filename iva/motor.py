"""Llena la plantilla validada con los bloques del mes, recalcula y lee los resultados.

Dos motores:
  * "excel"       (el normal en la PC de contabilidad): abre la plantilla con Microsoft Excel
                  en segundo plano, pega los valores, recalcula y guarda. Es exactamente lo que
                  se hacía a mano, así que el resultado es idéntico al de la plantilla validada.
  * "libreoffice" (respaldo / pruebas sin Excel): llena con openpyxl y recalcula con LibreOffice.
                  LibreOffice anterior a 24.8 no conoce la función LET, así que las
                  verificaciones 15 y 16 (ventas cobradas de Crystal) pueden salir con error.
"""
from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
import threading
import time
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal

HOJAS_ENTRADA = ["BC", "DESC", "PT COMPRAS", "DIOT SAT", "AUX", "VC ICG1", "VC ICG2"]

PARAMETROS = {  # nombre -> celda de la hoja Parámetros
    "mes": "B4",
    "anio": "B5",
    "ajuste_l57": "B12",
    "acreditado": "B13",
    "remanente_inicio": "B15",
}

RESULTADOS = {  # nombre -> (hoja, celda)
    "periodo": ("Parámetros", "B7"),
    "ventas_16": ("IVA10", "F10"),
    "ventas_0": ("IVA10", "F22"),
    "iva_causado": ("IVA10", "H10"),
    "iva_trasladado": ("IVA10", "H122"),
    "iva_acreditable": ("IVA10", "N10"),
    "saldo_mes": ("IVA10", "O118"),          # + a cargo / - a favor, antes de acreditar
    "saldo_final": ("IVA10", "O131"),        # después de acreditar saldo a favor
    "remanente_cierre": ("IVA10", "O135"),
    "sugerencia_acreditar": ("Parámetros", "B14"),
    "estado_general": ("Verificaciones", "F25"),
}

_candado = threading.Lock()   # Excel no se debe usar desde dos cálculos a la vez


@dataclass
class ResultadoCalculo:
    valores: dict = field(default_factory=dict)
    verificaciones: list = field(default_factory=list)  # dicts: numero, descripcion, a, b, diferencia, estado
    archivo: str = ""
    motor: str = ""
    segundos: float = 0.0

    @property
    def todo_ok(self):
        return self.valores.get("estado_general") == "TODO OK"


def _a_numero(v):
    if isinstance(v, Decimal):
        return float(v)
    return v


# =========================================================== motor Excel (COM)

_ERRORES_COM = {-2146826281: "#DIV/0!", -2146826246: "#N/A", -2146826259: "#NAME?",
                -2146826288: "#NULL!", -2146826252: "#NUM!", -2146826265: "#REF!",
                -2146826273: "#VALUE!"}


def _valor_para_excel(v):
    import pywintypes
    if v is None:
        return None
    if isinstance(v, str):
        # el apóstrofo evita que Excel convierta '04' en 4 o '01/10/2026' en fecha,
        # igual que cuando se pega como valores
        if v == "":
            return None
        return "'" + v
    if isinstance(v, datetime):
        return pywintypes.Time(v)
    if isinstance(v, date):
        return pywintypes.Time(datetime(v.year, v.month, v.day))
    if isinstance(v, Decimal):
        return float(v)
    if hasattr(v, "total_seconds"):  # timedelta (hora sin fecha)
        return v.total_seconds() / 86400
    return v


def _rango(celda, filas, columnas):
    """'B1', 3, 2 -> 'B1:C3'"""
    from openpyxl.utils.cell import coordinate_from_string, column_index_from_string, get_column_letter
    col_txt, fila0 = coordinate_from_string(celda)
    col_fin = get_column_letter(column_index_from_string(col_txt) + columnas - 1)
    return f"{celda}:{col_fin}{fila0 + filas - 1}"


def _valor_de_excel(v):
    if isinstance(v, int) and v in _ERRORES_COM:
        return _ERRORES_COM[v]
    if isinstance(v, Decimal):   # celdas con formato moneda llegan como Currency -> Decimal
        return float(v)
    if hasattr(v, "year") and hasattr(v, "Format"):  # pywintypes.datetime
        return datetime(v.year, v.month, v.day)
    return v


def _calcular_excel(plantilla, salida, bloques, parametros) -> ResultadoCalculo:
    import pythoncom
    import win32com.client

    shutil.copyfile(plantilla, salida)
    pythoncom.CoInitialize()
    xl = None
    wb = None
    try:
        xl = win32com.client.DispatchEx("Excel.Application")  # instancia propia, no toca la del usuario
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.ScreenUpdating = False
        xl.EnableEvents = False
        wb = xl.Workbooks.Open(os.path.abspath(salida), UpdateLinks=0, ReadOnly=False)
        xl.Calculation = -4135  # manual mientras se pega

        for hoja in HOJAS_ENTRADA:
            wb.Worksheets(hoja).Cells.ClearContents()

        for b in bloques:
            hoja, celda = b.destino
            filas = b.datos
            if not filas:
                continue
            ancho = max(len(f) for f in filas)
            matriz = tuple(tuple(_valor_para_excel(f[j]) if j < len(f) else None for j in range(ancho)) for f in filas)
            ws = wb.Worksheets(hoja)
            # Dirección explícita (p. ej. B1:G2819). No usar Range(...).Resize(f, c): con
            # pywin32 dinámico eso se interpreta como Range.Item(f, c) y pega en UNA sola celda.
            ws.Range(_rango(celda, len(matriz), ancho)).Value = matriz

        hp = wb.Worksheets("Parámetros")
        for nombre, celda in PARAMETROS.items():
            if nombre in parametros and parametros[nombre] is not None:
                hp.Range(celda).Value = _a_numero(parametros[nombre])

        xl.Calculation = -4105  # automático
        xl.CalculateFull()

        res = ResultadoCalculo(archivo=salida, motor="excel")
        for nombre, (hoja, celda) in RESULTADOS.items():
            res.valores[nombre] = _valor_de_excel(wb.Worksheets(hoja).Range(celda).Value)
        wv = wb.Worksheets("Verificaciones")
        res.verificaciones = _leer_verificaciones(lambda c: _valor_de_excel(wv.Range(c).Value))
        wb.Save()
        return res
    finally:
        if wb is not None:
            wb.Close(SaveChanges=False)
        if xl is not None:
            xl.Quit()
        pythoncom.CoUninitialize()


# ============================================== motor openpyxl + LibreOffice

def _llenar_openpyxl(plantilla, salida, bloques, parametros):
    import openpyxl
    from openpyxl.utils.cell import coordinate_from_string, column_index_from_string

    wb = openpyxl.load_workbook(plantilla)
    for hoja in HOJAS_ENTRADA:
        ws = wb[hoja]
        for fila in ws.iter_rows():
            for c in fila:
                if c.value is not None:
                    c.value = None
    for b in bloques:
        hoja, celda = b.destino
        ws = wb[hoja]
        col_txt, fila0 = coordinate_from_string(celda)
        col0 = column_index_from_string(col_txt)
        for i, f in enumerate(b.datos):
            for j, v in enumerate(f):
                if v is None or v == "":
                    continue
                c = ws.cell(row=fila0 + i, column=col0 + j)
                c.value = _a_numero(v)
                if isinstance(v, str) and v.startswith("="):
                    c.data_type = "s"  # texto, no fórmula
    hp = wb["Parámetros"]
    for nombre, celda in PARAMETROS.items():
        if nombre in parametros and parametros[nombre] is not None:
            hp[celda] = _a_numero(parametros[nombre])
    wb.calculation.fullCalcOnLoad = True  # Excel recalcula al abrir
    wb.save(salida)


def _soffice():
    for c in ("soffice", r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if shutil.which(c) or os.path.exists(c):
            return shutil.which(c) or c
    raise RuntimeError("No se encontró LibreOffice ni Microsoft Excel para recalcular la plantilla.")


_SCRIPT_UNO = r'''
import sys, uno, time
from com.sun.star.beans import PropertyValue
def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p
entrada, salida, puerto = sys.argv[1], sys.argv[2], sys.argv[3]
local = uno.getComponentContext()
res = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
for _ in range(60):
    try:
        ctx = res.resolve("uno:socket,host=127.0.0.1,port=%s;urp;StarOffice.ComponentContext" % puerto); break
    except Exception:
        time.sleep(0.5)
desk = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
doc = desk.loadComponentFromURL(uno.systemPathToFileUrl(entrada), "_blank", 0, (pv("Hidden", True),))
doc.calculateAll()
doc.storeToURL(uno.systemPathToFileUrl(salida), (pv("FilterName", "Calc MS Excel 2007 XML"),))
doc.close(True)
try:
    desk.terminate()
except Exception:
    pass
'''


def _recalcular_libreoffice(entrada) -> str:
    """Devuelve la ruta de una copia recalculada por LibreOffice (solo para leer valores)."""
    tmp = tempfile.mkdtemp(prefix="iva_lo_")
    salida = os.path.join(tmp, "recalculado.xlsx")
    script = os.path.join(tmp, "recalc.py")
    with open(script, "w", encoding="utf-8") as f:
        f.write(_SCRIPT_UNO)
    puerto = str(20000 + os.getpid() % 10000)
    perfil = "file://" + os.path.join(tmp, "perfil").replace("\\", "/")
    proc = subprocess.Popen([_soffice(), "--headless", "--invisible", "--nologo", "--norestore",
                             f"-env:UserInstallation={perfil}",
                             f"--accept=socket,host=127.0.0.1,port={puerto};urp;"],
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        py = os.environ.get("LIBREOFFICE_PYTHON", "python3")
        subprocess.run([py, script, os.path.abspath(entrada), salida, puerto], check=True, timeout=300)
    finally:
        try:
            proc.wait(timeout=20)
        except subprocess.TimeoutExpired:
            proc.kill()
    return salida


def _calcular_libreoffice(plantilla, salida, bloques, parametros) -> ResultadoCalculo:
    import openpyxl
    _llenar_openpyxl(plantilla, salida, bloques, parametros)
    recalculado = _recalcular_libreoffice(salida)
    wb = openpyxl.load_workbook(recalculado, data_only=True)
    res = ResultadoCalculo(archivo=salida, motor="libreoffice")
    for nombre, (hoja, celda) in RESULTADOS.items():
        res.valores[nombre] = wb[hoja][celda].value
    wv = wb["Verificaciones"]
    res.verificaciones = _leer_verificaciones(lambda c: wv[c].value)
    shutil.rmtree(os.path.dirname(recalculado), ignore_errors=True)
    return res


# ================================================================= comunes

def _leer_verificaciones(leer) -> list:
    """Lee la tabla de la hoja Verificaciones (renglones con número en la columna A)."""
    out = []
    for r in range(5, 60):
        a = leer(f"A{r}")
        if isinstance(a, str) and a.strip().upper() == "ESTADO GENERAL":
            break
        if a is None or a == "":
            continue
        out.append({
            "numero": a if not isinstance(a, float) else int(a),
            "descripcion": leer(f"B{r}"),
            "valor_a": leer(f"C{r}"),
            "valor_b": leer(f"D{r}"),
            "diferencia": leer(f"E{r}"),
            "estado": leer(f"F{r}"),
        })
    return out


def motor_disponible() -> str:
    """'excel' si se puede usar Microsoft Excel en este equipo; si no, 'libreoffice'."""
    elegido = os.environ.get("MOTOR_CALCULO", "auto").lower()
    if elegido in ("excel", "libreoffice"):
        return elegido
    if os.name == "nt":
        try:
            import win32com.client  # noqa: F401
            import winreg
            winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Excel.Application").Close()
            return "excel"
        except Exception:
            pass
    return "libreoffice"


def calcular(plantilla, salida, bloques, parametros, motor=None) -> ResultadoCalculo:
    motor = motor or motor_disponible()
    inicio = time.time()
    with _candado:
        if motor == "excel":
            res = _calcular_excel(plantilla, salida, bloques, parametros)
        else:
            res = _calcular_libreoffice(plantilla, salida, bloques, parametros)
    res.segundos = round(time.time() - inicio, 1)
    return res
