"""Reconoce los archivos del mes y extrae lo que se pega en cada hoja de la plantilla.

El usuario sube todos los archivos juntos, en cualquier orden y con cualquier nombre.
Aquí se revisa el contenido de cada hoja para saber qué es (balanza, póliza, DIOT, ...)
y se extrae el bloque de valores tal como se pegaba a mano en la plantilla.

Reglas validadas contra octubre 2026 (cada hoja queda idéntica a la pegada a mano):
  BC          balanza desde el renglón "Cuenta", columnas A:F  -> BC!B1
  DESC        póliza de deducciones desde el renglón "Dr" hasta FIN_PARTIDAS, A:G -> DESC!A3
  PT COMPRAS  hoja "PT COMPRAS mm aa" del papel de trabajo, completa -> PT COMPRAS!A1
  DIOT SAT    DIOT definitiva, columnas A:AE -> DIOT SAT!A1
  AUX         auxiliar 1200-002 desde el renglón "Tipo", columnas A:I -> AUX!A1
  VC ICG1     hoja PTVC (ICG1) desde su primer renglón con datos -> VC ICG1!A1
  VC ICG2     hoja PTVCXAL (ICG2) desde su primer renglón con datos -> VC ICG2!A1
"""
from __future__ import annotations

import os
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime

import openpyxl


def _tolerar_sheetformatpr_no_estandar():
    """Algunos sistemas exportan la balanza con <sheetFormatPr customWidth="6" .../>.
    'customWidth' no es válido ahí; Excel lo ignora, pero openpyxl truena con TypeError.
    Aquí se ignoran los atributos que openpyxl no conoce, igual que Excel."""
    from openpyxl.worksheet.dimensions import SheetFormatProperties as SFP
    if getattr(SFP, "_tolerante", False):
        return
    original = SFP.from_tree.__func__

    def from_tree(cls, node):
        for k in list(node.attrib):
            if k not in cls.__attrs__:
                del node.attrib[k]
        return original(cls, node)

    SFP.from_tree = classmethod(from_tree)
    SFP._tolerante = True


_tolerar_sheetformatpr_no_estandar()

ERRORES_EXCEL = {"#N/A", "#VALUE!", "#REF!", "#DIV/0!", "#NAME?", "#NULL!", "#NUM!", "#SPILL!", "#CALC!"}
MESES = ["ENE", "FEB", "MAR", "ABR", "MAY", "JUN", "JUL", "AGO", "SEP", "OCT", "NOV", "DIC"]
MESES_LARGOS = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
                "septiembre", "octubre", "noviembre", "diciembre"]

# tipo -> (nombre para el usuario, hoja destino, celda destino, de dónde sale normalmente)
TIPOS = {
    "BC": ("Balanza de comprobación", "BC", "B1",
           "Hoja de la balanza (ej. BC 10 26 en BALANZA, IVA ACRE 1026.xlsx)"),
    "DESC": ("Póliza de deducciones por descuentos directos", "DESC", "A3",
             "Ej. DR51 DED X DSCDRFVCRE1 1026.xlsx (la de deducciones, no la de ingresos)"),
    "VC1": ("Ventas cobradas ICG1", "VC ICG1", "A1",
            "Hoja PTVC del reporte de ventas cobradas (ej. 3 PT OCT 26 1-30 VTAS COBRADAS.xlsx)"),
    "VC2": ("Ventas cobradas ICG2 (Xalapa)", "VC ICG2", "A1",
            "Hoja PTVCXAL del mismo reporte de ventas cobradas"),
    "DIOT": ("DIOT definitiva", "DIOT SAT", "A1",
             "DIOT definitiva que manda el contador (archivo .xlsx de la DIOT)"),
    "PTC": ("PT COMPRAS del contador", "PT COMPRAS", "A1",
            "Hoja PT COMPRAS del estado de cuenta de proveedores (ej. _ EDO CTA PROV 10 26.xlsx)"),
    "AUX": ("Auxiliar de IVA acreditable 1200-002", "AUX", "A1",
            "Ej. NUEVO IVA ACREDITABLE 10 26.xlsx (o la hoja IVA ACRE de la balanza)"),
}
ORDEN_TIPOS = ["BC", "DESC", "VC1", "VC2", "DIOT", "PTC", "AUX"]


@dataclass
class Bloque:
    tipo: str
    archivo: str            # nombre del archivo como lo subió el usuario
    hoja: str
    datos: list             # lista de renglones (listas) con valores
    resumen: str = ""
    avisos: list = field(default_factory=list)
    prioridad: int = 0      # entre dos candidatos del mismo tipo gana el mayor
    periodo: tuple | None = None  # (mes, año) que se detectó en el archivo, si se pudo

    @property
    def nombre_tipo(self):
        return TIPOS[self.tipo][0]

    @property
    def destino(self):
        return TIPOS[self.tipo][1], TIPOS[self.tipo][2]

    @property
    def filas(self):
        return len(self.datos)


@dataclass
class Revision:
    """Resultado de revisar un lote de archivos."""
    bloques: dict = field(default_factory=dict)       # tipo -> Bloque elegido
    descartados: list = field(default_factory=list)   # (archivo, hoja, motivo)
    errores: list = field(default_factory=list)       # problemas que impiden calcular
    avisos: list = field(default_factory=list)        # avisos generales
    archivos_sin_uso: list = field(default_factory=list)

    @property
    def faltantes(self):
        return [t for t in ORDEN_TIPOS if t not in self.bloques]

    @property
    def completo(self):
        return not self.faltantes and not self.errores


# ----------------------------------------------------------------- utilidades

def _norm(v) -> str:
    """Texto en minúsculas, sin acentos ni espacios repetidos."""
    if v is None:
        return ""
    s = str(v).strip().lower()
    s = "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s)


def _limpiar(v):
    if isinstance(v, str):
        if v.strip() in ERRORES_EXCEL:
            return None
        return v
    return v


def _leer_hoja(ws, max_col=None) -> list:
    """Lee todos los valores de la hoja (renglones completos, empezando en el renglón 1)."""
    filas = []
    for r in ws.iter_rows(min_row=1, min_col=1, max_col=max_col, values_only=True):
        filas.append([_limpiar(v) for v in r])
    # quita renglones vacíos al final
    while filas and all(v in (None, "") for v in filas[-1]):
        filas.pop()
    # quita columnas vacías a la derecha
    ancho = 0
    for f in filas:
        for j in range(len(f) - 1, -1, -1):
            if f[j] not in (None, ""):
                ancho = max(ancho, j + 1)
                break
    return [list(f[:ancho]) + [None] * (ancho - len(f[:ancho])) for f in filas]


def _primeras(ws, n=10, max_col=45) -> list:
    return [list(r) for r in ws.iter_rows(min_row=1, max_row=n, max_col=max_col, values_only=True)]


def _es_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def periodo_de_texto(texto: str):
    """Busca 'OCT26', 'OCT 26', '10 26' o '1026' en un texto. Devuelve (mes, año) o None."""
    t = (texto or "").upper()
    m = re.search(r"\b(" + "|".join(MESES) + r")\s?-?(\d{2})\b", t)
    if m:
        return MESES.index(m.group(1)) + 1, 2000 + int(m.group(2))
    m = re.search(r"\b(0[1-9]|1[0-2])[ -]?(2\d)\b", t)
    if m:
        return int(m.group(1)), 2000 + int(m.group(2))
    return None


def nombre_periodo(mes, anio):
    return f"{MESES_LARGOS[mes - 1]} {anio}"


# ------------------------------------------------------------ detectores

def _detectar_balanza(ws, archivo, unica_hoja):
    for i, fila in enumerate(_primeras(ws, 10, 8)):
        textos = [_norm(v) for v in fila]
        if "cuenta" in textos and any("total de cargos" in t for t in textos):
            datos = _leer_hoja(ws, max_col=6)[i:]
            # recorta hasta la última cuenta
            while datos and datos[-1][0] in (None, ""):
                datos.pop()
            cuentas = sum(1 for f in datos[1:] if isinstance(f[0], str) and re.match(r"\d{4}-\d{3}-\d{3}", f[0].strip()))
            b = Bloque("BC", archivo, ws.title, datos, f"{cuentas:,} cuentas",
                       prioridad=1, periodo=periodo_de_texto(ws.title) or periodo_de_texto(archivo))
            if cuentas < 50:
                b.avisos.append("La balanza trae muy pocas cuentas; revisa que sea la balanza completa.")
            return b
    return None


def _detectar_auxiliar(ws, archivo, unica_hoja):
    filas = _primeras(ws, 10, 10)
    for i, fila in enumerate(filas):
        textos = [_norm(v) for v in fila]
        if textos and textos[0] == "tipo" and "debe" in textos and "haber" in textos:
            sig = " ".join(_norm(v) for v in (filas[i + 1] if i + 1 < len(filas) else []))
            if "1200-002" not in sig:
                return None
            datos = _leer_hoja(ws, max_col=9)[i:]
            # periodo por las fechas de la columna D (dd/mm/aaaa)
            conteo = {}
            for f in datos[2:]:
                v = f[3] if len(f) > 3 else None
                if isinstance(v, datetime):
                    k = (v.month, v.year)
                else:
                    m = re.match(r"\s*\d{1,2}/(\d{1,2})/(\d{4})", str(v or ""))
                    k = (int(m.group(1)), int(m.group(2))) if m else None
                if k:
                    conteo[k] = conteo.get(k, 0) + 1
            periodo = max(conteo, key=conteo.get) if conteo else None
            debe = sum(f[6] for f in datos[2:] if len(f) > 6 and _es_num(f[6]) and f[1])
            haber = sum(f[7] for f in datos[2:] if len(f) > 7 and _es_num(f[7]) and f[1])
            return Bloque("AUX", archivo, ws.title, datos,
                          f"{len(datos) - 2:,} renglones · IVA neto {debe - haber:,.2f}",
                          prioridad=2 if unica_hoja else 1, periodo=periodo)
    return None


def _detectar_poliza(ws, archivo, unica_hoja):
    filas = _primeras(ws, 10, 8)
    for i, fila in enumerate(filas):
        if _norm(fila[0] if fila else "") == "dr":
            concepto = str(fila[2] or "") if len(fila) > 2 else ""
            nc = _norm(concepto)
            if "deduc" not in nc:
                if "ingres" in nc:
                    return ("descartar", f"Es la póliza de ingresos ({concepto.strip()}); se necesita la de DEDUCCIONES.")
                return None
            todo = _leer_hoja(ws, max_col=7)
            datos = []
            fin = False
            for f in todo[i:]:
                datos.append(f)
                if len(f) > 1 and _norm(f[1]) == "fin_partidas":
                    fin = True
                    break
            b = Bloque("DESC", archivo, ws.title, datos, "", prioridad=1,
                       periodo=periodo_de_texto(concepto) or periodo_de_texto(archivo))
            partidas = datos[1:-1] if fin else datos[1:]
            cargos = sum(f[5] for f in partidas if len(f) > 5 and _es_num(f[5]))
            abonos = sum(f[6] for f in partidas if len(f) > 6 and _es_num(f[6]))
            if not fin:
                # el renglón de cierre lo usa la verificación 7 (póliza cuadrada)
                while datos and all(v in (None, "") for v in datos[-1]):
                    datos.pop()
                datos.append([None, "FIN_PARTIDAS", None, None, None, cargos, abonos])
                b.avisos.append("La póliza no traía el renglón FIN_PARTIDAS; se agregó con la suma de cargos y abonos.")
            n = sum(1 for f in partidas if len(f) > 1 and isinstance(f[1], str) and f[1].strip().startswith("4"))
            b.resumen = f"Póliza {fila[1]}: {n} partidas de descuento · cargos {cargos:,.2f}"
            return b
    return None


def _detectar_ventas(ws, archivo, unica_hoja):
    nombre = ws.title.upper().replace(" ", "")
    if not nombre.startswith("PTVC"):
        return None
    tipo = "VC2" if "XAL" in nombre else "VC1"
    datos = _leer_hoja(ws)
    while datos and all(v in (None, "") for v in datos[0]):
        datos.pop(0)              # se pega desde su primer renglón con datos
    cabeza = datos[:5]
    tiene_16 = any(len(f) > 9 and f[9] == 0.16 for f in cabeza)
    tiene_0 = any(len(f) > 10 and "0%" in str(f[10] or "") for f in cabeza)
    if not (tiene_16 and tiene_0):
        return ("descartar", f"La hoja {ws.title} no tiene los encabezados 0.16 (columna J) y TASA 0% (columna K).")
    productos = [f for f in datos if f and _es_num(f[0])]
    t16 = sum(f[9] for f in productos if len(f) > 9 and _es_num(f[9]))
    t0 = sum(f[10] for f in productos if len(f) > 10 and _es_num(f[10]))
    b = Bloque(tipo, archivo, ws.title, datos,
               f"{len(productos)} líneas · 16% {t16:,.2f} · 0% {t0:,.2f}", prioridad=1)
    if not productos:
        b.avisos.append("No se encontraron renglones de producto (columna A numerada).")
    return b


def _detectar_diot(ws, archivo, unica_hoja, libro_tiene_pt):
    filas = _primeras(ws, 5, 31)
    for fila in filas:
        textos = " | ".join(_norm(v) for v in fila)
        if "rfc del proveedor" in textos and "devoluciones, descuentos y bonificaciones sobre compras" in textos:
            if libro_tiene_pt:
                return ("descartar", "Es la DIOT del papel de trabajo; se usa la DIOT definitiva en su propio archivo.")
            datos = _leer_hoja(ws, max_col=31)
            total = next((f for f in datos if len(f) > 4 and _norm(f[4]) == "total general"), None)
            proveedores = sum(1 for f in datos if len(f) > 4 and isinstance(f[4], str)
                              and re.match(r"^[A-ZÑ&]{3,4}\d{6}[A-Z0-9]{3}$", f[4].strip()))
            b = Bloque("DIOT", archivo, ws.title, datos, f"{proveedores} renglones de proveedor",
                       prioridad=2 if unica_hoja else 1)
            if total is None:
                b.avisos.append('No tiene el renglón "Total general" en la columna E; la plantilla lo necesita.')
            elif len(total) <= 12 or not _es_num(total[12]):
                b.avisos.append("El Total general no tiene valores calculados: abre el archivo en Excel, guárdalo y vuelve a subirlo.")
            else:
                ac = total[28] if len(total) > 28 and _es_num(total[28]) else 0
                ae = total[30] if len(total) > 30 and _es_num(total[30]) else 0
                iva = ac - ae
                b.resumen += f" · IVA neto {iva:,.2f}"
            return b
    return None


def _detectar_pt_compras(ws, archivo, unica_hoja):
    nombre = _norm(ws.title)
    if not (nombre.startswith("pt compras") or nombre == "pt contador") or "auto" in nombre:
        return None
    datos = _leer_hoja(ws)
    total = next((f for f in datos if len(f) > 2 and _norm(f[2]) == "total general"), None)
    if total is None:
        return ("descartar", f'La hoja {ws.title} no tiene el renglón "Total general" en la columna C.')
    per = periodo_de_texto(ws.title)
    b = Bloque("PTC", archivo, ws.title, datos, "", prioridad=2 if per else 1, periodo=per)
    vals = [total[i] if len(total) > i else None for i in (15, 16, 17)]
    if not all(_es_num(v) or v in (None, "") for v in vals) or all(v in (None, "") for v in vals):
        b.avisos.append("El Total general no tiene valores calculados: abre el archivo en Excel, guárdalo y vuelve a subirlo.")
    else:
        b.resumen = f"Compras 16% {vals[0] or 0:,.2f} · 8% {vals[1] or 0:,.2f} · 0% {vals[2] or 0:,.2f}"
    return b


# --------------------------------------------------------------- principal

def revisar_archivos(rutas: dict, mes: int | None = None, anio: int | None = None) -> Revision:
    """rutas: {nombre_original: ruta_en_disco}. Revisa todas las hojas de todos los archivos."""
    rev = Revision()
    candidatos = {}
    for nombre, ruta in rutas.items():
        ext = os.path.splitext(nombre)[1].lower()
        if ext == ".xls":
            rev.errores.append(f"{nombre}: es formato .xls antiguo. Ábrelo en Excel y guárdalo como .xlsx.")
            continue
        if ext not in (".xlsx", ".xlsm"):
            rev.archivos_sin_uso.append((nombre, "No es un archivo de Excel"))
            continue
        try:
            wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
        except Exception as e:  # archivo dañado o abierto con contraseña
            rev.errores.append(f"{nombre}: no se pudo abrir ({e.__class__.__name__}). ¿Está protegido o dañado?")
            continue
        try:
            hojas = wb.worksheets
            unica = len(hojas) == 1
            libro_tiene_pt = any(_norm(h.title).startswith("pt compras") for h in hojas)
            encontrados, descartados = [], []
            hoja_actual = None
            for ws in hojas:
                if ws.sheet_state != "visible" and not unica:
                    continue
                hoja_actual = ws.title
                for det in (_detectar_balanza, _detectar_auxiliar, _detectar_poliza, _detectar_ventas,
                            _detectar_pt_compras):
                    r = det(ws, nombre, unica)
                    if r:
                        break
                else:
                    r = _detectar_diot(ws, nombre, unica, libro_tiene_pt)
                if r is None:
                    continue
                if isinstance(r, tuple):
                    descartados.append((nombre, ws.title, r[1]))
                    continue
                encontrados.append(r)
        except Exception as e:
            # con read_only las hojas se leen hasta recorrerlas: un XML raro truena aquí, no al abrir
            donde = f"la hoja «{hoja_actual}»" if hoja_actual else "el archivo"
            rev.errores.append(f"{nombre}: no se pudo leer {donde} ({e.__class__.__name__}). "
                               "Ábrelo en Excel, guárdalo de nuevo como .xlsx y vuelve a subirlo.")
            continue
        else:
            rev.descartados.extend(descartados)
            for r in encontrados:
                candidatos.setdefault(r.tipo, []).append(r)
            if not encontrados:
                rev.archivos_sin_uso.append((nombre, "No se reconoció ninguna hoja que use el cálculo"))
        finally:
            wb.close()

    for tipo, lista in candidatos.items():
        lista.sort(key=lambda b: b.prioridad, reverse=True)
        if mes and anio:
            # si hay varios, prefiere el que coincide con el periodo
            lista.sort(key=lambda b: (b.periodo == (mes, anio), b.prioridad), reverse=True)
        elegido = lista[0]
        rev.bloques[tipo] = elegido
        for otro in lista[1:]:
            rev.descartados.append((otro.archivo, otro.hoja, f"También es {TIPOS[tipo][0].lower()}; se usó {elegido.archivo} / {elegido.hoja}"))

    if mes and anio:
        for b in rev.bloques.values():
            if b.periodo and b.periodo != (mes, anio):
                b.avisos.append(f"Parece ser de {nombre_periodo(*b.periodo)}, no de {nombre_periodo(mes, anio)}.")
    return rev
