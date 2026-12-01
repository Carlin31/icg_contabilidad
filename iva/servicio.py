"""Une todo: guarda los archivos del mes, los revisa, calcula y registra el historial."""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import uuid
from datetime import datetime

from sqlalchemy import select

from . import detector, modelos, motor

# Qué hacer cuando una verificación no sale OK (por número de la hoja Verificaciones)
AYUDA = {
    1: "Las ventas al 16% no cuadran con la balanza. Revisa que la balanza sea la definitiva del mes.",
    2: "Las ventas al 0% no cuadran con la balanza. Revisa que la balanza sea la definitiva del mes.",
    3: "Las ventas al 0% de contado no cuadran con la balanza. Puede haber una reclasificación nueva; consulta al contador.",
    4: "Hay descuentos al 16% en una subcuenta 4200-001 que la plantilla no tiene. Avisa a sistemas para agregarla.",
    5: "Hay descuentos al 0% en una subcuenta 4200-003 que la plantilla no tiene. Avisa a sistemas para agregarla.",
    6: "La póliza de descuentos trae una subcuenta 4200 que la plantilla no tiene. Avisa a sistemas para agregarla.",
    7: "La póliza de descuentos no cuadra (cargos distintos de abonos). Pide al contador la póliza corregida.",
    8: "El cotejo interno con la balanza no cuadra. Revisa que la balanza sea la del mes.",
    9: "Los descuentos no cuadran contra la balanza. Revisa la balanza y la póliza de descuentos.",
    10: "La hoja de cálculo tiene celdas con error. Avisa a sistemas.",
    11: "Hay ventas en una cuenta 4100 que la plantilla no lee. Confirma con el contador si causa IVA.",
    12: "Hay descuentos o bonificaciones en una cuenta 4200 que la plantilla no lee. Confirma con el contador.",
    13: "Hay devoluciones en una cuenta 4201 que la plantilla no lee. Confirma con el contador.",
    14: "Hay otros ingresos (4205) con movimiento. Confirma con el contador si causan IVA.",
    15: "Las ventas cobradas al 16% del reporte de Crystal no cuadran con la balanza. Revisa que el reporte sea del mes.",
    16: "Las ventas cobradas al 0% del reporte de Crystal no cuadran con la balanza. Revisa que el reporte sea del mes.",
    17: "El saldo a favor que se acredita es mayor de lo permitido. Ajústalo con el contador.",
    18: "El IVA trasladado no cuadra con la cuenta 2171-001 de la balanza. Consulta al contador.",
    19: "El IVA acreditable no cuadra con la cuenta 1200-002 de la balanza. Pide la balanza y el auxiliar actualizados.",
    20: "El IVA de la DIOT definitiva no cuadra con el auxiliar 1200-002. Consulta al contador cuál está bien.",
}


class Configuracion:
    def __init__(self, carpeta_datos: str, plantilla: str):
        self.carpeta_datos = carpeta_datos
        self.plantilla = plantilla
        os.makedirs(self.carpeta_temp, exist_ok=True)

    @property
    def carpeta_temp(self):
        return os.path.join(self.carpeta_datos, "_por_calcular")


def _sha256(ruta):
    h = hashlib.sha256()
    with open(ruta, "rb") as f:
        for trozo in iter(lambda: f.read(1 << 20), b""):
            h.update(trozo)
    return h.hexdigest()


def _nombre_seguro(nombre):
    nombre = os.path.basename(nombre.replace("\\", "/"))
    nombre = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", nombre).strip(" .")
    return nombre or "archivo.xlsx"


# --------------------------------------------------------------- lotes

def guardar_lote(cfg: Configuracion, archivos) -> str:
    """archivos: lista de (nombre, objeto con .save(ruta)). Devuelve el id del lote."""
    lote = uuid.uuid4().hex[:12]
    carpeta = os.path.join(cfg.carpeta_temp, lote)
    os.makedirs(carpeta)
    for nombre, f in archivos:
        nombre = _nombre_seguro(nombre)
        if not nombre or nombre.startswith("~$"):   # archivos temporales de Excel
            continue
        f.save(os.path.join(carpeta, nombre))
    return lote


def carpeta_lote(cfg, lote):
    if not re.fullmatch(r"[0-9a-f]{12}", lote or ""):
        raise ValueError("Lote no válido")
    return os.path.join(cfg.carpeta_temp, lote)


def agregar_a_lote(cfg, lote, archivos):
    carpeta = carpeta_lote(cfg, lote)
    for nombre, f in archivos:
        nombre = _nombre_seguro(nombre)
        if nombre.startswith("~$"):
            continue
        f.save(os.path.join(carpeta, nombre))


def quitar_de_lote(cfg, lote, nombre):
    ruta = os.path.join(carpeta_lote(cfg, lote), _nombre_seguro(nombre))
    if os.path.isfile(ruta):
        os.remove(ruta)


def rutas_de_carpeta(carpeta):
    return {n: os.path.join(carpeta, n) for n in sorted(os.listdir(carpeta))
            if os.path.isfile(os.path.join(carpeta, n)) and not n.startswith("~$")}


def revisar_lote(cfg, lote, mes, anio) -> detector.Revision:
    return detector.revisar_archivos(rutas_de_carpeta(carpeta_lote(cfg, lote)), mes, anio)


# -------------------------------------------------- valores por omisión

def capturas_sugeridas(mes, anio, plantilla=None):
    """Valores para prellenar las capturas del contador a partir del mes anterior."""
    s = modelos.sesion()
    try:
        prev = modelos.calculo_anterior(s, mes, anio)
        if prev:
            return {
                "remanente_inicio": prev.remanente_cierre,
                "ajuste_l57": prev.ajuste_l57,
                "acreditado": 0.0,
                "origen": f"del cálculo de {detector.nombre_periodo(prev.mes, prev.anio)}"
                          + (" (definitivo)" if prev.definitivo else " (no está marcado como definitivo)"),
            }
    finally:
        s.close()
    if plantilla:
        try:
            import openpyxl
            wb = openpyxl.load_workbook(plantilla, data_only=True, read_only=True)
            p = wb["Parámetros"]
            vals = {"ajuste_l57": p["B12"].value, "remanente_inicio": p["B15"].value}
            wb.close()
            return {**vals, "acreditado": 0.0,
                    "origen": "de la plantilla base (no hay cálculos del mes anterior en el historial)"}
        except Exception:
            pass
    return {"remanente_inicio": None, "ajuste_l57": 0.0, "acreditado": 0.0, "origen": ""}


# ---------------------------------------------------------------- cálculo

def _texto(v):
    if v is None:
        return None
    if isinstance(v, float):
        return f"{v:.6f}".rstrip("0").rstrip(".")
    return str(v)[:60]


def _corregir_verificaciones_sin_let(res, rev):
    """Con LibreOffice < 24.8 la función LET da #NAME?; las verificaciones 15 y 16
    (ventas cobradas de Crystal vs balanza) se calculan aquí con la misma regla."""
    def suma(tipo, col):
        b = rev.bloques.get(tipo)
        if not b:
            return 0.0
        return sum(f[col] for f in b.datos
                   if f and isinstance(f[0], (int, float)) and len(f) > col and isinstance(f[col], (int, float)))
    for v in res.verificaciones:
        if v["estado"] in ("#NAME?",) and v["numero"] in (15, 16):
            col = 9 if v["numero"] == 15 else 10
            a = suma("VC1", col) + suma("VC2", col)
            b = v["valor_b"] if isinstance(v["valor_b"], (int, float)) else None
            v["valor_a"] = a
            if b is not None:
                v["diferencia"] = a - b
                v["estado"] = "OK" if abs(a - b) <= 0.05 else "REVISAR"
    malos = [v for v in res.verificaciones if v["estado"] not in ("OK", "N/A")]
    res.valores["estado_general"] = "TODO OK" if not malos else "HAY ALERTAS"


def calcular_lote(cfg, lote, mes, anio, capturas, usuario=None, notas=None, motor_nombre=None):
    """Calcula el mes con los archivos del lote. Devuelve el id del cálculo guardado."""
    origen = carpeta_lote(cfg, lote)
    rev = detector.revisar_archivos(rutas_de_carpeta(origen), mes, anio)
    if not rev.completo:
        faltan = ", ".join(detector.TIPOS[t][0] for t in rev.faltantes)
        raise ValueError("No se puede calcular. " + (f"Faltan: {faltan}. " if faltan else "") + " ".join(rev.errores))

    sello = datetime.now().strftime("%Y%m%d-%H%M%S")
    carpeta = os.path.join(cfg.carpeta_datos, f"{anio}-{mes:02d}", f"calculo {sello}")
    entradas = os.path.join(carpeta, "entradas")
    os.makedirs(entradas, exist_ok=True)
    for n, r in rutas_de_carpeta(origen).items():
        shutil.copy2(r, os.path.join(entradas, n))
    shutil.rmtree(origen, ignore_errors=True)
    rev = detector.revisar_archivos(rutas_de_carpeta(entradas), mes, anio)
    return _calcular(cfg, rev, carpeta, mes, anio, capturas, usuario, notas, motor_nombre)


def recalcular(cfg, calculo_id, capturas, usuario=None, notas=None, motor_nombre=None):
    """Vuelve a calcular un mes con los mismos archivos y otras capturas del contador."""
    s = modelos.sesion()
    try:
        prev = s.get(modelos.CalculoIVA, calculo_id)
        if prev is None:
            raise ValueError("No existe ese cálculo")
        mes, anio, base = prev.mes, prev.anio, prev.carpeta
    finally:
        s.close()
    sello = datetime.now().strftime("%Y%m%d-%H%M%S")
    carpeta = os.path.join(cfg.carpeta_datos, f"{anio}-{mes:02d}", f"calculo {sello}")
    shutil.copytree(os.path.join(base, "entradas"), os.path.join(carpeta, "entradas"))
    rev = detector.revisar_archivos(rutas_de_carpeta(os.path.join(carpeta, "entradas")), mes, anio)
    return _calcular(cfg, rev, carpeta, mes, anio, capturas, usuario, notas, motor_nombre)


def _calcular(cfg, rev, carpeta, mes, anio, capturas, usuario, notas, motor_nombre):
    acreditado = capturas.get("acreditado") or 0.0
    parametros = {
        "mes": mes,
        "anio": anio,
        "ajuste_l57": capturas.get("ajuste_l57") or 0.0,
        "acreditado": -abs(acreditado),          # en la plantilla va en negativo
        "remanente_inicio": capturas.get("remanente_inicio"),
    }
    salida = os.path.join(carpeta, f"PT IVA SAT {mes:02d}-{anio}.xlsx")
    bloques = [rev.bloques[t] for t in detector.ORDEN_TIPOS]
    res = motor.calcular(cfg.plantilla, salida, bloques, parametros, motor=motor_nombre)
    if res.motor == "libreoffice":
        _corregir_verificaciones_sin_let(res, rev)

    # resumen legible junto al Excel
    with open(os.path.join(carpeta, "resumen.json"), "w", encoding="utf-8") as f:
        json.dump({"mes": mes, "anio": anio, "parametros": parametros, "valores": res.valores,
                   "verificaciones": res.verificaciones, "motor": res.motor,
                   "archivos": {t: [b.archivo, b.hoja] for t, b in rev.bloques.items()}},
                  f, ensure_ascii=False, indent=2, default=str)

    v = res.valores
    num = lambda k: float(v[k]) if isinstance(v.get(k), (int, float)) else None  # noqa: E731
    s = modelos.sesion()
    try:
        c = modelos.CalculoIVA(
            anio=anio, mes=mes, usuario=usuario, motor=res.motor, notas=notas,
            ajuste_l57=parametros["ajuste_l57"], acreditado=abs(acreditado),
            remanente_inicio=parametros["remanente_inicio"],
            ventas_16=num("ventas_16"), ventas_0=num("ventas_0"),
            iva_trasladado=num("iva_trasladado"), iva_acreditable=num("iva_acreditable"),
            saldo_mes=num("saldo_mes"), saldo_final=num("saldo_final"),
            remanente_cierre=num("remanente_cierre"),
            sugerencia_acreditar=abs(num("sugerencia_acreditar") or 0.0),
            estado_general=str(v.get("estado_general") or ""),
            archivo_resultado=salida, carpeta=carpeta,
        )
        for ver in res.verificaciones:
            c.verificaciones.append(modelos.VerificacionIVA(
                numero=str(ver["numero"]), descripcion=ver["descripcion"],
                valor_a=_texto(ver["valor_a"]), valor_b=_texto(ver["valor_b"]),
                diferencia=_texto(ver["diferencia"]), estado=str(ver["estado"])))
        for t in detector.ORDEN_TIPOS:
            b = rev.bloques[t]
            ruta = os.path.join(carpeta, "entradas", b.archivo)
            c.archivos.append(modelos.ArchivoEntrada(
                tipo=t, nombre_tipo=b.nombre_tipo, archivo=b.archivo, hoja=b.hoja,
                renglones=b.filas, resumen=b.resumen[:300],
                sha256=_sha256(ruta) if os.path.exists(ruta) else None))
        s.add(c)
        s.commit()
        return c.id
    finally:
        s.close()


def _dentro_de(ruta, base):
    ruta, base = os.path.realpath(ruta), os.path.realpath(base)
    return os.path.commonpath([ruta, base]) == base and ruta != base


def eliminar_calculo(cfg, calculo_id):
    """Borra un cálculo del historial y su carpeta (entradas + PT IVA + resumen).

    Devuelve (mes, anio, era_definitivo, id de otro cálculo del mismo mes o None).
    Si el Excel del cálculo está abierto, no borra nada y lanza PermissionError.
    """
    s = modelos.sesion()
    try:
        c = s.get(modelos.CalculoIVA, calculo_id)
        if c is None:
            raise ValueError("Ese cálculo ya no existe.")
        mes, anio, era_definitivo, carpeta = c.mes, c.anio, c.definitivo, c.carpeta

        # Solo se borran carpetas que el programa creó dentro de CARPETA_DATOS.
        # Primero se renombra: en Windows falla si algún archivo está abierto,
        # así no queda la carpeta a medio borrar.
        por_borrar = None
        if carpeta and os.path.isdir(carpeta) and _dentro_de(carpeta, cfg.carpeta_datos):
            por_borrar = carpeta + " (eliminando)"
            try:
                os.rename(carpeta, por_borrar)
            except PermissionError:
                raise PermissionError("El PT IVA o un archivo de este cálculo está abierto. "
                                      "Ciérralo en Excel y vuelve a intentar.")

        s.delete(c)   # borra también sus verificaciones y archivos (cascade)
        s.commit()

        if por_borrar:
            shutil.rmtree(por_borrar, ignore_errors=True)
            carpeta_mes = os.path.dirname(carpeta)
            if _dentro_de(carpeta_mes, cfg.carpeta_datos) and os.path.isdir(carpeta_mes) \
                    and not os.listdir(carpeta_mes):
                os.rmdir(carpeta_mes)

        otro = s.scalars(select(modelos.CalculoIVA)
                         .where(modelos.CalculoIVA.mes == mes, modelos.CalculoIVA.anio == anio)
                         .order_by(modelos.CalculoIVA.definitivo.desc(),
                                   modelos.CalculoIVA.creado_en.desc())).first()
        return mes, anio, era_definitivo, (otro.id if otro else None)
    finally:
        s.close()


def marcar_definitivo(calculo_id):
    """Deja un solo cálculo definitivo por mes (el que se declara)."""
    s = modelos.sesion()
    try:
        c = s.get(modelos.CalculoIVA, calculo_id)
        for otro in s.query(modelos.CalculoIVA).filter_by(mes=c.mes, anio=c.anio).all():
            otro.definitivo = otro.id == c.id
        s.commit()
    finally:
        s.close()
