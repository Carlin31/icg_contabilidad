"""Contabilidad ICG — cálculo mensual de IVA.

Formas de abrirlo:
  * Programa instalado (contabilidad): "Contabilidad ICG.exe", con ventana propia (escritorio.py).
  * Desde el código: python escritorio.py (ventana propia) o python app.py (navegador en
    http://127.0.0.1:5050; iniciar.bat hace esto último).
"""
from __future__ import annotations

import os
import sys
from datetime import date

from iva import rutas

BASE = rutas.carpeta_recursos()   # templates\, static\, plantilla\


def _usar_venv():
    """Si se ejecuta `python app.py` con el Python del sistema, se reinicia con el de .venv,
    que es donde están instaladas las dependencias (las instala iniciar.bat)."""
    if rutas.congelado():
        return
    venv = os.path.join(BASE, ".venv")
    py = os.path.join(venv, "Scripts" if os.name == "nt" else "bin",
                      "python.exe" if os.name == "nt" else "python")
    en_venv = os.path.normcase(os.path.realpath(sys.prefix)) == os.path.normcase(os.path.realpath(venv))
    if __name__ == "__main__" and not en_venv and os.path.exists(py):
        import subprocess
        try:
            sys.exit(subprocess.call([py, os.path.abspath(__file__), *sys.argv[1:]]))
        except KeyboardInterrupt:
            sys.exit(0)


_usar_venv()

from dotenv import load_dotenv  # noqa: E402
from flask import (Flask, abort, flash, redirect, render_template, request, send_file,  # noqa: E402
                   url_for)
from sqlalchemy import select  # noqa: E402

load_dotenv(rutas.archivo_configuracion())

from iva import detector, modelos, motor, servicio  # noqa: E402


def _ruta(var, defecto, base):
    v = os.environ.get(var) or defecto
    return v if os.path.isabs(v) else os.path.join(base, v)


_BASE_DATOS = os.path.dirname(rutas.archivo_configuracion())
CARPETA_DATOS = _ruta("CARPETA_DATOS", rutas.carpeta_datos_por_omision(), _BASE_DATOS)
PLANTILLA = _ruta("PLANTILLA", os.path.join("plantilla", "PT IVA SAT - PLANTILLA BASE.xlsx"), BASE)
BD_URL = os.environ.get("DATABASE_URL") or "sqlite:///" + os.path.join(CARPETA_DATOS, "historial.db").replace("\\", "/")

os.makedirs(CARPETA_DATOS, exist_ok=True)
modelos.iniciar_bd(BD_URL)
cfg = servicio.Configuracion(CARPETA_DATOS, PLANTILLA)

app = Flask(__name__, template_folder=os.path.join(BASE, "templates"),
            static_folder=os.path.join(BASE, "static"))
app.secret_key = os.environ.get("SECRET_KEY", "contabilidad-icg-local")
app.config["MAX_CONTENT_LENGTH"] = 300 * 1024 * 1024


def _usuario():
    return os.environ.get("USERNAME") or os.environ.get("USER") or "contabilidad"


# ------------------------------------------------------------------ filtros

@app.template_filter("pesos")
def pesos(v):
    if v is None or v == "":
        return "—"
    try:
        return f"{float(v):,.2f}"
    except (TypeError, ValueError):
        return str(v)


@app.template_filter("periodo")
def periodo(c):
    return detector.nombre_periodo(c.mes, c.anio).capitalize()


@app.context_processor
def comunes():
    return {"MESES": [m.capitalize() for m in detector.MESES_LARGOS], "TIPOS": detector.TIPOS,
            "ORDEN_TIPOS": detector.ORDEN_TIPOS, "es_windows": os.name == "nt",
            "motor_actual": motor.motor_disponible()}


def _num(campo):
    """Lee un número capturado como 1,234.56 o 1234.56."""
    v = (request.form.get(campo) or "").replace(",", "").replace("$", "").strip()
    if v == "":
        return None
    try:
        return float(v)
    except ValueError:
        raise ValueError(f"El valor «{request.form.get(campo)}» no es un número válido.")


def _mes_anio():
    hoy = date.today()
    defecto_mes, defecto_anio = (12, hoy.year - 1) if hoy.month == 1 else (hoy.month - 1, hoy.year)
    mes = int(request.values.get("mes") or defecto_mes)
    anio = int(request.values.get("anio") or defecto_anio)
    if not (1 <= mes <= 12 and 2020 <= anio <= 2100):
        abort(400)
    return mes, anio


# ------------------------------------------------------------------- rutas

@app.get("/")
def inicio():
    s = modelos.sesion()
    try:
        calculos = s.scalars(select(modelos.CalculoIVA)
                             .order_by(modelos.CalculoIVA.anio.desc(), modelos.CalculoIVA.mes.desc(),
                                       modelos.CalculoIVA.creado_en.desc())).all()
    finally:
        s.close()
    meses = {}
    for c in calculos:
        meses.setdefault((c.anio, c.mes), []).append(c)
    resumen = []
    principales = {}
    for (anio, mes), lista in meses.items():
        principal = next((c for c in lista if c.definitivo), lista[0])
        principales[(anio, mes)] = principal
        resumen.append({"principal": principal, "todos": lista})
    return render_template("inicio.html", meses=resumen, anios=_calendario(principales))


def _calendario(principales):
    """Una tira de 12 meses por año: cuáles ya se calcularon y cuál toca calcular ahora."""
    hoy = date.today()
    toca = (hoy.year - 1, 12) if hoy.month == 1 else (hoy.year, hoy.month - 1)
    anios = sorted({a for a, _ in principales} | {toca[0]}, reverse=True)
    tiras = []
    for anio in anios:
        celdas = []
        for mes in range(1, 13):
            c = principales.get((anio, mes))
            if c:
                estado = "hecho"
            elif (anio, mes) == toca:
                estado = "toca"
            elif (anio, mes) > toca:
                estado = "futuro"
            else:
                estado = "sin"
            celdas.append({"mes": mes, "corto": detector.MESES_LARGOS[mes - 1][:3].capitalize(),
                           "c": c, "estado": estado})
        tiras.append({"anio": anio, "celdas": celdas})
    return tiras


@app.get("/nuevo")
def nuevo():
    mes, anio = _mes_anio()
    return render_template("nuevo.html", mes=mes, anio=anio)


@app.post("/nuevo")
def nuevo_subir():
    mes, anio = _mes_anio()
    archivos = [(f.filename, f) for f in request.files.getlist("archivos") if f and f.filename]
    if not archivos:
        flash("No se seleccionó ningún archivo.", "error")
        return redirect(url_for("nuevo", mes=mes, anio=anio))
    lote = servicio.guardar_lote(cfg, archivos)
    return redirect(url_for("lote", lote=lote, mes=mes, anio=anio))


@app.get("/lote/<lote>")
def lote(lote):
    mes, anio = _mes_anio()
    try:
        carpeta = servicio.carpeta_lote(cfg, lote)
    except ValueError:
        abort(404)
    if not os.path.isdir(carpeta):
        flash("Esos archivos ya se usaron o se borraron. Vuelve a subirlos.", "error")
        return redirect(url_for("nuevo", mes=mes, anio=anio))
    rev = servicio.revisar_lote(cfg, lote, mes, anio)
    capturas = servicio.capturas_sugeridas(mes, anio, PLANTILLA)
    archivos = list(servicio.rutas_de_carpeta(carpeta))
    return render_template("lote.html", lote=lote, mes=mes, anio=anio, rev=rev,
                           capturas=capturas, archivos=archivos)


@app.post("/lote/<lote>/agregar")
def lote_agregar(lote):
    mes, anio = _mes_anio()
    archivos = [(f.filename, f) for f in request.files.getlist("archivos") if f and f.filename]
    servicio.agregar_a_lote(cfg, lote, archivos)
    return redirect(url_for("lote", lote=lote, mes=mes, anio=anio))


@app.post("/lote/<lote>/quitar")
def lote_quitar(lote):
    mes, anio = _mes_anio()
    servicio.quitar_de_lote(cfg, lote, request.form.get("archivo", ""))
    return redirect(url_for("lote", lote=lote, mes=mes, anio=anio))


@app.post("/lote/<lote>/calcular")
def lote_calcular(lote):
    mes, anio = _mes_anio()
    try:
        capturas = {"remanente_inicio": _num("remanente_inicio"), "acreditado": _num("acreditado"),
                    "ajuste_l57": _num("ajuste_l57")}
        if capturas["remanente_inicio"] is None:
            raise ValueError("Falta el remanente de saldo a favor al inicio del mes.")
        cid = servicio.calcular_lote(cfg, lote, mes, anio, capturas, usuario=_usuario(),
                                     notas=request.form.get("notas"))
    except Exception as e:  # se muestra al usuario en lenguaje claro
        app.logger.exception("Error al calcular")
        flash(_mensaje_error(e), "error")
        return redirect(url_for("lote", lote=lote, mes=mes, anio=anio))
    return redirect(url_for("calculo", cid=cid))


def _mensaje_error(e):
    t = str(e)
    if "com_error" in e.__class__.__name__ or "pywintypes" in t:
        return ("Excel no pudo completar el cálculo. Cierra cualquier ventana de Excel con un mensaje "
                "pendiente y vuelve a intentar. Detalle: " + t[:200])
    if isinstance(e, PermissionError):
        return "Un archivo está abierto en Excel y no se puede usar. Ciérralo y vuelve a intentar."
    return t


def _cargar(cid):
    s = modelos.sesion()
    c = s.get(modelos.CalculoIVA, cid)
    if c is None:
        s.close()
        abort(404)
    _ = c.verificaciones, c.archivos  # carga antes de cerrar la sesión
    s.close()
    return c


@app.get("/calculo/<int:cid>")
def calculo(cid):
    c = _cargar(cid)
    otros = []
    s = modelos.sesion()
    try:
        otros = s.scalars(select(modelos.CalculoIVA).where(modelos.CalculoIVA.mes == c.mes,
                                                           modelos.CalculoIVA.anio == c.anio)
                          .order_by(modelos.CalculoIVA.creado_en.desc())).all()
    finally:
        s.close()
    return render_template("calculo.html", c=c, otros=otros, ayuda=servicio.AYUDA)


@app.get("/calculo/<int:cid>/descargar")
def descargar(cid):
    c = _cargar(cid)
    if not c.archivo_resultado or not os.path.exists(c.archivo_resultado):
        flash("No se encontró el archivo del cálculo.", "error")
        return redirect(url_for("calculo", cid=cid))
    return send_file(c.archivo_resultado, as_attachment=True,
                     download_name=os.path.basename(c.archivo_resultado))


@app.post("/calculo/<int:cid>/abrir")
def abrir(cid):
    """Solo en la PC donde corre el programa: abre el Excel o la carpeta."""
    c = _cargar(cid)
    if os.name != "nt":
        abort(404)
    destino = c.carpeta if request.form.get("que") == "carpeta" else c.archivo_resultado
    os.startfile(destino)  # noqa: S606 (archivo propio del programa)
    return redirect(url_for("calculo", cid=cid))


@app.post("/calculo/<int:cid>/definitivo")
def definitivo(cid):
    servicio.marcar_definitivo(cid)
    flash("Este cálculo quedó como el definitivo del mes. Su remanente se usará para el mes siguiente.", "ok")
    return redirect(url_for("calculo", cid=cid))


@app.post("/calculo/<int:cid>/recalcular")
def recalcular(cid):
    try:
        capturas = {"remanente_inicio": _num("remanente_inicio"), "acreditado": _num("acreditado"),
                    "ajuste_l57": _num("ajuste_l57")}
        nuevo_id = servicio.recalcular(cfg, cid, capturas, usuario=_usuario(), notas=request.form.get("notas"))
    except Exception as e:
        app.logger.exception("Error al recalcular")
        flash(_mensaje_error(e), "error")
        return redirect(url_for("calculo", cid=cid))
    flash("Se recalculó con los mismos archivos y los nuevos datos del contador.", "ok")
    return redirect(url_for("calculo", cid=nuevo_id))


@app.post("/calculo/<int:cid>/eliminar")
def eliminar(cid):
    try:
        mes, anio, era_definitivo, otro = servicio.eliminar_calculo(cfg, cid)
    except Exception as e:
        app.logger.exception("Error al eliminar")
        flash(_mensaje_error(e), "error")
        return redirect(url_for("calculo", cid=cid) if request.form.get("desde") == "calculo" else url_for("inicio"))
    msg = f"Se eliminó el cálculo de {detector.nombre_periodo(mes, anio)} y sus archivos."
    if era_definitivo and otro:
        msg += " Era el definitivo: marca otro cálculo de ese mes como definitivo."
    flash(msg, "ok")
    if otro and request.form.get("desde") == "calculo":
        return redirect(url_for("calculo", cid=otro))
    return redirect(url_for("inicio"))


@app.get("/favicon.ico")
def favicon():
    """Algunos navegadores piden /favicon.ico aunque la página declare el SVG."""
    return app.send_static_file("favicon.ico")


@app.errorhandler(413)
def demasiado_grande(_):
    flash("Los archivos pesan demasiado (máximo 300 MB en total).", "error")
    return redirect(url_for("nuevo"))


if __name__ == "__main__":
    puerto = int(os.environ.get("PUERTO", "5050"))
    if "--dev" in sys.argv:
        app.run(host="127.0.0.1", port=puerto, debug=True)
    else:
        from waitress import serve
        print(f"Contabilidad ICG lista en http://127.0.0.1:{puerto}  (cierra esta ventana para apagarla)")
        serve(app, host="127.0.0.1", port=puerto, threads=4)
