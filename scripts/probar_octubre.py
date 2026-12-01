"""Prueba de regresión: calcula octubre 2026 y lo compara con lo que validó el contador.

Uso (desde la carpeta del programa, con el entorno ya instalado):
    .venv\\Scripts\\python.exe scripts\\probar_octubre.py "C:\\...\\1 Plantilla y entradas"
    ... --motor libreoffice     (para probar sin Excel)
    ... --registrar             (además lo guarda en el historial como definitivo, para que
                                 noviembre tome de ahí el remanente inicial)

Las cifras validadas y las capturas del contador se leen de scripts\\referencia_octubre.json.
Ese archivo tiene información de la empresa: es local y no se sube al repositorio.
"""
import argparse
import glob
import json
import os
import sys
import tempfile

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, BASE)

from iva import detector, motor  # noqa: E402

REFERENCIA = os.path.join(os.path.dirname(os.path.abspath(__file__)), "referencia_octubre.json")


def _referencia():
    """(esperado, capturas) de octubre 2026, o None si falta el archivo local."""
    if not os.path.exists(REFERENCIA):
        return None
    with open(REFERENCIA, encoding="utf-8") as f:
        datos = json.load(f)
    return datos["esperado"], datos["capturas"]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("carpeta", help="Carpeta con los archivos de entrada de octubre 2026")
    ap.add_argument("--motor", choices=["excel", "libreoffice"], default=None)
    ap.add_argument("--registrar", action="store_true")
    a = ap.parse_args()

    ref = _referencia()
    if ref is None:
        print(f"Falta {REFERENCIA}: tiene las cifras validadas de octubre y no viene en el repositorio. "
              "Pídelo a quien administra el programa.")
        return 2
    ESPERADO, CAPTURAS_OCT = ref

    rutas = {os.path.basename(f): f for f in glob.glob(os.path.join(a.carpeta, "*.xls*"))
             if "PT IVA SAT" not in os.path.basename(f) and not os.path.basename(f).startswith("~$")}
    rev = detector.revisar_archivos(rutas, 10, 2026)
    print("Archivos reconocidos:")
    for t in detector.ORDEN_TIPOS:
        b = rev.bloques.get(t)
        print(f"  {'OK ' if b else 'FALTA'} {detector.TIPOS[t][0]}: {b.archivo + ' / ' + b.hoja if b else ''}")
    if not rev.completo:
        print("No se puede calcular:", rev.faltantes, rev.errores)
        return 2

    if a.registrar:
        from dotenv import load_dotenv
        load_dotenv(os.path.join(BASE, ".env"))
        os.chdir(BASE)
        import app as programa  # inicia la base de datos con la misma configuración
        from iva import servicio
        import shutil
        lote = servicio.guardar_lote(programa.cfg, [])
        for n, r in rutas.items():
            shutil.copy2(r, os.path.join(servicio.carpeta_lote(programa.cfg, lote), n))
        cid = servicio.calcular_lote(programa.cfg, lote, 10, 2026, CAPTURAS_OCT,
                                     usuario="prueba", notas="Octubre 2026 validado por el contador",
                                     motor_nombre=a.motor)
        servicio.marcar_definitivo(cid)
        from iva import modelos
        s = modelos.sesion()
        c = s.get(modelos.CalculoIVA, cid)
        valores = {k: getattr(c, k) for k in ESPERADO}
        valores["estado_general"] = c.estado_general
        print(f"Registrado en el historial como definitivo (cálculo {cid}).")
        s.close()
    else:
        salida = os.path.join(tempfile.mkdtemp(), "PT IVA SAT 10-2026 PRUEBA.xlsx")
        params = dict(mes=10, anio=2026, **CAPTURAS_OCT)
        res = motor.calcular(os.path.join(BASE, "plantilla", "PT IVA SAT - PLANTILLA BASE.xlsx"),
                             salida, [rev.bloques[t] for t in detector.ORDEN_TIPOS], params, motor=a.motor)
        valores = res.valores
        print(f"Motor: {res.motor} · {res.segundos} s · archivo: {salida}")
        for v in res.verificaciones:
            if v["estado"] not in ("OK", "N/A"):
                print(f"  Verificación {v['numero']}: {v['estado']} ({v['diferencia']})")

    fallas = 0
    for k, esperado in ESPERADO.items():
        obtenido = valores.get(k)
        bien = isinstance(obtenido, (int, float)) and abs(obtenido - esperado) <= 0.01
        fallas += not bien
        print(f"  {'OK   ' if bien else 'FALLA'} {k}: {obtenido} (esperado {esperado:,.2f})")
    print(f"  Estado general: {valores.get('estado_general')}")
    if fallas == 0 and valores.get("estado_general") == "TODO OK":
        print("\nPRUEBA SUPERADA: octubre 2026 sale igual que lo validado por el contador.")
        return 0
    print("\nPRUEBA FALLIDA")
    return 1


if __name__ == "__main__":
    sys.exit(main())
