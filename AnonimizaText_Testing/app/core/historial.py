# app/core/historial.py
import json
import os
from datetime import datetime


def ruta_historial():
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    carpeta = os.path.join(base, "AnonimizaText")
    os.makedirs(carpeta, exist_ok=True)
    return os.path.join(carpeta, "ultimos_resultados.json")


def cargar_historial():
    # Si el archivo no existe o está dañado, se empieza con un historial vacío
    try:
        with open(ruta_historial(), "r", encoding="utf-8") as archivo:
            return json.load(archivo)
    except Exception:
        return {}


def guardar_historial(nombre, tp, fp, fn, tiempo, docs):
    """Guarda el último resultado de cada solución, identificada por su nombre.

    tp, fp y fn son verdaderos positivos, falsos positivos y falsos negativos."""
    historial = cargar_historial()
    historial[nombre] = {
        "tp": tp,
        "fp": fp,
        "fn": fn,
        "tiempo": tiempo,
        "docs": docs,
        "fecha": datetime.now().strftime("%d/%m/%Y %H:%M"),
    }
    try:
        with open(ruta_historial(), "w", encoding="utf-8") as archivo:
            json.dump(historial, archivo, ensure_ascii=False, indent=2)
    except OSError:
        pass  # si no se puede escribir, la evaluación sigue sin guardar el historial