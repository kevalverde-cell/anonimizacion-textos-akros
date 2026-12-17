
import json
import os
import shutil
import uuid


def _carpeta_datos():
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    carpeta = os.path.join(base, "ECOTEC", "AnonimizaText")
    os.makedirs(carpeta, exist_ok=True)
    return carpeta


RUTA_JSON = os.path.join(_carpeta_datos(), "soluciones.json")


def guardar(soluciones):
    # primero se escribe en un temporal para no dañar el archivo si algo falla
    ruta_temporal = RUTA_JSON + ".tmp"
    with open(ruta_temporal, "w", encoding="utf-8") as archivo:
        json.dump(soluciones, archivo, ensure_ascii=False, indent=2)
    os.replace(ruta_temporal, RUTA_JSON)


def cargar():
    if not os.path.exists(RUTA_JSON):
        return []

    try:
        with open(RUTA_JSON, encoding="utf-8") as archivo:
            soluciones = json.load(archivo)
        if isinstance(soluciones, list):
            return soluciones
    except (OSError, json.JSONDecodeError):
        pass

    # el archivo no se pudo leer: se guarda una copia y se empieza vacío
    try:
        shutil.copy(RUTA_JSON, RUTA_JSON + ".bak")
    except OSError:
        pass
    return []


def nueva_id():
    return uuid.uuid4().hex[:8]