# app/core/anonymizer.py
import importlib
import os
import re
import shlex
import subprocess
import sys

from app.core import solution_store


class AnonimizadorBase:
    """Base para todas las soluciones."""

    def __init__(self, nombre):
        self.nombre = nombre

    def anonimizar(self, texto):
        raise NotImplementedError("Cada solución debe definir anonimizar().")


def ejecutar_comandos(texto, timeout=600):
    """Corre un comando por línea. Devuelve (ok, salida).

    Se detiene en el primero que falle. Ignora líneas vacías y las que
    empiezan con #."""
    registro = []
    sin_ventana = getattr(subprocess, "CREATE_NO_WINDOW", 0)

    for linea in texto.splitlines():
        linea = linea.strip()
        if not linea or linea.startswith("#"):
            continue
        try:
            if re.match(r"^pip3?\s", linea):
                # Usa el pip del mismo Python que está corriendo la app
                argumentos = [a.strip("\"'") for a in
                              shlex.split(linea, posix=(os.name != "nt"))[1:]]
                proceso = subprocess.run(
                    [sys.executable, "-m", "pip"] + argumentos,
                    capture_output=True, text=True,
                    timeout=timeout, creationflags=sin_ventana)
            else:
                proceso = subprocess.run(
                    linea, shell=True, capture_output=True, text=True,
                    timeout=timeout, creationflags=sin_ventana)
        except subprocess.TimeoutExpired:
            return False, f"$ {linea}\nTiempo agotado ({timeout} s)."

        salida_normal = (proceso.stdout or "")[-800:]
        salida_error = (proceso.stderr or "")[-800:]
        registro.append(f"$ {linea}\n{salida_normal}{salida_error}")
        if proceso.returncode != 0:
            return False, "\n".join(registro)

    # Para poder importar lo que se acaba de instalar
    importlib.invalidate_caches()
    return True, "\n".join(registro)


class SolucionPersonalizada(AnonimizadorBase):
    """Solución que el usuario añade desde la interfaz.

    El código de inicialización corre una vez. El de anonimización corre por
    cada texto: recibe la variable `texto` y debe dejar la salida en `resultado`."""

    def __init__(self, datos):
        super().__init__(datos["nombre"])
        self.entorno = {"__name__": "solucion_personalizada"}

        codigo_inicio = datos.get("init", "").strip()
        if datos.get("tipo_init") == "python" and codigo_inicio:
            exec(compile(codigo_inicio, "<inicializacion>", "exec"), self.entorno)

        self.codigo_anonimizar = compile(datos["codigo"], "<anonimizar>", "exec")

    def anonimizar(self, texto):
        self.entorno["texto"] = texto
        self.entorno.pop("resultado", None)
        exec(self.codigo_anonimizar, self.entorno)

        resultado = self.entorno.get("resultado")
        if resultado is None:
            raise ValueError("El código no asignó la variable 'resultado'.")
        return str(resultado)


def obtener_solucion(identificador):
    """Busca la solución guardada con ese id. Devuelve None si no existe."""
    for datos in solution_store.cargar():
        if datos["id"] == identificador:
            return SolucionPersonalizada(datos)
    return None