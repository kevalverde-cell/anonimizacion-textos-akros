import csv
import os
import re
import time

from PySide6.QtCore import QThread, Signal

from app.core.anonymizer import obtener_solucion
from app.core.anotaciones import extraer_anotaciones
from app.core.exportador import recrear_documento
from app.core.file_manager import FileManager
from app.core.metricas import analizar_documento


class ProcessWorker(QThread):
    progreso_actualizado = Signal(int, int)     # (actual, total)
    resultado_listo = Signal(str, dict, float)  # (solución, conteos, segundos)
    detalle_listo = Signal(str, str, dict)      # (solución, archivo, detalle)
    error_ocurrido = Signal(str)
    advertencia = Signal(str)
    resumen = Signal(dict)
    cancelado = Signal()
    finalizado = Signal()

    def __init__(self, ruta_salida, soluciones, archivos_orig, archivos_anot):
        super().__init__()
        self.ruta_salida = ruta_salida
        self.soluciones = soluciones
        self.archivos_orig = archivos_orig
        self.archivos_anot = archivos_anot

    @staticmethod
    def _stem(nombre):
        # Nombre sin extensión, para emparejar el original con su anotación
        return os.path.splitext(nombre)[0].strip().lower()

    @staticmethod
    def _carpeta(base, nombre):
        return os.path.join(base, re.sub(r'[<>:"/\\|?*]', "_", nombre))

    def _cargar(self, rutas):
        """Lee los originales. Devuelve ({nombre: texto}, [nombres sin texto])."""
        textos, sin_texto = {}, []
        for ruta in rutas:
            if self.isInterruptionRequested():
                break
            nombre = os.path.basename(ruta)
            texto = FileManager.leer_documento(ruta) if os.path.exists(ruta) else ""
            if not texto.strip():
                sin_texto.append(nombre)
                continue
            textos[nombre] = texto
        return textos, sin_texto

    def _cargar_anotaciones(self, rutas):
        """Devuelve {nombre sin extensión: palabras marcadas} solo si hay alguna."""
        referencias = {}
        for ruta in rutas:
            if self.isInterruptionRequested():
                break
            nombre = os.path.basename(ruta)
            try:
                entidades = extraer_anotaciones(ruta) if os.path.exists(ruta) else []
            except Exception:
                entidades = []
            if entidades:
                referencias[self._stem(nombre)] = entidades
        return referencias

    @staticmethod
    def _escribir_csv(ruta, filas):
        with open(ruta, "w", newline="", encoding="utf-8-sig") as archivo:
            escritor = csv.writer(archivo, delimiter=";")
            escritor.writerow(["archivo", "estado", "fragmento_original", "reemplazo",
                               "anotado_en_referencia", "veces_aplicado_en_archivo"])
            escritor.writerows(filas)

    def run(self):
        originales, referencias = {}, {}
        try:
            originales, sin_texto = self._cargar(self.archivos_orig)
            referencias = self._cargar_anotaciones(self.archivos_anot)
            nombres_anotados = {self._stem(os.path.basename(r)) for r in self.archivos_anot}
            rutas_originales = {os.path.basename(r): r for r in self.archivos_orig}

            if self.isInterruptionRequested():
                self.cancelado.emit()
                return

            # Solo se evalúan los originales que tienen anotaciones con palabras marcadas
            evaluables = {nombre: texto for nombre, texto in originales.items()
                          if self._stem(nombre) in referencias}
            pareja_sin_marcas = [n for n in originales
                                 if self._stem(n) in nombres_anotados
                                 and self._stem(n) not in referencias]
            sin_pareja = [n for n in originales if self._stem(n) not in nombres_anotados]

            self.resumen.emit({
                "solicitados": len(self.archivos_orig),
                "leidos": len(originales),
                "sin_texto": sin_texto,
                "con_pareja": len(evaluables) + len(pareja_sin_marcas),
                "evaluables": len(evaluables),
                "entidades": sum(len(referencias[self._stem(n)]) for n in evaluables),
                "pareja_sin_marcas": pareja_sin_marcas,
                "sin_pareja": sin_pareja,
            })

            if not evaluables:
                self.error_ocurrido.emit(
                    "No hay ninguna pareja original-anotación con palabras marcadas "
                    "para evaluar.")
                return

            # Se inicializa cada solución seleccionada
            anonimizadores = []
            for identificador in self.soluciones:
                try:
                    anonimizador = obtener_solucion(identificador)
                except Exception as error:
                    self.advertencia.emit(
                        f"No se pudo inicializar la solución '{identificador}': {error}")
                    continue
                if anonimizador:
                    anonimizadores.append(anonimizador)

            if not anonimizadores:
                self.error_ocurrido.emit("Ninguna solución seleccionada se pudo inicializar.")
                return

            total = len(evaluables) * len(anonimizadores)
            completados = 0
            fallos_anonimizar = []
            fallos_guardado = []

            for anonimizador in anonimizadores:
                carpeta_solucion = self._carpeta(self.ruta_salida, anonimizador.nombre)
                os.makedirs(carpeta_solucion, exist_ok=True)
                filas_csv = []

                # Una pasada de calentamiento para que se carguen los modelos;
                # no se cronometra ni se guarda
                try:
                    anonimizador.anonimizar(
                        "Juan Pérez vive en Lima. Correo: prueba@correo.com")
                except Exception:
                    pass

                for nombre_archivo, texto in evaluables.items():
                    if self.isInterruptionRequested():
                        self.cancelado.emit()
                        return

                    try:
                        inicio = time.perf_counter()
                        texto_anonimizado = anonimizador.anonimizar(texto)
                        segundos = time.perf_counter() - inicio
                    except Exception as error:
                        fallos_anonimizar.append(
                            f"{anonimizador.nombre} / {nombre_archivo}: {error}")
                        completados += 1
                        self.progreso_actualizado.emit(completados, total)
                        continue

                    entidades = referencias[self._stem(nombre_archivo)]
                    analisis = analizar_documento(texto, texto_anonimizado, entidades)

                    # Se recrea el documento original aplicando solo los reemplazos
                    veces_aplicado = {}
                    try:
                        _, veces_aplicado = recrear_documento(
                            rutas_originales[nombre_archivo],
                            os.path.join(carpeta_solucion, f"anon_{nombre_archivo}"),
                            analisis["reemplazos"])
                    except Exception as error:
                        fallos_guardado.append(
                            f"{anonimizador.nombre} / {nombre_archivo}: {error}")

                    detecciones = []
                    for deteccion in analisis["detecciones"]:
                        clave = re.sub(r"\s+", " ", deteccion["original"]).strip()
                        veces = veces_aplicado.get(clave, 0)
                        detecciones.append({**deteccion, "aplicado": veces})
                        filas_csv.append([
                            nombre_archivo, "Detectada", deteccion["original"],
                            deteccion["reemplazo"],
                            "sí" if deteccion["anotada"] else "no", veces])
                    for omitida in analisis["no_detectadas"]:
                        filas_csv.append([nombre_archivo, "Anotada no detectada",
                                          omitida, "", "sí", ""])

                    self.detalle_listo.emit(anonimizador.nombre, nombre_archivo, {
                        "detecciones": detecciones,
                        "no_detectadas": analisis["no_detectadas"],
                    })
                    self.resultado_listo.emit(
                        anonimizador.nombre,
                        {clave: analisis[clave] for clave in ("tp", "fp", "fn", "parciales")},
                        segundos)
                    completados += 1
                    self.progreso_actualizado.emit(completados, total)

                try:
                    self._escribir_csv(os.path.join(carpeta_solucion, "detecciones.csv"),
                                       filas_csv)
                except OSError as error:
                    fallos_guardado.append(f"{anonimizador.nombre} / detecciones.csv: {error}")

            avisos = []
            if fallos_anonimizar:
                avisos.append(
                    f"{len(fallos_anonimizar)} documento(s) fallaron al anonimizarse. "
                    f"Ejemplo: {fallos_anonimizar[0]}")
            if fallos_guardado:
                avisos.append(
                    f"{len(fallos_guardado)} archivo(s) no se pudieron recrear o guardar. "
                    f"Ejemplo: {fallos_guardado[0]}")
            if avisos:
                self.advertencia.emit("\n\n".join(avisos))

            self.finalizado.emit()

        except Exception as error:
            self.error_ocurrido.emit(f"Error en el procesamiento: {error}")

        finally:
            originales.clear()
            referencias.clear()