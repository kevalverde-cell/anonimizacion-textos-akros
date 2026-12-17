# app/core/evaluator.py
import re
from difflib import SequenceMatcher


class Evaluador:
    """Calcula métricas sencillas sobre el resultado de la anonimización."""

    @staticmethod
    def _extraer_etiquetas(texto):
        """Devuelve las etiquetas entre corchetes, por ejemplo NOMBRE o EMAIL."""
        return re.findall(r"\[([A-ZÁÉÍÓÚ]+)\]", texto.upper())

    @staticmethod
    def _similitud_texto(texto_a, texto_b):
        """Parecido entre dos textos, de 0 (distintos) a 1 (iguales)."""
        return SequenceMatcher(None, texto_a, texto_b).ratio()

    @staticmethod
    def calcular_metricas(texto_original, texto_anonimizado, texto_referencia=""):
        """Calcula tres métricas y las devuelve redondeadas a 3 decimales.

        metrica_1: cuánto cambió el texto respecto al original.
        metrica_2: proporción de etiquetas distintas sobre el total de etiquetas.
        metrica_3: parecido con el texto de referencia, si se dio uno.
        """
        # Cuanto menos se parecen original y anonimizado, más cambió el texto
        ratio_cambio = 1.0 - Evaluador._similitud_texto(texto_original, texto_anonimizado)

        # Etiquetas distintas / etiquetas totales (0 si no hay ninguna)
        etiquetas = Evaluador._extraer_etiquetas(texto_anonimizado)
        if etiquetas:
            proporcion_etiquetas = len(set(etiquetas)) / len(etiquetas)
        else:
            proporcion_etiquetas = 0.0

        # Sin referencia no se puede comparar, así que queda en 0
        if texto_referencia:
            similitud_referencia = Evaluador._similitud_texto(
                texto_anonimizado, texto_referencia)
        else:
            similitud_referencia = 0.0

        return {
            "metrica_1": round(ratio_cambio, 3),
            "metrica_2": round(proporcion_etiquetas, 3),
            "metrica_3": round(similitud_referencia, 3),
        }