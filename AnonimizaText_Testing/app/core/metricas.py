# app/core/metricas.py
import difflib
import re


def _norm(palabra):
    # Minúsculas y sin signos, para comparar palabras sin que importe el formato
    return re.sub(r"[^\w]", "", palabra.casefold())


def _recortar(fragmento, reemplazo):
    """Quita la puntuación que coincide al inicio y al final de ambos textos.

    Solo recorta símbolos, nunca letras ni dígitos."""
    izquierda = 0
    while (izquierda < min(len(fragmento), len(reemplazo))
           and fragmento[izquierda] == reemplazo[izquierda]
           and not fragmento[izquierda].isalnum()):
        izquierda += 1
    fragmento, reemplazo = fragmento[izquierda:], reemplazo[izquierda:]

    derecha = 0
    while (derecha < min(len(fragmento), len(reemplazo))
           and fragmento[-1 - derecha] == reemplazo[-1 - derecha]
           and not fragmento[-1 - derecha].isalnum()):
        derecha += 1
    if derecha:
        fragmento = fragmento[:len(fragmento) - derecha]
        reemplazo = reemplazo[:len(reemplazo) - derecha]
    return fragmento, reemplazo


def _menciones(palabras, entidades):
    """Busca en el original los tramos (inicio, fin, texto) que son una anotación.

    Si dos anotaciones se solapan, se queda la más larga para no contar
    dos veces las mismas palabras."""
    candidatas = []
    for entidad in set(entidades):
        palabras_entidad = [p for p in (_norm(x) for x in entidad.split()) if p]
        cantidad = len(palabras_entidad)
        if not cantidad:
            continue
        for inicio in range(len(palabras) - cantidad + 1):
            if palabras[inicio:inicio + cantidad] == palabras_entidad:
                candidatas.append((inicio, inicio + cantidad, entidad))

    # Primero las más largas; ante empate, las que aparecen antes
    candidatas.sort(key=lambda m: (-(m[1] - m[0]), m[0], m[2]))

    ocupadas = set()
    elegidas = []
    for inicio, fin, entidad in candidatas:
        posiciones = set(range(inicio, fin))
        if posiciones & ocupadas:
            continue
        ocupadas |= posiciones
        elegidas.append((inicio, fin, entidad))

    elegidas.sort()
    return elegidas


def analizar_documento(original, anonimizado, entidades):
    """Compara lo que la solución cambió contra las palabras anotadas.

    TP: mención anotada con todas sus palabras modificadas.
    FN: mención anotada sin modificar, o modificada solo en parte.
    FP: tramo modificado que no toca ninguna mención anotada.

    Devuelve los conteos, la lista de reemplazos (para recrear el documento)
    y el detalle de lo detectado y lo omitido."""
    palabras_orig = original.split()
    palabras_anon = anonimizado.split()
    norm_orig = [_norm(p) for p in palabras_orig]
    norm_anon = [_norm(p) for p in palabras_anon]

    menciones = _menciones(norm_orig, entidades)
    posiciones_anotadas = set()
    for inicio, fin, _ in menciones:
        posiciones_anotadas.update(range(inicio, fin))

    posiciones_cambiadas = set()
    reemplazos = []
    detecciones = []
    fp = 0

    comparador = difflib.SequenceMatcher(None, norm_orig, norm_anon, autojunk=False)
    for tipo, o_ini, o_fin, a_ini, a_fin in comparador.get_opcodes():
        if tipo in ("equal", "insert"):
            continue

        posiciones_tramo = [i for i in range(o_ini, o_fin) if norm_orig[i]]
        posiciones_cambiadas.update(posiciones_tramo)

        # Si el tramo tiene el mismo largo se emparejan palabra por palabra;
        # si no, se toma el tramo completo como un solo reemplazo
        if o_fin - o_ini == a_fin - a_ini:
            pares = [(palabras_orig[o_ini + k], palabras_anon[a_ini + k], [o_ini + k])
                     for k in range(o_fin - o_ini)]
        else:
            pares = [(" ".join(palabras_orig[o_ini:o_fin]),
                      " ".join(palabras_anon[a_ini:a_fin]),
                      list(range(o_ini, o_fin)))]

        for texto_orig, texto_anon, indices in pares:
            if texto_orig == texto_anon:
                continue
            fragmento, reemplazo = _recortar(texto_orig, texto_anon)
            if fragmento.strip():
                reemplazos.append((fragmento, reemplazo))
                detecciones.append({
                    "original": fragmento,
                    "reemplazo": reemplazo,
                    "anotada": any(i in posiciones_anotadas for i in indices),
                })

        # Cada grupo seguido de palabras cambiadas fuera de las anotadas cuenta como un FP
        dentro_de_grupo = False
        for i in range(o_ini, o_fin):
            if i in posiciones_anotadas or not norm_orig[i]:
                dentro_de_grupo = False
            elif not dentro_de_grupo:
                fp += 1
                dentro_de_grupo = True

    tp = fn = parciales = 0
    no_detectadas = []
    for inicio, fin, texto in menciones:
        palabras_mencion = [k for k in range(inicio, fin) if norm_orig[k]]
        cubiertas = sum(1 for k in palabras_mencion if k in posiciones_cambiadas)
        if cubiertas == len(palabras_mencion):
            tp += 1
        else:
            fn += 1
            if cubiertas:
                parciales += 1
            no_detectadas.append(texto)

    return {
        "tp": tp,
        "fp": fp,
        "fn": fn,
        "parciales": parciales,
        "reemplazos": reemplazos,
        "detecciones": detecciones,
        "no_detectadas": no_detectadas,
    }


def calcular_prf(tp, fp, fn):
    """Precisión, exhaustividad (recall) y F1 a partir de los conteos.
    Sirve también para sumas globales de varios documentos."""
    precision = tp / (tp + fp) if tp + fp else 0.0
    recall = tp / (tp + fn) if tp + fn else 0.0
    f1 = (2 * precision * recall / (precision + recall)
          if precision + recall else 0.0)
    return precision, recall, f1