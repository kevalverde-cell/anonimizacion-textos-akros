import re
import math
import random
import pandas as pd
import matplotlib.pyplot as plt
from pathlib import Path


# ---------- Configuración general ----------
# Carpeta con los .txt del corpus, en el Escritorio
carpeta = Path.home() / "Desktop" / "Cobertura_lexica"

# Archivos que se generan al final
archivo_excel = carpeta / "resultados_cobertura_lexica.xlsx"
archivo_grafico = carpeta / "curva_crecimiento_vocabulario.png"

SEMILLA = 42   # para que el orden aleatorio se pueda repetir

# Lee un .txt y devuelve la lista de palabras en minúscula
def leer_documento(ruta):
    # Se prueban varias codificaciones hasta que una funcione
    texto = None
    for codificacion in ["utf-8", "utf-8-sig", "cp1252", "latin-1"]:
        try:
            texto = ruta.read_text(encoding=codificacion)
            break
        except UnicodeDecodeError:
            texto = None

    if texto is None:
        raise ValueError(f"No se pudo leer el archivo {ruta.name}")

    # Solo letras (con tildes y ñ); acepta apóstrofo interno, sin números ni guiones bajos
    palabras = re.findall(
        r"[^\W\d_]+(?:['’][^\W\d_]+)?",
        texto.casefold(),
        flags=re.UNICODE
    )

    return palabras


# Ajusta la Ley de Heaps (V = K * N^beta) con una regresión lineal en logaritmos
def calcular_heaps(tokens, tipos):
    log_n = []
    log_v = []

    # Solo valores positivos, porque el logaritmo no existe para 0
    for n, v in zip(tokens, tipos):
        if n > 0 and v > 0:
            log_n.append(math.log(n))
            log_v.append(math.log(v))

    # Con menos de 2 puntos no se puede ajustar una recta
    if len(log_n) < 2:
        return None, None

    media_n = sum(log_n) / len(log_n)
    media_v = sum(log_v) / len(log_v)

    divisor = sum((valor - media_n) ** 2 for valor in log_n)

    if divisor == 0:
        return None, None

    # Pendiente de la recta = beta
    beta = sum(
        (dn - media_n) * (dv - media_v)
        for dn, dv in zip(log_n, log_v)
    ) / divisor

    # K sale de despejar el intercepto
    k = math.exp(media_v - beta * media_n)

    return k, beta


def procesar_corpus():

    if not carpeta.exists():
        print(f"No se encontró la carpeta: {carpeta}")
        return

    # Primero alfabético, para partir de una lista estable en cualquier computadora
    documentos = sorted(carpeta.glob("*.txt"))

    if not documentos:
        print("No se encontraron archivos TXT.")
        return

    # Luego se mezcla con semilla fija, así el orden no depende de los nombres de archivo
    random.Random(SEMILLA).shuffle(documentos)

    palabras_corpus = set()     # vocabulario acumulado del corpus
    tokens_total = 0
    resultados = []

    print(f"\nDocumentos encontrados: {len(documentos)}\n")

    # Se procesan en el orden aleatorio
    for numero, documento in enumerate(documentos, start=1):

        palabras = leer_documento(documento)
        vocabulario = set(palabras)

        # Palabras que aparecen por primera vez
        nuevas = vocabulario - palabras_corpus

        tokens = len(palabras)
        tipos = len(vocabulario)

        tokens_total += tokens
        palabras_corpus.update(vocabulario)

        tipos_total = len(palabras_corpus)

        # Qué parte del vocabulario acumulado es nueva con este documento
        porcentaje = (
            len(nuevas) / tipos_total * 100
            if tipos_total else 0
        )

        resultados.append({
            "Documento": documento.name,
            "Numero": numero,
            "Tokens": tokens,
            "Tokens_acumulados": tokens_total,
            "Tipos": tipos,
            "Tipos_nuevos": len(nuevas),
            "Tipos_acumulados": tipos_total,
            "Porcentaje_nuevo": round(porcentaje, 2)
        })

        print(
            f"{numero}. {documento.name} | "
            f"Tokens: {tokens} | "
            f"Palabras nuevas: {len(nuevas)}"
        )

    datos = pd.DataFrame(resultados)

    # Ajuste de la Ley de Heaps sobre la curva acumulada
    k, beta = calcular_heaps(
        datos["Tokens_acumulados"],
        datos["Tipos_acumulados"]
    )

    # Resumen general
    resumen = pd.DataFrame({
        "Indicador": [
            "Documentos procesados",
            "Total de tokens",
            "Total de tipos léxicos",
            "Parámetro K",
            "Parámetro beta",
            "Semilla del orden aleatorio"
        ],
        "Resultado": [
            len(documentos),
            tokens_total,
            len(palabras_corpus),
            k,
            beta,
            SEMILLA
        ]
    })

    # Guardar los resultados en un Excel con dos hojas
    with pd.ExcelWriter(archivo_excel, engine="openpyxl") as excel:
        datos.to_excel(
            excel,
            sheet_name="Documentos",
            index=False
        )

        resumen.to_excel(
            excel,
            sheet_name="Resumen",
            index=False
        )

    # Gráfica: crecimiento del vocabulario
    plt.figure(figsize=(10, 6))

    # Curva observada
    plt.plot(
        datos["Tokens_acumulados"],
        datos["Tipos_acumulados"],
        marker="o",
        markersize=4,
        linewidth=1.8,
        label="Vocabulario observado (orden aleatorio)"
    )

    # Curva teórica de Heaps, solo si se pudo ajustar
    if k is not None:

        valores_heaps = [
            k * (n ** beta)
            for n in datos["Tokens_acumulados"]
        ]

        plt.plot(
            datos["Tokens_acumulados"],
            valores_heaps,
            linestyle="--",
            label=f"Ley de Heaps (K={k:.3f}, β={beta:.3f})"
        )

    plt.xlabel("Tokens acumulados")
    plt.ylabel("Tipos léxicos acumulados")
    plt.title("Crecimiento del vocabulario del corpus")

    plt.legend()
    plt.grid(alpha=0.25)
    plt.tight_layout()

    plt.savefig(
        archivo_grafico,
        dpi=300,
        bbox_inches="tight"
    )

    plt.close()

    # Resumen en consola
    print("\nResultados:")
    print(f"Documentos: {len(documentos)}")
    print(f"Tokens: {tokens_total}")
    print(f"Tipos léxicos: {len(palabras_corpus)}")

    if k is not None:
        print(f"K: {k:.4f}")
        print(f"Beta: {beta:.4f}")

    print("\nArchivos guardados:")
    print(archivo_excel)
    print(archivo_grafico)


if __name__ == "__main__":
    procesar_corpus()