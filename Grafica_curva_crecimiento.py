# ---------------Instalar de Forma Previa------------------
# python -m pip install pandas openpyxl plotly


import re
import math
import random
import pandas as pd
import plotly.graph_objects as go
from pathlib import Path


# ---------- Configuración general ----------
carpeta = Path.home() / "Documents" / "Adicionales" / "3 Corpus Generado" / "3.5_Cobertura_Lexica_80"

archivo_excel = carpeta / "resultados_cobertura_lexica.xlsx"
archivo_html = carpeta / "curva_crecimiento_vocabulario.html"

SEMILLA = 59

COLOR_OBSERVADO = "#1f77b4"
COLOR_HEAPS = "#ff7f0e"


def leer_documento(ruta):
    texto = None
    for codificacion in ["utf-8", "utf-8-sig", "cp1252", "latin-1"]:
        try:
            texto = ruta.read_text(encoding=codificacion)
            break
        except UnicodeDecodeError:
            texto = None

    if texto is None:
        raise ValueError(f"No se pudo leer el archivo {ruta.name}")

    palabras = re.findall(
        r"[^\W\d_]+(?:['’][^\W\d_]+)?",
        texto.casefold(),
        flags=re.UNICODE
    )
    return palabras


def calcular_heaps(tokens, tipos):
    log_n = []
    log_v = []

    for n, v in zip(tokens, tipos):
        if n > 0 and v > 0:
            log_n.append(math.log(n))
            log_v.append(math.log(v))

    if len(log_n) < 2:
        return None, None

    media_n = sum(log_n) / len(log_n)
    media_v = sum(log_v) / len(log_v)

    divisor = sum((valor - media_n) ** 2 for valor in log_n)
    if divisor == 0:
        return None, None

    beta = sum(
        (dn - media_n) * (dv - media_v)
        for dn, dv in zip(log_n, log_v)
    ) / divisor

    k = math.exp(media_v - beta * media_n)
    return k, beta


def grafico_interactivo(datos, k, beta):
    fig = go.Figure()

    fig.add_trace(go.Scatter(
        x=datos["Tokens_acumulados"],
        y=datos["Tipos_acumulados"],
        mode="lines+markers",
        name="Vocabulario observado (orden aleatorio)",
        line=dict(color=COLOR_OBSERVADO, width=1.8),
        marker=dict(color=COLOR_OBSERVADO, size=6),
        customdata=datos[["Documento", "Numero", "Tipos_nuevos"]],
        hovertemplate=(
            "Documento %{customdata[1]}: %{customdata[0]}<br>"
            "Tokens acumulados: %{x:,}<br>"
            "Tipos acumulados: %{y:,}<br>"
            "Tipos nuevos: %{customdata[2]}<extra></extra>"
        )
    ))

    if k is not None:
        fig.add_trace(go.Scatter(
            x=datos["Tokens_acumulados"],
            y=[k * (n ** beta) for n in datos["Tokens_acumulados"]],
            mode="lines",
            line=dict(color=COLOR_HEAPS, dash="dash", width=1.8),
            name=f"Ley de Heaps (K={k:.3f}, β={beta:.3f})",
            hovertemplate=(
                "Heaps<br>Tokens: %{x:,}<br>"
                "Tipos estimados: %{y:,.0f}<extra></extra>"
            )
        ))

    fig.update_layout(
        title="Crecimiento del vocabulario del corpus",
        xaxis_title="Tokens acumulados",
        yaxis_title="Tipos léxicos acumulados",
        template="plotly_white",
        hovermode="closest",
        legend=dict(
            x=0.02, y=0.98,
            xanchor="left", yanchor="top",
            bgcolor="rgba(255,255,255,0.9)",
            bordercolor="#888888",
            borderwidth=1
        ),
        xaxis=dict(gridcolor="rgba(0,0,0,0.15)"),
        yaxis=dict(gridcolor="rgba(0,0,0,0.15)")
    )

    fig.write_html(archivo_html, include_plotlyjs=True)

def texto_celda(palabras, limite=32000):
    # Excel admite como máximo 32 767 caracteres por celda
    texto = ", ".join(sorted(palabras))
    if len(texto) > limite:
        texto = texto[:limite] + " ... [recortado]"
    return texto

def procesar_corpus():

    if not carpeta.exists():
        print(f"No se encontró la carpeta: {carpeta}")
        return

    documentos = sorted(carpeta.glob("*.txt"))

    if not documentos:
        print("No se encontraron archivos TXT.")
        return

    random.Random(SEMILLA).shuffle(documentos)

    palabras_corpus = set()
    tokens_total = 0
    resultados = []

    print(f"\nDocumentos encontrados: {len(documentos)}\n")

    for numero, documento in enumerate(documentos, start=1):

        palabras = leer_documento(documento)
        vocabulario = set(palabras)
        nuevas = vocabulario - palabras_corpus

        tokens = len(palabras)
        tipos = len(vocabulario)

        tokens_total += tokens
        palabras_corpus.update(vocabulario)
        tipos_total = len(palabras_corpus)

        porcentaje = len(nuevas) / tipos_total * 100 if tipos_total else 0

        resultados.append({
            "Documento": documento.name,
            "Numero": numero,
            "Tokens": tokens,
            "Tokens_acumulados": tokens_total,
            "Tipos": tipos,
            "Tipos_nuevos": len(nuevas),
            "Tipos_acumulados": tipos_total,
            "Porcentaje_nuevo": round(porcentaje, 2),
            "Palabras_nuevas": texto_celda(nuevas)
        })

        print(
            f"{numero}. {documento.name} | "
            f"Tokens: {tokens} | "
            f"Palabras nuevas: {len(nuevas)}"
        )

    datos = pd.DataFrame(resultados)

    k, beta = calcular_heaps(
        datos["Tokens_acumulados"],
        datos["Tipos_acumulados"]
    )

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

    with pd.ExcelWriter(archivo_excel, engine="openpyxl") as excel:
        datos.to_excel(excel, sheet_name="Documentos", index=False)
        resumen.to_excel(excel, sheet_name="Resumen", index=False)

    grafico_interactivo(datos, k, beta)

    print("\nResultados:")
    print(f"Documentos: {len(documentos)}")
    print(f"Tokens: {tokens_total}")
    print(f"Tipos léxicos: {len(palabras_corpus)}")

    if k is not None:
        print(f"K: {k:.4f}")
        print(f"Beta: {beta:.4f}")

    print("\nArchivos guardados:")
    print(archivo_excel)
    print(archivo_html)


if __name__ == "__main__":
    procesar_corpus()