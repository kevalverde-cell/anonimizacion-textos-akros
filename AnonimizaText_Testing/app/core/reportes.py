# app/core/reportes.py
"""Excel de resultados detallados e informe PDF de la evaluación comparativa"""
import os
import re

from app.core.metricas import calcular_prf


# --------------------------------utilidades-------------------------------- 
def _t(segundos):
    # menos de un minuto va en segundos, con coma decimal
    if segundos < 60:
        return f"{segundos:.2f} s".replace(".", ",")
    return f"{int(segundos // 60)} min {int(segundos % 60)} s"


def _nombre_hoja(nombre, usados):
    # Excel no deja ciertos símbolos y corta el nombre a 31 caracteres
    base = re.sub(r"[\[\]:*?/\\]", "", nombre).strip()[:28] or "Solucion"
    hoja, contador = base, 2
    while hoja in usados:
        hoja = f"{base[:25]}_{contador}"
        contador += 1
    usados.add(hoja)
    return hoja


def _filas_historial(datos):
    # resultados guardados de soluciones que no se ejecutaron ahora
    nombres_actuales = {s["nombre"] for s in datos["soluciones"]}
    filas = []
    for nombre, guardado in (datos.get("historial") or {}).items():
        if nombre in nombres_actuales:
            continue
        precision, recall, f1 = calcular_prf(guardado["tp"], guardado["fp"], guardado["fn"])
        docs = guardado.get("docs", 0)
        tiempo = guardado.get("tiempo", 0.0)
        filas.append({
            "nombre": nombre, "historial": guardado.get("fecha", ""),
            "precision": precision, "recall": recall, "f1": f1,
            "tp": guardado["tp"], "fp": guardado["fp"], "fn": guardado["fn"],
            "parciales": 0, "docs": docs,
            "tiempo_total": tiempo,
            "tiempo_medio": (tiempo / docs) if docs else 0.0,
        })
    return filas


def _id_evaluacion(datos):
    return "EVAL-" + datos["fecha_fin"].strftime("%Y-%m-%d-%H%M")


# -------------------------------Excel--------------------------------- 
def exportar_excel(ruta, datos):
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference
    from openpyxl.formatting.rule import ColorScaleRule
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    AZUL, GRIS = "1F3864", "F2F2F2"
    letra_blanca = Font(bold=True, color="FFFFFF")
    colores_estado = {
        "Detectada (anotada)": "E6F4EA",
        "Detectada (no anotada)": "FFF4E0",
        "Anotada no detectada": "FDE8E8",
    }

    def relleno(color):
        return PatternFill("solid", start_color=color, end_color=color)

    libro = Workbook()
    resumen = libro.active
    resumen.title = "Resumen"
    resumen.sheet_view.showGridLines = False

    # título
    resumen.merge_cells("A1:L1")
    resumen["A1"] = "AnonimizaText Testing · Resultados detallados"
    resumen["A1"].font = Font(size=16, bold=True, color="FFFFFF")
    resumen["A1"].fill = relleno(AZUL)
    resumen["A1"].alignment = Alignment(vertical="center", indent=1)
    resumen.row_dimensions[1].height = 30

    # datos generales
    informacion = [
        ("ID de evaluación", _id_evaluacion(datos)),
        ("Fecha", f'{datos["fecha_inicio"]:%d/%m/%Y %H:%M} a {datos["fecha_fin"]:%H:%M}'),
        ("Parejas evaluadas", f'{datos["n_evaluables"]} de {datos["n_originales"]} originales'),
        ("Entidades de referencia", datos["entidades"]),
        ("Carpetas", f'Originales: {datos["ruta_orig"]}  |  Anotados: {datos["ruta_anot"]}'),
    ]
    for fila, (titulo, valor) in enumerate(informacion, start=3):
        resumen.cell(fila, 1, titulo).font = Font(bold=True)
        resumen.cell(fila, 2, valor)

    # tabla con una fila por solución
    encabezados = ["Solución", "Tipo", "Precision", "Recall", "F1-Score", "Tiempo total (s)",
                   "Tiempo medio (s)", "Documentos", "Detectadas y anotadas",
                   "Detección parcial", "Anotadas no detectadas", "Detectadas no anotadas"]
    fila_encabezado = 9
    for columna, texto in enumerate(encabezados, start=1):
        celda = resumen.cell(fila_encabezado, columna, texto)
        celda.font, celda.fill = letra_blanca, relleno(AZUL)
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    resumen.row_dimensions[fila_encabezado].height = 32

    filas = list(datos["soluciones"]) + _filas_historial(datos)
    for fila, solucion in enumerate(filas, start=fila_encabezado + 1):
        if solucion.get("historial"):
            tipo = f'Última evaluación guardada {solucion["historial"]}'
        else:
            tipo = "Medida en esta evaluación"

        valores = [solucion["nombre"], tipo, solucion["precision"], solucion["recall"],
                   solucion["f1"], round(solucion["tiempo_total"], 2),
                   round(solucion["tiempo_medio"], 3), solucion["docs"],
                   solucion["tp"], solucion.get("parciales", 0), solucion["fn"], solucion["fp"]]
        for columna, valor in enumerate(valores, start=1):
            celda = resumen.cell(fila, columna, valor)
            if columna in (3, 4, 5):
                celda.number_format = "0.000"

    ultima_fila = fila_encabezado + len(filas)

    # colores rojo, amarillo y verde en Precision, Recall y F1
    for columna in "CDE":
        resumen.conditional_formatting.add(
            f"{columna}{fila_encabezado + 1}:{columna}{ultima_fila}",
            ColorScaleRule(start_type="num", start_value=0, start_color="F8696B",
                           mid_type="num", mid_value=0.5, mid_color="FFEB84",
                           end_type="num", end_value=1, end_color="63BE7B"))

    anchos = [34, 34, 11, 11, 11, 14, 14, 12, 14, 12, 14, 14]
    for columna, ancho in enumerate(anchos, start=1):
        resumen.column_dimensions[get_column_letter(columna)].width = ancho

    # gráfico de barras
    grafico = BarChart()
    grafico.type, grafico.grouping = "col", "clustered"
    grafico.title, grafico.y_axis.title = "Precision, Recall y F1-Score", "Valor"
    grafico.y_axis.scaling.min, grafico.y_axis.scaling.max = 0, 1
    grafico.add_data(Reference(resumen, min_col=3, max_col=5,
                               min_row=fila_encabezado, max_row=ultima_fila),
                     titles_from_data=True)
    grafico.set_categories(Reference(resumen, min_col=1,
                                     min_row=fila_encabezado + 1, max_row=ultima_fila))
    grafico.height, grafico.width = 8.5, 20
    resumen.add_chart(grafico, f"A{ultima_fila + 3}")

    # una hoja de detalle por solución
    nombres_usados = {"Resumen"}
    for solucion in datos["soluciones"]:
        hoja = libro.create_sheet(_nombre_hoja(solucion["nombre"], nombres_usados))

        titulos = ["Documento", "Estado", "Palabra original", "Reemplazo", "Veces aplicado"]
        for columna, texto in enumerate(titulos, start=1):
            celda = hoja.cell(1, columna, texto)
            celda.font, celda.fill = letra_blanca, relleno(AZUL)

        fila = 2
        resumen_por_documento = []
        for archivo in sorted(solucion["detalle"]):
            detalle = solucion["detalle"][archivo]
            n_anotadas = n_no_anotadas = 0

            for deteccion in detalle["detecciones"]:
                if deteccion["anotada"]:
                    estado = "Detectada (anotada)"
                    n_anotadas += 1
                else:
                    estado = "Detectada (no anotada)"
                    n_no_anotadas += 1
                valores = [archivo, estado, deteccion["original"],
                           deteccion["reemplazo"], deteccion["aplicado"]]
                for columna, valor in enumerate(valores, start=1):
                    hoja.cell(fila, columna, valor).fill = relleno(colores_estado[estado])
                fila += 1

            for texto in detalle["no_detectadas"]:
                valores = [archivo, "Anotada no detectada", texto, "", ""]
                for columna, valor in enumerate(valores, start=1):
                    hoja.cell(fila, columna, valor).fill = relleno(
                        colores_estado["Anotada no detectada"])
                fila += 1

            resumen_por_documento.append(
                (archivo, n_anotadas, len(detalle["no_detectadas"]), n_no_anotadas))

        hoja.freeze_panes = "A2"
        hoja.auto_filter.ref = f"A1:E{max(fila - 1, 1)}"
        for columna, ancho in zip("ABCDE", (30, 24, 34, 28, 14)):
            hoja.column_dimensions[columna].width = ancho

        # resumen por documento, a la derecha del detalle
        titulos_resumen = ["Documento", "Detectadas y anotadas", "Anotadas no detectadas",
                           "Detectadas no anotadas"]
        for columna, texto in enumerate(titulos_resumen, start=7):
            celda = hoja.cell(1, columna, texto)
            celda.font, celda.fill = letra_blanca, relleno("2E75B6")
            celda.alignment = Alignment(wrap_text=True, horizontal="center")
            hoja.column_dimensions[get_column_letter(columna)].width = 22
        for fila_resumen, datos_documento in enumerate(resumen_por_documento, start=2):
            for columna, valor in enumerate(datos_documento, start=7):
                hoja.cell(fila_resumen, columna, valor).fill = relleno(GRIS)

    libro.save(ruta)
    return ruta


def _normalizar_tiempos(datos):
    # el tiempo medio se calcula como total entre documentos procesados
    for solucion in datos["soluciones"]:
        docs = solucion.get("docs", 0)
        solucion["tiempo_medio"] = (solucion["tiempo_total"] / docs) if docs else 0.0


# ------------------------------PDF---------------------------------- 
def generar_pdf(ruta, datos):
    _normalizar_tiempos(datos)

    from reportlab.graphics.charts.barcharts import VerticalBarChart
    from reportlab.graphics.charts.legends import Legend
    from reportlab.graphics.shapes import Drawing
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import (PageBreak, Paragraph, SimpleDocTemplate, Spacer,
                                    Table, TableStyle)

    azul = colors.HexColor("#1F3864")
    gris = colors.HexColor("#F2F2F2")

    estilos = getSampleStyleSheet()
    estilo_normal = ParagraphStyle("n", parent=estilos["Normal"], fontSize=9, leading=12)
    estilo_chico = ParagraphStyle("c", parent=estilo_normal, fontSize=8, leading=10)
    estilo_titulo = ParagraphStyle("h1", parent=estilos["Heading1"], fontSize=20,
                                   textColor=azul)
    estilo_seccion = ParagraphStyle("h2", parent=estilos["Heading2"], fontSize=13,
                                    textColor=azul, spaceBefore=10, spaceAfter=4)

    def parrafo(texto, estilo=estilo_normal):
        return Paragraph(str(texto), estilo)

    def tabla(filas, anchos=None, con_encabezado=True):
        celdas = [[parrafo(c, estilo_chico) if isinstance(c, str) else c for c in fila]
                  for fila in filas]
        tabla_pdf = Table(celdas, colWidths=anchos, repeatRows=1 if con_encabezado else 0)
        estilo = [("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#BFBFBF")),
                  ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                  ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, gris])]
        if con_encabezado:
            estilo += [("BACKGROUND", (0, 0), (-1, 0), azul),
                       ("TEXTCOLOR", (0, 0), (-1, 0), colors.white)]
        tabla_pdf.setStyle(TableStyle(estilo))
        return tabla_pdf

    def encabezado(texto):
        return Paragraph(f'<font color="white"><b>{texto}</b></font>', estilo_chico)

    def nombre_visible(solucion):
        # los resultados de otras ejecuciones llevan su fecha
        if solucion.get("historial"):
            return solucion["nombre"] + f' (última evaluación guardada {solucion["historial"]})'
        return solucion["nombre"]

    soluciones = datos["soluciones"]
    del_historial = _filas_historial(datos)
    todas = soluciones + del_historial
    n_completadas = sum(s["docs"] for s in soluciones)
    n_previstas = datos["n_evaluables"] * len(soluciones)
    id_evaluacion = _id_evaluacion(datos)

    def dibujar_pagina(canvas, documento_pdf):
        # franja azul de arriba y pie de página
        canvas.saveState()
        ancho, alto = A4
        canvas.setFillColor(azul)
        canvas.rect(0, alto - 1.3 * cm, ancho, 1.3 * cm, fill=1, stroke=0)
        canvas.setFillColor(colors.white)
        canvas.setFont("Helvetica-Bold", 10)
        canvas.drawString(1.5 * cm, alto - 0.8 * cm, "AnonimizaText Testing")
        canvas.setFont("Helvetica", 8)
        canvas.drawRightString(ancho - 1.5 * cm, alto - 0.8 * cm,
                               f"{id_evaluacion} · {datos['fecha_fin']:%d/%m/%Y %H:%M}")
        canvas.setFillColor(colors.grey)
        canvas.drawString(1.5 * cm, 1.0 * cm,
                          "Prototipo académico · Universidad Tecnológica ECOTEC · "
                          "Procesamiento local")
        canvas.drawRightString(ancho - 1.5 * cm, 1.0 * cm, f"Página {documento_pdf.page}")
        canvas.restoreState()

    plantilla = SimpleDocTemplate(
        ruta, pagesize=A4, leftMargin=1.5 * cm, rightMargin=1.5 * cm,
        topMargin=2.0 * cm, bottomMargin=1.8 * cm,
        title="Informe de evaluación comparativa")
    contenido = []

    # ---------------- página 1: resumen
    contenido += [parrafo("Informe de evaluación comparativa", estilo_titulo),
                  parrafo("Comparación de soluciones de anonimización de texto"),
                  Spacer(1, 8)]
    contenido.append(tabla([
        ["Fecha de evaluación",
         f'{datos["fecha_inicio"]:%d/%m/%Y · %H:%M} a {datos["fecha_fin"]:%H:%M}'],
        ["Documentos evaluados",
         f'{datos["n_evaluables"]} emparejados de {datos["n_originales"]} originales'],
        ["Entidades de referencia", str(datos["entidades"])],
        ["Soluciones evaluadas", ", ".join(s["nombre"] for s in soluciones)],
        ["Ejecuciones",
         f"{n_previstas} previstas · {n_completadas} completadas · "
         f"{max(n_previstas - n_completadas, 0)} con error"],
        ["Límites de la prueba", "Formatos PDF, DOCX, TXT y EML"],
    ], [5 * cm, 12.5 * cm], con_encabezado=False))

    contenido.append(parrafo("Resultados principales", estilo_seccion))
    for solucion in todas:
        tabla_resultado = tabla(
            [[encabezado("Solución"), encabezado("Precision"), encabezado("Recall"),
              encabezado("F1-Score"), encabezado("Tiempo medio por documento")],
             [nombre_visible(solucion), f'{solucion["precision"]:.3f}',
              f'{solucion["recall"]:.3f}', f'{solucion["f1"]:.3f}',
              _t(solucion["tiempo_medio"])]],
            [6.2 * cm, 2.4 * cm, 2.4 * cm, 2.4 * cm, 4.1 * cm])
        contenido += [tabla_resultado, Spacer(1, 5)]

    contenido.append(parrafo("Conclusión comparativa", estilo_seccion))
    if todas:
        mejor = max(todas, key=lambda s: s["f1"])
        contenido.append(parrafo(
            f'{mejor["nombre"]} obtuvo el mayor F1-Score ({mejor["f1"]:.3f}). '
            "Revisa Precision, Recall y el tiempo de ejecución para el análisis completo"))

    contenido.append(parrafo("Limitaciones", estilo_seccion))
    contenido.append(parrafo(
        "Los resultados dependen del corpus y de la calidad de las anotaciones de "
        "referencia. Una detección marcada como «Detectada, no anotada» puede deberse "
        "también a una omisión en la anotación, por eso conviene revisarla a mano. "
        "Las detecciones se sacan comparando el texto antes y después de anonimizar"))
    contenido.append(PageBreak())

    # ---------------- página 2: configuración, soluciones y corpus
    contenido.append(parrafo("1. Configuración de la evaluación", estilo_seccion))
    contenido.append(tabla([
        [encabezado("Elemento"), encabezado("Ruta o valor"), encabezado("Estado")],
        ["Documentos originales", datos["ruta_orig"], f'{datos["n_originales"]} archivos'],
        ["Anotaciones de referencia", datos["ruta_anot"],
         f'{datos["n_evaluables"]} parejas con palabras marcadas · '
         f'{datos["entidades"]} anotaciones'],
        ["Carpeta de salida", datos["ruta_sal"], f"{len(soluciones)} subcarpeta(s)"],
    ], [4 * cm, 7 * cm, 6.5 * cm]))

    excluidos = datos["excluidos"]
    contenido.append(Spacer(1, 4))
    contenido.append(parrafo(
        f'Excluidos de la evaluación: {len(excluidos["pareja_sin_marcas"])} con pareja de '
        f'anotaciones pero sin palabras marcadas, {len(excluidos["sin_pareja"])} sin pareja '
        f'de anotaciones y {len(excluidos["sin_texto"])} sin texto extraíble'))

    contenido.append(parrafo("2. Soluciones evaluadas", estilo_seccion))
    filas = [[encabezado("Solución"), encabezado("Creador"), encabezado("Ejecuciones")]]
    for solucion in soluciones:
        filas.append([solucion["nombre"], solucion.get("creador") or "Por definir",
                      str(solucion["docs"])])
    contenido.append(tabla(filas, [7 * cm, 6 * cm, 4.5 * cm]))
    contenido.append(parrafo(
        f'Ejecuciones: {datos["n_evaluables"]} documentos × {len(soluciones)} '
        f"soluciones = {n_previstas}", estilo_chico))

    contenido.append(parrafo("3. Corpus", estilo_seccion))
    contenido.append(tabla([[encabezado("Documentos"), encabezado("Entidades anotadas")],
                            [str(datos["n_evaluables"]), str(datos["entidades"])]],
                           [8.7 * cm, 8.8 * cm]))
    contenido.append(PageBreak())

    # ---------------- página 3: métricas
    contenido.append(parrafo("4. Métricas", estilo_seccion))
    filas = [[encabezado("Solución"), encabezado("Precision"), encabezado("Recall"),
              encabezado("F1-Score"), encabezado("Tiempo medio"), encabezado("Tiempo total")]]
    for solucion in todas:
        etiqueta = solucion["nombre"] + (" (guardada)" if solucion.get("historial") else "")
        filas.append([etiqueta, f'{solucion["precision"]:.3f}', f'{solucion["recall"]:.3f}',
                      f'{solucion["f1"]:.3f}', _t(solucion["tiempo_medio"]),
                      _t(solucion["tiempo_total"])])
    contenido.append(tabla(filas, [5.7 * cm, 2.3 * cm, 2.3 * cm, 2.3 * cm, 2.4 * cm, 2.5 * cm]))
    if del_historial:
        contenido.append(parrafo(
            "Las filas «guardada» son los últimos resultados almacenados de "
            "soluciones que no se ejecutaron en esta evaluación", estilo_chico))

    if todas:
        dibujo = Drawing(480, 210)
        grafico = VerticalBarChart()
        grafico.x, grafico.y, grafico.width, grafico.height = 40, 40, 400, 140
        grafico.data = [[s["precision"] for s in todas],
                        [s["recall"] for s in todas],
                        [s["f1"] for s in todas]]
        grafico.categoryAxis.categoryNames = [s["nombre"][:22] for s in todas]
        grafico.categoryAxis.labels.fontSize = 7
        grafico.valueAxis.valueMin = 0
        grafico.valueAxis.valueMax = 1
        grafico.valueAxis.valueStep = 0.25
        grafico.bars[0].fillColor = colors.HexColor("#2E75B6")
        grafico.bars[1].fillColor = colors.HexColor("#70AD47")
        grafico.bars[2].fillColor = colors.HexColor("#ED7D31")

        leyenda = Legend()
        leyenda.x, leyenda.y, leyenda.fontSize = 150, 205, 8
        leyenda.alignment, leyenda.columnMaximum = "right", 1
        leyenda.colorNamePairs = [(grafico.bars[0].fillColor, "Precision"),
                                  (grafico.bars[1].fillColor, "Recall"),
                                  (grafico.bars[2].fillColor, "F1-Score")]
        dibujo.add(grafico)
        dibujo.add(leyenda)
        contenido += [Spacer(1, 6), dibujo]

    contenido.append(parrafo("5. Resultados de la comparación", estilo_seccion))
    contenido.append(parrafo(
        "Conteo de entidades según lo anotado y lo detectado por cada solución",
        estilo_chico))
    filas = [[encabezado("Solución"), encabezado("Detectadas y anotadas"),
              encabezado("Detección parcial"), encabezado("Anotadas, no detectadas"),
              encabezado("Detectadas, no anotadas")]]
    for solucion in todas:
        filas.append([solucion["nombre"], str(solucion["tp"]),
                      str(solucion.get("parciales", 0)), str(solucion["fn"]),
                      str(solucion["fp"])])
    contenido.append(tabla(filas, [5.5 * cm, 3 * cm, 2.8 * cm, 3.2 * cm, 3 * cm]))
    contenido.append(PageBreak())

    # ---------------- página 4: ejemplos, ejecuciones y archivos
    contenido.append(parrafo("6. Ejemplos de errores", estilo_seccion))
    contenido.append(parrafo(
        "Algunos casos de muestra, el listado completo está en el Excel detallado",
        estilo_chico))

    ejemplos = []
    for solucion in soluciones:
        for archivo in sorted(solucion["detalle"]):
            detalle = solucion["detalle"][archivo]
            for texto in detalle["no_detectadas"][:2]:
                ejemplos.append([archivo, texto, solucion["nombre"], "Anotada, no detectada"])
            no_anotadas = [d for d in detalle["detecciones"] if not d["anotada"]]
            for deteccion in no_anotadas[:1]:
                ejemplos.append([archivo, deteccion["original"], solucion["nombre"],
                                 "Detectada, no anotada"])
    if ejemplos:
        contenido.append(tabla(
            [[encabezado("Documento"), encabezado("Palabra o entidad"),
              encabezado("Solución"), encabezado("Resultado")]] + ejemplos[:10],
            [4.2 * cm, 5 * cm, 4.3 * cm, 4 * cm]))
    else:
        contenido.append(parrafo("No hay ejemplos de error disponibles"))

    contenido.append(parrafo("7. Registro de ejecuciones", estilo_seccion))
    filas = [[encabezado("Solución"), encabezado("Correctas"), encabezado("Con error"),
              encabezado("Detalle")]]
    for solucion in soluciones:
        con_error = max(datos["n_evaluables"] - solucion["docs"], 0)
        filas.append([solucion["nombre"], str(solucion["docs"]), str(con_error),
                      "Ver avisos" if con_error else "—"])
    contenido.append(tabla(filas, [6 * cm, 2.5 * cm, 2.5 * cm, 6.5 * cm]))
    for advertencia in datos.get("advertencias", [])[:3]:
        contenido.append(parrafo(advertencia.replace("\n", " ")[:300], estilo_chico))

    contenido.append(parrafo("8. Archivos generados", estilo_seccion))
    filas = [[encabezado("Archivo o carpeta"), encabezado("Contenido")]]
    for solucion in soluciones:
        carpeta = re.sub(r'[<>:"/\\|?*]', "_", solucion["nombre"])
        filas.append([os.path.join(datos["ruta_sal"], carpeta) + "\\",
                      f'{solucion["docs"]} documentos recreados + detecciones.csv'])
    filas.append([f'Resultados_detallados_{datos["fecha_fin"]:%Y-%m-%d}.xlsx',
                  "Comparación palabra por palabra"])
    filas.append([os.path.basename(ruta), "Este informe"])
    contenido.append(tabla(filas, [10 * cm, 7.5 * cm]))

    plantilla.build(contenido, onFirstPage=dibujar_pagina, onLaterPages=dibujar_pagina)
    return ruta