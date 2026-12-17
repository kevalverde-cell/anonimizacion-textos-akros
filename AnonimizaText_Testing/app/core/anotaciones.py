# app/core/anotaciones.py
import html
import re
from email import message_from_binary_file
from email.header import decode_header, make_header

from docx import Document

try:
    import pymupdf
except ImportError:
    pymupdf = None


def _normalizar(texto):
    # Junta espacios y saltos de línea seguidos en un solo espacio
    return re.sub(r"\s+", " ", texto).strip()


# ---------- TXT: **dato** ----------
def anotaciones_txt(ruta, texto):
    """Devuelve (palabras, texto_limpio). Solo toma lo que está entre ** **."""
    patron = re.compile(r"\*\*([^*\n]+?)\*\*")
    palabras = [_normalizar(m) for m in patron.findall(texto)]
    return palabras, patron.sub(r"\1", texto)


# ---------- EML: <mark>dato</mark> ----------
PATRON_MARK = re.compile(r"<mark\b[^>]*>(.*?)</mark\s*>", re.S | re.I)
PATRON_SALTO = re.compile(r"<\s*/?\s*(br|p|div|li|tr|td|th|h[1-6])\b[^>]*>", re.I)
PATRON_ETIQUETA = re.compile(r"<[^>]+>")


def _texto_parte(parte):
    """Lee el texto de una parte del correo probando varias codificaciones."""
    contenido = parte.get_payload(decode=True)
    if contenido is None:
        return ""
    for codificacion in (parte.get_content_charset(), "utf-8", "cp1252", "latin-1"):
        if not codificacion:
            continue
        try:
            return contenido.decode(codificacion)
        except (LookupError, UnicodeDecodeError):
            continue
    return contenido.decode("utf-8", errors="replace")


def _marcas_en(texto):
    # Algunos correos traen las etiquetas escapadas (&lt;mark&gt;)
    if re.search(r"&lt;\s*/?\s*mark", texto, re.I):
        texto = html.unescape(texto)

    encontradas = []
    for fragmento in PATRON_MARK.findall(texto):
        sin_etiquetas = PATRON_ETIQUETA.sub("", PATRON_SALTO.sub(" ", fragmento))
        limpio = _normalizar(html.unescape(sin_etiquetas))
        if limpio:
            encontradas.append(limpio)
    return encontradas


def _decodificar_cabecera(valor):
    try:
        return str(make_header(decode_header(valor)))
    except Exception:
        return str(valor)


def anotaciones_eml(ruta):
    """Devuelve lo que está dentro de <mark>…</mark> (asunto, remitentes y cuerpo)."""
    with open(ruta, "rb") as archivo:
        mensaje = message_from_binary_file(archivo)

    marcas_cabeceras = []
    for nombre in ("Subject", "From", "To", "Cc"):
        valor = mensaje.get(nombre)
        if valor:
            marcas_cabeceras += _marcas_en(_decodificar_cabecera(valor))

    marcas_por_parte = []
    for parte in mensaje.walk():
        if parte.is_multipart() or parte.get_content_maintype() != "text":
            continue
        if parte.get_filename():  # se saltan los adjuntos de texto
            continue
        marcas = _marcas_en(_texto_parte(parte))
        if marcas:
            marcas_por_parte.append(marcas)

    # Si el correo trae versión en texto y en HTML con las mismas marcas,
    # se queda con la que tenga más para no repetirlas
    marcas_cuerpo = max(marcas_por_parte, key=len) if marcas_por_parte else []
    return marcas_cabeceras + marcas_cuerpo


# ---------- DOCX: resaltado o subrayado ----------
def anotaciones_docx(ruta, incluir_subrayado=True):
    documento = Document(ruta)

    # Párrafos normales, de tablas, encabezados y pies de página
    parrafos = list(documento.paragraphs)
    for tabla in documento.tables:
        for fila in tabla.rows:
            for celda in fila.cells:
                parrafos += celda.paragraphs
    for seccion in documento.sections:
        parrafos += seccion.header.paragraphs + seccion.footer.paragraphs

    def esta_marcado(fragmento):
        if fragmento.font.highlight_color is not None:
            return True
        return incluir_subrayado and bool(fragmento.font.underline)

    palabras = []
    for parrafo in parrafos:
        grupo_actual = []
        for fragmento in parrafo.runs:
            if esta_marcado(fragmento):
                grupo_actual.append(fragmento.text)
            elif grupo_actual:
                # Terminó una zona marcada: se guarda como un solo dato
                palabras.append(_normalizar("".join(grupo_actual)))
                grupo_actual = []
        if grupo_actual:
            palabras.append(_normalizar("".join(grupo_actual)))

    return [palabra for palabra in palabras if palabra]


# ---------- PDF: resaltado o subrayado (anotaciones) ----------
def anotaciones_pdf(ruta):
    if pymupdf is None:
        print("pymupdf no está instalado en este Python: no se leen anotaciones del PDF.")
        return []

    tipos_anotacion = [pymupdf.PDF_ANNOT_HIGHLIGHT,
                       pymupdf.PDF_ANNOT_UNDERLINE,
                       pymupdf.PDF_ANNOT_SQUIGGLY]
    marcadas = []

    with pymupdf.open(ruta) as documento:
        for pagina in documento:
            palabras_pagina = pagina.get_text("words")

            for anotacion in pagina.annots(types=tipos_anotacion) or []:
                vertices = anotacion.vertices or []
                zonas = [pymupdf.Quad(vertices[i:i + 4]).rect
                         for i in range(0, len(vertices), 4)]
                if not zonas:
                    zonas = [anotacion.rect]

                # Palabras cuyo centro cae dentro de la zona marcada
                palabras_marcadas = []
                for palabra in palabras_pagina:
                    centro = pymupdf.Point((palabra[0] + palabra[2]) / 2,
                                           (palabra[1] + palabra[3]) / 2)
                    if any(zona.contains(centro) for zona in zonas):
                        palabras_marcadas.append(palabra)

                # Se ordenan por bloque, línea y posición para leerlas en orden
                palabras_marcadas.sort(key=lambda p: (p[5], p[6], p[7]))
                texto = _normalizar(" ".join(p[4] for p in palabras_marcadas))
                if texto:
                    marcadas.append(texto)

    return marcadas


# ---------- Selector según la extensión ----------
def extraer_anotaciones(ruta):
    """Devuelve la lista de datos marcados, según el tipo de archivo."""
    from app.core.file_manager import FileManager  # se importa aquí para evitar un import circular

    nombre = ruta.lower()
    if nombre.endswith(".pdf"):
        return anotaciones_pdf(ruta)
    if nombre.endswith(".docx"):
        return anotaciones_docx(ruta)
    if nombre.endswith(".eml"):
        return anotaciones_eml(ruta)
    if nombre.endswith(".txt"):
        texto = FileManager.leer_documento(ruta)
        return anotaciones_txt(ruta, texto)[0]
    return []