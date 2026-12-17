# app/core/file_manager.py
import html
import os
import re
from email import policy
from email.parser import BytesParser

from docx import Document
from pypdf import PdfReader

try:
    import pymupdf
except ImportError:
    pymupdf = None


TESSDATA_DIR = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tessdata")


class FileManager:
    """Lee y guarda los documentos que usa la aplicación."""

    EXTENSIONES_SOPORTADAS = (".pdf", ".docx", ".txt", ".eml")

    @staticmethod
    def listar_archivos(ruta_carpeta):
        """Devuelve los archivos de la carpeta con una extensión soportada."""
        if not os.path.isdir(ruta_carpeta):
            return []
        return [
            os.path.join(ruta_carpeta, nombre)
            for nombre in os.listdir(ruta_carpeta)
            if nombre.lower().endswith(FileManager.EXTENSIONES_SOPORTADAS)
        ]

    @staticmethod
    def _leer_txt(ruta):
        """Prueba UTF-8; si falla, Windows-1252 y después Latin-1."""
        with open(ruta, "rb") as archivo:
            contenido = archivo.read()
        for codificacion in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                return contenido.decode(codificacion)
            except UnicodeDecodeError:
                continue
        return contenido.decode("utf-8", errors="ignore")

    @staticmethod
    def _leer_docx(ruta):
        """Lee párrafos, tablas, encabezados y pies de página."""
        documento = Document(ruta)
        partes = [parrafo.text for parrafo in documento.paragraphs]

        for tabla in documento.tables:
            for fila in tabla.rows:
                partes.append("\t".join(celda.text for celda in fila.cells))

        for seccion in documento.sections:
            partes += [parrafo.text for parrafo in seccion.header.paragraphs]
            partes += [parrafo.text for parrafo in seccion.footer.paragraphs]
        return "\n".join(partes)

    @staticmethod
    def _leer_pdf(ruta):
        """Lee el texto digital y aplica OCR en español a las páginas casi vacías."""
        if pymupdf is None:
            print("pymupdf no está instalado en este Python: se lee sin OCR.")
            lector = PdfReader(ruta)
            return "\n".join([pagina.extract_text() or "" for pagina in lector.pages])

        ocr_disponible = os.path.isfile(os.path.join(TESSDATA_DIR, "spa.traineddata"))
        textos_paginas = []

        with pymupdf.open(ruta) as documento:
            for pagina in documento:
                texto = pagina.get_text()

                # Con muy poco texto se asume que la página es una imagen escaneada
                if len(texto.strip()) < 20:
                    if not ocr_disponible:
                        print(f"Falta spa.traineddata en {TESSDATA_DIR}: no se aplica OCR.")
                    else:
                        try:
                            texto_ocr_pagina = pagina.get_textpage_ocr(
                                language="spa", dpi=400, full=True, tessdata=TESSDATA_DIR)
                            texto_ocr = pagina.get_text(textpage=texto_ocr_pagina)
                            # Solo se usa el OCR si encontró más texto que el original
                            if len(texto_ocr.strip()) > len(texto.strip()):
                                texto = texto_ocr
                        except Exception as error:
                            print(f"OCR no disponible ({type(error).__name__}): {error}")

                textos_paginas.append(texto)
        return "\n".join(textos_paginas)

    @staticmethod
    def _leer_eml(ruta):
        with open(ruta, "rb") as archivo:
            mensaje = BytesParser(policy=policy.default).parse(archivo)

        cabeceras = [f"{nombre}: {mensaje[nombre]}"
                     for nombre in ("From", "To", "Cc", "Date", "Subject")
                     if mensaje[nombre]]

        # Se prefiere la versión en texto plano; si no hay, se usa el HTML
        parte = mensaje.get_body(preferencelist=("plain", "html"))
        cuerpo = parte.get_content() if parte else ""
        if parte and parte.get_content_type() == "text/html":
            cuerpo = re.sub(r"<(script|style).*?</\1>", " ", cuerpo, flags=re.S | re.I)
            cuerpo = html.unescape(re.sub(r"<[^>]+>", " ", cuerpo))
        return "\n".join(cabeceras) + "\n\n" + cuerpo

    @staticmethod
    def leer_documento(ruta):
        """Lee un documento según su extensión. Si falla, devuelve texto vacío."""
        try:
            nombre = ruta.lower()
            if nombre.endswith(".txt"):
                return FileManager._leer_txt(ruta)
            if nombre.endswith(".docx"):
                return FileManager._leer_docx(ruta)
            if nombre.endswith(".pdf"):
                return FileManager._leer_pdf(ruta)
            if nombre.endswith(".eml"):
                return FileManager._leer_eml(ruta)
            return ""
        except Exception as error:
            print(f"Error leyendo el documento ({type(error).__name__}): {error}")
            return ""

    @staticmethod
    def guardar_texto(ruta, texto):
        """Guarda el texto en un archivo y crea la carpeta si no existe."""
        try:
            carpeta = os.path.dirname(ruta)
            if carpeta:
                os.makedirs(carpeta, exist_ok=True)
            with open(ruta, "w", encoding="utf-8") as archivo:
                archivo.write(texto)
            return True
        except Exception as error:
            print(f"Error guardando el archivo ({type(error).__name__}): {error}")
            return False