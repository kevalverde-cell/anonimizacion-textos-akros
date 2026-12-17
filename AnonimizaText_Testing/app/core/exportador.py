# app/core/exportador.py
"""Recrea cada documento original aplicando solo los reemplazos de la solución."""
import os
import re
import shutil
from email import policy, message_from_binary_file
from email.header import Header, decode_header, make_header

from docx import Document

try:
    import pymupdf
except ImportError:
    pymupdf = None

TESSDATA_DIR = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tessdata")


def _clave(texto):
    return re.sub(r"\s+", " ", texto).strip()


def _patron(fragmento):
    """Regex del fragmento: tolera espacios distintos y respeta límites de palabra."""
    palabras = fragmento.split()
    cuerpo = r"\s+".join(re.escape(p) for p in palabras)
    ini = r"(?<!\w)" if fragmento[:1].isalnum() else ""
    fin = r"(?!\w)" if fragmento[-1:].isalnum() else ""
    return ini + cuerpo + fin


def _compilar(reemplazos):
    """Devuelve (regex, mapa clave->reemplazo, contador clave->veces)."""
    mapa = {}
    for frag, rep in reemplazos:
        if frag.strip():
            mapa.setdefault(_clave(frag), rep)
    if not mapa:
        return None, {}, {}
    orden = sorted(mapa, key=len, reverse=True)
    regex = re.compile("|".join(_patron(k) for k in orden))
    return regex, mapa, {k: 0 for k in mapa}


def _sustituir(texto, regex, mapa, contador):
    if regex is None:
        return texto

    def cambio(m):
        k = _clave(m.group(0))
        if k in mapa:
            contador[k] += 1
            return mapa[k]
        return m.group(0)
    return regex.sub(cambio, texto)


# ---------------- TXT ----------------
def _txt(ruta_orig, ruta_sal, regex, mapa, contador):
    with open(ruta_orig, "rb") as f:
        datos = f.read()
    texto = None
    for cod in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            texto = datos.decode(cod)
            break
        except UnicodeDecodeError:
            continue
    nuevo = _sustituir(texto or "", regex, mapa, contador)
    with open(ruta_sal, "w", encoding="utf-8") as f:
        f.write(nuevo)


# ---------------- DOCX ----------------
def _parrafos_docx(doc):
    def de_tabla(tabla):
        for fila in tabla.rows:
            for celda in fila.cells:
                yield from celda.paragraphs
                for t in celda.tables:
                    yield from de_tabla(t)

    yield from doc.paragraphs
    for t in doc.tables:
        yield from de_tabla(t)
    for s in doc.sections:
        for parte in (s.header, s.footer, s.first_page_header, s.first_page_footer,
                      s.even_page_header, s.even_page_footer):
            yield from parte.paragraphs
            for t in parte.tables:
                yield from de_tabla(t)


def _parrafo(p, regex, mapa, contador):
    runs = p.runs
    if not runs:
        return
    textos = [r.text for r in runs]
    completo = "".join(textos)
    coincidencias = list(regex.finditer(completo))
    if not coincidencias:
        return
    inicios, pos = [], 0
    for t in textos:
        inicios.append(pos)
        pos += len(t)
    cambiados = set()
    for m in reversed(coincidencias):
        k = _clave(m.group(0))
        if k not in mapa:
            continue
        contador[k] += 1
        a, b = m.start(), m.end()
        ia = max(i for i in range(len(runs)) if inicios[i] <= a)
        ib = max(i for i in range(len(runs)) if inicios[i] < b)
        pref = textos[ia][:a - inicios[ia]]
        suf = textos[ib][b - inicios[ib]:]
        if ia == ib:
            textos[ia] = pref + mapa[k] + suf
        else:
            textos[ia] = pref + mapa[k]
            for j in range(ia + 1, ib):
                textos[j] = ""
            textos[ib] = suf
        cambiados.update(range(ia, ib + 1))
    for i in cambiados:           # solo se tocan los runs modificados (conserva imágenes)
        runs[i].text = textos[i]


def _docx(ruta_orig, ruta_sal, regex, mapa, contador):
    doc = Document(ruta_orig)
    if regex is not None:
        for p in _parrafos_docx(doc):
            _parrafo(p, regex, mapa, contador)
    doc.save(ruta_sal)


# ---------------- EML ----------------
def _decodificar(valor):
    try:
        return str(make_header(decode_header(valor)))
    except Exception:
        return valor


def _eml(ruta_orig, ruta_sal, regex, mapa, contador):
    with open(ruta_orig, "rb") as f:
        msg = message_from_binary_file(f)
    if regex is not None:
        for nombre in ("From", "To", "Cc", "Subject"):
            valor = msg.get(nombre)
            if valor is None:
                continue
            original = _decodificar(valor)
            nuevo = _sustituir(original, regex, mapa, contador)
            if nuevo != original:
                del msg[nombre]
                msg[nombre] = Header(nuevo, "utf-8")
        for parte in msg.walk():
            if parte.get_content_maintype() != "text" or parte.get_filename():
                continue
            cargas = parte.get_payload(decode=True)
            if cargas is None:
                continue
            codificacion = parte.get_content_charset() or "utf-8"
            try:
                texto = cargas.decode(codificacion, errors="replace")
            except LookupError:
                texto = cargas.decode("utf-8", errors="replace")
            nuevo = _sustituir(texto, regex, mapa, contador)
            if nuevo != texto:
                del parte["Content-Transfer-Encoding"]
                parte.set_payload(nuevo, "utf-8")
    with open(ruta_sal, "wb") as f:
        f.write(msg.as_bytes())


# ---------------- PDF ----------------
def _pdf(ruta_orig, ruta_sal, regex, mapa, contador):
    if pymupdf is None:
        raise RuntimeError("pymupdf no está instalado")
    doc = pymupdf.open(ruta_orig)
    try:
        if mapa:
            for pagina in doc:
                digital = len(pagina.get_text().strip()) >= 20
                tp = None
                if not digital:
                    tp = pagina.get_textpage_ocr(language="spa", dpi=300, full=True,
                                                 tessdata=TESSDATA_DIR)
                hubo = False
                for clave, rep in mapa.items():
                    kwargs = {"textpage": tp} if tp is not None else {}
                    for rect in pagina.search_for(clave, **kwargs):
                        tam = max(5.0, min(11.0, rect.height * 0.8))
                        largo = pymupdf.get_text_length(rep, fontname="helv", fontsize=tam)
                        if largo > rect.width and largo > 0:
                            tam = max(4.0, tam * rect.width / largo)
                        pagina.add_redact_annot(rect, text=rep, fontname="helv",
                                                fontsize=tam, fill=(1, 1, 1),
                                                text_color=(0, 0, 0))
                        contador[clave] += 1
                        hubo = True
                if hubo:
                    pagina.apply_redactions(
                        images=(pymupdf.PDF_REDACT_IMAGE_PIXELS if tp is not None
                                else pymupdf.PDF_REDACT_IMAGE_NONE))
        doc.save(ruta_sal, garbage=3, deflate=True)
    finally:
        doc.close()


def recrear_documento(ruta_orig, ruta_sal, reemplazos):
    """Copia el original aplicando solo los reemplazos (fragmento, sustituto).
    Devuelve (ruta_escrita, {fragmento: veces_aplicado})."""
    carpeta = os.path.dirname(ruta_sal)
    if carpeta:
        os.makedirs(carpeta, exist_ok=True)
    regex, mapa, contador = _compilar(reemplazos)
    ext = os.path.splitext(ruta_orig)[1].lower()
    if ext == ".docx":
        _docx(ruta_orig, ruta_sal, regex, mapa, contador)
    elif ext == ".eml":
        _eml(ruta_orig, ruta_sal, regex, mapa, contador)
    elif ext == ".pdf":
        _pdf(ruta_orig, ruta_sal, regex, mapa, contador)
    elif ext == ".txt":
        _txt(ruta_orig, ruta_sal, regex, mapa, contador)
    else:
        shutil.copyfile(ruta_orig, ruta_sal)
    return ruta_sal, contador