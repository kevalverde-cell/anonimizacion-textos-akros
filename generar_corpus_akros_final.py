# ---------- Requisitos ----------
#   pip install ollama python-docx fpdf2 pymupdf pillow numpy
#   ollama pull llama3.2

# ---------- Generador de 80 documentos ----------
import math
import random
import re
import time
import unicodedata
import urllib.request
import zlib
from datetime import datetime, timedelta, timezone
from email.message import EmailMessage
from email.utils import format_datetime
from io import BytesIO
from pathlib import Path

import fitz
import numpy as np
import ollama
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor
from fpdf import FPDF
from fpdf.fonts import FontFace
from PIL import Image, ImageDraw, ImageEnhance, ImageFont

# ---------- Configuración general ----------
MODELO = "llama3.2"
CONTEXTO_MODELO = 6144
REGENERAR_TEXTOS = False             # True = vuelve a pedir todos los textos al modelo
ESCANEAR_CONSTANCIAS = True  # efecto de escaneo en los documentos T09
URL_LOGO = ("https://admin.grupo-ekos.com//storage/posts/June2021/"
            "Captura%20de%20Pantalla%202021-05-06%20a%20la(s)%2012.03.12.jpg")

# Las carpetas se crean en el escritorio 
ESCRITORIO = next((p for p in (Path.home() / "Desktop", Path.home() / "Escritorio")
                   if p.exists()), Path.home())
RAIZ = ESCRITORIO / "Corpus_AKROS"
CARPETA_REPOSITORIO = RAIZ / "Repositorio"   # T01 a T15
CARPETA_CORREOS = RAIZ / "Correos"           # T16 (.eml)
CARPETA_RECURSOS = RAIZ / "_recursos"        # imagenes y cache de texto
CARPETA_CACHE = CARPETA_RECURSOS / "texto"
CARPETA_FIRMAS = CARPETA_RECURSOS / "firmas"

TOPE_TOKENS = {"T01": 800, "T02": 600, "T03": 900, "T04": 800, "T05": 1000,
              "T06": 350, "T07": 1000, "T08": 550, "T09": 550, "T10": 700,
              "T11": 1400, "T13": 400, "T14": 1300, "T15": 700, "T16": 500}

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
         "agosto", "septiembre", "octubre", "noviembre", "diciembre"]


# Fecha para los documentos
def fecha_texto(dia, mes):
    return f"{dia} de {MESES[mes - 1]} de 2026"


TIPOS_DOCUMENTO = {
    "T01": "Manual de procedimiento", "T02": "Solicitud", "T03": "Perfil de puesto",
    "T04": "Anuncio de vacante", "T05": "Currículum", "T06": "Formulario",
    "T07": "Evaluación", "T08": "Matriz comparativa",
    "T09": "Constancia o certificado simulado", "T10": "Plan",
    "T11": "Material de orientación", "T12": "Registro", "T13": "Acta",
    "T14": "Informe", "T15": "Ticket", "T16": "Correo electrónico",
}

# ---------- Registro maestro de empleados ----------
EMPLEADOS = {
    "EMP-001": ("Daniela Cedeño Vargas", "Gerente de TH"),
    "EMP-002": ("Valeria Paredes León", "Jefa de TH"),
    "EMP-003": ("Camila Vera Ríos", "Generalista de TH"),
    "EMP-004": ("Nicolás Herrera Paz", "Analista de Nómina"),
    "EMP-005": ("Lucía Zambrano Ruiz", "Analista de Nómina"),
    "EMP-006": ("Andrea Suárez Campos", "Pasante de TH"),
    "EMP-007": ("Sebastián Rojas Medina", "Pasante de TH"),
    "EMP-008": ("Andrés Molina Castro", "Gerente de TI"),
    "EMP-009": ("Esteban Andrade Solís", "Especialista de TI"),
    "EMP-010": ("Sofía Delgado Núñez", "Especialista de TI"),
    "EMP-011": ("Paula Benítez Mora", "Especialista en Automatización"),
    "EMP-012": ("Mateo Cabrera Flores", "Pasante de TI"),
    "EMP-013": ("Diego Romero Silva", "Pasante de TI"),
    "EMP-014": ("Ricardo Salazar Peña", "Asesor legal"),
    "EMP-015": ("Elena Sánchez Bravo", "Coordinadora de Logística"),
    "EMP-016": ("Jorge Medina López", "Asistente de Logística"),
    "EMP-017": ("Carolina Rivas Ortega", "Ejecutiva Comercial"),
    "EMP-018": ("Fernando Acosta Véliz", "Analista de Finanzas"),
    "EMP-019": ("Mariana López Cárdenas", "Pasante de soporte de TI"),
    "EMP-020": ("Luis Ponce Arias", "Pasante de gestión documental de TH"),
    "EMP-021": ("Natalia Freire Soto", "Pasante de automatización de TI"),
}


# Quita tildes y ñ para armar correos y nombres de archivo.
def quitar_tildes(t):
    return unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode()

def nombre_y_cargo(i): #id de empleado
    n, c = EMPLEADOS[i]
    return f"{n}, {c}"

def nombre_de(i):
    return EMPLEADOS[i][0]


# Arma el correo corporativo en minúsculas y sin tildes.
def correo_de(i):
    partes = EMPLEADOS[i][0].split()
    return f"{quitar_tildes(partes[0]).lower()}.{quitar_tildes(partes[1]).lower()}@akros.example"


# Formato de cabecera de correo: Nombre <correo>.
def nombre_con_correo(i):
    return f"{nombre_de(i)} <{correo_de(i)}>"

# ---------- Candidatos a las pasantías ----------
CANDIDATOS = {
    1: dict(emp="EMP-019", clave="Mariana", cod="mariana.lopez", tel="0990000001",
            estudios="Sexto semestre de la carrera de Sistemas",
            inst="Universidad Ficticia del Litoral",
            acad="prácticas de mantenimiento y diagnóstico básico de equipos en el laboratorio de la carrera; atención de consultas técnicas de compañeros en proyectos de curso",
            conoc="Windows, paquete ofimático, nociones de redes y armado de equipos"),
    2: dict(emp="EMP-020", clave="Luis", cod="luis.ponce", tel="0990000002",
            estudios="Quinto semestre de la carrera de Sistemas",
            inst="Instituto Universitario Ficticio Andino",
            acad="proyectos de curso con hojas de cálculo, organización de información y elaboración de documentación de trabajos grupales",
            conoc="Excel y hojas de cálculo en línea, organización de archivos, redacción de documentos"),
    3: dict(emp="EMP-021", clave="Natalia", cod="natalia.freire", tel="0990000003",
            estudios="Sexto semestre de la carrera de Sistemas",
            inst="Universidad Ficticia del Pacífico",
            acad="programación y automatización: scripts en Python para tareas repetitivas y un proyecto de curso que automatiza la generación de reportes",
            conoc="Python, lógica de programación, manejo de archivos CSV y control de versiones básico"),
}

# Nombre y correo se completan a partir del registro maestro
for c in CANDIDATOS.values():
    c["nombre"] = EMPLEADOS[c["emp"]][0]
    c["mail"] = f"{c['cod']}@correo-ficticio.example"


VACANTES = {
    "soporte": dict(id="VAC-01", cargo="Pasante de soporte", area="TI", sup="EMP-009",
                    funciones="atender y registrar tickets de usuarios; hacer comprobaciones básicas de equipos y conectividad; apoyar el diagnóstico de fallas bajo supervisión; escalar lo que no pueda resolver",
                    conoc="Windows y paquete ofimático; nociones de redes; hardware de equipos de oficina"),
    "gestion": dict(id="VAC-02", cargo="Pasante de gestión documental", area="TH", sup="EMP-003",
                    funciones="organizar y archivar documentos del área; mantener hojas de seguimiento; apoyar el registro de personal; verificar que los expedientes estén completos",
                    conoc="Excel u hojas de cálculo en línea; organización de archivos; redacción básica"),
    "automatizacion": dict(id="VAC-03", cargo="Pasante de automatización", area="TI", sup="EMP-011",
                           funciones="apoyar la preparación de automatizaciones ficticias; escribir y probar scripts sencillos; documentar los flujos desarrollados",
                           conoc="Python u otro lenguaje; lógica de programación; manejo de archivos y datos"),
}


# Ámbitos que se evalúan en la entrevista
AMBITOS = [  # clave, etiqueta, evaluador, criterios
    ("soporte", "Soporte", "EMP-009", "diagnóstico de fallas, atención al usuario y registro de tickets"),
    ("gestion", "Gestión documental", "EMP-003", "organización de archivos, uso de hojas de cálculo y orden documental"),
    ("automatizacion", "Automatización", "EMP-011", "lógica de programación, scripts y documentación del código"),
]

# Puntajes por candidato
PUNTAJES = {1: {"soporte": 80, "gestion": 72, "automatizacion": 65},
        2: {"soporte": 68, "gestion": 85, "automatizacion": 60},
        3: {"soporte": 75, "gestion": 70, "automatizacion": 90}}

# Para cada vacante gana quien tenga el puntaje más alto
GANADOR = {k: max(PUNTAJES, key=lambda n: PUNTAJES[n][k]) for k in VACANTES}  # soporte 1, gestion 2, automat. 3

INGRESO = "17 de agosto de 2026, de 09:00 a 13:00"

# ---------- Instrucciones al modelo según el tipo de documento ----------
REGLAS = {
    "T01": "Describe el proceso general, nunca un caso particular.",
    "T02": "Distingue solicitud, aprobación y ejecución; respeta la secuencia de fechas dada.",
    "T03": "Objetivo, funciones, formación, conocimientos, horario y supervisión.",
    "T04": "Cargo, funciones, requisitos, horario y forma simulada de postulación, sin alterar el perfil.",
    "T05": "Distingue claramente experiencia académica de experiencia laboral.",
    "T06": "Escribe solo lo que el postulante diría en observaciones.",
    "T07": "Entrevista y pruebas en el mismo documento; no declares aún quién es seleccionado.",
    "T08": "Fundamenta el resultado en las evaluaciones, con los mismos criterios para todos.",
    "T09": "Solo los campos necesarios; nada que sirva como documento real.",
    "T10": "Es una planificación: nada de lo planificado se presenta como realizado.",
    "T11": "Objetivos, conceptos, ejemplos y recomendaciones aplicables. No inventes políticas oficiales de AKROS.",
    "T13": "Conformidad simulada. No escribas firmas, nombres de firmantes ni líneas de firma: se añaden aparte.",
    "T14": "Sustenta las conclusiones solo en los datos dados. No cites leyes, artículos ni normas.",
    "T15": "Cada acción lleva su fecha. No adelantes hechos posteriores a la fecha del reporte.",
    "T16": "Solo el cuerpo del mensaje: saludo breve, contenido y una línea de cierre cordial. No escribas firma, nombre ni cargo: se añaden aparte. No reveles datos innecesarios (por ejemplo, puntajes).",
}
ESTRUCTURA = {
    "T02": "## Justificación\n(uno o dos párrafos)",
    "T03": "## Objetivo del puesto\n## Funciones\n## Formación y conocimientos\n## Horario\n## Supervisión",
    "T04": "## Funciones\n## Requisitos\n## Horario y modalidad\n## Cómo postular",
    "T05": "## Perfil\n## Formación académica\n## Experiencia académica\n## Experiencia laboral\n## Conocimientos\n## Disponibilidad",
    "T06": "## Motivación y observaciones\n(un párrafo en primera persona, 3 o 4 líneas)",
    "T07": "## Entrevista\n## Evidencias de las pruebas\n## Observaciones",
    "T08": "## Fundamento de la decisión\n(dos párrafos breves)",
    "T09": "## Referencia\n(dos párrafos escritos por el docente)",
    "T10": "## Objetivo\n## Recursos\n## Observaciones",
    "T11": "## Objetivos\n## Conceptos\n## Ejemplos\n## Recomendaciones",
    "T13": "## Operación realizada\n(un párrafo breve)",
    "T14": "## Antecedentes\n## Actuaciones\n## Resultados\n## Limitaciones\n## Conclusiones",
    "T15": "## Problema\n## Acciones realizadas\n(una línea por acción, empezando por la fecha)\n## Resolución",
    "T16": "Solo el cuerpo del mensaje: saludo breve, contenido y cierre cordial. Sin firma (se añade aparte).",
}
INSTRUCCION_SISTEMA = """Eres personal administrativo de AKROS (empresa ficticia de Ecuador, con áreas de TH, TI, Legal, Logística, Comercial y Finanzas) y redactas documentos internos para un corpus de simulación.
Escribe como en una oficina real: frases directas, vocabulario administrativo corriente ("se solicita", "se procede a", "queda pendiente"), longitud de frases variada.
Evita muletillas y frases de relleno ("es importante destacar", "cabe señalar", "en el dinámico mundo actual"), emojis y adjetivos grandilocuentes.
Usa únicamente los datos que se te entregan. Si falta un dato indispensable escribe [dato no disponible] en lugar de inventarlo. No inventes leyes, cifras, nombres ni fechas.
Formato: "## " para títulos de sección, "- " para viñetas, "1." para pasos, "|" para tablas. Nada de negritas.
No saludes al lector, no expliques lo que haces y no cierres ofreciendo más ayuda."""

# Secciones del manual que redacta el modelo, una por una
SECCIONES_MANUAL = [
    ("Objetivo", "Dos párrafos: para qué existe el manual, qué se logra con él y qué beneficio da a AKROS."),
    ("Alcance", "Dos párrafos: qué áreas, cargos y procesos cubre y qué queda fuera."),
    ("Definiciones", "Ocho términos distintos, uno por línea, con formato 'Término: definición' en una o dos frases. No repitas ningún término."),
    ("Responsables", ""),  # la arma el código con una tabla; el modelo no la toca
    ("Desarrollo del procedimiento", "Entre 6 y 9 pasos numerados (1., 2., ...). Cada paso indica qué se hace, quién lo hace (solo cargos de la lista) y qué documento o registro se usa. Describe el proceso general, sin casos ni nombres de personas."),
    ("Autorizaciones y excepciones", "Dos párrafos: qué autorizaciones exige el procedimiento, quién las da (solo cargos de la lista) y qué excepciones se admiten y cómo se documentan."),
]


# ---------- Inventario de documentos - Se define cada documento ----------

def crear_documento(id, tipo, titulo, ficha, fecha, fmt="docx", autor=None, cab=(), tablas=(),
      hechos="", refs=(), personas=(), ia=True, cierre="", foto=False,
      cab_auto=True, **extra):
    # Un documento es un diccionario con todos sus datos
    return dict(id=id, tipo=tipo, titulo=titulo, ficha=ficha, fecha=fecha, fmt=fmt,
                autor=autor, cab=list(cab), tablas=list(tablas), hechos=hechos,
                refs=list(refs), personas=list(personas), ia=ia, cierre=cierre,
                foto=foto, cab_auto=cab_auto, **extra)


DOCUMENTOS = []


# Crea un documento y lo agrega a la lista DOCUMENTOS.
def registrar(*a, **k):
    DOCUMENTOS.append(crear_documento(*a, **k))


# manuales (T01)
# "procesos" = (proceso, autoriza, ejecuta, verifica) con ids de empleados; de ahi sale la tabla de responsables
MANUALES = {
    "MAN-01": dict(titulo="Manual de gestión de Talento Humano", elabora="EMP-002", aprueba="EMP-001",
                   area="Talento Humano", imagen="captura_rrhh",
                   alcance="selección de personal, revisión de requisitos de candidatos, novedades de personal, vacaciones y capacitación",
                   personas=["EMP-001", "EMP-002", "EMP-003", "EMP-004", "EMP-006", "EMP-007", "EMP-014"],
                   procesos=[
                       ("Selección de personal", "EMP-001", "EMP-003", "EMP-002"),
                       ("Revisión de requisitos de candidatos", "EMP-002", "EMP-006", "EMP-003"),
                       ("Consulta de pertinencia legal de requisitos", "EMP-002", "EMP-014", "EMP-001"),
                       ("Novedades de personal", "EMP-002", "EMP-004", "EMP-003"),
                       ("Vacaciones", "EMP-002", "EMP-004", "EMP-003"),
                       ("Capacitación", "EMP-001", "EMP-002", "EMP-003"),
                   ],
                   asociados=["SOL-01", "PER-01", "ANU-01", "FOR-01", "EVA-01", "MAT-01", "INF-01", "SOL-03", "REG-02", "PLA-02"]),
    "MAN-02": dict(titulo="Manual de atención de TI", elabora="EMP-010", aprueba="EMP-008",
                   area="Tecnologías de la Información", imagen="captura_tickets",
                   alcance="registro y atención de tickets, diagnóstico, mantenimiento, gestión de equipos y de accesos",
                   personas=["EMP-008", "EMP-009", "EMP-010", "EMP-011", "EMP-012", "EMP-013"],
                   procesos=[
                       ("Registro de tickets", "EMP-009", "EMP-012", "EMP-010"),
                       ("Diagnóstico y atención de fallas", "EMP-008", "EMP-010", "EMP-009"),
                       ("Mantenimiento de equipos", "EMP-008", "EMP-010", "EMP-013"),
                       ("Préstamo y entrega de equipos", "EMP-008", "EMP-013", "EMP-010"),
                       ("Gestión de accesos", "EMP-008", "EMP-011", "EMP-009"),
                   ],
                   asociados=["TIC-01", "PLA-03", "INF-02", "ACT-01", "ACT-02", "REG-03", "SOL-02", "ORI-03"]),
    "MAN-03": dict(titulo="Manual de coordinación TH–TI", elabora="EMP-003", aprueba="EMP-001",
                   area="Talento Humano y Tecnologías de la Información", imagen="diagrama_flujo",
                   alcance="coordinación entre TH y TI en la incorporación y en la desvinculación de personal (cuentas, accesos y equipos)",
                   personas=["EMP-001", "EMP-002", "EMP-003", "EMP-008", "EMP-009", "EMP-010", "EMP-013"],
                   procesos=[
                       ("Solicitud de cuentas y accesos", "EMP-008", "EMP-010", "EMP-003"),
                       ("Entrega de equipos al personal que ingresa", "EMP-008", "EMP-013", "EMP-010"),
                       ("Notificación de desvinculación", "EMP-002", "EMP-003", "EMP-001"),
                       ("Desactivación de cuentas", "EMP-002", "EMP-010", "EMP-008"),
                       ("Devolución de equipos", "EMP-002", "EMP-013", "EMP-003"),
                       ("Cierre y registro del proceso", "EMP-001", "EMP-003", "EMP-002"),
                   ],
                   asociados=["SOL-02", "PLA-01", "ORI-01", "REG-01", "ACT-01", "COR-03", "REG-03", "INF-03"]),
}
for i, (mid, datos_manual) in enumerate(MANUALES.items(), 1):
    registrar(mid, "T01", datos_manual["titulo"], f"{datos_manual['titulo']}.", fecha_texto(31, 7), fmt="pdf", ia=True,
        hechos=f"Alcance del manual: {datos_manual['alcance']}. Es un documento general; no menciones personas ni casos concretos.",
        personas=datos_manual["personas"], manual=datos_manual)

# solicitudes (T02)
registrar("SOL-01", "T02", "Solicitud de apertura de plazas de pasantía",
    "Solicitud de apertura de las tres plazas de pasantía, con justificación y aprobación registrada.", fecha_texto(3, 8),
    cab=[("Solicitante", nombre_y_cargo("EMP-002")), ("Destinatario", nombre_y_cargo("EMP-001")),
         ("Objeto", "Apertura de tres plazas de pasantía"),
         ("Aprobación", f"Aprobada el {fecha_texto(4, 8)} por {nombre_de('EMP-001')}"), ("Estado", "Aprobada")],
    tablas=[("Plazas solicitadas", [["Vacante", "Cargo", "Área", "Supervisor"]] +
             [[v["id"], v["cargo"], v["area"], nombre_de(v["sup"])] for v in VACANTES.values()], "antes")],
    hechos=f"Solicitud presentada el {fecha_texto(3, 8)}; aprobada el {fecha_texto(4, 8)}. Selección del 3 al 14 de agosto de 2026; incorporación prevista el {INGRESO}. Pasantías de media jornada. Motivo: reforzar el soporte de TI, la gestión documental de TH y las automatizaciones de TI con apoyo de pasantes supervisados. Procedimiento aplicable: MAN-01.",
    refs=["MAN-01"], personas=["EMP-001", "EMP-002"])

registrar("SOL-02", "T02", "Solicitud de accesos para nuevos pasantes",
    "Solicitud de accesos de los tres incorporados, con permisos diferenciados y aprobación de responsables.", fecha_texto(13, 8),
    cab=[("Solicitante", nombre_y_cargo("EMP-003")), ("Destinatario", nombre_y_cargo("EMP-008")),
         ("Objeto", "Creación de cuentas y accesos para tres pasantes que ingresan el 17 de agosto de 2026"),
         ("Aprobación final", f"{nombre_de('EMP-008')}, {fecha_texto(14, 8)}"), ("Estado", "Aprobada")],
    tablas=[("Accesos solicitados y aprobación", [
        ["Pasante", "Cargo", "Accesos", "Aprobado por", "Fecha"],
        [CANDIDATOS[1]["nombre"], "Pasante de soporte de TI", "Correo corporativo; sistema de tickets (perfil de registro); consulta de inventario de equipos", nombre_de("EMP-009"), fecha_texto(14, 8)],
        [CANDIDATOS[2]["nombre"], "Pasante de gestión documental de TH", "Correo corporativo; repositorio documental de TH; consulta del registro de personal", nombre_de("EMP-003"), fecha_texto(14, 8)],
        [CANDIDATOS[3]["nombre"], "Pasante de automatización de TI", "Correo corporativo; entorno de pruebas de automatización; repositorio de scripts", nombre_de("EMP-011"), fecha_texto(14, 8)]], "antes")],
    hechos=f"Solicitud del {fecha_texto(13, 8)}; aprobada el {fecha_texto(14, 8)}. Los accesos rigen desde el ingreso, el {INGRESO}. Cada responsable aprobó los accesos de su pasante y TI dio la autorización final. Procedimiento: MAN-03.",
    refs=["PER-01", "PER-02", "PER-03", "MAN-03"], personas=["EMP-003", "EMP-008", "EMP-009", "EMP-011"])

registrar("SOL-03", "T02", "Solicitud de vacaciones de Carolina Rivas",
    "Solicitud de vacaciones de Carolina, con fecha de presentación y aprobación.", fecha_texto(7, 9),
    cab=[("Solicitante", nombre_y_cargo("EMP-017")), ("Destinatario", nombre_y_cargo("EMP-002")),
         ("Periodo solicitado", "Del 12 al 16 de octubre de 2026 (5 días laborables); retorno el 19 de octubre"),
         ("Revisión de novedades", f"{nombre_de('EMP-004')}, {fecha_texto(8, 9)}"),
         ("Aprobación", f"Aprobada el {fecha_texto(8, 9)} por {nombre_de('EMP-002')}"), ("Estado", "Aprobada")],
    hechos=f"Presentada el {fecha_texto(7, 9)} y aprobada el {fecha_texto(8, 9)}. Vacaciones del 12 al 16 de octubre de 2026. Motivo: descanso anual. Procedimiento: MAN-01.",
    refs=["MAN-01"], personas=["EMP-017", "EMP-002"])

# perfiles (T03) y anuncios (T04)
for n, v in enumerate(VACANTES.values(), 1):
    cargo_min = v["cargo"].lower()
    registrar(f"PER-0{n}", "T03", f"Perfil del {cargo_min}", f"Perfil del {cargo_min} ({v['id']}).", fecha_texto(4, 8), autor="EMP-002",
        cab=[("Vacante", v["id"]), ("Área", v["area"]), ("Supervisor", nombre_y_cargo(v["sup"])), ("Estado", "Vigente")],
        hechos=f"{v['cargo']}, área {v['area']}, supervisa {nombre_de(v['sup'])}. Pasantía de media jornada, de 09:00 a 13:00. Formación: estudiante de Sistemas o afín, desde quinto semestre. Funciones: {v['funciones']}. Conocimientos: {v['conoc']}. No se exige experiencia laboral; cuenta la experiencia académica.",
        refs=["SOL-01"], personas=[v["sup"]])
    registrar(f"ANU-0{n}", "T04", f"Anuncio de vacante: {cargo_min}", f"Anuncio de la vacante de {cargo_min}.", fecha_texto(5, 8),
        cab=[("Vacante", v["id"]), ("Publicación", fecha_texto(5, 8)), ("Cierre de postulaciones", fecha_texto(7, 8)),
             ("Postulación", "talento.humano@akros.example (simulado)")],
        hechos=f"Se publica {v['cargo']} en {v['area']}. Funciones: {v['funciones']}. Requisitos: estudiante de Sistemas o afín desde quinto semestre; {v['conoc']}. Horario 09:00 a 13:00. Para postular se envían el currículum y el formulario de postulación al correo simulado de TH hasta el {fecha_texto(7, 8)}. No cambies nada respecto del perfil PER-0{n}.",
        refs=[f"PER-0{n}"])

# curriculums (T05) y postulaciones (T06)
fechas_cv = {1: fecha_texto(6, 8), 2: fecha_texto(6, 8), 3: fecha_texto(7, 8)}
for n, c in CANDIDATOS.items():
    registrar(f"CV-0{n}", "T05", f"Currículum de {c['nombre']}", f"Currículum de {c['nombre']}.", fechas_cv[n], fmt="pdf",
        foto=True, cab_auto=False,
        cab=[("Nombre", c["nombre"]), ("Teléfono", c["tel"]), ("Correo", c["mail"]),
             ("Actualizado", fechas_cv[n])],
        hechos=f"{c['nombre']}. Estudios en curso: {c['estudios']}, {c['inst']}. Experiencia académica: {c['acad']}. Experiencia laboral: no registra experiencia laboral formal. Conocimientos: {c['conoc']}. Disponibilidad: 09:00 a 13:00.")
    filas = [["Campo", "Registro", "Estado"],
             ["Nombre completo", c["nombre"], "Registrado"],
             ["Correo de contacto", c["mail"], "Registrado"],
             ["Teléfono", c["tel"], "Registrado"],
             ["Formación en curso", f"{c['estudios']}, {c['inst']}", "Registrado"]]
    filas += [[f"{v['id']} - {v['cargo']}", "Interés: sí", "Registrado"] for v in VACANTES.values()]
    filas += [["Disponibilidad", "09:00 a 13:00", "Registrado"],
              ["Experiencia laboral formal", "-", "No aplica"],
              ["Currículum adjunto", f"CV-0{n}", "Registrado"],
              ["Cédula de identidad", "Sin entregar a la fecha", "Pendiente"],
              ["Referencia académica", "Sin entregar a la fecha", "Pendiente"]]
    registrar(f"FOR-0{n}", "T06", f"Formulario de postulación de {c['nombre']}",
        f"Postulación de {c['nombre']}, con vacantes de interés y disponibilidad.", fechas_cv[n],
        cab=[("Postulante", c["nombre"]), ("Fecha de postulación", fechas_cv[n])],
        tablas=[("Datos de la postulación", filas, "antes")],
        hechos=f"{c['nombre']} declara interés en las tres vacantes (VAC-01, VAC-02 y VAC-03). Estudia {c['estudios'].lower()} en {c['inst']}. Disponible de 09:00 a 13:00.",
        refs=[f"CV-0{n}", "ANU-01", "ANU-02", "ANU-03"])

# evaluaciones (T07) y matrices (T08)
horas_eva = {1: (11, "09:00"), 2: (12, "09:00"), 3: (12, "10:30")}
for n, c in CANDIDATOS.items():
    dia, hora = horas_eva[n]
    mejor = max(PUNTAJES[n], key=PUNTAJES[n].get)
    peor = min(PUNTAJES[n], key=PUNTAJES[n].get)
    etiqueta = {a[0]: a[1] for a in AMBITOS}
    filas = [["Ámbito", "Criterios valorados", "Evaluador", "Puntaje"]] + [
        [a[1], a[3], nombre_de(a[2]), f"{PUNTAJES[n][a[0]]}/100"] for a in AMBITOS]
    registrar(f"EVA-0{n}", "T07", f"Evaluación integrada de {c['nombre']}",
        f"Evaluación integrada de {c['nombre']}: entrevista y resultados por ámbito.", fecha_texto(dia, 8),
        cab=[("Evaluado", c["nombre"]), ("Fecha y hora", f"{fecha_texto(dia, 8)}, {hora}"),
             ("Evaluadores", "; ".join(f"{nombre_de(a[2])} ({a[1].lower()})" for a in AMBITOS)),
             ("Vacantes consideradas", "VAC-01, VAC-02 y VAC-03")],
        tablas=[("Resultados por ámbito", filas, "antes")],
        hechos=f"Entrevista y tres ejercicios (soporte, gestión documental, automatización) el {fecha_texto(dia, 8)}. Puntajes: " +
               ", ".join(f"{etiqueta[k]} {v}/100" for k, v in PUNTAJES[n].items()) +
               f". Mejor resultado: {etiqueta[mejor].lower()}; resultado más bajo: {etiqueta[peor].lower()}. Perfil: {c['estudios']}, {c['inst']}, sin experiencia laboral formal; experiencia académica: {c['acad']}.",
        refs=[f"CV-0{n}", f"FOR-0{n}", "PER-01", "PER-02", "PER-03"],
        personas=["EMP-003", "EMP-009", "EMP-011"])

for n, (k, v) in enumerate(VACANTES.items(), 1):
    orden = sorted(CANDIDATOS, key=lambda x: -PUNTAJES[x][k])
    ganador = CANDIDATOS[GANADOR[k]]
    filas = [["Candidato", f"Puntaje en {k.replace('gestion', 'gestión documental').replace('automatizacion', 'automatización')}", "Posición"]] + [
        [CANDIDATOS[x]["nombre"], f"{PUNTAJES[x][k]}/100", f"{pos}.º"] for pos, x in enumerate(orden, 1)]
    registrar(f"MAT-0{n}", "T08", f"Matriz comparativa: {v['cargo'].lower()}",
        f"Comparación de los tres candidatos para {v['cargo'].lower()}; selección de {ganador['clave']}.", fecha_texto(13, 8),
        cab=[("Vacante", f"{v['id']} - {v['cargo']}"), ("Supervisor", nombre_y_cargo(v["sup"])),
             ("Fuente de los puntajes", "EVA-01, EVA-02 y EVA-03")],
        tablas=[("Comparación", filas, "antes")],
        cierre=f"## Decisión\nSe selecciona a {ganador['nombre']} para la vacante {v['id']} ({v['cargo']}, supervisa {nombre_de(v['sup'])}). Ingreso previsto: {INGRESO}.",
        hechos="Puntajes: " + "; ".join(f"{CANDIDATOS[x]['nombre']} {PUNTAJES[x][k]}/100" for x in orden) +
               f". Selección: {ganador['nombre']}. Cada candidato queda en el ámbito donde obtuvo su mejor puntaje.",
        refs=[f"PER-0{n}", "EVA-01", "EVA-02", "EVA-03"])

# constancias (T09): solo Mariana
candidata_1 = CANDIDATOS[1]
registrar("CER-01", "T09", "Representación identificativa de Mariana López",
    "Representación identificativa de Mariana, no válida para trámites.", fecha_texto(13, 8), fmt="pdf_escaneado",
    ia=False, foto=True,
    cab=[("Nombres y apellidos", candidata_1["nombre"]), ("Documento (ficticio)", "0900000001"),
         ("Nacionalidad", "Ecuatoriana"), ("Condición", "Representación simulada")],
    cierre="## Aviso\nRepresentación ficticia elaborada para una simulación. No es un documento de identidad ni puede usarse en ningún trámite.",
    hechos="Representación ficticia de datos identificativos de Mariana López Cárdenas, revisada el 13 de agosto de 2026.",
    refs=["CV-01"])
registrar("CER-02", "T09", "Constancia de matrícula de Mariana López",
    "Constancia de matrícula de Mariana con carrera, institución y semestre.", fecha_texto(27, 7), fmt="pdf_escaneado",
    ia=False,
    cab=[("Institución", candidata_1["inst"]), ("Estudiante", candidata_1["nombre"]), ("Carrera", "Sistemas"),
         ("Semestre", "Sexto"), ("Fecha de emisión", fecha_texto(27, 7))],
    cierre=f"## Constancia\nLa Secretaría de la {candidata_1['inst']} deja constancia de que {candidata_1['nombre']} se encuentra matriculada en el sexto semestre de la carrera de Sistemas.\n\n## Aviso\nConstancia simulada, sin validez para trámites.",
    hechos="Constancia de matrícula: sexto semestre de Sistemas, Universidad Ficticia del Litoral, emitida el 27 de julio de 2026.",
    refs=["CV-01"])
registrar("CER-03", "T09", "Referencia académica de Mariana López",
    "Referencia académica de Mariana emitida por un docente ficticio.", fecha_texto(31, 7), fmt="pdf_escaneado",
    cab=[("Emitida por", "Mgs. Carlos Mendoza Idrovo, docente de Soporte Técnico (ficticio)"),
         ("Institución", candidata_1["inst"]), ("Referida", candidata_1["nombre"]), ("Fecha de emisión", fecha_texto(31, 7))],
    cierre="## Aviso\nReferencia simulada, sin validez para trámites.",
    hechos=f"El docente conoce a Mariana de la materia de soporte técnico; destaca su orden al diagnosticar fallas y su trato con compañeros. Ella cursa {candidata_1['estudios'].lower()}. No menciones notas ni cifras.",
    refs=["CV-01"], personas=[])

# planes (T10)
registrar("PLA-01", "T10", "Plan de inducción para pasantes", "Plan de inducción para los tres incorporados, con actividades comunes y específicas.",
    fecha_texto(14, 8), autor="EMP-003", fmt="docx",
    cab=[("Participantes", ", ".join(c["nombre"] for c in CANDIDATOS.values())), ("Periodo", "17 al 18 de agosto de 2026"),
         ("Estado", "Planificado")],
    tablas=[("Actividades programadas", [
        ["Fecha y hora", "Actividad", "Responsable", "Participantes"],
        ["17 ago, 09:00", "Bienvenida y presentación del equipo", nombre_de("EMP-003"), "Los tres pasantes"],
        ["17 ago, 10:00", "Entrega de equipos y activación de cuentas", f"{nombre_de('EMP-013')} y {nombre_de('EMP-012')}", "Los tres pasantes"],
        ["17 ago, 11:30", "Recorrido por los procedimientos de TH y TI", nombre_de("EMP-002"), "Los tres pasantes"],
        ["18 ago, 09:00", "Inducción específica de soporte", nombre_de("EMP-009"), CANDIDATOS[1]["nombre"]],
        ["18 ago, 09:00", "Inducción específica de gestión documental", nombre_de("EMP-003"), CANDIDATOS[2]["nombre"]],
        ["18 ago, 09:00", "Inducción específica de automatización", nombre_de("EMP-011"), CANDIDATOS[3]["nombre"]]], "despues")],
    hechos=f"Plan elaborado el {fecha_texto(14, 8)} tras comunicar los resultados. Ingreso: {INGRESO}. Todo es futuro respecto a la fecha del plan. Equipos previstos: EQ-017, EQ-018 y EQ-019.",
    refs=["COR-01", "PER-01", "PER-02", "PER-03"], personas=["EMP-002", "EMP-003"])
registrar("PLA-02", "T10", "Plan de capacitación en protección de información",
    "Plan de capacitación sobre protección de información.", fecha_texto(8, 9), autor="EMP-002",
    cab=[("Actividad", "Capacitación sobre protección de información y uso de herramientas de IA"),
         ("Fecha prevista", f"{fecha_texto(24, 9)}, 10:00 a 12:00"), ("Modalidad", "Presencial"), ("Estado", "Planificada")],
    tablas=[("Actividades de preparación", [
        ["Fecha", "Actividad", "Responsable"],
        ["Hasta el 15 sep", "Preparar el material técnico (ORI-02)", nombre_de("EMP-011")],
        ["14 sep", "Enviar la convocatoria (COR-02)", f"{nombre_de('EMP-002')} con apoyo de {nombre_de('EMP-007')}"],
        ["24 sep", "Dictar la capacitación", nombre_de("EMP-011")]], "despues")],
    hechos=f"Plan del {fecha_texto(8, 9)}. La capacitación está prevista para el {fecha_texto(24, 9)} (futuro). Participan los tres pasantes y el personal que convoque TH. Coordina {nombre_de('EMP-002')}; el material lo prepara {nombre_de('EMP-011')}. No existe todavía evaluación de aprendizaje ni informe de ejecución.",
    refs=["MAN-01"], personas=["EMP-002", "EMP-007", "EMP-011"])
registrar("PLA-03", "T10", "Plan de mantenimiento del equipo EQ-028", "Plan de mantenimiento y continuidad para EQ-028, con préstamo previsto.",
    fecha_texto(21, 9), autor="EMP-010",
    cab=[("Equipo", "EQ-028 (usuario: Fernando Acosta Véliz, Finanzas)"), ("Equipo de reemplazo", "EQ-041 (préstamo temporal)"),
         ("Estado", "Planificado")],
    tablas=[("Cronograma previsto", [
        ["Fecha", "Actividad", "Responsable"],
        ["21 sep", "Diagnóstico inicial del EQ-028", nombre_de("EMP-010")],
        ["22 sep", "Préstamo del EQ-041 al usuario y retiro del EQ-028", nombre_de("EMP-013")],
        ["22 al 25 sep", "Mantenimiento del EQ-028", nombre_de("EMP-010")],
        ["25 sep", "Pruebas, devolución del EQ-041 y entrega del EQ-028", f"{nombre_de('EMP-010')} y {nombre_de('EMP-013')}"]], "despues")],
    hechos=f"Plan del {fecha_texto(21, 9)}, el día del reporte. Todo lo del cronograma es previsto, no realizado. Objetivo: que Fernando no pierda continuidad de trabajo mientras se repara su equipo.",
    refs=["TIC-01", "MAN-02"], personas=["EMP-010", "EMP-013", "EMP-018"])

# material de orientacion (T11)
registrar("ORI-01", "T11", "Orientación de incorporación", "Orientación de incorporación: responsables, recursos y canales internos simulados.",
    fecha_texto(14, 8), autor="EMP-003",
    hechos="Dirigido a los tres pasantes que ingresan el 17 de agosto de 2026. Incluye a quién acudir según el tema (TH: Camila Vera y Valeria Paredes; TI: Sofía Delgado y Esteban Andrade), los recursos que recibirán (equipo EQ-017, EQ-018 o EQ-019, cuenta de correo y accesos) y canales simulados (correo interno, mesa de ayuda de TI). Horario 09:00 a 13:00.",
    refs=["PLA-01", "MAN-03"], personas=["EMP-002", "EMP-003", "EMP-009", "EMP-010"])
registrar("ORI-02", "T11", "Material de capacitación: protección de información", "Material de capacitación sobre protección de información y uso de herramientas de IA.",
    fecha_texto(15, 9), autor="EMP-011",
    hechos="Material para la capacitación planificada el 24 de septiembre de 2026. Temas: qué es información sensible, buenas prácticas de contraseñas y correo, qué no pegar en una herramienta de IA (datos personales, datos de nómina, credenciales), ejemplos cotidianos y recomendaciones. Sin políticas oficiales inventadas.",
    refs=["PLA-02"], personas=["EMP-011"])
registrar("ORI-03", "T11", "Guía de reporte de incidentes y uso de equipos", "Guía de reporte de incidentes y uso de equipos.",
    fecha_texto(17, 8), autor="EMP-010",
    hechos="Guía para usuarios. Cómo reportar una falla a la mesa de ayuda de TI (qué datos dar: equipo, qué pasó, urgencia), qué esperar, cómo cuidar el equipo asignado y cómo devolverlo o pedir uno prestado. Sin plazos oficiales inventados.",
    refs=["MAN-02"], personas=["EMP-010", "EMP-012"])

# registros (T12): todo sale del codigo, sin modelo
registrar("REG-01", "T12", "Registro de personal", "Registro de personal: incorporaciones, supervisores, estado de requisitos y cambio de cargo de Jorge.",
    fecha_texto(4, 9), autor="EMP-003", ia=False,
    cab=[("Corte", f"Actualizado al {fecha_texto(4, 9)}")],
    tablas=[("Personal", [
        ["Persona", "Cargo", "Supervisor", "Ingreso / vigencia", "Estado"],
        [f"{CANDIDATOS[1]['nombre']} (EMP-019)", "Pasante de soporte de TI", nombre_de("EMP-009"), fecha_texto(17, 8), "Completado"],
        [f"{CANDIDATOS[2]['nombre']} (EMP-020)", "Pasante de gestión documental de TH", nombre_de("EMP-003"), fecha_texto(17, 8), "Completado"],
        [f"{CANDIDATOS[3]['nombre']} (EMP-021)", "Pasante de automatización de TI", nombre_de("EMP-011"), fecha_texto(17, 8), "Completado"],
        [f"{nombre_de('EMP-016')} (EMP-016)", "Asistente de control logístico (antes: Asistente)", nombre_de("EMP-015"), f"Vigente desde {fecha_texto(4, 9)}", "Completado"]], "antes"),
        ("Estado de requisitos", [
            ["Persona", "Requisito", "Fecha", "Estado"],
            [nombre_de("EMP-019"), "Identificación", fecha_texto(13, 8), "Completado"],
            [nombre_de("EMP-019"), "Constancia de matrícula", fecha_texto(13, 8), "Completado"],
            [nombre_de("EMP-019"), "Referencia académica", fecha_texto(13, 8), "Completado"],
            [nombre_de("EMP-019"), "Antecedentes penales (ver INF-01)", "-", "No aplicable"],
            [nombre_de("EMP-020"), "Revisión documental", "-", "Pendiente (fuera del alcance de esta versión)"],
            [nombre_de("EMP-021"), "Revisión documental", "-", "Pendiente (fuera del alcance de esta versión)"]], "antes"),
        ("Historial", [
            ["Fecha", "Evento", "Responsable"],
            [fecha_texto(13, 8), "Revisión de requisitos de Mariana López", f"{nombre_de('EMP-006')}, bajo supervisión de {nombre_de('EMP-003')}"],
            [fecha_texto(14, 8), "Comunicación de resultados de selección (COR-01)", nombre_de("EMP-002")],
            [fecha_texto(17, 8), "Incorporación de los tres pasantes", nombre_de("EMP-003")],
            [fecha_texto(4, 9), "Cambio de cargo de Jorge Medina; permisos revisados por TI", f"{nombre_de('EMP-015')} (solicita y valida)"]], "antes")],
    hechos="Registro de personal al 4 de septiembre de 2026. Incorporaciones del 17 de agosto, cambio de cargo de Jorge con vigencia 4 de septiembre.",
    refs=["COR-01", "CER-01", "CER-02", "CER-03", "INF-01"])
registrar("REG-02", "T12", "Registro de vacaciones de Carolina Rivas", "Registro de vacaciones de Carolina, con solicitud, aprobación y periodo vigente.",
    fecha_texto(8, 9), autor="EMP-004", ia=False,
    cab=[("Colaboradora", nombre_y_cargo("EMP-017")), ("Corte", f"Al {fecha_texto(8, 9)}")],
    tablas=[("Seguimiento", [
        ["Elemento", "Fecha", "Responsable", "Estado"],
        ["Solicitud presentada (SOL-03)", fecha_texto(7, 9), nombre_de("EMP-017"), "Completado"],
        ["Revisión de novedades", fecha_texto(8, 9), nombre_de("EMP-004"), "Completado"],
        ["Aprobación", fecha_texto(8, 9), nombre_de("EMP-002"), "Completado"],
        ["Periodo vigente de vacaciones", "12 al 16 de octubre de 2026", nombre_de("EMP-017"), "Pendiente (programado)"],
        ["Reincorporación", fecha_texto(19, 10), nombre_de("EMP-017"), "Pendiente"]], "antes")],
    hechos="Vacaciones aprobadas el 8 de septiembre de 2026 para el 12 al 16 de octubre.", refs=["SOL-03"])
registrar("REG-03", "T12", "Registro de activos", "Registro de activos: asignaciones, mantenimiento, préstamo y devolución de Carolina.",
    fecha_texto(6, 11), autor="EMP-013", ia=False,
    cab=[("Corte", f"Al {fecha_texto(6, 11)}")],
    tablas=[("Movimientos de equipos", [
        ["Equipo", "Usuario", "Movimiento", "Fecha", "Responsable", "Estado"],
        ["EQ-017", CANDIDATOS[1]["nombre"], "Asignación (ACT-01)", fecha_texto(17, 8), nombre_de("EMP-013"), "Completado"],
        ["EQ-018", CANDIDATOS[2]["nombre"], "Asignación (ACT-01)", fecha_texto(17, 8), nombre_de("EMP-013"), "Completado"],
        ["EQ-019", CANDIDATOS[3]["nombre"], "Asignación (ACT-01)", fecha_texto(17, 8), nombre_de("EMP-013"), "Completado"],
        ["EQ-041", nombre_de("EMP-018"), "Préstamo temporal (ACT-02)", fecha_texto(22, 9), nombre_de("EMP-013"), "Completado"],
        ["EQ-028", nombre_de("EMP-018"), "Ingreso a mantenimiento", fecha_texto(22, 9), nombre_de("EMP-010"), "Completado"],
        ["EQ-028", nombre_de("EMP-018"), "Mantenimiento finalizado y entregado (ACT-03)", fecha_texto(25, 9), nombre_de("EMP-010"), "Completado"],
        ["EQ-041", nombre_de("EMP-018"), "Devolución (ACT-03)", fecha_texto(25, 9), nombre_de("EMP-013"), "Completado"],
        ["EQ-033", nombre_de("EMP-017"), "Devolución por desvinculación", fecha_texto(6, 11), nombre_de("EMP-013"), "Completado"]], "antes")],
    cierre="## Observaciones\nLa devolución del EQ-033 se registra aquí y en el informe INF-03; no se elaboró acta adicional.",
    hechos="Registro de activos con corte al 6 de noviembre de 2026. EQ-033 devuelto por Carolina el 6 de noviembre.",
    refs=["ACT-01", "ACT-02", "ACT-03"])


# actas (T13)
def fila_acta(n, apartado, eq):
    c = CANDIDATOS[n]
    return [apartado, f"{c['nombre']} ({EMPLEADOS[c['emp']][1]})", eq, "Entregado", "Conforme (simulada)"]


registrar("ACT-01", "T13", "Acta de entrega de equipos a pasantes", "Acta conjunta de entrega de EQ-017, EQ-018 y EQ-019, con apartados individuales.",
    fecha_texto(17, 8), fmt="pdf",
    cab=[("Entrega", nombre_y_cargo("EMP-013")), ("Autoriza", nombre_y_cargo("EMP-008")), ("Hora", "10:00"), ("Estado", "Entregado")],
    tablas=[("Apartados de entrega", [["Apartado", "Receptor", "Equipo", "Estado", "Conformidad"],
                                      fila_acta(1, "A", "EQ-017"), fila_acta(2, "B", "EQ-018"), fila_acta(3, "C", "EQ-019")], "antes")],
    cierre="## Novedades\nSin novedades en la entrega.\n\n## Conformidad (simulada)\nLos receptores manifiestan su conformidad. Acta sin firmas auténticas.",
    hechos="Entrega conjunta el 17 de agosto de 2026 a las 10:00, según el plan de inducción. Equipos EQ-017 (Mariana), EQ-018 (Luis), EQ-019 (Natalia).",
    refs=["SOL-02"], personas=["EMP-013", "EMP-008"])
registrar("ACT-02", "T13", "Acta de préstamo del equipo EQ-041", "Acta de préstamo temporal de EQ-041 a Fernando.", fecha_texto(22, 9), fmt="pdf",
    cab=[("Entrega", nombre_y_cargo("EMP-013")), ("Recibe", nombre_y_cargo("EMP-018")), ("Autoriza", nombre_y_cargo("EMP-008")), ("Estado", "Préstamo vigente")],
    tablas=[("Recurso prestado", [["Equipo", "Motivo", "Devolución prevista"],
                                  ["EQ-041", "Mantenimiento del EQ-028 (TIC-01)", fecha_texto(25, 9)]], "antes")],
    cierre="## Novedades\nSin novedades en la entrega.\n\n## Conformidad (simulada)\nFernando Acosta manifiesta su conformidad con el préstamo. Acta sin firmas auténticas.",
    hechos="Préstamo del EQ-041 el 22 de septiembre de 2026 mientras el EQ-028 está en mantenimiento. La devolución está prevista para el 25 de septiembre (aún no ocurre).",
    refs=["PLA-03"], personas=["EMP-013", "EMP-018"])
registrar("ACT-03", "T13", "Acta de devolución de EQ-041 y recepción de EQ-028", "Acta de devolución de EQ-041 y recepción de EQ-028 por Fernando.", fecha_texto(25, 9), fmt="pdf",
    cab=[("Recibe (TI)", nombre_y_cargo("EMP-013")), ("Entrega (TI)", nombre_y_cargo("EMP-010")), ("Usuario", nombre_y_cargo("EMP-018")), ("Estado", "Cerrada")],
    tablas=[("Movimientos", [["Equipo", "Operación", "Estado"],
                             ["EQ-041", "Devuelto por el usuario", "Devuelto"],
                             ["EQ-028", "Recibido por el usuario tras mantenimiento", "Entregado"]], "antes")],
    cierre="## Novedades\nEl EQ-028 se entrega con las pruebas de funcionamiento superadas (ver INF-02).\n\n## Conformidad (simulada)\nFernando Acosta manifiesta su conformidad. Acta sin firmas auténticas.",
    hechos="Devolución del EQ-041 y recepción del EQ-028 el 25 de septiembre de 2026, una vez finalizado el mantenimiento. Acta que cierra el ACT-02.",
    refs=["ACT-02", "INF-02"], personas=["EMP-010", "EMP-013", "EMP-018"])

# informes (T14)
registrar("INF-01", "T14", "Informe jurídico sobre antecedentes penales", "Informe jurídico ficticio sobre la pertinencia de solicitar antecedentes penales.",
    fecha_texto(6, 8), fmt="pdf", autor="EMP-014",
    cab=[("Consulta de", nombre_y_cargo("EMP-002")), ("Asunto", "Pertinencia de solicitar antecedentes penales a postulantes a pasantía")],
    cierre="## Emisión\nInforme ficticio emitido por Ricardo Salazar Peña, Asesor legal. Sin firma auténtica.",
    hechos="Consulta de TH el 6 de agosto de 2026, durante la selección de tres pasantes de media jornada (soporte, gestión documental, automatización) que acceden a equipos y sistemas de AKROS bajo supervisión. Conclusión: no se considera pertinente solicitar antecedentes penales para estas pasantías, porque los perfiles no lo exigen y bastan los requisitos de formación y las referencias académicas. El informe es un ejercicio ficticio, no cita normas y no sustituye una asesoría real.",
    refs=["PER-01", "PER-02", "PER-03", "MAN-01"], personas=["EMP-014", "EMP-002"])
registrar("INF-02", "T14", "Informe de mantenimiento del equipo EQ-028", "Informe de mantenimiento de EQ-028 y pruebas de funcionamiento.",
    fecha_texto(25, 9), fmt="pdf", autor="EMP-010",
    cab=[("Equipo", "EQ-028"), ("Usuario", nombre_y_cargo("EMP-018")), ("Ticket asociado", "TIC-01")],
    hechos="Fernando reportó el 21 de septiembre de 2026 que el EQ-028 se apagaba solo (falla de encendido intermitente). Sofía Delgado diagnosticó el 21; el 22 el equipo ingresó a mantenimiento y Fernando recibió el EQ-041 en préstamo. Mantenimiento: revisión de la fuente de poder y la ventilación, limpieza interna y actualización del sistema. Pruebas del 25 de septiembre: arranque repetido sin apagados, uso con carga normal durante una hora, conexión a red y a las aplicaciones habituales: todas superadas. El 25 de septiembre se devolvió el EQ-041 y se entregó el EQ-028.",
    refs=["TIC-01", "PLA-03"], personas=["EMP-010", "EMP-013", "EMP-018"])
registrar("INF-03", "T14", "Informe de cierre de desvinculación de Carolina Rivas", "Informe de cierre de desvinculación de Carolina: devolución, accesos y pendientes.",
    fecha_texto(6, 11), fmt="pdf", autor="EMP-003",
    cab=[("Colaboradora", nombre_y_cargo("EMP-017")), ("Notificación", fecha_texto(2, 11)), ("Efecto de la salida", fecha_texto(6, 11))],
    hechos="La salida se notificó el 2 de noviembre de 2026 (COR-03) y tuvo efecto el 6 de noviembre. Carolina devolvió el EQ-033 el 6 de noviembre, recibido por Diego Romero (registrado en REG-03; no se hizo acta). La cuenta se desactivó a las 17:00 del 6 de noviembre y Sofía Delgado verificó el bloqueo. Pendiente: cierre final de información laboral a cargo de Nómina (Lucía Zambrano), fuera del alcance de este corpus. El ticket TIC-03 (29 de septiembre) fue un problema de acceso anterior, sin relación con esta desactivación.",
    refs=["COR-03", "REG-03"], personas=["EMP-003", "EMP-010", "EMP-013", "EMP-005"])

# tickets (T15)
registrar("TIC-01", "T15", "Ticket TIC-01: falla del equipo EQ-028", "Ticket de Fernando: reporte inicial, diagnóstico, actuaciones y resolución.",
    fecha_texto(21, 9), fmt="txt", cab_auto=False,
    cab=[("ID", "TIC-01"), ("Solicitante", nombre_y_cargo("EMP-018")), ("Fecha de reporte", fecha_texto(21, 9)), ("Recurso", "EQ-028"),
         ("Prioridad", "Alta"), ("Responsable", nombre_y_cargo("EMP-010")), ("Registrado por", nombre_y_cargo("EMP-012")), ("Estado", f"Resuelto el {fecha_texto(25, 9)}")],
    hechos="21 sep: Fernando reporta que el EQ-028 se apaga solo; Mateo registra el ticket; Sofía diagnostica falla de encendido intermitente y decide mantenimiento. 22 sep: se presta el EQ-041 (ACT-02) y el EQ-028 pasa a mantenimiento. 25 sep: termina el mantenimiento, pruebas superadas, se devuelve el EQ-041 y se entrega el EQ-028 (ACT-03, INF-02). Ticket cerrado.",
    refs=["MAN-02"], personas=["EMP-010", "EMP-012", "EMP-018"])
registrar("TIC-02", "T15", "Ticket TIC-02: problema de conectividad", "Ticket de Jorge: problema de conectividad, acciones y resultado.",
    fecha_texto(28, 9), fmt="txt", cab_auto=False,
    cab=[("ID", "TIC-02"), ("Solicitante", nombre_y_cargo("EMP-016")), ("Fecha de reporte", fecha_texto(28, 9)), ("Recurso", "Equipo de trabajo asignado y conexión de red"),
         ("Prioridad", "Media"), ("Responsable", nombre_y_cargo("EMP-010")), ("Registrado por", nombre_y_cargo("EMP-012")), ("Estado", f"Resuelto el {fecha_texto(28, 9)}")],
    hechos="28 sep: Jorge reporta que su equipo no se conecta a la red de la oficina; Mateo registra el ticket y hace comprobaciones básicas (cable, adaptador, reinicio) sin éxito; escala a Sofía. Sofía detecta una configuración de red incorrecta, la corrige y confirma con Jorge que ya navega y accede a sus aplicaciones. Ticket cerrado el mismo día.",
    refs=["MAN-02"], personas=["EMP-010", "EMP-012", "EMP-016"])
registrar("TIC-03", "T15", "Ticket TIC-03: problema de acceso a la cuenta", "Ticket de Carolina: problema de acceso, acciones y resultado anterior a su salida.",
    fecha_texto(29, 9), fmt="txt", cab_auto=False,
    cab=[("ID", "TIC-03"), ("Solicitante", nombre_y_cargo("EMP-017")), ("Fecha de reporte", fecha_texto(29, 9)), ("Recurso", "Cuenta de usuario corporativa"),
         ("Prioridad", "Media"), ("Responsable", nombre_y_cargo("EMP-010")), ("Registrado por", nombre_y_cargo("EMP-012")), ("Estado", f"Resuelto el {fecha_texto(29, 9)}")],
    hechos="29 sep: Carolina no puede ingresar a su cuenta (bloqueada tras varios intentos fallidos); Mateo registra el ticket; Sofía verifica el bloqueo, restablece el acceso y pide a Carolina cambiar su clave al ingresar. Carolina confirma el acceso. Ticket cerrado el mismo día. Es un incidente ordinario, anterior y ajeno a su futura salida.",
    refs=["MAN-02"], personas=["EMP-010", "EMP-012", "EMP-017"])

# correos (T16)
ZONA_HORARIA = timezone(timedelta(hours=-5))
registrar("COR-01", "T16", "Resultados de selección de pasantes", "Correo interno de TH a los responsables con los tres resultados de selección y fecha de ingreso.",
    fecha_texto(14, 8), fmt="eml",
    mail=dict(de="EMP-002", para=["EMP-009", "EMP-003", "EMP-011"], cc=["EMP-001", "EMP-008"],
              fecha=datetime(2026, 8, 14, 10, 30, tzinfo=ZONA_HORARIA),
              asunto="Resultados del proceso de selección de pasantes", adj=["MAT-01", "MAT-02", "MAT-03"]),
    hechos=f"Resultados: {CANDIDATOS[1]['nombre']} para soporte (VAC-01, supervisa {nombre_de('EMP-009')}); {CANDIDATOS[2]['nombre']} para gestión documental (VAC-02, supervisa {nombre_de('EMP-003')}); {CANDIDATOS[3]['nombre']} para automatización (VAC-03, supervisa {nombre_de('EMP-011')}). Ingreso el {INGRESO}. Se pide a los supervisores preparar la recepción. No des puntajes.",
    refs=["MAT-01", "MAT-02", "MAT-03"], personas=["EMP-002"])
registrar("COR-02", "T16", "Convocatoria a capacitación", "Convocatoria a capacitación, sin afirmar que ya se ejecutó.", fecha_texto(14, 9), fmt="eml",
    mail=dict(de="EMP-002", para=["EMP-019", "EMP-020", "EMP-021"], cc=["EMP-009", "EMP-003", "EMP-011", "EMP-007"],
              fecha=datetime(2026, 9, 14, 9, 0, tzinfo=ZONA_HORARIA),
              asunto="Convocatoria: capacitación sobre protección de información (24 de septiembre)", adj=[]),
    hechos=f"Se convoca a la capacitación sobre protección de información y uso de herramientas de IA el {fecha_texto(24, 9)}, de 10:00 a 12:00, presencial. La dictará {nombre_de('EMP-011')}. Se pide confirmar asistencia a {nombre_de('EMP-007')} respondiendo este correo. La capacitación aún no se realiza.",
    refs=["PLA-02"], personas=["EMP-002", "EMP-007", "EMP-011"])
registrar("COR-03", "T16", "Notificación de desvinculación", "Notificación de desvinculación de Carolina y autorización del momento de desactivación.", fecha_texto(2, 11), fmt="eml",
    mail=dict(de="EMP-002", para=["EMP-008", "EMP-010"], cc=["EMP-003", "EMP-001", "EMP-013"],
              fecha=datetime(2026, 11, 2, 9, 0, tzinfo=ZONA_HORARIA),
              asunto="Desvinculación de Carolina Rivas: devolución de equipo y desactivación de cuenta", adj=[]),
    hechos=f"Se notifica la salida de Carolina Rivas Ortega (Ejecutiva Comercial) con efecto el {fecha_texto(6, 11)}. Devolverá el equipo EQ-033 ese día. TH autoriza desactivar su cuenta a las 17:00 del {fecha_texto(6, 11)}, no antes. Diego Romero recibirá el equipo. Pide a TI confirmar por correo cuando la cuenta esté desactivada. No des motivos de la salida.",
    refs=["MAN-03"], personas=["EMP-002", "EMP-010", "EMP-013"])


# ---------- ampliacion: 16 documentos mas (el 4.º de cada tipo) ----------
# Entra Tomas Aguirre como cuarto candidato (EMP-022) y VAC-04 como cuarta plaza.
# Todo se agrega DESPUES de armar los 48 documentos de arriba: los diccionarios
# crecen, pero los documentos viejos ya quedaron con sus datos fijos.
EMPLEADOS["EMP-022"] = ("Tomás Aguirre Mendoza", "Pasante de infraestructura de TI")

CANDIDATOS[4] = dict(emp="EMP-022", clave="Tomás", cod="tomas.aguirre", tel="0990000004",
               estudios="Sexto semestre de la carrera de Redes",
               inst="Instituto Universitario Ficticio de la Sierra",
               acad="redes, inventario y configuración de infraestructura: prácticas de configuración de equipos de red en el laboratorio, levantamiento del inventario de equipos del laboratorio y documentación de topologías en proyectos de curso",
               conoc="Redes y direccionamiento, configuración de equipos de infraestructura, inventario de activos, Windows")
CANDIDATOS[4]["nombre"] = EMPLEADOS["EMP-022"][0]
CANDIDATOS[4]["mail"] = f"{CANDIDATOS[4]['cod']}@correo-ficticio.example"
candidato_4 = CANDIDATOS[4]

VACANTES["infraestructura"] = dict(
    id="VAC-04", cargo="Pasante de infraestructura", area="TI", sup="EMP-009",
    funciones="apoyar el inventario de equipos y activos de TI; colaborar en la configuración básica de equipos y de la red de la oficina; registrar los cambios en hojas de seguimiento; escalar lo que no pueda resolver",
    conoc="redes (direccionamiento, cableado y conectividad); Windows; inventario y documentación de configuraciones")
vacante_4 = VACANTES["infraestructura"]

# puntajes con el cuarto ambito; los de los tres primeros en los otros ambitos no cambian
AMBITOS_4 = AMBITOS + [("infraestructura", "Infraestructura", "EMP-009",
                       "redes, inventario y configuración de infraestructura")]
PUNTAJES_4 = {n: dict(p) for n, p in PUNTAJES.items()}
for n, p in {1: 70, 2: 62, 3: 76}.items():
    PUNTAJES_4[n]["infraestructura"] = p
PUNTAJES_4[4] = {"soporte": 78, "gestion": 66, "automatizacion": 70, "infraestructura": 92}

# convocados a la capacitacion: EMP-001 a EMP-013 y EMP-015 a EMP-022 (Ricardo no va)
CONVOCADOS_CAP = [f"EMP-{n:03d}" for n in range(1, 23) if n != 14]
AUSENTES_CAP = ["EMP-005", "EMP-016"]
ASISTENTES_CAP = [i for i in CONVOCADOS_CAP if i not in AUSENTES_CAP]
NOMBRES_AUSENTES = " y ".join(nombre_de(i) for i in AUSENTES_CAP)

# --- MAN-04 (T01) ---
manual_4 = dict(titulo="Manual de control de accesos y manejo de información", elabora="EMP-009", aprueba="EMP-008",
            area="Tecnologías de la Información", imagen="diagrama_accesos",
            alcance="autorización, asignación, revisión y retiro de cuentas y permisos, y manejo de archivos e información de trabajo; complementa a MAN-01, MAN-02 y MAN-03 sin repetirlos",
            personas=["EMP-001", "EMP-002", "EMP-003", "EMP-008", "EMP-009", "EMP-010", "EMP-011", "EMP-013"],
            procesos=[
                ("Autorización de cuentas y accesos", "EMP-008", "EMP-010", "EMP-009"),
                ("Asignación de permisos por perfil", "EMP-008", "EMP-009", "EMP-010"),
                ("Revisión periódica de permisos", "EMP-008", "EMP-009", "EMP-003"),
                ("Manejo de archivos e información de trabajo", "EMP-008", "EMP-011", "EMP-010"),
                ("Retiro de accesos por cambio de cargo o salida", "EMP-002", "EMP-010", "EMP-008"),
            ],
            asociados=["SOL-02", "ORI-02", "ORI-04", "COR-04", "REG-01", "PLA-04", "ACT-04", "INF-03"])
MANUALES["MAN-04"] = manual_4
registrar("MAN-04", "T01", manual_4["titulo"], f"{manual_4['titulo']}.", fecha_texto(31, 7), fmt="pdf", ia=True,
    hechos=f"Alcance del manual: {manual_4['alcance']}. Es un documento general; no menciones personas ni casos concretos.",
    personas=manual_4["personas"], manual=manual_4)

# --- SOL-04 (T02) ---
registrar("SOL-04", "T02", "Solicitud de cambio de cargo de Jorge Medina",
    "Solicitud de cambio de cargo de Jorge, con nuevas funciones, fecha efectiva y aprobación.", fecha_texto(1, 9),
    cab=[("Solicitante", nombre_y_cargo("EMP-015")), ("Destinatario", nombre_y_cargo("EMP-002")), ("Colaborador", nombre_y_cargo("EMP-016")),
         ("Cargo actual", "Asistente de Logística"), ("Cargo solicitado", "Asistente de control logístico"),
         ("Fecha efectiva", fecha_texto(4, 9)), ("Aprobación", f"Aprobada el {fecha_texto(2, 9)} por {nombre_de('EMP-002')}"),
         ("Estado", "Aprobada")],
    hechos=f"Presentada el {fecha_texto(1, 9)} por {nombre_de('EMP-015')}, que solicita y valida el cambio; aprobada el {fecha_texto(2, 9)}; vigente desde el {fecha_texto(4, 9)}. Nuevo cargo: asistente de control logístico. Nuevas funciones: apoyar el control de despachos y recepciones; mantener actualizado el registro de inventario logístico; confirmar novedades con la coordinadora. El cambio no incluye modificación salarial: no menciones remuneración. Después de la vigencia, TI revisa los permisos que correspondan (es posterior a la solicitud). Procedimiento: MAN-01.",
    refs=["MAN-01"], personas=["EMP-015", "EMP-016", "EMP-002"])

# --- PER-04 y ANU-04 (T03, T04) ---
cargo_min_4 = vacante_4["cargo"].lower()
registrar("PER-04", "T03", f"Perfil del {cargo_min_4}", f"Perfil del {cargo_min_4} ({vacante_4['id']}).", fecha_texto(4, 8), autor="EMP-002",
    cab=[("Vacante", vacante_4["id"]), ("Área", vacante_4["area"]), ("Supervisor", nombre_y_cargo(vacante_4["sup"])), ("Estado", "Vigente")],
    hechos=f"{vacante_4['cargo']}, área {vacante_4['area']}, supervisa {nombre_de(vacante_4['sup'])}. Pasantía de media jornada, de 09:00 a 13:00. Formación: estudiante de Sistemas, Redes o afín, desde quinto semestre. Funciones: {vacante_4['funciones']}. Conocimientos: {vacante_4['conoc']}. No se exige experiencia laboral; cuenta la experiencia académica.",
    refs=["SOL-01"], personas=[vacante_4["sup"]])
registrar("ANU-04", "T04", f"Anuncio de vacante: {cargo_min_4}", f"Anuncio de la vacante de {cargo_min_4}.", fecha_texto(5, 8),
    cab=[("Vacante", vacante_4["id"]), ("Publicación", fecha_texto(5, 8)), ("Cierre de postulaciones", fecha_texto(7, 8)),
         ("Postulación", "talento.humano@akros.example (simulado)")],
    hechos=f"Se publica {vacante_4['cargo']} en {vacante_4['area']}. Funciones: {vacante_4['funciones']}. Requisitos: estudiante de Sistemas, Redes o afín desde quinto semestre; {vacante_4['conoc']}. Horario 09:00 a 13:00. Para postular se envían el currículum y el formulario de postulación al correo simulado de TH hasta el {fecha_texto(7, 8)}. No cambies nada respecto del perfil PER-04.",
    refs=["PER-04"])

# --- CV-04 y FOR-04 (T05, T06) ---
registrar("CV-04", "T05", f"Currículum de {candidato_4['nombre']}", f"Currículum de {candidato_4['nombre']}.", fecha_texto(7, 8), fmt="pdf",
    foto=True, cab_auto=False,
    cab=[("Nombre", candidato_4["nombre"]), ("Teléfono", candidato_4["tel"]), ("Correo", candidato_4["mail"]), ("Actualizado", fecha_texto(7, 8))],
    hechos=f"{candidato_4['nombre']}. Estudios en curso: {candidato_4['estudios']}, {candidato_4['inst']}. Experiencia académica: {candidato_4['acad']}. Experiencia laboral: no registra experiencia laboral formal. Conocimientos: {candidato_4['conoc']}. Disponibilidad: 09:00 a 13:00.")
filas = [["Campo", "Registro", "Estado"],
         ["Nombre completo", candidato_4["nombre"], "Registrado"],
         ["Correo de contacto", candidato_4["mail"], "Registrado"],
         ["Teléfono", candidato_4["tel"], "Registrado"],
         ["Formación en curso", f"{candidato_4['estudios']}, {candidato_4['inst']}", "Registrado"]]
filas += [[f"{v['id']} - {v['cargo']}", "Interés: sí", "Registrado"] for v in VACANTES.values()]
filas += [["Disponibilidad", "09:00 a 13:00", "Registrado"],
          ["Experiencia laboral formal", "-", "No aplica"],
          ["Currículum adjunto", "CV-04", "Registrado"],
          ["Cédula de identidad", "Sin entregar a la fecha", "Pendiente"],
          ["Referencia académica", "Sin entregar a la fecha", "Pendiente"]]
registrar("FOR-04", "T06", f"Formulario de postulación de {candidato_4['nombre']}",
    f"Postulación de {candidato_4['nombre']}, con vacantes de interés y disponibilidad.", fecha_texto(7, 8),
    cab=[("Postulante", candidato_4["nombre"]), ("Fecha de postulación", fecha_texto(7, 8))],
    tablas=[("Datos de la postulación", filas, "antes")],
    hechos=f"{candidato_4['nombre']} declara interés en las cuatro vacantes (VAC-01, VAC-02, VAC-03 y VAC-04). Estudia {candidato_4['estudios'].lower()} en {candidato_4['inst']}. Disponible de 09:00 a 13:00.",
    refs=["CV-04", "ANU-01", "ANU-02", "ANU-03", "ANU-04"])

# --- EVA-04 y MAT-04 (T07, T08) ---
etiqueta_4 = {a[0]: a[1] for a in AMBITOS_4}
puntajes_4 = PUNTAJES_4[4]
mejor_4 = max(puntajes_4, key=puntajes_4.get)
peor_4 = min(puntajes_4, key=puntajes_4.get)
filas = [["Ámbito", "Criterios valorados", "Evaluador", "Puntaje"]] + [
    [a[1], a[3], nombre_de(a[2]), f"{puntajes_4[a[0]]}/100"] for a in AMBITOS_4]
registrar("EVA-04", "T07", f"Evaluación integrada de {candidato_4['nombre']}",
    f"Evaluación integrada de {candidato_4['nombre']}: entrevista y resultados por ámbito.", fecha_texto(11, 8),
    cab=[("Evaluado", candidato_4["nombre"]), ("Fecha y hora", f"{fecha_texto(11, 8)}, 10:30"),
         ("Evaluadores", "; ".join(f"{nombre_de(a[2])} ({a[1].lower()})" for a in AMBITOS_4)),
         ("Vacantes consideradas", "VAC-01, VAC-02, VAC-03 y VAC-04")],
    tablas=[("Resultados por ámbito", filas, "antes")],
    hechos=f"Entrevista y cuatro ejercicios (soporte, gestión documental, automatización, infraestructura) el {fecha_texto(11, 8)}. Puntajes: " +
           ", ".join(f"{etiqueta_4[k]} {v}/100" for k, v in puntajes_4.items()) +
           f". Mejor resultado: {etiqueta_4[mejor_4].lower()}; resultado más bajo: {etiqueta_4[peor_4].lower()}. Perfil: {candidato_4['estudios']}, {candidato_4['inst']}, sin experiencia laboral formal; experiencia académica: {candidato_4['acad']}.",
    refs=["CV-04", "FOR-04", "PER-01", "PER-02", "PER-03", "PER-04"],
    personas=["EMP-003", "EMP-009", "EMP-011"])

orden_4 = sorted(PUNTAJES_4, key=lambda x: -PUNTAJES_4[x]["infraestructura"])
filas = [["Candidato", "Puntaje en infraestructura", "Posición"]] + [
    [CANDIDATOS[x]["nombre"], f"{PUNTAJES_4[x]['infraestructura']}/100", f"{pos}.º"] for pos, x in enumerate(orden_4, 1)]
registrar("MAT-04", "T08", f"Matriz comparativa: {cargo_min_4}",
    f"Comparación de los cuatro candidatos para {cargo_min_4}; selección de {candidato_4['clave']}.", fecha_texto(13, 8),
    cab=[("Vacante", f"{vacante_4['id']} - {vacante_4['cargo']}"), ("Supervisor", nombre_y_cargo(vacante_4["sup"])),
         ("Fuente de los puntajes", "EVA-01, EVA-02, EVA-03 y EVA-04")],
    tablas=[("Comparación", filas, "antes")],
    cierre=f"## Decisión\nSe selecciona a {candidato_4['nombre']} para la vacante {vacante_4['id']} ({vacante_4['cargo']}, supervisa {nombre_de(vacante_4['sup'])}). Ingreso previsto: {INGRESO}.",
    hechos="Puntajes en infraestructura: " + "; ".join(f"{CANDIDATOS[x]['nombre']} {PUNTAJES_4[x]['infraestructura']}/100" for x in orden_4) +
           f". Selección: {candidato_4['nombre']}. Fundamenta la decisión en el puntaje, la entrevista y la correspondencia con las funciones del perfil PER-04, no solo en la cifra.",
    refs=["PER-04", "EVA-01", "EVA-02", "EVA-03", "EVA-04"])

# --- CER-04 (T09) ---
registrar("CER-04", "T09", "Constancia de matrícula de Tomás Aguirre",
    "Constancia de matrícula de Tomás con carrera, institución y semestre.", fecha_texto(28, 7), fmt="pdf_escaneado",
    ia=False,
    cab=[("Institución", candidato_4["inst"]), ("Estudiante", candidato_4["nombre"]), ("Carrera", "Redes"),
         ("Semestre", "Sexto"), ("Fecha de emisión", fecha_texto(28, 7))],
    cierre=f"## Constancia\nLa Secretaría del {candidato_4['inst']} deja constancia de que {candidato_4['nombre']} se encuentra matriculado en el sexto semestre de la carrera de Redes.\n\n## Aviso\nConstancia simulada, sin validez para trámites.",
    hechos="Constancia de matrícula: sexto semestre de Redes, Instituto Universitario Ficticio de la Sierra, emitida el 28 de julio de 2026.",
    refs=["CV-04"])

# --- PLA-04 (T10) ---
registrar("PLA-04", "T10", "Plan de desvinculación de Carolina Rivas",
    "Plan de desvinculación de Carolina: recursos, responsables, comprobaciones y horarios.", fecha_texto(3, 11),
    autor="EMP-003",
    cab=[("Colaboradora", nombre_y_cargo("EMP-017")), ("Notificación", fecha_texto(2, 11)), ("Efecto de la salida", fecha_texto(6, 11)),
         ("Equipo a devolver", "EQ-033"), ("Estado", "Planificado")],
    tablas=[("Actividades y comprobaciones previstas", [
        ["Fecha y hora", "Actividad", "Responsable"],
        ["6 nov, durante la jornada", "Devolución del EQ-033 y revisión de su estado", f"{nombre_de('EMP-013')} (recibe)"],
        ["6 nov, durante la jornada", "Registro de la devolución en el acta individual (ACT-04) y en el registro de activos (REG-03)", nombre_de("EMP-013")],
        ["6 nov, 17:00", "Desactivación de la cuenta, autorizada por TH y no antes de esa hora", nombre_de("EMP-010")],
        ["6 nov, después de las 17:00", "Verificación del bloqueo y confirmación por correo a TH", nombre_de("EMP-010")],
        ["Después del 6 nov", "Informe de cierre (INF-03)", nombre_de("EMP-003")],
        ["Pendiente (fuera del alcance)", "Cierre final de información laboral", nombre_de("EMP-005")]], "despues")],
    hechos=f"Plan elaborado el {fecha_texto(3, 11)}, después de la notificación del {fecha_texto(2, 11)} (COR-03). La salida tiene efecto el {fecha_texto(6, 11)}; Carolina devuelve el EQ-033 ese día y su cuenta permanece activa hasta las 17:00, momento autorizado por TH para desactivarla. Todo lo del cronograma es previsto, no realizado. Procedimiento: MAN-03.",
    refs=["COR-03", "MAN-03"], personas=["EMP-002", "EMP-003", "EMP-010", "EMP-013", "EMP-017"])

# --- ORI-04 (T11) ---
registrar("ORI-04", "T11", "Orientación sobre cuentas, permisos y manejo de archivos",
    "Orientación sobre uso de cuentas, permisos y manejo de archivos, con ejemplos para los nuevos pasantes.",
    fecha_texto(14, 8), autor="EMP-009",
    hechos="Dirigida a los cuatro pasantes que ingresan el 17 de agosto de 2026. Temas: para qué sirve la cuenta personal y por qué no se comparte ni se anota la clave; los permisos son los aprobados para su cargo y cualquier acceso adicional se pide a su supervisor (Esteban Andrade para soporte e infraestructura, Camila Vera para gestión documental, Paula Benítez para automatización), nunca por cuenta propia; dónde guardar los archivos de trabajo y cómo nombrarlos; qué hacer si se pierde un acceso o se recibe un archivo que no corresponde. Incluye ejemplos cotidianos para cada puesto. Sin políticas oficiales inventadas ni contraseñas reales.",
    refs=["MAN-04", "SOL-02"], personas=["EMP-003", "EMP-009", "EMP-011"])

# --- REG-04 (T12): asistencia a capacitacion, todo desde el codigo ---
filas_asis = [["ID", "Persona", "Cargo", "Asistencia"]] + [
    [i, nombre_de(i), EMPLEADOS[i][1], "Ausente" if i in AUSENTES_CAP else "Asistió"] for i in CONVOCADOS_CAP]
filas_aus = [["Persona", "Cargo", "Observación"]] + [
    [nombre_de(i), EMPLEADOS[i][1], "Sin justificación registrada"] for i in AUSENTES_CAP]
registrar("REG-04", "T12", "Registro de asistencia a capacitación",
    "Registro de asistencia a la capacitación, con convocados, asistentes y ausencias.", fecha_texto(24, 9),
    autor="EMP-007", ia=False,
    cab=[("Actividad", "Capacitación sobre protección de información y uso de herramientas de IA"),
         ("Fecha y hora", f"{fecha_texto(24, 9)}, 10:00 a 12:00"), ("Modalidad", "Presencial"),
         ("Coordina", nombre_y_cargo("EMP-002")), ("Facilitadora", nombre_y_cargo("EMP-011")),
         ("Resumen", f"{len(CONVOCADOS_CAP)} convocados; {len(ASISTENTES_CAP)} asistentes; {len(AUSENTES_CAP)} ausencias")],
    tablas=[("Asistencia", filas_asis, "antes"), ("Ausencias", filas_aus, "antes")],
    hechos=f"Capacitación del {fecha_texto(24, 9)}: {len(CONVOCADOS_CAP)} convocados (EMP-001 a EMP-013 y EMP-015 a EMP-022), {len(ASISTENTES_CAP)} asistentes y {len(AUSENTES_CAP)} ausentes ({NOMBRES_AUSENTES}). Asistencia registrada por {nombre_de('EMP-007')}.",
    refs=["PLA-02", "COR-02"])

# --- ACT-04 (T13) ---
registrar("ACT-04", "T13", "Acta de devolución del equipo EQ-033", "Acta de devolución de EQ-033 por Carolina, con estado y observaciones.",
    fecha_texto(6, 11), fmt="pdf",
    cab=[("Entrega", nombre_y_cargo("EMP-017")), ("Recibe (TI)", nombre_y_cargo("EMP-013")), ("Autoriza (TH)", nombre_y_cargo("EMP-002")), ("Estado", "Cerrada")],
    tablas=[("Recurso devuelto", [["Equipo", "Usuaria", "Operación", "Estado"],
                                  ["EQ-033", nombre_de("EMP-017"), "Devolución por desvinculación", "Devuelto"]], "antes")],
    cierre="## Novedades\nEl equipo se recibe sin daños visibles ni piezas faltantes. Sin otras novedades.\n\n## Conformidad (simulada)\nCarolina Rivas manifiesta su conformidad con la devolución. Acta sin firmas auténticas.",
    hechos=f"Devolución del EQ-033 el {fecha_texto(6, 11)} por Carolina Rivas, recibido por Diego Romero. El equipo estaba asignado a Carolina desde antes de este proceso. Es la devolución prevista en PLA-04. La desactivación de la cuenta es posterior (17:00) y no forma parte de esta acta.",
    refs=["PLA-04", "REG-03"], personas=["EMP-013", "EMP-017", "EMP-002"])

# --- INF-04 (T14) ---
registrar("INF-04", "T14", "Informe de capacitación sobre protección de información",
    "Informe de capacitación: asistencia, contenidos desarrollados, observaciones y pendientes.", fecha_texto(25, 9),
    fmt="pdf", autor="EMP-002",
    cab=[("Actividad", "Capacitación sobre protección de información y uso de herramientas de IA"),
         ("Fecha de ejecución", f"{fecha_texto(24, 9)}, 10:00 a 12:00"), ("Facilitadora", nombre_y_cargo("EMP-011")),
         ("Asistencia", f"{len(ASISTENTES_CAP)} de {len(CONVOCADOS_CAP)} convocados")],
    cierre="## Emisión\nInforme elaborado por Valeria Paredes León, Jefa de TH. Sin firma auténtica.",
    hechos=f"Capacitación del {fecha_texto(24, 9)}, de 10:00 a 12:00, presencial, coordinada por {nombre_de('EMP-002')} y dictada por {nombre_de('EMP-011')}. Asistencia (REG-04, registrada por {nombre_de('EMP-007')}): {len(CONVOCADOS_CAP)} convocados, {len(ASISTENTES_CAP)} asistentes y {len(AUSENTES_CAP)} ausentes ({NOMBRES_AUSENTES}). Contenidos desarrollados (según ORI-02): qué es información sensible, buenas prácticas de contraseñas y correo, qué no pegar en una herramienta de IA (datos personales, datos de nómina, credenciales), ejemplos cotidianos y recomendaciones. Pendiente: poner el material a disposición de las personas ausentes. Limitación: esta versión no incluye una prueba de aprendizaje, así que el informe solo da cuenta de asistencia y contenidos; no afirmes resultados de aprendizaje ni mejoras medidas.",
    refs=["PLA-02", "ORI-02", "REG-04"], personas=["EMP-002", "EMP-007", "EMP-011"])

# --- TIC-04 (T15) ---
registrar("TIC-04", "T15", "Ticket TIC-04: configuración de herramienta en EQ-020",
    "Ticket de Tomás: configuración de una herramienta en EQ-020, comprobaciones y cierre.",
    fecha_texto(18, 8), fmt="txt", cab_auto=False,
    cab=[("ID", "TIC-04"), ("Solicitante", nombre_y_cargo("EMP-022")), ("Fecha de reporte", fecha_texto(18, 8)), ("Recurso", "EQ-020"),
         ("Prioridad", "Media"), ("Responsable", nombre_y_cargo("EMP-010")), ("Registrado por", nombre_y_cargo("EMP-012")),
         ("Estado", f"Resuelto el {fecha_texto(18, 8)}")],
    hechos="18 ago: Tomás reporta que una herramienta de trabajo instalada en el EQ-020 quedó con la configuración incompleta y no puede usarla; Mateo registra el ticket y comprueba que lo pedido corresponde a los accesos ya aprobados para su puesto (SOL-02, COR-04); Sofía completa la configuración dentro de esos accesos autorizados. No se otorgan permisos adicionales ni es una solicitud de privilegios. Tomás confirma que ya funciona. Ticket cerrado el mismo día.",
    refs=["MAN-02", "SOL-02", "COR-04"], personas=["EMP-010", "EMP-012", "EMP-022"])

# --- COR-04 (T16) ---
registrar("COR-04", "T16", "Confirmación de habilitación de pasantes",
    "Correo de TI a TH que confirma cuentas, permisos y equipos de los cuatro incorporados.", fecha_texto(17, 8), fmt="eml",
    mail=dict(de="EMP-010", para=["EMP-003", "EMP-002"], cc=["EMP-008", "EMP-009", "EMP-011", "EMP-013"],
              fecha=datetime(2026, 8, 17, 12, 20, tzinfo=ZONA_HORARIA),
              asunto="Confirmación de habilitación de cuentas, permisos y equipos de los nuevos pasantes",
              adj=["ACT-01"]),
    hechos=f"Se confirma que el {fecha_texto(17, 8)} quedaron habilitadas las cuentas y los permisos aprobados en SOL-02 para {CANDIDATOS[1]['nombre']}, {CANDIDATOS[2]['nombre']}, {CANDIDATOS[3]['nombre']} y {CANDIDATOS[4]['nombre']}, y que se entregaron los equipos EQ-017, EQ-018, EQ-019 y EQ-020 (acta ACT-01 adjunta). Cada pasante tiene solo los accesos de su puesto. No menciones contraseñas ni credenciales de ningún tipo.",
    refs=["SOL-02", "ACT-01"], personas=["EMP-010", "EMP-003"])


# ---------- ampliacion: 16 documentos mas (el 5.º de cada tipo) ----------
# Entra Victoria Ponce como quinta candidata (EMP-023) y VAC-05 como quinta plaza.
# Se agrega DESPUES de los 64 documentos de arriba: los documentos viejos ya
# quedaron con sus datos fijos y no se tocan.
EMPLEADOS["EMP-023"] = ("Victoria Ponce Salinas", "Pasante de pruebas de software de TI")

CANDIDATOS[5] = dict(emp="EMP-023", clave="Victoria", cod="victoria.ponce", tel="0990000005",
               estudios="Sexto semestre de la carrera de Software",
               inst="Universidad Ficticia del Austro",
               acad="casos de prueba, documentación de errores y verificación de aplicaciones: diseño de casos de prueba para aplicaciones de proyectos de curso, registro de errores con los pasos para reproducirlos y verificación de aplicaciones desarrolladas por compañeros",
               conoc="Diseño de casos de prueba, documentación de errores, verificación de aplicaciones, hojas de cálculo, Windows")
CANDIDATOS[5]["nombre"] = EMPLEADOS["EMP-023"][0]
CANDIDATOS[5]["mail"] = f"{CANDIDATOS[5]['cod']}@correo-ficticio.example"
candidato_5 = CANDIDATOS[5]
candidato_2 = CANDIDATOS[2]

VACANTES["pruebas"] = dict(
    id="VAC-05", cargo="Pasante de pruebas de software", area="TI", sup="EMP-011",
    funciones="diseñar y ejecutar casos de prueba sencillos sobre aplicaciones internas; documentar los errores encontrados con los pasos para reproducirlos; verificar las correcciones; registrar las evidencias de cada prueba",
    conoc="nociones de pruebas de software; documentación de errores; hojas de cálculo; Windows")
vacante_5 = VACANTES["pruebas"]

# puntajes con el quinto ambito; los de los cuatro primeros en los otros ambitos no cambian
AMBITOS_5 = AMBITOS_4 + [("pruebas", "Pruebas de software", "EMP-011",
                        "casos de prueba, documentación de errores y verificación de aplicaciones")]
PUNTAJES_5 = {n: dict(p) for n, p in PUNTAJES_4.items()}
for n, p in {1: 68, 2: 64, 3: 82, 4: 72}.items():
    PUNTAJES_5[n]["pruebas"] = p
PUNTAJES_5[5] = {"soporte": 73, "gestion": 78, "automatizacion": 84, "infraestructura": 69, "pruebas": 94}

# --- MAN-05 (T01) ---
manual_5 = dict(titulo="Manual de organización de expedientes de Talento Humano", elabora="EMP-003", aprueba="EMP-002",
            area="Talento Humano", imagen="diagrama_expedientes",
            alcance="recepción, clasificación, revisión de faltantes, consulta autorizada y actualización de los expedientes de personal; complementa a MAN-01 sin repetirlo",
            personas=["EMP-001", "EMP-002", "EMP-003", "EMP-004", "EMP-006", "EMP-007"],
            procesos=[
                ("Recepción de documentos del expediente", "EMP-002", "EMP-006", "EMP-003"),
                ("Clasificación y archivo", "EMP-002", "EMP-006", "EMP-003"),
                ("Revisión de faltantes", "EMP-002", "EMP-006", "EMP-003"),
                ("Consulta autorizada de expedientes", "EMP-001", "EMP-003", "EMP-002"),
                ("Actualización de datos del expediente", "EMP-002", "EMP-004", "EMP-003"),
            ],
            asociados=["MAN-01", "MAN-04", "FOR-01", "CER-01", "CER-02", "CER-03", "REG-01", "SOL-05"])
MANUALES["MAN-05"] = manual_5
registrar("MAN-05", "T01", manual_5["titulo"], f"{manual_5['titulo']}.", fecha_texto(31, 7), fmt="pdf", ia=True,
    hechos=f"Alcance del manual: {manual_5['alcance']}. Es un documento general; no menciones personas ni casos concretos.",
    personas=manual_5["personas"], manual=manual_5)

# --- SOL-05 (T02) ---
registrar("SOL-05", "T02", "Solicitud de acceso temporal de Luis Ponce a la documentación de capacitación",
    "Solicitud de acceso temporal de Luis a la documentación de capacitación, con alcance, autorización y vencimiento el 25 de septiembre a las 13:00.",
    fecha_texto(18, 9),
    cab=[("Solicitante", nombre_y_cargo("EMP-003")), ("Destinatario", nombre_y_cargo("EMP-008")), ("Colaborador", nombre_y_cargo("EMP-020")),
         ("Objeto", "Acceso temporal a la carpeta de organización de la capacitación del 24 de septiembre de 2026"),
         ("Vigencia", "Del 21 al 25 de septiembre de 2026; vence a las 13:00 del 25 de septiembre"),
         ("Confirmación de necesidad", f"{nombre_de('EMP-002')}, {fecha_texto(18, 9)}"),
         ("Aprobación", f"Aprobada el {fecha_texto(18, 9)} por {nombre_de('EMP-008')}"), ("Estado", "Aprobada")],
    tablas=[("Alcance del acceso", [
        ["Elemento", "Detalle"],
        ["Recurso", "Carpeta de organización de la capacitación (documentos autorizados)"],
        ["Tipo de permiso", "Lectura y edición de los documentos de esa carpeta, sin privilegios de administración"],
        ["Vigencia", "21 al 25 de septiembre de 2026; vence a las 13:00 del 25 de septiembre"],
        ["Excluido", "Expedientes laborales completos, información de nómina y privilegios de administración"],
        ["Permisos habituales", "Se conservan sin cambios"],
        ["Retiro", "TI retira el acceso temporal al vencimiento y lo confirma por correo a TH"]], "antes")],
    hechos=f"Solicitud presentada el {fecha_texto(18, 9)} por {nombre_de('EMP-003')}, supervisora de Luis, y aprobada el mismo día. {nombre_de('EMP-002')}, que coordina la capacitación del {fecha_texto(24, 9)} (PLA-02), confirma la necesidad y {nombre_de('EMP-008')} autoriza el acceso. Luis apoyará la organización de la documentación de la capacitación. El acceso rige del 21 al 25 de septiembre de 2026 y vence el 25 a las 13:00. Alcance: solo la carpeta de organización de la capacitación; no incluye expedientes laborales completos, información de nómina ni privilegios de administración. Sus permisos habituales no cambian. El retiro es posterior a esta solicitud: aún no ocurre. Procedimientos: MAN-04 y MAN-05.",
    refs=["PLA-02", "MAN-04", "MAN-05"], personas=["EMP-003", "EMP-002", "EMP-008", "EMP-020"])

# --- PER-05 y ANU-05 (T03, T04) ---
cargo_min_5 = vacante_5["cargo"].lower()
registrar("PER-05", "T03", f"Perfil del {cargo_min_5}", f"Perfil del {cargo_min_5} ({vacante_5['id']}).", fecha_texto(4, 8), autor="EMP-002",
    cab=[("Vacante", vacante_5["id"]), ("Área", vacante_5["area"]), ("Supervisor", nombre_y_cargo(vacante_5["sup"])), ("Estado", "Vigente")],
    hechos=f"{vacante_5['cargo']}, área {vacante_5['area']}, supervisa {nombre_de(vacante_5['sup'])}. Pasantía de media jornada, de 09:00 a 13:00. Formación: estudiante de Sistemas, Software o afín, desde quinto semestre. Funciones: {vacante_5['funciones']}. Conocimientos: {vacante_5['conoc']}. No se exige experiencia laboral; cuenta la experiencia académica.",
    refs=["SOL-01"], personas=[vacante_5["sup"]])
registrar("ANU-05", "T04", f"Anuncio de vacante: {cargo_min_5}", f"Anuncio de la vacante de {cargo_min_5}.", fecha_texto(5, 8),
    cab=[("Vacante", vacante_5["id"]), ("Publicación", fecha_texto(5, 8)), ("Cierre de postulaciones", fecha_texto(7, 8)),
         ("Postulación", "talento.humano@akros.example (simulado)")],
    hechos=f"Se publica {vacante_5['cargo']} en {vacante_5['area']}. Funciones: {vacante_5['funciones']}. Requisitos: estudiante de Sistemas, Software o afín desde quinto semestre; {vacante_5['conoc']}. Horario 09:00 a 13:00. Para postular se envían el currículum y el formulario de postulación al correo simulado de TH hasta el {fecha_texto(7, 8)}. No cambies nada respecto del perfil PER-05.",
    refs=["PER-05"])

# --- CV-05 y FOR-05 (T05, T06) ---
registrar("CV-05", "T05", f"Currículum de {candidato_5['nombre']}", f"Currículum de {candidato_5['nombre']}.", fecha_texto(7, 8), fmt="pdf",
    foto=True, cab_auto=False,
    cab=[("Nombre", candidato_5["nombre"]), ("Teléfono", candidato_5["tel"]), ("Correo", candidato_5["mail"]), ("Actualizado", fecha_texto(7, 8))],
    hechos=f"{candidato_5['nombre']}. Estudios en curso: {candidato_5['estudios']}, {candidato_5['inst']}. Experiencia académica: {candidato_5['acad']}. Experiencia laboral: no registra experiencia laboral formal. Conocimientos: {candidato_5['conoc']}. Disponibilidad: 09:00 a 13:00.")
filas = [["Campo", "Registro", "Estado"],
         ["Nombre completo", candidato_5["nombre"], "Registrado"],
         ["Correo de contacto", candidato_5["mail"], "Registrado"],
         ["Teléfono", candidato_5["tel"], "Registrado"],
         ["Formación en curso", f"{candidato_5['estudios']}, {candidato_5['inst']}", "Registrado"]]
filas += [[f"{v['id']} - {v['cargo']}", "Interés: sí", "Registrado"] for v in VACANTES.values()]
filas += [["Disponibilidad", "09:00 a 13:00", "Registrado"],
          ["Experiencia laboral formal", "-", "No aplica"],
          ["Currículum adjunto", "CV-05", "Registrado"],
          ["Cédula de identidad", "Sin entregar a la fecha", "Pendiente"],
          ["Referencia académica", "Sin entregar a la fecha", "Pendiente"]]
registrar("FOR-05", "T06", f"Formulario de postulación de {candidato_5['nombre']}",
    f"Postulación de {candidato_5['nombre']}, con vacantes de interés y disponibilidad.", fecha_texto(7, 8),
    cab=[("Postulante", candidato_5["nombre"]), ("Fecha de postulación", fecha_texto(7, 8))],
    tablas=[("Datos de la postulación", filas, "antes")],
    hechos=f"{candidato_5['nombre']} declara interés en las cinco vacantes (VAC-01, VAC-02, VAC-03, VAC-04 y VAC-05). Estudia {candidato_5['estudios'].lower()} en {candidato_5['inst']}. Disponible de 09:00 a 13:00.",
    refs=["CV-05", "ANU-01", "ANU-02", "ANU-03", "ANU-04", "ANU-05"])

# --- EVA-05 y MAT-05 (T07, T08) ---
etiqueta_5 = {a[0]: a[1] for a in AMBITOS_5}
puntajes_5 = PUNTAJES_5[5]
mejor_5 = max(puntajes_5, key=puntajes_5.get)
peor_5 = min(puntajes_5, key=puntajes_5.get)
filas = [["Ámbito", "Criterios valorados", "Evaluador", "Puntaje"]] + [
    [a[1], a[3], nombre_de(a[2]), f"{puntajes_5[a[0]]}/100"] for a in AMBITOS_5]
registrar("EVA-05", "T07", f"Evaluación integrada de {candidato_5['nombre']}",
    f"Evaluación integrada de {candidato_5['nombre']}: entrevista y resultados por ámbito.", fecha_texto(10, 8),
    cab=[("Evaluado", candidato_5["nombre"]), ("Fecha y hora", f"{fecha_texto(10, 8)}, 09:00"),
         ("Evaluadores", "; ".join(f"{nombre_de(a[2])} ({a[1].lower()})" for a in AMBITOS_5)),
         ("Vacantes consideradas", "VAC-01, VAC-02, VAC-03, VAC-04 y VAC-05")],
    tablas=[("Resultados por ámbito", filas, "antes")],
    hechos=f"Entrevista y cinco ejercicios (soporte, gestión documental, automatización, infraestructura, pruebas de software) el {fecha_texto(10, 8)}. Puntajes: " +
           ", ".join(f"{etiqueta_5[k]} {v}/100" for k, v in puntajes_5.items()) +
           f". Mejor resultado: {etiqueta_5[mejor_5].lower()}; resultado más bajo: {etiqueta_5[peor_5].lower()}. Perfil: {candidato_5['estudios']}, {candidato_5['inst']}, sin experiencia laboral formal; experiencia académica: {candidato_5['acad']}.",
    refs=["CV-05", "FOR-05", "PER-01", "PER-02", "PER-03", "PER-04", "PER-05"],
    personas=["EMP-003", "EMP-009", "EMP-011"])

orden_5 = sorted(PUNTAJES_5, key=lambda x: -PUNTAJES_5[x]["pruebas"])
filas = [["Candidato", "Puntaje en pruebas de software", "Posición"]] + [
    [CANDIDATOS[x]["nombre"], f"{PUNTAJES_5[x]['pruebas']}/100", f"{pos}.º"] for pos, x in enumerate(orden_5, 1)]
registrar("MAT-05", "T08", f"Matriz comparativa: {cargo_min_5}",
    f"Comparación de los cinco candidatos para {cargo_min_5}; selección de {candidato_5['clave']}.", fecha_texto(13, 8),
    cab=[("Vacante", f"{vacante_5['id']} - {vacante_5['cargo']}"), ("Supervisor", nombre_y_cargo(vacante_5["sup"])),
         ("Fuente de los puntajes", "EVA-01 a EVA-05")],
    tablas=[("Comparación", filas, "antes")],
    cierre=f"## Decisión\nSe selecciona a {candidato_5['nombre']} para la vacante {vacante_5['id']} ({vacante_5['cargo']}, supervisa {nombre_de(vacante_5['sup'])}). Ingreso previsto: {INGRESO}.",
    hechos="Puntajes en pruebas de software: " + "; ".join(f"{CANDIDATOS[x]['nombre']} {PUNTAJES_5[x]['pruebas']}/100" for x in orden_5) +
           f". Selección: {candidato_5['nombre']}. Fundamenta la decisión en el puntaje, la entrevista y la correspondencia con las funciones del perfil PER-05, no solo en la cifra.",
    refs=["PER-05", "EVA-01", "EVA-02", "EVA-03", "EVA-04", "EVA-05"])

# --- CER-05 (T09) ---
registrar("CER-05", "T09", "Constancia de matrícula de Luis Ponce",
    "Constancia de matrícula de Luis con carrera, institución y semestre.", fecha_texto(29, 7), fmt="pdf_escaneado",
    ia=False,
    cab=[("Institución", candidato_2["inst"]), ("Estudiante", candidato_2["nombre"]), ("Carrera", "Sistemas"),
         ("Semestre", "Quinto"), ("Fecha de emisión", fecha_texto(29, 7))],
    cierre=f"## Constancia\nLa Secretaría del {candidato_2['inst']} deja constancia de que {candidato_2['nombre']} se encuentra matriculado en el quinto semestre de la carrera de Sistemas.\n\n## Aviso\nConstancia simulada, sin validez para trámites.",
    hechos="Constancia de matrícula: quinto semestre de Sistemas, Instituto Universitario Ficticio Andino, emitida el 29 de julio de 2026.",
    refs=["CV-02"])

# --- PLA-05 (T10) ---
registrar("PLA-05", "T10", "Plan de revisión de permisos",
    "Plan de revisión de permisos: alcance, cuentas, autorizaciones, responsables y criterios de contraste.", fecha_texto(19, 10),
    autor="EMP-009",
    cab=[("Alcance", "Cuentas de los cinco pasantes incorporados el 17 de agosto, cuenta de Jorge Medina López tras su cambio de cargo y acceso temporal de Luis Ponce Arias"),
         ("Fecha de ejecución", fecha_texto(20, 10)), ("Estado", "Planificado")],
    tablas=[("Actividades previstas", [
        ["Fecha y hora", "Actividad", "Responsable"],
        ["19 oct", "Aprobación del plan", nombre_de("EMP-008")],
        ["20 oct, 09:00", "Obtención del listado de permisos registrados de las cuentas del alcance", nombre_de("EMP-010")],
        ["20 oct", "Contraste de los permisos registrados con las autorizaciones (SOL-02, SOL-04 y SOL-05)", nombre_de("EMP-009")],
        ["20 oct", "Comprobación del retiro del acceso temporal de Luis (vencido el 25 sep, 13:00)", nombre_de("EMP-010")],
        ["20 oct", "Registro de la revisión (REG-05)", nombre_de("EMP-009")],
        ["20 oct", "Verificación del registro", nombre_de("EMP-003")],
        ["Después del 20 oct", "Informe de resultados (INF-05)", nombre_de("EMP-009")]], "despues"),
        ("Criterios de contraste", [
        ["Resultado", "Criterio"],
        ["Coincide", "El permiso observado es el autorizado para el cargo y la vigencia"],
        ["Diferencia", "Hay un permiso observado sin autorización vigente, o una autorización sin permiso registrado"],
        ["No aplicable", "La comprobación no corresponde a la cuenta"]], "despues")],
    hechos=f"Plan elaborado el {fecha_texto(19, 10)}; la revisión se ejecutará el {fecha_texto(20, 10)} (todo es futuro respecto a la fecha del plan). Alcance: los permisos de las cinco personas incorporadas el 17 de agosto (EMP-019 a EMP-023); la correspondencia entre el nuevo cargo de Jorge Medina (asistente de control logístico, vigente desde el 4 de septiembre) y sus accesos; la comprobación de que el acceso temporal de Luis, vencido el 25 de septiembre a las 13:00, fue retirado; y la identificación de diferencias entre permisos autorizados y registrados. La revisión solo contrasta y documenta: no retira ni modifica ningún acceso; cualquier diferencia se trata después con autorización. Procedimiento: MAN-04.",
    refs=["SOL-02", "SOL-04", "SOL-05", "MAN-04"], personas=["EMP-008", "EMP-009", "EMP-010", "EMP-003"])

# --- ORI-05 (T11) ---
registrar("ORI-05", "T11", "Orientación para registrar evidencias de pruebas de software",
    "Orientación para registrar evidencias de pruebas de software sin incorporar información personal innecesaria.",
    fecha_texto(14, 8), autor="EMP-011",
    hechos="Dirigida al pasante de pruebas de software que ingresa el 17 de agosto de 2026 y a quien apoye verificaciones de aplicaciones. Temas: qué es una evidencia de prueba (caso, pasos, resultado esperado, resultado obtenido, captura); cómo registrar un error con los datos mínimos para reproducirlo; usar datos de prueba ficticios en lugar de datos reales; recortar o difuminar las capturas para que no muestren nombres, correos, documentos de identidad, datos de nómina ni credenciales; dónde guardar las evidencias y cómo nombrarlas; qué hacer si una evidencia ya contiene un dato personal (retirarla y avisar a la supervisora, Paula Benítez). Incluye ejemplos cotidianos. Sin políticas oficiales inventadas ni credenciales reales.",
    refs=["PER-05", "MAN-04"], personas=["EMP-011"])

# --- REG-05 (T12): contraste de permisos, todo desde el codigo ---
REVISION = [   # persona, autorizacion, permiso autorizado, permiso observado, resultado
    (f"{nombre_de('EMP-019')} ({correo_de('EMP-019')})", "SOL-02; habilitación confirmada en COR-04",
     "Correo corporativo; sistema de tickets (perfil de registro); consulta de inventario de equipos", "Los mismos", "Coincide"),
    (f"{nombre_de('EMP-020')} ({correo_de('EMP-020')}), permisos habituales", "SOL-02; habilitación confirmada en COR-04",
     "Correo corporativo; repositorio documental de TH; consulta del registro de personal", "Los mismos", "Coincide"),
    (f"{nombre_de('EMP-020')} ({correo_de('EMP-020')}), acceso temporal", "SOL-05 (21 al 25 sep, hasta las 13:00); retiro confirmado en COR-05",
     "Carpeta de organización de la capacitación (temporal)", "No figura: acceso retirado", "Coincide"),
    (f"{nombre_de('EMP-021')} ({correo_de('EMP-021')})", "SOL-02; habilitación confirmada en COR-04",
     "Correo corporativo; entorno de pruebas de automatización; repositorio de scripts", "Los mismos", "Coincide"),
    (f"{nombre_de('EMP-022')} ({correo_de('EMP-022')})", "SOL-02; habilitación confirmada en COR-04",
     "Correo corporativo; consulta de inventario de equipos; herramienta de trabajo en EQ-020 (sin privilegios adicionales)", "Los mismos", "Coincide"),
    (f"{nombre_de('EMP-023')} ({correo_de('EMP-023')})", "SOL-02; habilitación confirmada en COR-04",
     "Correo corporativo; entorno de pruebas de software; registro de defectos (perfil de registro)", "Los mismos", "Coincide"),
    (f"{nombre_de('EMP-016')} ({correo_de('EMP-016')}), cargo nuevo", "SOL-04 (vigente desde el 4 sep)",
     "Correo corporativo; despachos y recepciones; registro de inventario logístico", "Los mismos", "Coincide"),
    (f"{nombre_de('EMP-016')} ({correo_de('EMP-016')}), cargo anterior", "Sin autorización vigente para el nuevo cargo (SOL-04)",
     "Ninguno", "Carpeta compartida de solicitudes de transporte (cargo anterior)", "Diferencia"),
]
n_rev = len(REVISION)
n_dif = sum(r[4] == "Diferencia" for r in REVISION)
registrar("REG-05", "T12", "Registro de revisión de permisos",
    "Registro de revisión de permisos: cuenta, autorización, permiso observado, resultado y observaciones.",
    fecha_texto(20, 10), autor="EMP-009", ia=False,
    cab=[("Plan", "PLA-05"), ("Corte", f"Al {fecha_texto(20, 10)}"), ("Verifica", nombre_y_cargo("EMP-003")),
         ("Resumen", f"{n_rev} comprobaciones: {n_rev - n_dif} coinciden; {n_dif} con diferencia")],
    tablas=[("Contraste de permisos", [["Persona y cuenta", "Autorización", "Permiso autorizado", "Permiso observado", "Resultado"]] +
                                         [list(r) for r in REVISION], "antes")],
    cierre="## Observaciones\nLa única diferencia es un acceso del cargo anterior de Jorge Medina que no figura entre los autorizados en SOL-04. La revisión solo la documenta: no retiró ni modificó ningún acceso. El acceso temporal de Luis Ponce no figura en su cuenta, y sus permisos habituales coinciden con los autorizados.",
    hechos=f"Registro de revisión de permisos del {fecha_texto(20, 10)} según PLA-05. {n_rev} comprobaciones; {n_rev - n_dif} coinciden y {n_dif} presenta diferencia.",
    refs=["PLA-05", "SOL-02", "SOL-04", "SOL-05", "COR-04", "COR-05"])

# --- ACT-05 (T13) ---
registrar("ACT-05", "T13", "Acta de préstamo y devolución del proyector EQ-050",
    "Acta de préstamo y devolución del proyector EQ-050 a Paula durante la capacitación, con horas y estado de recepción.",
    fecha_texto(24, 9), fmt="pdf",
    cab=[("Entrega y recibe (TI)", nombre_y_cargo("EMP-013")), ("Usuaria", nombre_y_cargo("EMP-011")), ("Autoriza", nombre_y_cargo("EMP-008")),
         ("Estado", "Cerrada (devuelto el mismo día)")],
    tablas=[("Apartados", [["Apartado", "Operación", "Hora", "Entrega", "Recibe", "Estado"],
                             ["A", "Préstamo del EQ-050 (proyector)", "09:30", nombre_de("EMP-013"), nombre_de("EMP-011"), "Prestado"],
                             ["B", "Devolución del EQ-050 (proyector)", "12:10", nombre_de("EMP-011"), nombre_de("EMP-013"), "Devuelto sin daños"]], "antes")],
    cierre="## Novedades\nEl proyector se recibe sin daños visibles ni accesorios faltantes. Sin otras novedades.\n\n## Conformidad (simulada)\nPaula Benítez manifiesta su conformidad con el préstamo y la devolución. Acta sin firmas auténticas.",
    hechos=f"Préstamo del proyector EQ-050 a Paula el {fecha_texto(24, 9)} a las 09:30 para la capacitación de 10:00 a 12:00 (PLA-02), y devolución el mismo día a las 12:10, recibido por Diego Romero sin daños. Un solo documento con dos apartados: A (préstamo) y B (devolución).",
    refs=["PLA-02"], personas=["EMP-013", "EMP-011", "EMP-008"])

# --- INF-05 (T14) ---
registrar("INF-05", "T14", "Informe de revisión de permisos",
    "Informe de revisión de permisos: comprobaciones, diferencias encontradas y acciones pendientes o completadas.",
    fecha_texto(21, 10), fmt="pdf", autor="EMP-009",
    cab=[("Revisión ejecutada", fecha_texto(20, 10)), ("Plan", "PLA-05"), ("Registro", "REG-05"),
         ("Resultado", f"{n_rev} comprobaciones: {n_rev - n_dif} coinciden; {n_dif} con diferencia")],
    cierre="## Emisión\nInforme elaborado por Esteban Andrade Solís, Especialista de TI. Sin firma auténtica.",
    hechos=f"Revisión del {fecha_texto(20, 10)} según PLA-05, con los resultados de REG-05. Alcance: permisos de los cinco incorporados del 17 de agosto, accesos de Jorge Medina tras su cambio de cargo y retiro del acceso temporal de Luis Ponce. Resultado: {n_rev} comprobaciones; {n_rev - n_dif} coinciden. Los permisos de los cinco incorporados coinciden con los autorizados; el acceso temporal de Luis (SOL-05, vencido el 25 de septiembre a las 13:00) no figura en su cuenta y sus permisos habituales se conservan. Diferencia encontrada: Jorge conserva el acceso a una carpeta compartida de solicitudes de transporte de su cargo anterior, que no figura entre los autorizados en SOL-04. Acción pendiente: retirar ese acceso, previa confirmación de {nombre_de('EMP-015')}, que validó el cambio de cargo, y autorización de {nombre_de('EMP-008')}; aún no se ha retirado. La revisión solo contrastó y documentó: no retiró ni modificó ningún acceso. Limitación: solo se revisaron las cuentas del alcance; no se revisó el resto de las cuentas. No cites normas.",
    refs=["PLA-05", "REG-05", "SOL-05"], personas=["EMP-009", "EMP-010", "EMP-008", "EMP-015", "EMP-016"])

# --- TIC-05 (T15) ---
registrar("TIC-05", "T15", "Ticket TIC-05: error de acceso a la aplicación documental en EQ-018",
    "Ticket de Luis: error de acceso a la aplicación documental habitual en EQ-018, comprobaciones y cierre.",
    fecha_texto(19, 8), fmt="txt", cab_auto=False,
    cab=[("ID", "TIC-05"), ("Solicitante", nombre_y_cargo("EMP-020")), ("Fecha de reporte", fecha_texto(19, 8)), ("Recurso", "EQ-018"),
         ("Prioridad", "Media"), ("Responsable", nombre_y_cargo("EMP-010")), ("Registrado por", nombre_y_cargo("EMP-012")),
         ("Estado", f"Resuelto el {fecha_texto(19, 8)}")],
    hechos="19 ago: Luis reporta que la aplicación documental del repositorio de TH, que usa habitualmente en el EQ-018, le muestra un error de acceso y no puede abrir los documentos; Mateo registra el ticket y comprueba que ese acceso está entre los aprobados para su puesto (SOL-02, COR-04); Sofía detecta que el perfil de la aplicación no quedó vinculado correctamente a su sesión en el equipo y lo corrige dentro de los accesos ya autorizados. No se otorgan permisos adicionales ni se concede ningún acceso temporal. Luis confirma que ya abre los documentos. Ticket cerrado el mismo día.",
    refs=["MAN-02", "SOL-02", "COR-04"], personas=["EMP-010", "EMP-012", "EMP-020"])

# --- COR-05 (T16) ---
registrar("COR-05", "T16", "Confirmación de retiro del acceso temporal de Luis",
    "Correo de TI a TH que confirma el retiro del acceso temporal de Luis el 25 de septiembre a las 13:00, conservando sus permisos habituales.",
    fecha_texto(25, 9), fmt="eml",
    mail=dict(de="EMP-010", para=["EMP-003", "EMP-002"], cc=["EMP-008", "EMP-009"],
              fecha=datetime(2026, 9, 25, 13, 10, tzinfo=ZONA_HORARIA),
              asunto="Confirmación de retiro del acceso temporal de Luis Ponce a la documentación de capacitación",
              adj=[]),
    hechos=f"TI confirma que el {fecha_texto(25, 9)}, a las 13:00, hora de vencimiento autorizada en SOL-05, se retiró el acceso temporal de Luis Ponce a la carpeta de organización de la capacitación. Sus permisos habituales (correo corporativo, repositorio documental de TH y consulta del registro de personal) se conservan sin cambios. No se modificó ningún otro permiso. No menciones contraseñas ni credenciales de ningún tipo.",
    refs=["SOL-05"], personas=["EMP-010", "EMP-020", "EMP-003"])


# ---------- Firmas simuladas ----------
def firma_empleado(rol, i):
    return (rol, EMPLEADOS[i][0], EMPLEADOS[i][1])


# Igual que firma_empleado, pero tomando los datos de un candidato
def firma_candidato(rol, n):
    c = CANDIDATOS[n]
    return (rol, c["nombre"], EMPLEADOS[c["emp"]][1])


# Decide quién firma cada documento según su tipo y su id
def firmas_de(documento):
    i, t = documento["id"], documento["tipo"]
    if t == "T16":
        return []                       # los correos llevan su propia firma de texto
    if t == "T01":
        datos_manual = documento["manual"]
        return [firma_empleado("Elaborado por", datos_manual["elabora"]), firma_empleado("Aprobado por", datos_manual["aprueba"])]
    vac = list(VACANTES.values())
    if t in ("T03", "T04", "T08"):
        v = vac[int(i[-1]) - 1]
        if t == "T04":
            return [firma_empleado("Publica", "EMP-002")]
        return [firma_empleado("Elabora", "EMP-002"), firma_empleado("Supervisor", v["sup"])]
    if t in ("T05", "T06"):
        return [firma_candidato("Postulante", int(i[-1]))]
    if t == "T07":
        n = int(i[-1])
        evaluadores = [firma_empleado("Evaluador (soporte)", "EMP-009"), firma_empleado("Evaluador (gestión documental)", "EMP-003"),
                       firma_empleado("Evaluador (automatización)", "EMP-011")]
        if n >= 4:
            evaluadores.append(firma_empleado("Evaluador (infraestructura)", "EMP-009"))
        if n == 5:
            evaluadores.append(firma_empleado("Evaluador (pruebas de software)", "EMP-011"))
        return evaluadores + [firma_candidato("Evaluado", n)]
    firmas_fijas = {
        "SOL-01": [firma_empleado("Solicita", "EMP-002"), firma_empleado("Aprueba", "EMP-001")],
        "SOL-02": [firma_empleado("Solicita y aprueba gestión documental", "EMP-003"),
                   firma_empleado("Aprueba accesos de soporte", "EMP-009"),
                   firma_empleado("Aprueba accesos de automatización", "EMP-011"),
                   firma_empleado("Autorización final", "EMP-008")],
        "SOL-03": [firma_empleado("Solicita", "EMP-017"), firma_empleado("Revisa novedades", "EMP-004"), firma_empleado("Aprueba", "EMP-002")],
        "SOL-04": [firma_empleado("Solicita y valida", "EMP-015"), firma_empleado("Aprueba", "EMP-002")],
        "SOL-05": [firma_empleado("Solicita", "EMP-003"), firma_empleado("Confirma la necesidad", "EMP-002"), firma_empleado("Autoriza", "EMP-008")],
        "CER-01": [firma_empleado("Revisó", "EMP-006")],
        "CER-02": [("Emite", "Secretaría Académica (ficticia)", CANDIDATOS[1]["inst"])],
        "CER-03": [("Emite", "Mgs. Carlos Mendoza Idrovo", "Docente de Soporte Técnico (ficticio)")],
        "CER-04": [("Emite", "Secretaría Académica (ficticia)", CANDIDATOS[4]["inst"])],
        "CER-05": [("Emite", "Secretaría Académica (ficticia)", CANDIDATOS[2]["inst"])],
        "PLA-01": [firma_empleado("Elabora", "EMP-003"), firma_empleado("Revisa", "EMP-002")],
        "PLA-02": [firma_empleado("Elabora", "EMP-002"), firma_empleado("Prepara el material", "EMP-011")],
        "PLA-03": [firma_empleado("Elabora", "EMP-010"), firma_empleado("Autoriza", "EMP-008")],
        "PLA-04": [firma_empleado("Elabora", "EMP-003"), firma_empleado("Autoriza", "EMP-002")],
        "PLA-05": [firma_empleado("Elabora", "EMP-009"), firma_empleado("Autoriza", "EMP-008")],
        "REG-04": [firma_empleado("Registra la asistencia", "EMP-007"), firma_empleado("Coordina", "EMP-002")],
        "ACT-01": [firma_empleado("Entrega", "EMP-013"), firma_empleado("Autoriza", "EMP-008"),
                   firma_candidato("Recibe (apartado A)", 1), firma_candidato("Recibe (apartado B)", 2), firma_candidato("Recibe (apartado C)", 3)],
        "ACT-02": [firma_empleado("Entrega", "EMP-013"), firma_empleado("Recibe", "EMP-018"), firma_empleado("Autoriza", "EMP-008")],
        "ACT-03": [firma_empleado("Recibe (TI)", "EMP-013"), firma_empleado("Entrega (TI)", "EMP-010"), firma_empleado("Usuario", "EMP-018")],
        "ACT-04": [firma_empleado("Entrega", "EMP-017"), firma_empleado("Recibe (TI)", "EMP-013"), firma_empleado("Autoriza (TH)", "EMP-002")],
        "ACT-05": [firma_empleado("Entrega y recibe (TI)", "EMP-013"), firma_empleado("Usuaria", "EMP-011"), firma_empleado("Autoriza", "EMP-008")],
        "TIC-01": [firma_empleado("Solicitante", "EMP-018"), firma_empleado("Responsable", "EMP-010"), firma_empleado("Registrado por", "EMP-012")],
        "TIC-02": [firma_empleado("Solicitante", "EMP-016"), firma_empleado("Responsable", "EMP-010"), firma_empleado("Registrado por", "EMP-012")],
        "TIC-03": [firma_empleado("Solicitante", "EMP-017"), firma_empleado("Responsable", "EMP-010"), firma_empleado("Registrado por", "EMP-012")],
        "TIC-04": [firma_empleado("Solicitante", "EMP-022"), firma_empleado("Responsable", "EMP-010"), firma_empleado("Registrado por", "EMP-012")],
        "TIC-05": [firma_empleado("Solicitante", "EMP-020"), firma_empleado("Responsable", "EMP-010"), firma_empleado("Registrado por", "EMP-012")],
    }
    if i in firmas_fijas:
        return firmas_fijas[i]
    return [firma_empleado("Elaborado por", documento["autor"])] if documento["autor"] else []   # ORI, REG, INF


for _d in DOCUMENTOS:
    _d["firmas"] = firmas_de(_d)


# Devuelve el bloque de firmas del documento, o una lista vacía si no lleva
def bloque_firmas(documento):
    return [("firmas", documento["firmas"])] if documento.get("firmas") else []


# Firma de texto con la que se cierra cada correo
def firma_correo(i):
    n, c = EMPLEADOS[i]
    return f"\n\nSaludos cordiales,\n{n}\n{c}\nAKROS Cía. Ltda."


# Dibuja una firma a mano alzada para esa persona y la guarda como PNG
# Se reutiliza si ya existe
def firma_imagen(nombre):
    destino = CARPETA_FIRMAS / f"{slug(nombre)}.png"
    if destino.exists():
        return destino
    rng = random.Random(zlib.crc32(nombre.encode()))
    W, ZONA_HORARIA = 900, 320
    img = Image.new("RGBA", (W, ZONA_HORARIA), (0, 0, 0, 0))
    dib = ImageDraw.Draw(img)
    letras = max(5, len(nombre.replace(" ", "")) // 2)
    alturas = [rng.uniform(0.35, 1.0) for _ in range(letras + 2)]
    paso = (W - 160) / letras
    inclinacion = rng.uniform(0.18, 0.32)
    base = ZONA_HORARIA * 0.58
    pts = []
    for k in range(letras * 26 + 1):
        t = k / 26
        a = int(t)
        h = alturas[a] + (alturas[a + 1] - alturas[a]) * (t - a)
        ang = 2 * math.pi * t * rng.uniform(0.97, 1.03)
        y = base - h * 100 * math.cos(ang) + 18 * math.sin(ang * 0.5) + rng.uniform(-1.5, 1.5)
        x = 50 + t * paso - 32 * math.sin(ang) + (base - y) * inclinacion
        pts.append((x, y))
    # el trazo final vuelve por abajo, como el subrayado de una firma
    fx, fy = pts[-1]
    for k in range(1, 41):
        u = k / 40
        pts.append((fx - u * (fx - 90) * rng.uniform(0.85, 1.0), min(ZONA_HORARIA - 25, fy + 40 + 25 * math.sin(u * 3) - u * 8)))
    tinta = (22, 32, 110, 255)
    dib.line(pts, fill=tinta, width=6, joint="curve")
    for x, y in pts[::3]:
        dib.ellipse((x - 3, y - 3, x + 3, y + 3), fill=tinta)
    img = img.resize((450, 160), Image.LANCZOS)
    img.save(destino)
    return destino


# ---------- Validación y orden de generación ----------
# Revisa el inventario antes de generar, ids sin repetir, 5 documentos por tipo
# y referencias que apunten a documentos que existen
def validar():
    ids = [documento["id"] for documento in DOCUMENTOS]
    assert len(ids) == len(set(ids)), "hay IDs repetidos"
    for t in TIPOS_DOCUMENTO:
        n = sum(documento["tipo"] == t for documento in DOCUMENTOS)
        assert n == 5, f"{t} tiene {n} documentos y deberian ser 5"
    for documento in DOCUMENTOS:
        for r in documento["refs"]:
            assert r in ids, f"{documento['id']} referencia a {r}, que no existe"

# Ordena los documentos para que cada uno se genere después de los que cita
# Así el modelo puede leer el contexto de los documentos previos
def orden_generacion():
    por_id = {documento["id"]: documento for documento in DOCUMENTOS}
    visto, orden = set(), []

    def visitar(documento):
        if documento["id"] in visto:
            return
        visto.add(documento["id"])
        for r in documento["refs"]:
            visitar(por_id[r])
        orden.append(documento)

    for documento in DOCUMENTOS:
        visitar(documento)
    return orden


# ---------- Comunicación con el modelo ----------
PREAMBULO = re.compile(r"^(claro|por supuesto|aquí (está|tienes|te presento)|a continuación|sure|here)", re.I)
DESPEDIDA = re.compile(r"^(espero que (esto|este)|si necesitas (algo|más)|¿te gustaría|let me know|no dudes en pedirme)", re.I)
CIERRE_MAIL = re.compile(r"^(saludos|atentamente|cordialmente|cordial saludo|un saludo|quedo atent)", re.I)
LINEA_FIRMA = re.compile(r"^(_{3,}|-{4,}|\(?firma)", re.I)


# Limpia la respuesta del modelo, quita saludos iniciales, despedidas y saltos de línea de más
def depurar(texto):
    texto = re.sub(r"```\w*", "", texto).replace("**", "").replace("__", "")
    lineas = [l.rstrip() for l in texto.splitlines()]
    while lineas and (not lineas[0].strip() or PREAMBULO.match(lineas[0].strip())):
        lineas.pop(0)
    while lineas and (not lineas[-1].strip() or DESPEDIDA.match(lineas[-1].strip())):
        lineas.pop()
    return re.sub(r"\n{3,}", "\n\n", "\n".join(lineas))


# A veces el modelo agrega firma o despedida aunque se le pida que no; aquí se recorta
# para actas (T13) y correos (T16)
def quitar_firma_del_modelo(texto, tipo):
    lineas = texto.splitlines()
    if tipo == "T16":
        for k in range(max(0, len(lineas) - 7), len(lineas)):
            if CIERRE_MAIL.match(lineas[k].strip()):
                lineas = lineas[:k]
                break
    elif tipo == "T13":
        lineas = [l for l in lineas if not LINEA_FIRMA.match(l.strip())]
    return "\n".join(lineas).rstrip()


# Llama a Ollama con reintentos, devuelve el texto y el motivo de parada
def consultar(prompt, limite, intentos=3):
    for i in range(1, intentos + 1):
        try:
            r = ollama.chat(model=MODELO,
                            messages=[{"role": "system", "content": INSTRUCCION_SISTEMA},
                                      {"role": "user", "content": prompt}],
                            options={"num_ctx": CONTEXTO_MODELO, "num_predict": limite,
                                     "temperature": 0.4, "repeat_penalty": 1.1})
            return r["message"]["content"], r.get("done_reason", "stop")
        except Exception as e:
            print(f"    intento {i}/{intentos} fallido: {e}")
            time.sleep(8)
    raise RuntimeError("ollama no respondio")


# Pide el texto al modelo, si se corta por longitud, le pide que continúe (máximo 2 veces)
def redactar(prompt, limite):
    texto, motivo = consultar(prompt, limite)
    for _ in range(2):       
        if motivo != "length":
            break
        resto, motivo = consultar("Continúa este texto exactamente donde se cortó, sin repetir nada y sin saludos:\n\n"
                                  + texto[-300:], limite)
        texto += resto
    return depurar(texto)


# Resumen corto de los documentos que este cita, para dar contexto al modelo
def antecedentes(documento, textos):
    partes = [f"[{r}] {textos[r][:420]}" for r in documento["refs"][:4] if r in textos]
    return "Antecedentes (resumen de documentos previos):\n" + "\n".join(partes) if partes else ""


# Arma el prompt de un documento, datos fijos, reglas del tipo y estructura esperada
def prompt_cuerpo(documento, textos, adjuntos=()):
    t = documento["tipo"]
    p = [f"Redacta el cuerpo de {documento['id']}: {documento['titulo']} ({TIPOS_DOCUMENTO[t]}).",
         f"Fecha del documento: {documento['fecha']}. Qué es: {documento['ficha']}",
         f"Datos fijos (úsalos tal cual, sin cambiar fechas, nombres ni códigos):\n{documento['hechos']}"]
    if documento["personas"]:
        p.append("Personas que intervienen:\n" + "\n".join(f"- {nombre_y_cargo(i)}" for i in documento["personas"]))
    previos = antecedentes(documento, textos)
    if previos:
        p.append(previos)
    p.append(f"Reglas: {REGLAS[t]}")
    if t == "T16":
        p.append("Adjuntos reales: " + (", ".join(a.name for a in adjuntos) if adjuntos else "ninguno; no menciones adjuntos."))
        p.append(f"Remitente: {nombre_de(documento['mail']['de'])} (no escribas su firma: se añade aparte).")
    p.append(f"Estructura:\n{ESTRUCTURA[t]}")
    if t != "T16":
        p.append("La cabecera, las tablas y el bloque de firmas ya existen: no los repitas. Escribe solo el cuerpo.")
    return "\n\n".join(p)


# Los manuales se redactan sección por sección. La de 'Responsables' no se le pide al
# modelo, queda un marcador que luego se reemplaza por la tabla
def generar_manual(documento, textos):
    datos_manual = documento["manual"]
    contexto = (f"Manual: {datos_manual['titulo']} de AKROS. Alcance: {datos_manual['alcance']}.\n"
                "TH significa Talento Humano y TI significa Tecnologías de la Información.\n"
                "Cargos disponibles (no uses otros, no inventes departamentos ni un 'Gerente General'):\n"
                + "\n".join(f"- {EMPLEADOS[i][1]}" for i in datos_manual["personas"]))
    partes = []
    for n, (nombre, instruccion) in enumerate(SECCIONES_MANUAL, 2):
        print(f"    sección {n}: {nombre}")
        if nombre == "Responsables":
            partes.append(f"## {n}. {nombre}\n(tabla)")   # marcador: arreglar_responsables() lo cambia por la tabla
            continue
        try:
            texto = redactar(f"{contexto}\n\nEscribe SOLO la sección «{nombre}» (sin título).\n{instruccion}\n"
                             "Describe el proceso general; no nombres personas ni casos.", 800)
            texto = re.sub(rf"^#*\s*\d*\.?\s*{re.escape(nombre)}\s*:?\s*\n", "", texto, flags=re.I)
        except Exception as e:
            print(f"    falló: {e}")
            texto = "[Sección pendiente de redacción]"
        partes.append(f"## {n}. {nombre}\n{texto}")
        if nombre == "Desarrollo del procedimiento":
            partes.append(f"[IMAGEN: {datos_manual['imagen']}]")
    return "\n\n".join(partes)


# Devuelve el texto del documento, del caché si ya existe, o pidiéndolo al modelo.
# Si el documento no usa modelo (ia=False), devuelve cadena vacía.
def obtener_cuerpo(documento, textos, rutas):
    if not documento["ia"]:
        return ""
    cache = CARPETA_CACHE / f"{documento['id']}.txt"
    if cache.exists() and not REGENERAR_TEXTOS:
        cuerpo = cache.read_text(encoding="utf-8")
    else:
        if documento["tipo"] == "T01":
            cuerpo = generar_manual(documento, textos)
        else:
            adj = [rutas[i] for i in documento.get("mail", {}).get("adj", []) if i in rutas]
            cuerpo = redactar(prompt_cuerpo(documento, textos, adj), TOPE_TOKENS.get(documento["tipo"], 700))
        if len(cuerpo) < 60:
            raise RuntimeError("el modelo devolvió muy poco texto")
        cache.write_text(cuerpo, encoding="utf-8")
    if documento["tipo"] in ("T13", "T16"):
        cuerpo = quitar_firma_del_modelo(cuerpo, documento["tipo"])
    return cuerpo


# ---------- Estructura intermedia de cada documento ----------
# Convierte el texto en bloques (títulos, párrafos, viñetas, pasos, tablas e imágenes)
# para poder volcarlo luego a docx, pdf o txt
def parsear(texto):
    bloques, tabla = [], []

    def cerrar():
        if tabla:
            bloques.append(("tabla", list(tabla), "datos"))
            tabla.clear()

    for crudo in texto.splitlines():
        l = crudo.strip()
        if l[:2] in ("- ", "* ") and l[2:].lstrip().startswith("|"):
            l = l[2:].lstrip()
        if not l:
            cerrar()
            continue
        img = re.match(r"\[IMAGEN:\s*(\w+)\]", l)
        if img:
            cerrar()
            bloques.append(("img", img.group(1)))
            continue
        if l.count("|") >= 2:
            celdas = [c.strip() for c in l.strip("|").split("|")]
            if not all(set(c) <= set("-: ") for c in celdas):
                tabla.append(celdas)
            continue
        cerrar()
        if l.startswith("#"):
            bloques.append(("h", l.lstrip("# ").strip()))
        elif l[:2] in ("- ", "* ") or l.startswith("• "):
            bloques.append(("li", l[2:].strip()))
        elif re.match(r"^\d+[.)]\s", l):
            bloques.append(("num", l))
        else:
            bloques.append(("p", l))
    cerrar()
    return bloques


# Tabla de responsables del manual
def texto_responsables(datos_manual):
    filas = [("Proceso", "Autoriza", "Ejecuta", "Verifica")]
    filas += [(p, EMPLEADOS[a][1], EMPLEADOS[e][1], EMPLEADOS[v][1]) for p, a, e, v in datos_manual["procesos"]]
    return "\n".join(" | ".join(f) for f in filas)

def arreglar_responsables(cuerpo, datos_manual):
    # cambia lo que haya en esa seccion por la tabla armada con los datos del manual
    return re.sub(r"(## \d+\. Responsables\n)(.*?)(?=\n## |\n\[IMAGEN|\Z)",
                  lambda x: x.group(1) + texto_responsables(datos_manual), cuerpo, flags=re.S)


# Arma la lista de bloques final del documento - cabecera, tablas, texto del modelo,
# cierre y firmas, en el orden que corresponda a cada tipo
def componer(documento, cuerpo):
    b = []
    if documento["tipo"] == "T01":
        datos_manual = documento["manual"]
        cab = [("Código", documento["id"]), ("Versión", "1.0"), ("Fecha de emisión", documento["fecha"]),
               ("Fecha de última revisión", documento["fecha"]), ("Elaborado por", nombre_y_cargo(datos_manual["elabora"])),
               ("Aprobado por", nombre_y_cargo(datos_manual["aprueba"])), ("Área responsable", datos_manual["area"])]
        por_id = {x["id"]: x for x in DOCUMENTOS}
        asoc = [["Código", "Documento", "Descripción"]] + [
            [i, por_id[i]["titulo"], por_id[i]["ficha"]] for i in datos_manual["asociados"]]
        cambios = [["Versión", "Fecha", "Autor", "Descripción del cambio"],
                   ["0.9", fecha_texto(24, 7), nombre_de(datos_manual["elabora"]), "Borrador para revisión"],
                   ["1.0", documento["fecha"], nombre_de(datos_manual["elabora"]), f"Versión aprobada por {nombre_de(datos_manual['aprueba'])}"]]
        return ([("h", "1. Identificación"), ("tabla", [list(x) for x in cab], "cab")] +
                parsear(arreglar_responsables(cuerpo, datos_manual)) +
                [("h", "8. Documentos asociados"), ("tabla", asoc, "datos"),
                 ("h", "9. Control de cambios"), ("tabla", cambios, "datos")] + bloque_firmas(documento))
    cab = [("Código", documento["id"]), ("Fecha", documento["fecha"])] if documento["cab_auto"] else []
    if documento["autor"]:
        cab.append(("Elaborado por", nombre_y_cargo(documento["autor"])))
    cab += documento["cab"]
    b.append(("tabla", [list(x) for x in cab], "cab"))
    if documento["foto"]:
        b.append(("img", "foto_carnet", 1.1))
    for titulo, filas, pos in documento["tablas"]:
        if pos == "antes":
            b += [("h", titulo), ("tabla", filas, "datos")]
    b += parsear(cuerpo)
    for titulo, filas, pos in documento["tablas"]:
        if pos == "despues":
            b += [("h", titulo), ("tabla", filas, "datos")]
    b += parsear(documento["cierre"])
    b += bloque_firmas(documento)
    return b


# Rellena las filas cortas para que todas tengan el mismo número de columnas
def normalizar(filas):
    n = max(len(f) for f in filas)
    return [list(f) + [""] * (n - len(f)) for f in filas]


# Versión en texto plano del documento (se guarda como .txt junto al archivo)
def a_texto(titulo, bloques):
    s = [titulo.upper(), "=" * len(titulo)]
    for b in bloques:
        if b[0] == "h":
            s += ["", b[1].upper()]
        elif b[0] in ("p", "num"):
            s.append(b[1])
        elif b[0] == "li":
            s.append("  - " + b[1])
        elif b[0] == "tabla":
            for f in normalizar(b[1]):
                s.append(f"{f[0]}: {f[1]}" if b[2] == "cab" and len(f) == 2 else " | ".join(f))
            s.append("")
        elif b[0] == "firmas":
            s += ["", "FIRMAS (SIMULADAS)"]
            for rol, nom, car in b[1]:
                s += ["", "  ______________________________", f"  {nom}", f"  {car} - {rol} (firma simulada)"]
            s.append("")
    return "\n".join(s) + "\n"


# ---------- Imágenes y diagramas ----------
# Busca una fuente instalada en Windows, si no hay, usa la de PIL por defecto
def fuente(tam, negrita=False):
    nombres = ["arialbd.ttf", "segoeuib.ttf", "DejaVuSans-Bold.ttf"] if negrita else ["arial.ttf", "segoeui.ttf", "DejaVuSans.ttf"]
    for n in nombres:
        for base in ("C:/Windows/Fonts/", "/usr/share/fonts/truetype/dejavu/", ""):
            try:
                return ImageFont.truetype(base + n, tam)
            except OSError:
                continue
    return ImageFont.load_default()


# Descarga el logo, si no hay conexión genera uno sintético
def preparar_logo():
    destino = CARPETA_RECURSOS / "logo.png"
    if destino.exists():
        return destino
    try:
        req = urllib.request.Request(URL_LOGO, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=15) as r:
            Image.open(BytesIO(r.read())).convert("RGB").save(destino)
        print("logo descargado")
        return destino
    except Exception as e:
        print(f"no se pudo bajar el logo ({e}), uso uno sintético")
    img = Image.new("RGB", (600, 180), (25, 45, 90))
    lienzo = ImageDraw.Draw(img)
    lienzo.rectangle([0, 150, 600, 180], fill=(45, 90, 160))
    lienzo.ellipse([35, 35, 145, 145], outline="white", width=5)
    lienzo.text((90, 90), "A", fill="white", font=fuente(72, True), anchor="mm")
    lienzo.text((175, 35), "AKROS", fill="white", font=fuente(58, True))
    lienzo.text((180, 108), "CÍA. LTDA.", fill=(180, 210, 240), font=fuente(22))
    img.save(destino)
    return destino


# Dibuja una captura simulada de una aplicación
def ventana(nombre, titulo, color, columnas, filas):
    img = Image.new("RGB", (800, 360), (246, 246, 246))
    lienzo = ImageDraw.Draw(img)
    lienzo.rectangle([0, 0, 800, 38], fill=color)
    lienzo.text((12, 8), titulo, fill="white", font=fuente(18, True))
    lienzo.rectangle([20, 60, 780, 90], fill=(215, 215, 224))
    ancho = 760 // len(columnas)
    for i, c in enumerate(columnas):
        lienzo.text((30 + i * ancho, 68), c, fill="black", font=fuente(13, True))
    for r, fila in enumerate(filas):
        y = 98 + r * 34
        lienzo.rectangle([20, y, 780, y + 28], fill="white", outline=(205, 205, 205))
        for i, v in enumerate(fila):
            lienzo.text((30 + i * ancho, y + 6), v, fill=(30, 30, 30), font=fuente(12))
    img.save(CARPETA_RECURSOS / f"{nombre}.png")


# Diagrama de flujo simple para el manual de coordinación TH-TI
def diagrama_flujo():
    img = Image.new("RGB", (800, 220), "white")
    lienzo = ImageDraw.Draw(img)
    pasos = ["Solicitud\nde TH", "Aprobación\nde TI", "Cuentas y\naccesos", "Entrega de\nequipos", "Registro\nfinal"]
    for i, texto in enumerate(pasos):
        x = 80 + i * 160
        lienzo.rounded_rectangle([x - 62, 75, x + 62, 135], radius=8, fill=(205, 222, 242), outline="black")
        lienzo.multiline_text((x, 105), texto, fill="black", font=fuente(14), anchor="mm", align="center")
        if i < len(pasos) - 1:
            lienzo.line([x + 62, 105, x + 96, 105], fill="black", width=2)
            lienzo.polygon([(x + 98, 105), (x + 88, 100), (x + 88, 110)], fill="black")
    img.save(CARPETA_RECURSOS / "diagrama_flujo.png")


# Diagrama de cajas conectadas con flechas, a partir de una lista de pasos
def diagrama_pasos(nombre, pasos):
    img = Image.new("RGB", (800, 220), "white")
    lienzo = ImageDraw.Draw(img)
    for i, texto in enumerate(pasos):
        x = 80 + i * 160
        lienzo.rounded_rectangle([x - 62, 75, x + 62, 135], radius=8, fill=(205, 222, 242), outline="black")
        lienzo.multiline_text((x, 105), texto, fill="black", font=fuente(14), anchor="mm", align="center")
        if i < len(pasos) - 1:
            lienzo.line([x + 62, 105, x + 96, 105], fill="black", width=2)
            lienzo.polygon([(x + 98, 105), (x + 88, 100), (x + 88, 110)], fill="black")
    img.save(CARPETA_RECURSOS / f"{nombre}.png")


# Silueta genérica para los currículums
def foto_carnet():
    img = Image.new("RGB", (200, 250), (222, 222, 222))
    lienzo = ImageDraw.Draw(img)
    lienzo.ellipse((60, 40, 140, 120), fill=(105, 105, 105))
    lienzo.polygon([(40, 250), (160, 250), (140, 140), (60, 140)], fill=(105, 105, 105))
    img.save(CARPETA_RECURSOS / "foto_carnet.png")


# Genera de una vez las imágenes que usan los documentos como logo, capturas y diagramas
def preparar_recursos():
    global RUTA_LOGO
    RUTA_LOGO = preparar_logo()
    foto_carnet()
    ventana("captura_rrhh", "Registro de personal - AKROS", (50, 50, 70),
            ["ID", "Nombre", "Cargo", "Estado"],
            [("EMP-0XX", "Nombre Apellido", "Cargo de ejemplo", "Activo"),
             ("EMP-0XX", "Nombre Apellido", "Cargo de ejemplo", "Activo"),
             ("EMP-0XX", "Nombre Apellido", "Cargo de ejemplo", "Inactivo")])
    ventana("captura_tickets", "Mesa de ayuda - AKROS", (70, 50, 50),
            ["ID", "Usuario", "Problema", "Prioridad", "Estado"],
            [("TIC-000", "Usuario", "Descripción del problema", "Media", "Abierto"),
             ("TIC-000", "Usuario", "Descripción del problema", "Alta", "En proceso"),
             ("TIC-000", "Usuario", "Descripción del problema", "Baja", "Resuelto")])
    diagrama_flujo()
    diagrama_pasos("diagrama_accesos", ["Solicitud\nde acceso", "Autorización\nde TI", "Asignación\nde permisos",
                                        "Revisión\nperiódica", "Retiro de\naccesos"])
    diagrama_pasos("diagrama_expedientes", ["Recepción de\ndocumentos", "Clasificación\ny archivo", "Revisión de\nfaltantes",
                                            "Consulta\nautorizada", "Actualización\ndel expediente"])


# ---------- Escritura de archivos ----------
# El PDF usa Helvetica, que solo admite latin-1, donde se reemplazan comillas y guiones especiales.
def limpiar(t):
    for a, b in {"\u2022": "-", "\u2013": "-", "\u2014": "-", "\u2018": "'", "\u2019": "'",
                 "\u201c": '"', "\u201d": '"', "\u2026": "...", "\u00a0": " "}.items():
        t = t.replace(a, b)
    return t.encode("latin-1", "replace").decode("latin-1")


# Parte palabras muy largas para que no desborden las celdas del PDF
def partir_largas(t, limite=45):
    # las palabras kilometricas rompen las celdas del pdf
    return " ".join(p if len(p) <= limite else " ".join(p[i:i + limite] for i in range(0, len(p), limite))
                    for p in t.split(" "))


class PDF(FPDF):
    def __init__(self, codigo):
        super().__init__()
        self.codigo = codigo
        self.set_margins(20, 18, 20)
        self.set_auto_page_break(True, 18)

    def header(self):
        self.image(str(RUTA_LOGO), x=20, y=9, h=12)
        self.set_font("Helvetica", "", 8)
        self.set_text_color(110)
        self.set_xy(120, 13)
        self.cell(70, 5, "AKROS Cía. Ltda.", align="R")
        self.set_draw_color(185)
        self.line(20, 26, 190, 26)
        self.set_y(31)
        self.set_text_color(0)

    def footer(self):
        self.set_y(-14)
        self.set_font("Helvetica", "", 8)
        self.set_text_color(110)
        self.cell(130, 5, limpiar(f"{self.codigo} - Documento simulado, sin validez legal"))
        self.cell(0, 5, f"Página {self.page_no()}", align="R")
        self.set_text_color(0)


# Dibuja una tabla en el PDF
def tabla_pdf(pdf, filas, modo):
    filas = normalizar(filas)
    cab = modo == "cab"
    pdf.set_font("Helvetica", "", 9)
    with pdf.table(first_row_as_headings=not cab, width=pdf.epw, line_height=5, text_align="LEFT",
                   col_widths=(45, 125) if cab and len(filas[0]) == 2 else None) as t:
        for fila in filas:
            r = t.row()
            for i, c in enumerate(fila):
                r.cell(limpiar(partir_largas(c)), style=FontFace(emphasis="BOLD") if cab and i == 0 else None)
    pdf.ln(3)
    pdf.set_font("Helvetica", "", 10)


# Dibuja el bloque de firmas simuladas, 3 por fila
def firmas_pdf(pdf, firmas, por_fila=3):
    pdf.ln(4)
    if pdf.get_y() + 42 > pdf.h - pdf.b_margin:      # que el titulo no quede solo en una pagina
        pdf.add_page()
    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(0, 6, "Firmas (simuladas)", new_x="LMARGIN", new_y="NEXT")
    ancho = pdf.epw / por_fila
    for ini in range(0, len(firmas), por_fila):
        fila = firmas[ini:ini + por_fila]
        if pdf.get_y() + 34 > pdf.h - pdf.b_margin:
            pdf.add_page()
        y0 = pdf.get_y() + 17
        ymax = y0
        for j, (rol, nom, car) in enumerate(fila):
            x = pdf.l_margin + j * ancho
            pdf.image(str(firma_imagen(nom)), x=x + 4, y=y0 - 15, h=14)
            pdf.line(x + 2, y0, x + ancho - 4, y0)
            y = y0 + 1
            for txt, estilo, tam in ((nom, "B", 8), (car, "", 8), (f"{rol} - firma simulada", "I", 7)):
                pdf.set_font("Helvetica", estilo, tam)
                pdf.set_xy(x + 2, y)
                pdf.multi_cell(ancho - 6, 4, limpiar(txt), new_x="LEFT", new_y="NEXT")
                y = pdf.get_y()
            ymax = max(ymax, y)
        pdf.set_y(ymax + 3)
    pdf.set_font("Helvetica", "", 10)


# Vuelca los bloques a un PDF
def guardar_pdf(ruta, documento, bloques):
    pdf = PDF(documento["id"])
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 14)
    pdf.multi_cell(0, 7, limpiar(documento["titulo"]), new_x="LMARGIN", new_y="NEXT")
    pdf.ln(2)
    pdf.set_font("Helvetica", "", 10)
    for b in bloques:
        tipo = b[0]
        if tipo == "h":
            pdf.ln(3)
            pdf.set_font("Helvetica", "B", 11)
            pdf.multi_cell(0, 6, limpiar(partir_largas(b[1])), new_x="LMARGIN", new_y="NEXT")
            pdf.set_font("Helvetica", "", 10)
            pdf.ln(1)
        elif tipo == "p":
            pdf.multi_cell(0, 5, limpiar(partir_largas(b[1])), new_x="LMARGIN", new_y="NEXT")
            pdf.ln(1.5)
        elif tipo in ("li", "num"):
            pdf.set_x(25)
            txt = ("- " + b[1]) if tipo == "li" else b[1]
            pdf.multi_cell(0, 5, limpiar(partir_largas(txt)), new_x="LMARGIN", new_y="NEXT")
        elif tipo == "tabla":
            tabla_pdf(pdf, b[1], b[2])
        elif tipo == "firmas":
            firmas_pdf(pdf, b[1])
        elif tipo == "img":
            ruta_img = CARPETA_RECURSOS / f"{b[1]}.png"
            if ruta_img.exists():
                pdf.ln(2)
                if len(b) > 2:
                    pdf.image(str(ruta_img), x=pdf.l_margin, w=b[2] * 25.4)
                else:
                    pdf.image(str(ruta_img), x=pdf.l_margin + 10, w=pdf.epw - 20)
                pdf.ln(3)
    pdf.output(str(ruta))


# Inserta el número de página en el pie del docx
def campo_pagina(par):
    r = par.add_run()
    ini, ins, fin = OxmlElement("w:fldChar"), OxmlElement("w:instrText"), OxmlElement("w:fldChar")
    ini.set(qn("w:fldCharType"), "begin")
    ins.set(qn("xml:space"), "preserve")
    ins.text = "PAGE"
    fin.set(qn("w:fldCharType"), "end")
    for e in (ini, ins, fin):
        r._r.append(e)


# Vuelca los bloques a un documento Word con logo y pie de página
def guardar_docx(ruta, documento, bloques):
    doc = Document()
    sec = doc.sections[0]
    sec.left_margin = sec.right_margin = Cm(2.2)
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10.5)
    for nombre in ("Heading 1", "Heading 2"):
        est = doc.styles[nombre]
        est.font.name = "Calibri"
        est.font.color.rgb = RGBColor(0x1F, 0x2A, 0x44)
    cabecera = sec.header.paragraphs[0]
    cabecera.add_run().add_picture(str(RUTA_LOGO), height=Cm(1.1))
    cabecera.add_run("    AKROS Cía. Ltda.").font.size = Pt(8)
    pie = sec.footer.paragraphs[0]
    pie.add_run(f"{documento['id']} - Documento simulado, sin validez legal      Página ").font.size = Pt(8)
    campo_pagina(pie)

    doc.add_heading(documento["titulo"], level=1)
    for b in bloques:
        tipo = b[0]
        if tipo == "h":
            doc.add_heading(b[1], level=2)
        elif tipo == "p":
            doc.add_paragraph(b[1])
        elif tipo == "li":
            doc.add_paragraph(b[1], style="List Bullet")
        elif tipo == "num":
            doc.add_paragraph(b[1]).paragraph_format.left_indent = Inches(0.25)
        elif tipo == "tabla":
            filas = normalizar(b[1])
            t = doc.add_table(rows=len(filas), cols=len(filas[0]))
            t.style = "Table Grid"
            for i, fila in enumerate(filas):
                for j, valor in enumerate(fila):
                    celda = t.cell(i, j)
                    celda.text = ""
                    run = celda.paragraphs[0].add_run(valor)
                    run.font.size = Pt(9)
                    run.bold = (b[2] == "datos" and i == 0) or (b[2] == "cab" and j == 0)
            doc.add_paragraph()
        elif tipo == "firmas":
            doc.add_heading("Firmas (simuladas)", level=2)
            for ini in range(0, len(b[1]), 3):
                fila = b[1][ini:ini + 3]
                t = doc.add_table(rows=1, cols=3)
                for j, (rol, nom, car) in enumerate(fila):
                    p = t.cell(0, j).paragraphs[0]
                    p.add_run().add_picture(str(firma_imagen(nom)), height=Cm(1.4))
                    p.add_run("\n______________________________\n")
                    r = p.add_run(nom + "\n")
                    r.bold = True
                    r.font.size = Pt(9)
                    p.add_run(f"{car}\n{rol} - firma simulada").font.size = Pt(8.5)
                doc.add_paragraph()
        elif tipo == "img":
            ruta_img = CARPETA_RECURSOS / f"{b[1]}.png"
            if ruta_img.exists():
                doc.add_picture(str(ruta_img), width=Inches(b[2] if len(b) > 2 else 5.2))
    doc.save(str(ruta))


# Guarda el correo como .eml, con destinatarios, fecha y adjuntos
def guardar_eml(ruta, documento, cuerpo, adjuntos):
    datos_correo = documento["mail"]
    msg = EmailMessage()
    msg["From"] = nombre_con_correo(datos_correo["de"])
    msg["To"] = ", ".join(nombre_con_correo(i) for i in datos_correo["para"])
    if datos_correo["cc"]:
        msg["Cc"] = ", ".join(nombre_con_correo(i) for i in datos_correo["cc"])
    msg["Date"] = format_datetime(datos_correo["fecha"])
    msg["Subject"] = datos_correo["asunto"]
    msg.set_content(cuerpo)
    tipos = {".docx": ("application", "vnd.openxmlformats-officedocument.wordprocessingml.document"),
             ".pdf": ("application", "pdf")}
    for a in adjuntos:
        mt, st = tipos.get(a.suffix, ("application", "octet-stream"))
        msg.add_attachment(a.read_bytes(), maintype=mt, subtype=st, filename=a.name)
    ruta.write_bytes(bytes(msg))


# Simula un escaneo, donde rota un poco cada página y le añade ruido y contraste
def escanear(origen, destino):
    paginas = []
    with fitz.open(str(origen)) as pdf:
        for pag in pdf:
            pix = pag.get_pixmap(dpi=130)
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples).convert("L")
            img = img.rotate(random.uniform(-1.2, 1.2), resample=Image.BICUBIC, expand=True, fillcolor=255)
            ruido = np.random.normal(0, 6, (img.height, img.width))
            arr = np.clip(np.asarray(img, dtype=np.float32) + ruido, 0, 255).astype(np.uint8)
            paginas.append(ImageEnhance.Contrast(Image.fromarray(arr)).enhance(1.15).convert("RGB"))
    paginas[0].save(str(destino), save_all=True, append_images=paginas[1:], resolution=130)


# Nombre de archivo, sin tildes ni símbolos y de largo limitado
def slug(t):
    return re.sub(r"[^A-Za-z0-9]+", "_", quitar_tildes(t)).strip("_")[:55]


# Se decide el formato (docx, pdf, pdf escaneado, txt o eml) para guardarlo
# y deja una copia en .txt al lado
def guardar(documento, cuerpo, bloques, rutas):
    carpeta = CARPETA_CORREOS if documento["tipo"] == "T16" else CARPETA_REPOSITORIO
    base = f"{documento['id']}_{slug(documento['titulo'])}"
    fmt = documento["fmt"]
    if fmt == "eml":
        cuerpo = cuerpo.rstrip() + firma_correo(documento["mail"]["de"])
    if fmt == "docx":
        ruta = carpeta / f"{base}.docx"
        guardar_docx(ruta, documento, bloques)
    elif fmt == "pdf":
        ruta = carpeta / f"{base}.pdf"
        guardar_pdf(ruta, documento, bloques)
    elif fmt == "pdf_escaneado":
        ruta = carpeta / f"{base}.pdf"
        temporal = CARPETA_RECURSOS / f"{documento['id']}_tmp.pdf"
        guardar_pdf(temporal, documento, bloques)
        if ESCANEAR_CONSTANCIAS:
            escanear(temporal, ruta)
            temporal.unlink()
        else:
            temporal.replace(ruta)
    elif fmt == "txt":
        ruta = carpeta / f"{base}.txt"
        ruta.write_text(a_texto(documento["titulo"], bloques), encoding="utf-8")
    elif fmt == "eml":
        ruta = carpeta / f"{base}.eml"
        guardar_eml(ruta, documento, cuerpo, [rutas[i] for i in documento["mail"]["adj"] if i in rutas])
    if fmt != "txt":                       # copia en .txt al lado de cada documento
        if fmt == "eml":
            datos_correo = documento["mail"]
            plano = (f"De: {nombre_con_correo(datos_correo['de'])}\nPara: {', '.join(nombre_con_correo(i) for i in datos_correo['para'])}\n"
                     f"Cc: {', '.join(nombre_con_correo(i) for i in datos_correo['cc'])}\nFecha: {documento['fecha']}\n"
                     f"Asunto: {datos_correo['asunto']}\n\n{cuerpo}\n")
        else:
            plano = a_texto(documento["titulo"], bloques)
        ruta.with_suffix(".txt").write_text(plano, encoding="utf-8")
    rutas[documento["id"]] = ruta


# ---------- main ----------
# Si uno falla, sigue con el siguiente y al final lista los que quedaron sin generar
def main():
    inicio = time.time()
    validar()
    try:
        ollama.list()
    except Exception as e:
        raise SystemExit(f"ollama no responde: {e}")
    for carpeta in (CARPETA_REPOSITORIO, CARPETA_CORREOS, CARPETA_CACHE, CARPETA_FIRMAS):
        carpeta.mkdir(parents=True, exist_ok=True)
    preparar_recursos()

    textos, rutas = {}, {}
    orden = orden_generacion()
    for n, documento in enumerate(orden, 1):
        print(f"[{n}/{len(orden)}] {documento['id']} ({documento['tipo']}) {documento['titulo']}")
        t0 = time.time()
        try:
            cuerpo = obtener_cuerpo(documento, textos, rutas)
            bloques = [] if documento["fmt"] == "eml" else componer(documento, cuerpo)
            guardar(documento, cuerpo, bloques, rutas)
        except Exception as e:
            print(f"    FALLÓ {documento['id']}: {e}")
            continue
        textos[documento["id"]] = f"{documento['hechos']} {cuerpo}".strip()
        print(f"    listo en {time.time() - t0:.0f}s")

    print(f"\nTerminado en {(time.time() - inicio) / 60:.1f} min. Revisa {RAIZ}")
    faltan = [documento["id"] for documento in DOCUMENTOS if documento["id"] not in rutas]
    if faltan:
        print("Sin generar:", ", ".join(faltan))


if __name__ == "__main__":
    main()
