# Genera el corpus de AKROS (64 documentos, T01-T16).

# pip install ollama python-docx fpdf2 pymupdf pillow numpy
# ollama pull llama3.2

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

# ---------- configuracion ----------
MODELO = "llama3.2"
NUM_CTX = 6144
REGENERAR = False             # True = vuelve a pedir todos los textos al modelo
ESCANEAR_CERTIFICADOS = True  # efecto de escaneo en los T09
LOGO_URL = ("https://admin.grupo-ekos.com//storage/posts/June2021/"
            "Captura%20de%20Pantalla%202021-05-06%20a%20la(s)%2012.03.12.jpg")

ESCRITORIO = next((p for p in (Path.home() / "Desktop", Path.home() / "Escritorio")
                   if p.exists()), Path.home())
RAIZ = ESCRITORIO / "Corpus_AKROS"
REPO = RAIZ / "Repositorio"      # T01 a T15
CORREOS = RAIZ / "Correos"       # T16 (.eml)
RECURSOS = RAIZ / "_recursos"    # imagenes y cache de texto
CACHE = RECURSOS / "texto"
FIRMAS = RECURSOS / "firmas"

MAX_TOKENS = {"T01": 800, "T02": 600, "T03": 900, "T04": 800, "T05": 1000,
              "T06": 350, "T07": 1000, "T08": 550, "T09": 550, "T10": 700,
              "T11": 1400, "T13": 400, "T14": 1300, "T15": 700, "T16": 500}

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
         "agosto", "septiembre", "octubre", "noviembre", "diciembre"]


def F(dia, mes):
    return f"{dia} de {MESES[mes - 1]} de 2026"


TIPOS = {
    "T01": "Manual de procedimiento", "T02": "Solicitud", "T03": "Perfil de puesto",
    "T04": "Anuncio de vacante", "T05": "Currículum", "T06": "Formulario",
    "T07": "Evaluación", "T08": "Matriz comparativa",
    "T09": "Constancia o certificado simulado", "T10": "Plan",
    "T11": "Material de orientación", "T12": "Registro", "T13": "Acta",
    "T14": "Informe", "T15": "Ticket", "T16": "Correo electrónico",
}

# ---------- registro maestro ----------
EMP = {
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


def sin_tildes(t):
    return unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode()


def q(i):
    n, c = EMP[i]
    return f"{n}, {c}"


def corto(i):
    return EMP[i][0]


def correo(i):
    partes = EMP[i][0].split()
    return f"{sin_tildes(partes[0]).lower()}.{sin_tildes(partes[1]).lower()}@akros.example"


def con_correo(i):
    return f"{corto(i)} <{correo(i)}>"


CAND = {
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
for c in CAND.values():
    c["nombre"] = EMP[c["emp"]][0]
    c["mail"] = f"{c['cod']}@correo-ficticio.example"

VAC = {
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
AMBITOS = [  # clave, etiqueta, evaluador, criterios
    ("soporte", "Soporte", "EMP-009", "diagnóstico de fallas, atención al usuario y registro de tickets"),
    ("gestion", "Gestión documental", "EMP-003", "organización de archivos, uso de hojas de cálculo y orden documental"),
    ("automatizacion", "Automatización", "EMP-011", "lógica de programación, scripts y documentación del código"),
]
PUNT = {1: {"soporte": 80, "gestion": 72, "automatizacion": 65},
        2: {"soporte": 68, "gestion": 85, "automatizacion": 60},
        3: {"soporte": 75, "gestion": 70, "automatizacion": 90}}
GANADOR = {k: max(PUNT, key=lambda n: PUNT[n][k]) for k in VAC}  # soporte 1, gestion 2, automat. 3

INGRESO = "17 de agosto de 2026, de 09:00 a 13:00"

# ---------- reglas por tipo de documento ----------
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
SYSTEM = """Eres personal administrativo de AKROS (empresa ficticia de Ecuador, con áreas de TH, TI, Legal, Logística, Comercial y Finanzas) y redactas documentos internos para un corpus de simulación.
Escribe como en una oficina real: frases directas, vocabulario administrativo corriente ("se solicita", "se procede a", "queda pendiente"), longitud de frases variada.
Evita muletillas y frases de relleno ("es importante destacar", "cabe señalar", "en el dinámico mundo actual"), emojis y adjetivos grandilocuentes.
Usa únicamente los datos que se te entregan. Si falta un dato indispensable escribe [dato no disponible] en lugar de inventarlo. No inventes leyes, cifras, nombres ni fechas.
Formato: "## " para títulos de sección, "- " para viñetas, "1." para pasos, "|" para tablas. Nada de negritas.
No saludes al lector, no expliques lo que haces y no cierres ofreciendo más ayuda."""

SECCIONES_MANUAL = [
    ("Objetivo", "Dos párrafos: para qué existe el manual, qué se logra con él y qué beneficio da a AKROS."),
    ("Alcance", "Dos párrafos: qué áreas, cargos y procesos cubre y qué queda fuera."),
    ("Definiciones", "Ocho términos distintos, uno por línea, con formato 'Término: definición' en una o dos frases. No repitas ningún término."),
    ("Responsables", ""),  # esta la arma el codigo, el modelo no la toca
    ("Desarrollo del procedimiento", "Entre 6 y 9 pasos numerados (1., 2., ...). Cada paso indica qué se hace, quién lo hace (solo cargos de la lista) y qué documento o registro se usa. Describe el proceso general, sin casos ni nombres de personas."),
    ("Autorizaciones y excepciones", "Dos párrafos: qué autorizaciones exige el procedimiento, quién las da (solo cargos de la lista) y qué excepciones se admiten y cómo se documentan."),
]


# ---------- inventario ----------
def D(id, tipo, titulo, ficha, fecha, fmt="docx", autor=None, cab=(), tablas=(),
      hechos="", refs=(), personas=(), ia=True, cierre="", foto=False,
      cab_auto=True, **extra):
    return dict(id=id, tipo=tipo, titulo=titulo, ficha=ficha, fecha=fecha, fmt=fmt,
                autor=autor, cab=list(cab), tablas=list(tablas), hechos=hechos,
                refs=list(refs), personas=list(personas), ia=ia, cierre=cierre,
                foto=foto, cab_auto=cab_auto, **extra)


INVENTARIO = []


def add(*a, **k):
    INVENTARIO.append(D(*a, **k))


# manuales (T01)
# "procesos" = (proceso, autoriza, ejecuta, verifica) con ids de EMP; de ahi sale la tabla de responsables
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
for i, (mid, m) in enumerate(MANUALES.items(), 1):
    add(mid, "T01", m["titulo"], f"{m['titulo']}.", F(31, 7), fmt="pdf", ia=True,
        hechos=f"Alcance del manual: {m['alcance']}. Es un documento general; no menciones personas ni casos concretos.",
        personas=m["personas"], manual=m)

# solicitudes (T02)
add("SOL-01", "T02", "Solicitud de apertura de plazas de pasantía",
    "Solicitud de apertura de las tres plazas de pasantía, con justificación y aprobación registrada.", F(3, 8),
    cab=[("Solicitante", q("EMP-002")), ("Destinatario", q("EMP-001")),
         ("Objeto", "Apertura de tres plazas de pasantía"),
         ("Aprobación", f"Aprobada el {F(4, 8)} por {corto('EMP-001')}"), ("Estado", "Aprobada")],
    tablas=[("Plazas solicitadas", [["Vacante", "Cargo", "Área", "Supervisor"]] +
             [[v["id"], v["cargo"], v["area"], corto(v["sup"])] for v in VAC.values()], "antes")],
    hechos=f"Solicitud presentada el {F(3, 8)}; aprobada el {F(4, 8)}. Selección del 3 al 14 de agosto de 2026; incorporación prevista el {INGRESO}. Pasantías de media jornada. Motivo: reforzar el soporte de TI, la gestión documental de TH y las automatizaciones de TI con apoyo de pasantes supervisados. Procedimiento aplicable: MAN-01.",
    refs=["MAN-01"], personas=["EMP-001", "EMP-002"])

add("SOL-02", "T02", "Solicitud de accesos para nuevos pasantes",
    "Solicitud de accesos de los tres incorporados, con permisos diferenciados y aprobación de responsables.", F(13, 8),
    cab=[("Solicitante", q("EMP-003")), ("Destinatario", q("EMP-008")),
         ("Objeto", "Creación de cuentas y accesos para tres pasantes que ingresan el 17 de agosto de 2026"),
         ("Aprobación final", f"{corto('EMP-008')}, {F(14, 8)}"), ("Estado", "Aprobada")],
    tablas=[("Accesos solicitados y aprobación", [
        ["Pasante", "Cargo", "Accesos", "Aprobado por", "Fecha"],
        [CAND[1]["nombre"], "Pasante de soporte de TI", "Correo corporativo; sistema de tickets (perfil de registro); consulta de inventario de equipos", corto("EMP-009"), F(14, 8)],
        [CAND[2]["nombre"], "Pasante de gestión documental de TH", "Correo corporativo; repositorio documental de TH; consulta del registro de personal", corto("EMP-003"), F(14, 8)],
        [CAND[3]["nombre"], "Pasante de automatización de TI", "Correo corporativo; entorno de pruebas de automatización; repositorio de scripts", corto("EMP-011"), F(14, 8)]], "antes")],
    hechos=f"Solicitud del {F(13, 8)}; aprobada el {F(14, 8)}. Los accesos rigen desde el ingreso, el {INGRESO}. Cada responsable aprobó los accesos de su pasante y TI dio la autorización final. Procedimiento: MAN-03.",
    refs=["PER-01", "PER-02", "PER-03", "MAN-03"], personas=["EMP-003", "EMP-008", "EMP-009", "EMP-011"])

add("SOL-03", "T02", "Solicitud de vacaciones de Carolina Rivas",
    "Solicitud de vacaciones de Carolina, con fecha de presentación y aprobación.", F(7, 9),
    cab=[("Solicitante", q("EMP-017")), ("Destinatario", q("EMP-002")),
         ("Periodo solicitado", "Del 12 al 16 de octubre de 2026 (5 días laborables); retorno el 19 de octubre"),
         ("Revisión de novedades", f"{corto('EMP-004')}, {F(8, 9)}"),
         ("Aprobación", f"Aprobada el {F(8, 9)} por {corto('EMP-002')}"), ("Estado", "Aprobada")],
    hechos=f"Presentada el {F(7, 9)} y aprobada el {F(8, 9)}. Vacaciones del 12 al 16 de octubre de 2026. Motivo: descanso anual. Procedimiento: MAN-01.",
    refs=["MAN-01"], personas=["EMP-017", "EMP-002"])

# perfiles (T03) y anuncios (T04)
for n, v in enumerate(VAC.values(), 1):
    carg = v["cargo"].lower()
    add(f"PER-0{n}", "T03", f"Perfil del {carg}", f"Perfil del {carg} ({v['id']}).", F(4, 8), autor="EMP-002",
        cab=[("Vacante", v["id"]), ("Área", v["area"]), ("Supervisor", q(v["sup"])), ("Estado", "Vigente")],
        hechos=f"{v['cargo']}, área {v['area']}, supervisa {corto(v['sup'])}. Pasantía de media jornada, de 09:00 a 13:00. Formación: estudiante de Sistemas o afín, desde quinto semestre. Funciones: {v['funciones']}. Conocimientos: {v['conoc']}. No se exige experiencia laboral; cuenta la experiencia académica.",
        refs=["SOL-01"], personas=[v["sup"]])
    add(f"ANU-0{n}", "T04", f"Anuncio de vacante: {carg}", f"Anuncio de la vacante de {carg}.", F(5, 8),
        cab=[("Vacante", v["id"]), ("Publicación", F(5, 8)), ("Cierre de postulaciones", F(7, 8)),
             ("Postulación", "talento.humano@akros.example (simulado)")],
        hechos=f"Se publica {v['cargo']} en {v['area']}. Funciones: {v['funciones']}. Requisitos: estudiante de Sistemas o afín desde quinto semestre; {v['conoc']}. Horario 09:00 a 13:00. Para postular se envían el currículum y el formulario de postulación al correo simulado de TH hasta el {F(7, 8)}. No cambies nada respecto del perfil PER-0{n}.",
        refs=[f"PER-0{n}"])

# curriculums (T05) y postulaciones (T06)
fechas_cv = {1: F(6, 8), 2: F(6, 8), 3: F(7, 8)}
for n, c in CAND.items():
    add(f"CV-0{n}", "T05", f"Currículum de {c['nombre']}", f"Currículum de {c['nombre']}.", fechas_cv[n], fmt="pdf",
        foto=True, cab_auto=False,
        cab=[("Nombre", c["nombre"]), ("Teléfono", c["tel"]), ("Correo", c["mail"]),
             ("Actualizado", fechas_cv[n])],
        hechos=f"{c['nombre']}. Estudios en curso: {c['estudios']}, {c['inst']}. Experiencia académica: {c['acad']}. Experiencia laboral: no registra experiencia laboral formal. Conocimientos: {c['conoc']}. Disponibilidad: 09:00 a 13:00.")
    filas = [["Campo", "Registro", "Estado"],
             ["Nombre completo", c["nombre"], "Registrado"],
             ["Correo de contacto", c["mail"], "Registrado"],
             ["Teléfono", c["tel"], "Registrado"],
             ["Formación en curso", f"{c['estudios']}, {c['inst']}", "Registrado"]]
    filas += [[f"{v['id']} - {v['cargo']}", "Interés: sí", "Registrado"] for v in VAC.values()]
    filas += [["Disponibilidad", "09:00 a 13:00", "Registrado"],
              ["Experiencia laboral formal", "-", "No aplica"],
              ["Currículum adjunto", f"CV-0{n}", "Registrado"],
              ["Cédula de identidad", "Sin entregar a la fecha", "Pendiente"],
              ["Referencia académica", "Sin entregar a la fecha", "Pendiente"]]
    add(f"FOR-0{n}", "T06", f"Formulario de postulación de {c['nombre']}",
        f"Postulación de {c['nombre']}, con vacantes de interés y disponibilidad.", fechas_cv[n],
        cab=[("Postulante", c["nombre"]), ("Fecha de postulación", fechas_cv[n])],
        tablas=[("Datos de la postulación", filas, "antes")],
        hechos=f"{c['nombre']} declara interés en las tres vacantes (VAC-01, VAC-02 y VAC-03). Estudia {c['estudios'].lower()} en {c['inst']}. Disponible de 09:00 a 13:00.",
        refs=[f"CV-0{n}", "ANU-01", "ANU-02", "ANU-03"])

# evaluaciones (T07) y matrices (T08)
horas_eva = {1: (11, "09:00"), 2: (12, "09:00"), 3: (12, "10:30")}
for n, c in CAND.items():
    dia, hora = horas_eva[n]
    mejor = max(PUNT[n], key=PUNT[n].get)
    peor = min(PUNT[n], key=PUNT[n].get)
    etiqueta = {a[0]: a[1] for a in AMBITOS}
    filas = [["Ámbito", "Criterios valorados", "Evaluador", "Puntaje"]] + [
        [a[1], a[3], corto(a[2]), f"{PUNT[n][a[0]]}/100"] for a in AMBITOS]
    add(f"EVA-0{n}", "T07", f"Evaluación integrada de {c['nombre']}",
        f"Evaluación integrada de {c['nombre']}: entrevista y resultados por ámbito.", F(dia, 8),
        cab=[("Evaluado", c["nombre"]), ("Fecha y hora", f"{F(dia, 8)}, {hora}"),
             ("Evaluadores", "; ".join(f"{corto(a[2])} ({a[1].lower()})" for a in AMBITOS)),
             ("Vacantes consideradas", "VAC-01, VAC-02 y VAC-03")],
        tablas=[("Resultados por ámbito", filas, "antes")],
        hechos=f"Entrevista y tres ejercicios (soporte, gestión documental, automatización) el {F(dia, 8)}. Puntajes: " +
               ", ".join(f"{etiqueta[k]} {v}/100" for k, v in PUNT[n].items()) +
               f". Mejor resultado: {etiqueta[mejor].lower()}; resultado más bajo: {etiqueta[peor].lower()}. Perfil: {c['estudios']}, {c['inst']}, sin experiencia laboral formal; experiencia académica: {c['acad']}.",
        refs=[f"CV-0{n}", f"FOR-0{n}", "PER-01", "PER-02", "PER-03"],
        personas=["EMP-003", "EMP-009", "EMP-011"])

for n, (k, v) in enumerate(VAC.items(), 1):
    orden = sorted(CAND, key=lambda x: -PUNT[x][k])
    gan = CAND[GANADOR[k]]
    filas = [["Candidato", f"Puntaje en {k.replace('gestion', 'gestión documental').replace('automatizacion', 'automatización')}", "Posición"]] + [
        [CAND[x]["nombre"], f"{PUNT[x][k]}/100", f"{pos}.º"] for pos, x in enumerate(orden, 1)]
    add(f"MAT-0{n}", "T08", f"Matriz comparativa: {v['cargo'].lower()}",
        f"Comparación de los tres candidatos para {v['cargo'].lower()}; selección de {gan['clave']}.", F(13, 8),
        cab=[("Vacante", f"{v['id']} - {v['cargo']}"), ("Supervisor", q(v["sup"])),
             ("Fuente de los puntajes", "EVA-01, EVA-02 y EVA-03")],
        tablas=[("Comparación", filas, "antes")],
        cierre=f"## Decisión\nSe selecciona a {gan['nombre']} para la vacante {v['id']} ({v['cargo']}, supervisa {corto(v['sup'])}). Ingreso previsto: {INGRESO}.",
        hechos="Puntajes: " + "; ".join(f"{CAND[x]['nombre']} {PUNT[x][k]}/100" for x in orden) +
               f". Selección: {gan['nombre']}. Cada candidato queda en el ámbito donde obtuvo su mejor puntaje.",
        refs=[f"PER-0{n}", "EVA-01", "EVA-02", "EVA-03"])

# constancias (T09): solo Mariana
m1 = CAND[1]
add("CER-01", "T09", "Representación identificativa de Mariana López",
    "Representación identificativa de Mariana, no válida para trámites.", F(13, 8), fmt="pdf_escaneado",
    ia=False, foto=True,
    cab=[("Nombres y apellidos", m1["nombre"]), ("Documento (ficticio)", "0900000001"),
         ("Nacionalidad", "Ecuatoriana"), ("Condición", "Representación simulada")],
    cierre="## Aviso\nRepresentación ficticia elaborada para una simulación. No es un documento de identidad ni puede usarse en ningún trámite.",
    hechos="Representación ficticia de datos identificativos de Mariana López Cárdenas, revisada el 13 de agosto de 2026.",
    refs=["CV-01"])
add("CER-02", "T09", "Constancia de matrícula de Mariana López",
    "Constancia de matrícula de Mariana con carrera, institución y semestre.", F(27, 7), fmt="pdf_escaneado",
    ia=False,
    cab=[("Institución", m1["inst"]), ("Estudiante", m1["nombre"]), ("Carrera", "Sistemas"),
         ("Semestre", "Sexto"), ("Fecha de emisión", F(27, 7))],
    cierre=f"## Constancia\nLa Secretaría de la {m1['inst']} deja constancia de que {m1['nombre']} se encuentra matriculada en el sexto semestre de la carrera de Sistemas.\n\n## Aviso\nConstancia simulada, sin validez para trámites.",
    hechos="Constancia de matrícula: sexto semestre de Sistemas, Universidad Ficticia del Litoral, emitida el 27 de julio de 2026.",
    refs=["CV-01"])
add("CER-03", "T09", "Referencia académica de Mariana López",
    "Referencia académica de Mariana emitida por un docente ficticio.", F(31, 7), fmt="pdf_escaneado",
    cab=[("Emitida por", "Mgs. Carlos Mendoza Idrovo, docente de Soporte Técnico (ficticio)"),
         ("Institución", m1["inst"]), ("Referida", m1["nombre"]), ("Fecha de emisión", F(31, 7))],
    cierre="## Aviso\nReferencia simulada, sin validez para trámites.",
    hechos=f"El docente conoce a Mariana de la materia de soporte técnico; destaca su orden al diagnosticar fallas y su trato con compañeros. Ella cursa {m1['estudios'].lower()}. No menciones notas ni cifras.",
    refs=["CV-01"], personas=[])

# planes (T10)
add("PLA-01", "T10", "Plan de inducción para pasantes", "Plan de inducción para los tres incorporados, con actividades comunes y específicas.",
    F(14, 8), autor="EMP-003", fmt="docx",
    cab=[("Participantes", ", ".join(c["nombre"] for c in CAND.values())), ("Periodo", "17 al 18 de agosto de 2026"),
         ("Estado", "Planificado")],
    tablas=[("Actividades programadas", [
        ["Fecha y hora", "Actividad", "Responsable", "Participantes"],
        ["17 ago, 09:00", "Bienvenida y presentación del equipo", corto("EMP-003"), "Los tres pasantes"],
        ["17 ago, 10:00", "Entrega de equipos y activación de cuentas", f"{corto('EMP-013')} y {corto('EMP-012')}", "Los tres pasantes"],
        ["17 ago, 11:30", "Recorrido por los procedimientos de TH y TI", corto("EMP-002"), "Los tres pasantes"],
        ["18 ago, 09:00", "Inducción específica de soporte", corto("EMP-009"), CAND[1]["nombre"]],
        ["18 ago, 09:00", "Inducción específica de gestión documental", corto("EMP-003"), CAND[2]["nombre"]],
        ["18 ago, 09:00", "Inducción específica de automatización", corto("EMP-011"), CAND[3]["nombre"]]], "despues")],
    hechos=f"Plan elaborado el {F(14, 8)} tras comunicar los resultados. Ingreso: {INGRESO}. Todo es futuro respecto a la fecha del plan. Equipos previstos: EQ-017, EQ-018 y EQ-019.",
    refs=["COR-01", "PER-01", "PER-02", "PER-03"], personas=["EMP-002", "EMP-003"])
add("PLA-02", "T10", "Plan de capacitación en protección de información",
    "Plan de capacitación sobre protección de información.", F(8, 9), autor="EMP-002",
    cab=[("Actividad", "Capacitación sobre protección de información y uso de herramientas de IA"),
         ("Fecha prevista", f"{F(24, 9)}, 10:00 a 12:00"), ("Modalidad", "Presencial"), ("Estado", "Planificada")],
    tablas=[("Actividades de preparación", [
        ["Fecha", "Actividad", "Responsable"],
        ["Hasta el 15 sep", "Preparar el material técnico (ORI-02)", corto("EMP-011")],
        ["14 sep", "Enviar la convocatoria (COR-02)", f"{corto('EMP-002')} con apoyo de {corto('EMP-007')}"],
        ["24 sep", "Dictar la capacitación", corto("EMP-011")]], "despues")],
    hechos=f"Plan del {F(8, 9)}. La capacitación está prevista para el {F(24, 9)} (futuro). Participan los tres pasantes y el personal que convoque TH. Coordina {corto('EMP-002')}; el material lo prepara {corto('EMP-011')}. No existe todavía evaluación de aprendizaje ni informe de ejecución.",
    refs=["MAN-01"], personas=["EMP-002", "EMP-007", "EMP-011"])
add("PLA-03", "T10", "Plan de mantenimiento del equipo EQ-028", "Plan de mantenimiento y continuidad para EQ-028, con préstamo previsto.",
    F(21, 9), autor="EMP-010",
    cab=[("Equipo", "EQ-028 (usuario: Fernando Acosta Véliz, Finanzas)"), ("Equipo de reemplazo", "EQ-041 (préstamo temporal)"),
         ("Estado", "Planificado")],
    tablas=[("Cronograma previsto", [
        ["Fecha", "Actividad", "Responsable"],
        ["21 sep", "Diagnóstico inicial del EQ-028", corto("EMP-010")],
        ["22 sep", "Préstamo del EQ-041 al usuario y retiro del EQ-028", corto("EMP-013")],
        ["22 al 25 sep", "Mantenimiento del EQ-028", corto("EMP-010")],
        ["25 sep", "Pruebas, devolución del EQ-041 y entrega del EQ-028", f"{corto('EMP-010')} y {corto('EMP-013')}"]], "despues")],
    hechos=f"Plan del {F(21, 9)}, el día del reporte. Todo lo del cronograma es previsto, no realizado. Objetivo: que Fernando no pierda continuidad de trabajo mientras se repara su equipo.",
    refs=["TIC-01", "MAN-02"], personas=["EMP-010", "EMP-013", "EMP-018"])

# material de orientacion (T11)
add("ORI-01", "T11", "Orientación de incorporación", "Orientación de incorporación: responsables, recursos y canales internos simulados.",
    F(14, 8), autor="EMP-003",
    hechos="Dirigido a los tres pasantes que ingresan el 17 de agosto de 2026. Incluye a quién acudir según el tema (TH: Camila Vera y Valeria Paredes; TI: Sofía Delgado y Esteban Andrade), los recursos que recibirán (equipo EQ-017, EQ-018 o EQ-019, cuenta de correo y accesos) y canales simulados (correo interno, mesa de ayuda de TI). Horario 09:00 a 13:00.",
    refs=["PLA-01", "MAN-03"], personas=["EMP-002", "EMP-003", "EMP-009", "EMP-010"])
add("ORI-02", "T11", "Material de capacitación: protección de información", "Material de capacitación sobre protección de información y uso de herramientas de IA.",
    F(15, 9), autor="EMP-011",
    hechos="Material para la capacitación planificada el 24 de septiembre de 2026. Temas: qué es información sensible, buenas prácticas de contraseñas y correo, qué no pegar en una herramienta de IA (datos personales, datos de nómina, credenciales), ejemplos cotidianos y recomendaciones. Sin políticas oficiales inventadas.",
    refs=["PLA-02"], personas=["EMP-011"])
add("ORI-03", "T11", "Guía de reporte de incidentes y uso de equipos", "Guía de reporte de incidentes y uso de equipos.",
    F(17, 8), autor="EMP-010",
    hechos="Guía para usuarios. Cómo reportar una falla a la mesa de ayuda de TI (qué datos dar: equipo, qué pasó, urgencia), qué esperar, cómo cuidar el equipo asignado y cómo devolverlo o pedir uno prestado. Sin plazos oficiales inventados.",
    refs=["MAN-02"], personas=["EMP-010", "EMP-012"])

# registros (T12): todo sale del codigo, sin modelo
add("REG-01", "T12", "Registro de personal", "Registro de personal: incorporaciones, supervisores, estado de requisitos y cambio de cargo de Jorge.",
    F(4, 9), autor="EMP-003", ia=False,
    cab=[("Corte", f"Actualizado al {F(4, 9)}")],
    tablas=[("Personal", [
        ["Persona", "Cargo", "Supervisor", "Ingreso / vigencia", "Estado"],
        [f"{CAND[1]['nombre']} (EMP-019)", "Pasante de soporte de TI", corto("EMP-009"), F(17, 8), "Completado"],
        [f"{CAND[2]['nombre']} (EMP-020)", "Pasante de gestión documental de TH", corto("EMP-003"), F(17, 8), "Completado"],
        [f"{CAND[3]['nombre']} (EMP-021)", "Pasante de automatización de TI", corto("EMP-011"), F(17, 8), "Completado"],
        [f"{corto('EMP-016')} (EMP-016)", "Asistente de control logístico (antes: Asistente)", corto("EMP-015"), f"Vigente desde {F(4, 9)}", "Completado"]], "antes"),
        ("Estado de requisitos", [
            ["Persona", "Requisito", "Fecha", "Estado"],
            [corto("EMP-019"), "Identificación", F(13, 8), "Completado"],
            [corto("EMP-019"), "Constancia de matrícula", F(13, 8), "Completado"],
            [corto("EMP-019"), "Referencia académica", F(13, 8), "Completado"],
            [corto("EMP-019"), "Antecedentes penales (ver INF-01)", "-", "No aplicable"],
            [corto("EMP-020"), "Revisión documental", "-", "Pendiente (fuera del alcance de esta versión)"],
            [corto("EMP-021"), "Revisión documental", "-", "Pendiente (fuera del alcance de esta versión)"]], "antes"),
        ("Historial", [
            ["Fecha", "Evento", "Responsable"],
            [F(13, 8), "Revisión de requisitos de Mariana López", f"{corto('EMP-006')}, bajo supervisión de {corto('EMP-003')}"],
            [F(14, 8), "Comunicación de resultados de selección (COR-01)", corto("EMP-002")],
            [F(17, 8), "Incorporación de los tres pasantes", corto("EMP-003")],
            [F(4, 9), "Cambio de cargo de Jorge Medina; permisos revisados por TI", f"{corto('EMP-015')} (solicita y valida)"]], "antes")],
    hechos="Registro de personal al 4 de septiembre de 2026. Incorporaciones del 17 de agosto, cambio de cargo de Jorge con vigencia 4 de septiembre.",
    refs=["COR-01", "CER-01", "CER-02", "CER-03", "INF-01"])
add("REG-02", "T12", "Registro de vacaciones de Carolina Rivas", "Registro de vacaciones de Carolina, con solicitud, aprobación y periodo vigente.",
    F(8, 9), autor="EMP-004", ia=False,
    cab=[("Colaboradora", q("EMP-017")), ("Corte", f"Al {F(8, 9)}")],
    tablas=[("Seguimiento", [
        ["Elemento", "Fecha", "Responsable", "Estado"],
        ["Solicitud presentada (SOL-03)", F(7, 9), corto("EMP-017"), "Completado"],
        ["Revisión de novedades", F(8, 9), corto("EMP-004"), "Completado"],
        ["Aprobación", F(8, 9), corto("EMP-002"), "Completado"],
        ["Periodo vigente de vacaciones", "12 al 16 de octubre de 2026", corto("EMP-017"), "Pendiente (programado)"],
        ["Reincorporación", F(19, 10), corto("EMP-017"), "Pendiente"]], "antes")],
    hechos="Vacaciones aprobadas el 8 de septiembre de 2026 para el 12 al 16 de octubre.", refs=["SOL-03"])
add("REG-03", "T12", "Registro de activos", "Registro de activos: asignaciones, mantenimiento, préstamo y devolución de Carolina.",
    F(6, 11), autor="EMP-013", ia=False,
    cab=[("Corte", f"Al {F(6, 11)}")],
    tablas=[("Movimientos de equipos", [
        ["Equipo", "Usuario", "Movimiento", "Fecha", "Responsable", "Estado"],
        ["EQ-017", CAND[1]["nombre"], "Asignación (ACT-01)", F(17, 8), corto("EMP-013"), "Completado"],
        ["EQ-018", CAND[2]["nombre"], "Asignación (ACT-01)", F(17, 8), corto("EMP-013"), "Completado"],
        ["EQ-019", CAND[3]["nombre"], "Asignación (ACT-01)", F(17, 8), corto("EMP-013"), "Completado"],
        ["EQ-041", corto("EMP-018"), "Préstamo temporal (ACT-02)", F(22, 9), corto("EMP-013"), "Completado"],
        ["EQ-028", corto("EMP-018"), "Ingreso a mantenimiento", F(22, 9), corto("EMP-010"), "Completado"],
        ["EQ-028", corto("EMP-018"), "Mantenimiento finalizado y entregado (ACT-03)", F(25, 9), corto("EMP-010"), "Completado"],
        ["EQ-041", corto("EMP-018"), "Devolución (ACT-03)", F(25, 9), corto("EMP-013"), "Completado"],
        ["EQ-033", corto("EMP-017"), "Devolución por desvinculación", F(6, 11), corto("EMP-013"), "Completado"]], "antes")],
    cierre="## Observaciones\nLa devolución del EQ-033 se registra aquí y en el informe INF-03; no se elaboró acta adicional.",
    hechos="Registro de activos con corte al 6 de noviembre de 2026. EQ-033 devuelto por Carolina el 6 de noviembre.",
    refs=["ACT-01", "ACT-02", "ACT-03"])


# actas (T13)
def fila_acta(n, apartado, eq):
    c = CAND[n]
    return [apartado, f"{c['nombre']} ({EMP[c['emp']][1]})", eq, "Entregado", "Conforme (simulada)"]


add("ACT-01", "T13", "Acta de entrega de equipos a pasantes", "Acta conjunta de entrega de EQ-017, EQ-018 y EQ-019, con apartados individuales.",
    F(17, 8), fmt="pdf",
    cab=[("Entrega", q("EMP-013")), ("Autoriza", q("EMP-008")), ("Hora", "10:00"), ("Estado", "Entregado")],
    tablas=[("Apartados de entrega", [["Apartado", "Receptor", "Equipo", "Estado", "Conformidad"],
                                      fila_acta(1, "A", "EQ-017"), fila_acta(2, "B", "EQ-018"), fila_acta(3, "C", "EQ-019")], "antes")],
    cierre="## Novedades\nSin novedades en la entrega.\n\n## Conformidad (simulada)\nLos receptores manifiestan su conformidad. Acta sin firmas auténticas.",
    hechos="Entrega conjunta el 17 de agosto de 2026 a las 10:00, según el plan de inducción. Equipos EQ-017 (Mariana), EQ-018 (Luis), EQ-019 (Natalia).",
    refs=["SOL-02"], personas=["EMP-013", "EMP-008"])
add("ACT-02", "T13", "Acta de préstamo del equipo EQ-041", "Acta de préstamo temporal de EQ-041 a Fernando.", F(22, 9), fmt="pdf",
    cab=[("Entrega", q("EMP-013")), ("Recibe", q("EMP-018")), ("Autoriza", q("EMP-008")), ("Estado", "Préstamo vigente")],
    tablas=[("Recurso prestado", [["Equipo", "Motivo", "Devolución prevista"],
                                  ["EQ-041", "Mantenimiento del EQ-028 (TIC-01)", F(25, 9)]], "antes")],
    cierre="## Novedades\nSin novedades en la entrega.\n\n## Conformidad (simulada)\nFernando Acosta manifiesta su conformidad con el préstamo. Acta sin firmas auténticas.",
    hechos="Préstamo del EQ-041 el 22 de septiembre de 2026 mientras el EQ-028 está en mantenimiento. La devolución está prevista para el 25 de septiembre (aún no ocurre).",
    refs=["PLA-03"], personas=["EMP-013", "EMP-018"])
add("ACT-03", "T13", "Acta de devolución de EQ-041 y recepción de EQ-028", "Acta de devolución de EQ-041 y recepción de EQ-028 por Fernando.", F(25, 9), fmt="pdf",
    cab=[("Recibe (TI)", q("EMP-013")), ("Entrega (TI)", q("EMP-010")), ("Usuario", q("EMP-018")), ("Estado", "Cerrada")],
    tablas=[("Movimientos", [["Equipo", "Operación", "Estado"],
                             ["EQ-041", "Devuelto por el usuario", "Devuelto"],
                             ["EQ-028", "Recibido por el usuario tras mantenimiento", "Entregado"]], "antes")],
    cierre="## Novedades\nEl EQ-028 se entrega con las pruebas de funcionamiento superadas (ver INF-02).\n\n## Conformidad (simulada)\nFernando Acosta manifiesta su conformidad. Acta sin firmas auténticas.",
    hechos="Devolución del EQ-041 y recepción del EQ-028 el 25 de septiembre de 2026, una vez finalizado el mantenimiento. Acta que cierra el ACT-02.",
    refs=["ACT-02", "INF-02"], personas=["EMP-010", "EMP-013", "EMP-018"])

# informes (T14)
add("INF-01", "T14", "Informe jurídico sobre antecedentes penales", "Informe jurídico ficticio sobre la pertinencia de solicitar antecedentes penales.",
    F(6, 8), fmt="pdf", autor="EMP-014",
    cab=[("Consulta de", q("EMP-002")), ("Asunto", "Pertinencia de solicitar antecedentes penales a postulantes a pasantía")],
    cierre="## Emisión\nInforme ficticio emitido por Ricardo Salazar Peña, Asesor legal. Sin firma auténtica.",
    hechos="Consulta de TH el 6 de agosto de 2026, durante la selección de tres pasantes de media jornada (soporte, gestión documental, automatización) que acceden a equipos y sistemas de AKROS bajo supervisión. Conclusión: no se considera pertinente solicitar antecedentes penales para estas pasantías, porque los perfiles no lo exigen y bastan los requisitos de formación y las referencias académicas. El informe es un ejercicio ficticio, no cita normas y no sustituye una asesoría real.",
    refs=["PER-01", "PER-02", "PER-03", "MAN-01"], personas=["EMP-014", "EMP-002"])
add("INF-02", "T14", "Informe de mantenimiento del equipo EQ-028", "Informe de mantenimiento de EQ-028 y pruebas de funcionamiento.",
    F(25, 9), fmt="pdf", autor="EMP-010",
    cab=[("Equipo", "EQ-028"), ("Usuario", q("EMP-018")), ("Ticket asociado", "TIC-01")],
    hechos="Fernando reportó el 21 de septiembre de 2026 que el EQ-028 se apagaba solo (falla de encendido intermitente). Sofía Delgado diagnosticó el 21; el 22 el equipo ingresó a mantenimiento y Fernando recibió el EQ-041 en préstamo. Mantenimiento: revisión de la fuente de poder y la ventilación, limpieza interna y actualización del sistema. Pruebas del 25 de septiembre: arranque repetido sin apagados, uso con carga normal durante una hora, conexión a red y a las aplicaciones habituales: todas superadas. El 25 de septiembre se devolvió el EQ-041 y se entregó el EQ-028.",
    refs=["TIC-01", "PLA-03"], personas=["EMP-010", "EMP-013", "EMP-018"])
add("INF-03", "T14", "Informe de cierre de desvinculación de Carolina Rivas", "Informe de cierre de desvinculación de Carolina: devolución, accesos y pendientes.",
    F(6, 11), fmt="pdf", autor="EMP-003",
    cab=[("Colaboradora", q("EMP-017")), ("Notificación", F(2, 11)), ("Efecto de la salida", F(6, 11))],
    hechos="La salida se notificó el 2 de noviembre de 2026 (COR-03) y tuvo efecto el 6 de noviembre. Carolina devolvió el EQ-033 el 6 de noviembre, recibido por Diego Romero (registrado en REG-03; no se hizo acta). La cuenta se desactivó a las 17:00 del 6 de noviembre y Sofía Delgado verificó el bloqueo. Pendiente: cierre final de información laboral a cargo de Nómina (Lucía Zambrano), fuera del alcance de este corpus. El ticket TIC-03 (29 de septiembre) fue un problema de acceso anterior, sin relación con esta desactivación.",
    refs=["COR-03", "REG-03"], personas=["EMP-003", "EMP-010", "EMP-013", "EMP-005"])

# tickets (T15)
add("TIC-01", "T15", "Ticket TIC-01: falla del equipo EQ-028", "Ticket de Fernando: reporte inicial, diagnóstico, actuaciones y resolución.",
    F(21, 9), fmt="txt", cab_auto=False,
    cab=[("ID", "TIC-01"), ("Solicitante", q("EMP-018")), ("Fecha de reporte", F(21, 9)), ("Recurso", "EQ-028"),
         ("Prioridad", "Alta"), ("Responsable", q("EMP-010")), ("Registrado por", q("EMP-012")), ("Estado", f"Resuelto el {F(25, 9)}")],
    hechos="21 sep: Fernando reporta que el EQ-028 se apaga solo; Mateo registra el ticket; Sofía diagnostica falla de encendido intermitente y decide mantenimiento. 22 sep: se presta el EQ-041 (ACT-02) y el EQ-028 pasa a mantenimiento. 25 sep: termina el mantenimiento, pruebas superadas, se devuelve el EQ-041 y se entrega el EQ-028 (ACT-03, INF-02). Ticket cerrado.",
    refs=["MAN-02"], personas=["EMP-010", "EMP-012", "EMP-018"])
add("TIC-02", "T15", "Ticket TIC-02: problema de conectividad", "Ticket de Jorge: problema de conectividad, acciones y resultado.",
    F(28, 9), fmt="txt", cab_auto=False,
    cab=[("ID", "TIC-02"), ("Solicitante", q("EMP-016")), ("Fecha de reporte", F(28, 9)), ("Recurso", "Equipo de trabajo asignado y conexión de red"),
         ("Prioridad", "Media"), ("Responsable", q("EMP-010")), ("Registrado por", q("EMP-012")), ("Estado", f"Resuelto el {F(28, 9)}")],
    hechos="28 sep: Jorge reporta que su equipo no se conecta a la red de la oficina; Mateo registra el ticket y hace comprobaciones básicas (cable, adaptador, reinicio) sin éxito; escala a Sofía. Sofía detecta una configuración de red incorrecta, la corrige y confirma con Jorge que ya navega y accede a sus aplicaciones. Ticket cerrado el mismo día.",
    refs=["MAN-02"], personas=["EMP-010", "EMP-012", "EMP-016"])
add("TIC-03", "T15", "Ticket TIC-03: problema de acceso a la cuenta", "Ticket de Carolina: problema de acceso, acciones y resultado anterior a su salida.",
    F(29, 9), fmt="txt", cab_auto=False,
    cab=[("ID", "TIC-03"), ("Solicitante", q("EMP-017")), ("Fecha de reporte", F(29, 9)), ("Recurso", "Cuenta de usuario corporativa"),
         ("Prioridad", "Media"), ("Responsable", q("EMP-010")), ("Registrado por", q("EMP-012")), ("Estado", f"Resuelto el {F(29, 9)}")],
    hechos="29 sep: Carolina no puede ingresar a su cuenta (bloqueada tras varios intentos fallidos); Mateo registra el ticket; Sofía verifica el bloqueo, restablece el acceso y pide a Carolina cambiar su clave al ingresar. Carolina confirma el acceso. Ticket cerrado el mismo día. Es un incidente ordinario, anterior y ajeno a su futura salida.",
    refs=["MAN-02"], personas=["EMP-010", "EMP-012", "EMP-017"])

# correos (T16)
H = timezone(timedelta(hours=-5))
add("COR-01", "T16", "Resultados de selección de pasantes", "Correo interno de TH a los responsables con los tres resultados de selección y fecha de ingreso.",
    F(14, 8), fmt="eml",
    mail=dict(de="EMP-002", para=["EMP-009", "EMP-003", "EMP-011"], cc=["EMP-001", "EMP-008"],
              fecha=datetime(2026, 8, 14, 10, 30, tzinfo=H),
              asunto="Resultados del proceso de selección de pasantes", adj=["MAT-01", "MAT-02", "MAT-03"]),
    hechos=f"Resultados: {CAND[1]['nombre']} para soporte (VAC-01, supervisa {corto('EMP-009')}); {CAND[2]['nombre']} para gestión documental (VAC-02, supervisa {corto('EMP-003')}); {CAND[3]['nombre']} para automatización (VAC-03, supervisa {corto('EMP-011')}). Ingreso el {INGRESO}. Se pide a los supervisores preparar la recepción. No des puntajes.",
    refs=["MAT-01", "MAT-02", "MAT-03"], personas=["EMP-002"])
add("COR-02", "T16", "Convocatoria a capacitación", "Convocatoria a capacitación, sin afirmar que ya se ejecutó.", F(14, 9), fmt="eml",
    mail=dict(de="EMP-002", para=["EMP-019", "EMP-020", "EMP-021"], cc=["EMP-009", "EMP-003", "EMP-011", "EMP-007"],
              fecha=datetime(2026, 9, 14, 9, 0, tzinfo=H),
              asunto="Convocatoria: capacitación sobre protección de información (24 de septiembre)", adj=[]),
    hechos=f"Se convoca a la capacitación sobre protección de información y uso de herramientas de IA el {F(24, 9)}, de 10:00 a 12:00, presencial. La dictará {corto('EMP-011')}. Se pide confirmar asistencia a {corto('EMP-007')} respondiendo este correo. La capacitación aún no se realiza.",
    refs=["PLA-02"], personas=["EMP-002", "EMP-007", "EMP-011"])
add("COR-03", "T16", "Notificación de desvinculación", "Notificación de desvinculación de Carolina y autorización del momento de desactivación.", F(2, 11), fmt="eml",
    mail=dict(de="EMP-002", para=["EMP-008", "EMP-010"], cc=["EMP-003", "EMP-001", "EMP-013"],
              fecha=datetime(2026, 11, 2, 9, 0, tzinfo=H),
              asunto="Desvinculación de Carolina Rivas: devolución de equipo y desactivación de cuenta", adj=[]),
    hechos=f"Se notifica la salida de Carolina Rivas Ortega (Ejecutiva Comercial) con efecto el {F(6, 11)}. Devolverá el equipo EQ-033 ese día. TH autoriza desactivar su cuenta a las 17:00 del {F(6, 11)}, no antes. Diego Romero recibirá el equipo. Pide a TI confirmar por correo cuando la cuenta esté desactivada. No des motivos de la salida.",
    refs=["MAN-03"], personas=["EMP-002", "EMP-010", "EMP-013"])


# ---------- ampliacion: 16 documentos mas (el 4.º de cada tipo) ----------
# Entra Tomas Aguirre como cuarto candidato (EMP-022) y VAC-04 como cuarta plaza.
# Todo se agrega DESPUES de armar los 48 documentos de arriba: los diccionarios
# crecen, pero los documentos viejos ya quedaron con sus datos fijos.
EMP["EMP-022"] = ("Tomás Aguirre Mendoza", "Pasante de infraestructura de TI")

CAND[4] = dict(emp="EMP-022", clave="Tomás", cod="tomas.aguirre", tel="0990000004",
               estudios="Sexto semestre de la carrera de Redes",
               inst="Instituto Universitario Ficticio de la Sierra",
               acad="redes, inventario y configuración de infraestructura: prácticas de configuración de equipos de red en el laboratorio, levantamiento del inventario de equipos del laboratorio y documentación de topologías en proyectos de curso",
               conoc="Redes y direccionamiento, configuración de equipos de infraestructura, inventario de activos, Windows")
CAND[4]["nombre"] = EMP["EMP-022"][0]
CAND[4]["mail"] = f"{CAND[4]['cod']}@correo-ficticio.example"
c4 = CAND[4]

VAC["infraestructura"] = dict(
    id="VAC-04", cargo="Pasante de infraestructura", area="TI", sup="EMP-009",
    funciones="apoyar el inventario de equipos y activos de TI; colaborar en la configuración básica de equipos y de la red de la oficina; registrar los cambios en hojas de seguimiento; escalar lo que no pueda resolver",
    conoc="redes (direccionamiento, cableado y conectividad); Windows; inventario y documentación de configuraciones")
v4 = VAC["infraestructura"]

# puntajes con el cuarto ambito; los de los tres primeros en los otros ambitos no cambian
AMBITOS4 = AMBITOS + [("infraestructura", "Infraestructura", "EMP-009",
                       "redes, inventario y configuración de infraestructura")]
PUNT4 = {n: dict(p) for n, p in PUNT.items()}
for n, p in {1: 70, 2: 62, 3: 76}.items():
    PUNT4[n]["infraestructura"] = p
PUNT4[4] = {"soporte": 78, "gestion": 66, "automatizacion": 70, "infraestructura": 92}

# convocados a la capacitacion: EMP-001 a EMP-013 y EMP-015 a EMP-022 (Ricardo no va)
CONVOCADOS_CAP = [f"EMP-{n:03d}" for n in range(1, 23) if n != 14]
AUSENTES_CAP = ["EMP-005", "EMP-016"]
ASISTENTES_CAP = [i for i in CONVOCADOS_CAP if i not in AUSENTES_CAP]
NOMBRES_AUSENTES = " y ".join(corto(i) for i in AUSENTES_CAP)

# --- MAN-04 (T01) ---
man4 = dict(titulo="Manual de control de accesos y manejo de información", elabora="EMP-009", aprueba="EMP-008",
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
MANUALES["MAN-04"] = man4
add("MAN-04", "T01", man4["titulo"], f"{man4['titulo']}.", F(31, 7), fmt="pdf", ia=True,
    hechos=f"Alcance del manual: {man4['alcance']}. Es un documento general; no menciones personas ni casos concretos.",
    personas=man4["personas"], manual=man4)

# --- SOL-04 (T02) ---
add("SOL-04", "T02", "Solicitud de cambio de cargo de Jorge Medina",
    "Solicitud de cambio de cargo de Jorge, con nuevas funciones, fecha efectiva y aprobación.", F(1, 9),
    cab=[("Solicitante", q("EMP-015")), ("Destinatario", q("EMP-002")), ("Colaborador", q("EMP-016")),
         ("Cargo actual", "Asistente de Logística"), ("Cargo solicitado", "Asistente de control logístico"),
         ("Fecha efectiva", F(4, 9)), ("Aprobación", f"Aprobada el {F(2, 9)} por {corto('EMP-002')}"),
         ("Estado", "Aprobada")],
    hechos=f"Presentada el {F(1, 9)} por {corto('EMP-015')}, que solicita y valida el cambio; aprobada el {F(2, 9)}; vigente desde el {F(4, 9)}. Nuevo cargo: asistente de control logístico. Nuevas funciones: apoyar el control de despachos y recepciones; mantener actualizado el registro de inventario logístico; confirmar novedades con la coordinadora. El cambio no incluye modificación salarial: no menciones remuneración. Después de la vigencia, TI revisa los permisos que correspondan (es posterior a la solicitud). Procedimiento: MAN-01.",
    refs=["MAN-01"], personas=["EMP-015", "EMP-016", "EMP-002"])

# --- PER-04 y ANU-04 (T03, T04) ---
carg4 = v4["cargo"].lower()
add("PER-04", "T03", f"Perfil del {carg4}", f"Perfil del {carg4} ({v4['id']}).", F(4, 8), autor="EMP-002",
    cab=[("Vacante", v4["id"]), ("Área", v4["area"]), ("Supervisor", q(v4["sup"])), ("Estado", "Vigente")],
    hechos=f"{v4['cargo']}, área {v4['area']}, supervisa {corto(v4['sup'])}. Pasantía de media jornada, de 09:00 a 13:00. Formación: estudiante de Sistemas, Redes o afín, desde quinto semestre. Funciones: {v4['funciones']}. Conocimientos: {v4['conoc']}. No se exige experiencia laboral; cuenta la experiencia académica.",
    refs=["SOL-01"], personas=[v4["sup"]])
add("ANU-04", "T04", f"Anuncio de vacante: {carg4}", f"Anuncio de la vacante de {carg4}.", F(5, 8),
    cab=[("Vacante", v4["id"]), ("Publicación", F(5, 8)), ("Cierre de postulaciones", F(7, 8)),
         ("Postulación", "talento.humano@akros.example (simulado)")],
    hechos=f"Se publica {v4['cargo']} en {v4['area']}. Funciones: {v4['funciones']}. Requisitos: estudiante de Sistemas, Redes o afín desde quinto semestre; {v4['conoc']}. Horario 09:00 a 13:00. Para postular se envían el currículum y el formulario de postulación al correo simulado de TH hasta el {F(7, 8)}. No cambies nada respecto del perfil PER-04.",
    refs=["PER-04"])

# --- CV-04 y FOR-04 (T05, T06) ---
add("CV-04", "T05", f"Currículum de {c4['nombre']}", f"Currículum de {c4['nombre']}.", F(7, 8), fmt="pdf",
    foto=True, cab_auto=False,
    cab=[("Nombre", c4["nombre"]), ("Teléfono", c4["tel"]), ("Correo", c4["mail"]), ("Actualizado", F(7, 8))],
    hechos=f"{c4['nombre']}. Estudios en curso: {c4['estudios']}, {c4['inst']}. Experiencia académica: {c4['acad']}. Experiencia laboral: no registra experiencia laboral formal. Conocimientos: {c4['conoc']}. Disponibilidad: 09:00 a 13:00.")
filas = [["Campo", "Registro", "Estado"],
         ["Nombre completo", c4["nombre"], "Registrado"],
         ["Correo de contacto", c4["mail"], "Registrado"],
         ["Teléfono", c4["tel"], "Registrado"],
         ["Formación en curso", f"{c4['estudios']}, {c4['inst']}", "Registrado"]]
filas += [[f"{v['id']} - {v['cargo']}", "Interés: sí", "Registrado"] for v in VAC.values()]
filas += [["Disponibilidad", "09:00 a 13:00", "Registrado"],
          ["Experiencia laboral formal", "-", "No aplica"],
          ["Currículum adjunto", "CV-04", "Registrado"],
          ["Cédula de identidad", "Sin entregar a la fecha", "Pendiente"],
          ["Referencia académica", "Sin entregar a la fecha", "Pendiente"]]
add("FOR-04", "T06", f"Formulario de postulación de {c4['nombre']}",
    f"Postulación de {c4['nombre']}, con vacantes de interés y disponibilidad.", F(7, 8),
    cab=[("Postulante", c4["nombre"]), ("Fecha de postulación", F(7, 8))],
    tablas=[("Datos de la postulación", filas, "antes")],
    hechos=f"{c4['nombre']} declara interés en las cuatro vacantes (VAC-01, VAC-02, VAC-03 y VAC-04). Estudia {c4['estudios'].lower()} en {c4['inst']}. Disponible de 09:00 a 13:00.",
    refs=["CV-04", "ANU-01", "ANU-02", "ANU-03", "ANU-04"])

# --- EVA-04 y MAT-04 (T07, T08) ---
etiqueta4 = {a[0]: a[1] for a in AMBITOS4}
p4 = PUNT4[4]
mejor4 = max(p4, key=p4.get)
peor4 = min(p4, key=p4.get)
filas = [["Ámbito", "Criterios valorados", "Evaluador", "Puntaje"]] + [
    [a[1], a[3], corto(a[2]), f"{p4[a[0]]}/100"] for a in AMBITOS4]
add("EVA-04", "T07", f"Evaluación integrada de {c4['nombre']}",
    f"Evaluación integrada de {c4['nombre']}: entrevista y resultados por ámbito.", F(11, 8),
    cab=[("Evaluado", c4["nombre"]), ("Fecha y hora", f"{F(11, 8)}, 10:30"),
         ("Evaluadores", "; ".join(f"{corto(a[2])} ({a[1].lower()})" for a in AMBITOS4)),
         ("Vacantes consideradas", "VAC-01, VAC-02, VAC-03 y VAC-04")],
    tablas=[("Resultados por ámbito", filas, "antes")],
    hechos=f"Entrevista y cuatro ejercicios (soporte, gestión documental, automatización, infraestructura) el {F(11, 8)}. Puntajes: " +
           ", ".join(f"{etiqueta4[k]} {v}/100" for k, v in p4.items()) +
           f". Mejor resultado: {etiqueta4[mejor4].lower()}; resultado más bajo: {etiqueta4[peor4].lower()}. Perfil: {c4['estudios']}, {c4['inst']}, sin experiencia laboral formal; experiencia académica: {c4['acad']}.",
    refs=["CV-04", "FOR-04", "PER-01", "PER-02", "PER-03", "PER-04"],
    personas=["EMP-003", "EMP-009", "EMP-011"])

orden4 = sorted(PUNT4, key=lambda x: -PUNT4[x]["infraestructura"])
filas = [["Candidato", "Puntaje en infraestructura", "Posición"]] + [
    [CAND[x]["nombre"], f"{PUNT4[x]['infraestructura']}/100", f"{pos}.º"] for pos, x in enumerate(orden4, 1)]
add("MAT-04", "T08", f"Matriz comparativa: {carg4}",
    f"Comparación de los cuatro candidatos para {carg4}; selección de {c4['clave']}.", F(13, 8),
    cab=[("Vacante", f"{v4['id']} - {v4['cargo']}"), ("Supervisor", q(v4["sup"])),
         ("Fuente de los puntajes", "EVA-01, EVA-02, EVA-03 y EVA-04")],
    tablas=[("Comparación", filas, "antes")],
    cierre=f"## Decisión\nSe selecciona a {c4['nombre']} para la vacante {v4['id']} ({v4['cargo']}, supervisa {corto(v4['sup'])}). Ingreso previsto: {INGRESO}.",
    hechos="Puntajes en infraestructura: " + "; ".join(f"{CAND[x]['nombre']} {PUNT4[x]['infraestructura']}/100" for x in orden4) +
           f". Selección: {c4['nombre']}. Fundamenta la decisión en el puntaje, la entrevista y la correspondencia con las funciones del perfil PER-04, no solo en la cifra.",
    refs=["PER-04", "EVA-01", "EVA-02", "EVA-03", "EVA-04"])

# --- CER-04 (T09) ---
add("CER-04", "T09", "Constancia de matrícula de Tomás Aguirre",
    "Constancia de matrícula de Tomás con carrera, institución y semestre.", F(28, 7), fmt="pdf_escaneado",
    ia=False,
    cab=[("Institución", c4["inst"]), ("Estudiante", c4["nombre"]), ("Carrera", "Redes"),
         ("Semestre", "Sexto"), ("Fecha de emisión", F(28, 7))],
    cierre=f"## Constancia\nLa Secretaría del {c4['inst']} deja constancia de que {c4['nombre']} se encuentra matriculado en el sexto semestre de la carrera de Redes.\n\n## Aviso\nConstancia simulada, sin validez para trámites.",
    hechos="Constancia de matrícula: sexto semestre de Redes, Instituto Universitario Ficticio de la Sierra, emitida el 28 de julio de 2026.",
    refs=["CV-04"])

# --- PLA-04 (T10) ---
add("PLA-04", "T10", "Plan de desvinculación de Carolina Rivas",
    "Plan de desvinculación de Carolina: recursos, responsables, comprobaciones y horarios.", F(3, 11),
    autor="EMP-003",
    cab=[("Colaboradora", q("EMP-017")), ("Notificación", F(2, 11)), ("Efecto de la salida", F(6, 11)),
         ("Equipo a devolver", "EQ-033"), ("Estado", "Planificado")],
    tablas=[("Actividades y comprobaciones previstas", [
        ["Fecha y hora", "Actividad", "Responsable"],
        ["6 nov, durante la jornada", "Devolución del EQ-033 y revisión de su estado", f"{corto('EMP-013')} (recibe)"],
        ["6 nov, durante la jornada", "Registro de la devolución en el acta individual (ACT-04) y en el registro de activos (REG-03)", corto("EMP-013")],
        ["6 nov, 17:00", "Desactivación de la cuenta, autorizada por TH y no antes de esa hora", corto("EMP-010")],
        ["6 nov, después de las 17:00", "Verificación del bloqueo y confirmación por correo a TH", corto("EMP-010")],
        ["Después del 6 nov", "Informe de cierre (INF-03)", corto("EMP-003")],
        ["Pendiente (fuera del alcance)", "Cierre final de información laboral", corto("EMP-005")]], "despues")],
    hechos=f"Plan elaborado el {F(3, 11)}, después de la notificación del {F(2, 11)} (COR-03). La salida tiene efecto el {F(6, 11)}; Carolina devuelve el EQ-033 ese día y su cuenta permanece activa hasta las 17:00, momento autorizado por TH para desactivarla. Todo lo del cronograma es previsto, no realizado. Procedimiento: MAN-03.",
    refs=["COR-03", "MAN-03"], personas=["EMP-002", "EMP-003", "EMP-010", "EMP-013", "EMP-017"])

# --- ORI-04 (T11) ---
add("ORI-04", "T11", "Orientación sobre cuentas, permisos y manejo de archivos",
    "Orientación sobre uso de cuentas, permisos y manejo de archivos, con ejemplos para los nuevos pasantes.",
    F(14, 8), autor="EMP-009",
    hechos="Dirigida a los cuatro pasantes que ingresan el 17 de agosto de 2026. Temas: para qué sirve la cuenta personal y por qué no se comparte ni se anota la clave; los permisos son los aprobados para su cargo y cualquier acceso adicional se pide a su supervisor (Esteban Andrade para soporte e infraestructura, Camila Vera para gestión documental, Paula Benítez para automatización), nunca por cuenta propia; dónde guardar los archivos de trabajo y cómo nombrarlos; qué hacer si se pierde un acceso o se recibe un archivo que no corresponde. Incluye ejemplos cotidianos para cada puesto. Sin políticas oficiales inventadas ni contraseñas reales.",
    refs=["MAN-04", "SOL-02"], personas=["EMP-003", "EMP-009", "EMP-011"])

# --- REG-04 (T12): asistencia a capacitacion, todo desde el codigo ---
filas_asis = [["ID", "Persona", "Cargo", "Asistencia"]] + [
    [i, corto(i), EMP[i][1], "Ausente" if i in AUSENTES_CAP else "Asistió"] for i in CONVOCADOS_CAP]
filas_aus = [["Persona", "Cargo", "Observación"]] + [
    [corto(i), EMP[i][1], "Sin justificación registrada"] for i in AUSENTES_CAP]
add("REG-04", "T12", "Registro de asistencia a capacitación",
    "Registro de asistencia a la capacitación, con convocados, asistentes y ausencias.", F(24, 9),
    autor="EMP-007", ia=False,
    cab=[("Actividad", "Capacitación sobre protección de información y uso de herramientas de IA"),
         ("Fecha y hora", f"{F(24, 9)}, 10:00 a 12:00"), ("Modalidad", "Presencial"),
         ("Coordina", q("EMP-002")), ("Facilitadora", q("EMP-011")),
         ("Resumen", f"{len(CONVOCADOS_CAP)} convocados; {len(ASISTENTES_CAP)} asistentes; {len(AUSENTES_CAP)} ausencias")],
    tablas=[("Asistencia", filas_asis, "antes"), ("Ausencias", filas_aus, "antes")],
    hechos=f"Capacitación del {F(24, 9)}: {len(CONVOCADOS_CAP)} convocados (EMP-001 a EMP-013 y EMP-015 a EMP-022), {len(ASISTENTES_CAP)} asistentes y {len(AUSENTES_CAP)} ausentes ({NOMBRES_AUSENTES}). Asistencia registrada por {corto('EMP-007')}.",
    refs=["PLA-02", "COR-02"])

# --- ACT-04 (T13) ---
add("ACT-04", "T13", "Acta de devolución del equipo EQ-033", "Acta de devolución de EQ-033 por Carolina, con estado y observaciones.",
    F(6, 11), fmt="pdf",
    cab=[("Entrega", q("EMP-017")), ("Recibe (TI)", q("EMP-013")), ("Autoriza (TH)", q("EMP-002")), ("Estado", "Cerrada")],
    tablas=[("Recurso devuelto", [["Equipo", "Usuaria", "Operación", "Estado"],
                                  ["EQ-033", corto("EMP-017"), "Devolución por desvinculación", "Devuelto"]], "antes")],
    cierre="## Novedades\nEl equipo se recibe sin daños visibles ni piezas faltantes. Sin otras novedades.\n\n## Conformidad (simulada)\nCarolina Rivas manifiesta su conformidad con la devolución. Acta sin firmas auténticas.",
    hechos=f"Devolución del EQ-033 el {F(6, 11)} por Carolina Rivas, recibido por Diego Romero. El equipo estaba asignado a Carolina desde antes de este proceso. Es la devolución prevista en PLA-04. La desactivación de la cuenta es posterior (17:00) y no forma parte de esta acta.",
    refs=["PLA-04", "REG-03"], personas=["EMP-013", "EMP-017", "EMP-002"])

# --- INF-04 (T14) ---
add("INF-04", "T14", "Informe de capacitación sobre protección de información",
    "Informe de capacitación: asistencia, contenidos desarrollados, observaciones y pendientes.", F(25, 9),
    fmt="pdf", autor="EMP-002",
    cab=[("Actividad", "Capacitación sobre protección de información y uso de herramientas de IA"),
         ("Fecha de ejecución", f"{F(24, 9)}, 10:00 a 12:00"), ("Facilitadora", q("EMP-011")),
         ("Asistencia", f"{len(ASISTENTES_CAP)} de {len(CONVOCADOS_CAP)} convocados")],
    cierre="## Emisión\nInforme elaborado por Valeria Paredes León, Jefa de TH. Sin firma auténtica.",
    hechos=f"Capacitación del {F(24, 9)}, de 10:00 a 12:00, presencial, coordinada por {corto('EMP-002')} y dictada por {corto('EMP-011')}. Asistencia (REG-04, registrada por {corto('EMP-007')}): {len(CONVOCADOS_CAP)} convocados, {len(ASISTENTES_CAP)} asistentes y {len(AUSENTES_CAP)} ausentes ({NOMBRES_AUSENTES}). Contenidos desarrollados (según ORI-02): qué es información sensible, buenas prácticas de contraseñas y correo, qué no pegar en una herramienta de IA (datos personales, datos de nómina, credenciales), ejemplos cotidianos y recomendaciones. Pendiente: poner el material a disposición de las personas ausentes. Limitación: esta versión no incluye una prueba de aprendizaje, así que el informe solo da cuenta de asistencia y contenidos; no afirmes resultados de aprendizaje ni mejoras medidas.",
    refs=["PLA-02", "ORI-02", "REG-04"], personas=["EMP-002", "EMP-007", "EMP-011"])

# --- TIC-04 (T15) ---
add("TIC-04", "T15", "Ticket TIC-04: configuración de herramienta en EQ-020",
    "Ticket de Tomás: configuración de una herramienta en EQ-020, comprobaciones y cierre.",
    F(18, 8), fmt="txt", cab_auto=False,
    cab=[("ID", "TIC-04"), ("Solicitante", q("EMP-022")), ("Fecha de reporte", F(18, 8)), ("Recurso", "EQ-020"),
         ("Prioridad", "Media"), ("Responsable", q("EMP-010")), ("Registrado por", q("EMP-012")),
         ("Estado", f"Resuelto el {F(18, 8)}")],
    hechos="18 ago: Tomás reporta que una herramienta de trabajo instalada en el EQ-020 quedó con la configuración incompleta y no puede usarla; Mateo registra el ticket y comprueba que lo pedido corresponde a los accesos ya aprobados para su puesto (SOL-02, COR-04); Sofía completa la configuración dentro de esos accesos autorizados. No se otorgan permisos adicionales ni es una solicitud de privilegios. Tomás confirma que ya funciona. Ticket cerrado el mismo día.",
    refs=["MAN-02", "SOL-02", "COR-04"], personas=["EMP-010", "EMP-012", "EMP-022"])

# --- COR-04 (T16) ---
add("COR-04", "T16", "Confirmación de habilitación de pasantes",
    "Correo de TI a TH que confirma cuentas, permisos y equipos de los cuatro incorporados.", F(17, 8), fmt="eml",
    mail=dict(de="EMP-010", para=["EMP-003", "EMP-002"], cc=["EMP-008", "EMP-009", "EMP-011", "EMP-013"],
              fecha=datetime(2026, 8, 17, 12, 20, tzinfo=H),
              asunto="Confirmación de habilitación de cuentas, permisos y equipos de los nuevos pasantes",
              adj=["ACT-01"]),
    hechos=f"Se confirma que el {F(17, 8)} quedaron habilitadas las cuentas y los permisos aprobados en SOL-02 para {CAND[1]['nombre']}, {CAND[2]['nombre']}, {CAND[3]['nombre']} y {CAND[4]['nombre']}, y que se entregaron los equipos EQ-017, EQ-018, EQ-019 y EQ-020 (acta ACT-01 adjunta). Cada pasante tiene solo los accesos de su puesto. No menciones contraseñas ni credenciales de ningún tipo.",
    refs=["SOL-02", "ACT-01"], personas=["EMP-010", "EMP-003"])


# ---------- firmas ----------
# (rol, nombre, cargo). Salen del registro, el modelo no interviene.
def fm(rol, i):
    return (rol, EMP[i][0], EMP[i][1])


def fc(rol, n):
    c = CAND[n]
    return (rol, c["nombre"], EMP[c["emp"]][1])


def firmas_de(d):
    i, t = d["id"], d["tipo"]
    if t == "T16":
        return []                       # los correos llevan su propia firma de texto
    if t == "T01":
        m = d["manual"]
        return [fm("Elaborado por", m["elabora"]), fm("Aprobado por", m["aprueba"])]
    vac = list(VAC.values())
    if t in ("T03", "T04", "T08"):
        v = vac[int(i[-1]) - 1]
        if t == "T04":
            return [fm("Publica", "EMP-002")]
        return [fm("Elabora", "EMP-002"), fm("Supervisor", v["sup"])]
    if t in ("T05", "T06"):
        return [fc("Postulante", int(i[-1]))]
    if t == "T07":
        n = int(i[-1])
        evaluadores = [fm("Evaluador (soporte)", "EMP-009"), fm("Evaluador (gestión documental)", "EMP-003"),
                       fm("Evaluador (automatización)", "EMP-011")]
        if n == 4:
            evaluadores.append(fm("Evaluador (infraestructura)", "EMP-009"))
        return evaluadores + [fc("Evaluado", n)]
    fijas = {
        "SOL-01": [fm("Solicita", "EMP-002"), fm("Aprueba", "EMP-001")],
        "SOL-02": [fm("Solicita y aprueba gestión documental", "EMP-003"),
                   fm("Aprueba accesos de soporte", "EMP-009"),
                   fm("Aprueba accesos de automatización", "EMP-011"),
                   fm("Autorización final", "EMP-008")],
        "SOL-03": [fm("Solicita", "EMP-017"), fm("Revisa novedades", "EMP-004"), fm("Aprueba", "EMP-002")],
        "SOL-04": [fm("Solicita y valida", "EMP-015"), fm("Aprueba", "EMP-002")],
        "CER-01": [fm("Revisó", "EMP-006")],
        "CER-02": [("Emite", "Secretaría Académica (ficticia)", CAND[1]["inst"])],
        "CER-03": [("Emite", "Mgs. Carlos Mendoza Idrovo", "Docente de Soporte Técnico (ficticio)")],
        "CER-04": [("Emite", "Secretaría Académica (ficticia)", CAND[4]["inst"])],
        "PLA-01": [fm("Elabora", "EMP-003"), fm("Revisa", "EMP-002")],
        "PLA-02": [fm("Elabora", "EMP-002"), fm("Prepara el material", "EMP-011")],
        "PLA-03": [fm("Elabora", "EMP-010"), fm("Autoriza", "EMP-008")],
        "PLA-04": [fm("Elabora", "EMP-003"), fm("Autoriza", "EMP-002")],
        "REG-04": [fm("Registra la asistencia", "EMP-007"), fm("Coordina", "EMP-002")],
        "ACT-01": [fm("Entrega", "EMP-013"), fm("Autoriza", "EMP-008"),
                   fc("Recibe (apartado A)", 1), fc("Recibe (apartado B)", 2), fc("Recibe (apartado C)", 3)],
        "ACT-02": [fm("Entrega", "EMP-013"), fm("Recibe", "EMP-018"), fm("Autoriza", "EMP-008")],
        "ACT-03": [fm("Recibe (TI)", "EMP-013"), fm("Entrega (TI)", "EMP-010"), fm("Usuario", "EMP-018")],
        "ACT-04": [fm("Entrega", "EMP-017"), fm("Recibe (TI)", "EMP-013"), fm("Autoriza (TH)", "EMP-002")],
        "TIC-01": [fm("Solicitante", "EMP-018"), fm("Responsable", "EMP-010"), fm("Registrado por", "EMP-012")],
        "TIC-02": [fm("Solicitante", "EMP-016"), fm("Responsable", "EMP-010"), fm("Registrado por", "EMP-012")],
        "TIC-03": [fm("Solicitante", "EMP-017"), fm("Responsable", "EMP-010"), fm("Registrado por", "EMP-012")],
        "TIC-04": [fm("Solicitante", "EMP-022"), fm("Responsable", "EMP-010"), fm("Registrado por", "EMP-012")],
    }
    if i in fijas:
        return fijas[i]
    return [fm("Elaborado por", d["autor"])] if d["autor"] else []   # ORI, REG, INF


for _d in INVENTARIO:
    _d["firmas"] = firmas_de(_d)


def bloque_firmas(d):
    return [("firmas", d["firmas"])] if d.get("firmas") else []


def firma_correo(i):
    n, c = EMP[i]
    return f"\n\nSaludos cordiales,\n{n}\n{c}\nAKROS Cía. Ltda."


def firma_imagen(nombre):
    # rubrica a mano alzada. La semilla sale del nombre: cada persona
    # tiene siempre el mismo garabato en todos los documentos
    destino = FIRMAS / f"{slug(nombre)}.png"
    if destino.exists():
        return destino
    rng = random.Random(zlib.crc32(nombre.encode()))
    W, H = 900, 320
    img = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    dib = ImageDraw.Draw(img)
    letras = max(5, len(nombre.replace(" ", "")) // 2)
    alturas = [rng.uniform(0.35, 1.0) for _ in range(letras + 2)]
    paso = (W - 160) / letras
    inclinacion = rng.uniform(0.18, 0.32)
    base = H * 0.58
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
        pts.append((fx - u * (fx - 90) * rng.uniform(0.85, 1.0), min(H - 25, fy + 40 + 25 * math.sin(u * 3) - u * 8)))
    tinta = (22, 32, 110, 255)
    dib.line(pts, fill=tinta, width=6, joint="curve")
    for x, y in pts[::3]:
        dib.ellipse((x - 3, y - 3, x + 3, y + 3), fill=tinta)
    img = img.resize((450, 160), Image.LANCZOS)
    img.save(destino)
    return destino


# ---------- validacion y orden ----------
def validar():
    ids = [d["id"] for d in INVENTARIO]
    assert len(ids) == len(set(ids)), "hay IDs repetidos"
    for t in TIPOS:
        n = sum(d["tipo"] == t for d in INVENTARIO)
        assert n == 4, f"{t} tiene {n} documentos y deberian ser 4"
    for d in INVENTARIO:
        for r in d["refs"]:
            assert r in ids, f"{d['id']} referencia a {r}, que no existe"


def orden_generacion():
    # cada documento va despues de los que cita
    por_id = {d["id"]: d for d in INVENTARIO}
    visto, orden = set(), []

    def visitar(d):
        if d["id"] in visto:
            return
        visto.add(d["id"])
        for r in d["refs"]:
            visitar(por_id[r])
        orden.append(d)

    for d in INVENTARIO:
        visitar(d)
    return orden


# ---------- modelo ----------
PREAMBULO = re.compile(r"^(claro|por supuesto|aquí (está|tienes|te presento)|a continuación|sure|here)", re.I)
DESPEDIDA = re.compile(r"^(espero que (esto|este)|si necesitas (algo|más)|¿te gustaría|let me know|no dudes en pedirme)", re.I)
CIERRE_MAIL = re.compile(r"^(saludos|atentamente|cordialmente|cordial saludo|un saludo|quedo atent)", re.I)
LINEA_FIRMA = re.compile(r"^(_{3,}|-{4,}|\(?firma)", re.I)


def depurar(texto):
    texto = re.sub(r"```\w*", "", texto).replace("**", "").replace("__", "")
    lineas = [l.rstrip() for l in texto.splitlines()]
    while lineas and (not lineas[0].strip() or PREAMBULO.match(lineas[0].strip())):
        lineas.pop(0)
    while lineas and (not lineas[-1].strip() or DESPEDIDA.match(lineas[-1].strip())):
        lineas.pop()
    return re.sub(r"\n{3,}", "\n\n", "\n".join(lineas))


def quitar_firma_del_modelo(texto, tipo):
    # a veces mete firma aunque se le pida que no (y el cache viejo ya las trae)
    lineas = texto.splitlines()
    if tipo == "T16":
        for k in range(max(0, len(lineas) - 7), len(lineas)):
            if CIERRE_MAIL.match(lineas[k].strip()):
                lineas = lineas[:k]
                break
    elif tipo == "T13":
        lineas = [l for l in lineas if not LINEA_FIRMA.match(l.strip())]
    return "\n".join(lineas).rstrip()


def consultar(prompt, limite, intentos=3):
    for i in range(1, intentos + 1):
        try:
            r = ollama.chat(model=MODELO,
                            messages=[{"role": "system", "content": SYSTEM},
                                      {"role": "user", "content": prompt}],
                            options={"num_ctx": NUM_CTX, "num_predict": limite,
                                     "temperature": 0.4, "repeat_penalty": 1.1})
            return r["message"]["content"], r.get("done_reason", "stop")
        except Exception as e:
            print(f"    intento {i}/{intentos} fallido: {e}")
            time.sleep(8)
    raise RuntimeError("ollama no respondio")


def redactar(prompt, limite):
    texto, motivo = consultar(prompt, limite)
    for _ in range(2):          # si se corto por longitud, que siga
        if motivo != "length":
            break
        resto, motivo = consultar("Continúa este texto exactamente donde se cortó, sin repetir nada y sin saludos:\n\n"
                                  + texto[-300:], limite)
        texto += resto
    return depurar(texto)


def antecedentes(d, textos):
    partes = [f"[{r}] {textos[r][:420]}" for r in d["refs"][:4] if r in textos]
    return "Antecedentes (resumen de documentos previos):\n" + "\n".join(partes) if partes else ""


def prompt_cuerpo(d, textos, adjuntos=()):
    t = d["tipo"]
    p = [f"Redacta el cuerpo de {d['id']}: {d['titulo']} ({TIPOS[t]}).",
         f"Fecha del documento: {d['fecha']}. Qué es: {d['ficha']}",
         f"Datos fijos (úsalos tal cual, sin cambiar fechas, nombres ni códigos):\n{d['hechos']}"]
    if d["personas"]:
        p.append("Personas que intervienen:\n" + "\n".join(f"- {q(i)}" for i in d["personas"]))
    ant = antecedentes(d, textos)
    if ant:
        p.append(ant)
    p.append(f"Reglas: {REGLAS[t]}")
    if t == "T16":
        p.append("Adjuntos reales: " + (", ".join(a.name for a in adjuntos) if adjuntos else "ninguno; no menciones adjuntos."))
        p.append(f"Remitente: {corto(d['mail']['de'])} (no escribas su firma: se añade aparte).")
    p.append(f"Estructura:\n{ESTRUCTURA[t]}")
    if t != "T16":
        p.append("La cabecera, las tablas y el bloque de firmas ya existen: no los repitas. Escribe solo el cuerpo.")
    return "\n\n".join(p)


def generar_manual(d, textos):
    m = d["manual"]
    contexto = (f"Manual: {m['titulo']} de AKROS. Alcance: {m['alcance']}.\n"
                "TH significa Talento Humano y TI significa Tecnologías de la Información.\n"
                "Cargos disponibles (no uses otros, no inventes departamentos ni un 'Gerente General'):\n"
                + "\n".join(f"- {EMP[i][1]}" for i in m["personas"]))
    partes = []
    for n, (nombre, instruccion) in enumerate(SECCIONES_MANUAL, 2):
        print(f"    sección {n}: {nombre}")
        if nombre == "Responsables":
            partes.append(f"## {n}. {nombre}\n(tabla)")   # se reemplaza en componer()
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
            partes.append(f"[IMAGEN: {m['imagen']}]")
    return "\n\n".join(partes)


def obtener_cuerpo(d, textos, rutas):
    if not d["ia"]:
        return ""
    cache = CACHE / f"{d['id']}.txt"
    if cache.exists() and not REGENERAR:
        cuerpo = cache.read_text(encoding="utf-8")
    else:
        if d["tipo"] == "T01":
            cuerpo = generar_manual(d, textos)
        else:
            adj = [rutas[i] for i in d.get("mail", {}).get("adj", []) if i in rutas]
            cuerpo = redactar(prompt_cuerpo(d, textos, adj), MAX_TOKENS.get(d["tipo"], 700))
        if len(cuerpo) < 60:
            raise RuntimeError("el modelo devolvió muy poco texto")
        cache.write_text(cuerpo, encoding="utf-8")
    if d["tipo"] in ("T13", "T16"):
        cuerpo = quitar_firma_del_modelo(cuerpo, d["tipo"])
    return cuerpo


# ---------- bloques ----------
# todo documento se arma como lista de bloques y despues se vuelca a docx, pdf o txt:
#   ("h", txt) ("p", txt) ("li", txt) ("num", txt)
#   ("tabla", filas, "cab" | "datos")   ("img", nombre[, ancho_in])
#   ("firmas", [(rol, nombre, cargo), ...])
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


def texto_responsables(m):
    filas = [("Proceso", "Autoriza", "Ejecuta", "Verifica")]
    filas += [(p, EMP[a][1], EMP[e][1], EMP[v][1]) for p, a, e, v in m["procesos"]]
    return "\n".join(" | ".join(f) for f in filas)


def arreglar_responsables(cuerpo, m):
    # cambia lo que haya en esa seccion por la tabla armada con los datos del manual
    return re.sub(r"(## \d+\. Responsables\n)(.*?)(?=\n## |\n\[IMAGEN|\Z)",
                  lambda x: x.group(1) + texto_responsables(m), cuerpo, flags=re.S)


def componer(d, cuerpo):
    b = []
    if d["tipo"] == "T01":
        m = d["manual"]
        cab = [("Código", d["id"]), ("Versión", "1.0"), ("Fecha de emisión", d["fecha"]),
               ("Fecha de última revisión", d["fecha"]), ("Elaborado por", q(m["elabora"])),
               ("Aprobado por", q(m["aprueba"])), ("Área responsable", m["area"])]
        por_id = {x["id"]: x for x in INVENTARIO}
        asoc = [["Código", "Documento", "Descripción"]] + [
            [i, por_id[i]["titulo"], por_id[i]["ficha"]] for i in m["asociados"]]
        cambios = [["Versión", "Fecha", "Autor", "Descripción del cambio"],
                   ["0.9", F(24, 7), corto(m["elabora"]), "Borrador para revisión"],
                   ["1.0", d["fecha"], corto(m["elabora"]), f"Versión aprobada por {corto(m['aprueba'])}"]]
        return ([("h", "1. Identificación"), ("tabla", [list(x) for x in cab], "cab")] +
                parsear(arreglar_responsables(cuerpo, m)) +
                [("h", "8. Documentos asociados"), ("tabla", asoc, "datos"),
                 ("h", "9. Control de cambios"), ("tabla", cambios, "datos")] + bloque_firmas(d))
    cab = [("Código", d["id"]), ("Fecha", d["fecha"])] if d["cab_auto"] else []
    if d["autor"]:
        cab.append(("Elaborado por", q(d["autor"])))
    cab += d["cab"]
    b.append(("tabla", [list(x) for x in cab], "cab"))
    if d["foto"]:
        b.append(("img", "foto_carnet", 1.1))
    for titulo, filas, pos in d["tablas"]:
        if pos == "antes":
            b += [("h", titulo), ("tabla", filas, "datos")]
    b += parsear(cuerpo)
    for titulo, filas, pos in d["tablas"]:
        if pos == "despues":
            b += [("h", titulo), ("tabla", filas, "datos")]
    b += parsear(d["cierre"])
    b += bloque_firmas(d)
    return b


def normalizar(filas):
    n = max(len(f) for f in filas)
    return [list(f) + [""] * (n - len(f)) for f in filas]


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


# ---------- imagenes ----------
def fuente(tam, negrita=False):
    nombres = ["arialbd.ttf", "segoeuib.ttf", "DejaVuSans-Bold.ttf"] if negrita else ["arial.ttf", "segoeui.ttf", "DejaVuSans.ttf"]
    for n in nombres:
        for base in ("C:/Windows/Fonts/", "/usr/share/fonts/truetype/dejavu/", ""):
            try:
                return ImageFont.truetype(base + n, tam)
            except OSError:
                continue
    return ImageFont.load_default()


def preparar_logo():
    destino = RECURSOS / "logo.png"
    if destino.exists():
        return destino
    try:
        req = urllib.request.Request(LOGO_URL, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=15) as r:
            Image.open(BytesIO(r.read())).convert("RGB").save(destino)
        print("logo descargado")
        return destino
    except Exception as e:
        print(f"no se pudo bajar el logo ({e}), uso uno sintético")
    img = Image.new("RGB", (600, 180), (25, 45, 90))
    d = ImageDraw.Draw(img)
    d.rectangle([0, 150, 600, 180], fill=(45, 90, 160))
    d.ellipse([35, 35, 145, 145], outline="white", width=5)
    d.text((90, 90), "A", fill="white", font=fuente(72, True), anchor="mm")
    d.text((175, 35), "AKROS", fill="white", font=fuente(58, True))
    d.text((180, 108), "CÍA. LTDA.", fill=(180, 210, 240), font=fuente(22))
    img.save(destino)
    return destino


def ventana(nombre, titulo, color, columnas, filas):
    img = Image.new("RGB", (800, 360), (246, 246, 246))
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, 800, 38], fill=color)
    d.text((12, 8), titulo, fill="white", font=fuente(18, True))
    d.rectangle([20, 60, 780, 90], fill=(215, 215, 224))
    ancho = 760 // len(columnas)
    for i, c in enumerate(columnas):
        d.text((30 + i * ancho, 68), c, fill="black", font=fuente(13, True))
    for r, fila in enumerate(filas):
        y = 98 + r * 34
        d.rectangle([20, y, 780, y + 28], fill="white", outline=(205, 205, 205))
        for i, v in enumerate(fila):
            d.text((30 + i * ancho, y + 6), v, fill=(30, 30, 30), font=fuente(12))
    img.save(RECURSOS / f"{nombre}.png")


def diagrama_flujo():
    img = Image.new("RGB", (800, 220), "white")
    d = ImageDraw.Draw(img)
    pasos = ["Solicitud\nde TH", "Aprobación\nde TI", "Cuentas y\naccesos", "Entrega de\nequipos", "Registro\nfinal"]
    for i, texto in enumerate(pasos):
        x = 80 + i * 160
        d.rounded_rectangle([x - 62, 75, x + 62, 135], radius=8, fill=(205, 222, 242), outline="black")
        d.multiline_text((x, 105), texto, fill="black", font=fuente(14), anchor="mm", align="center")
        if i < len(pasos) - 1:
            d.line([x + 62, 105, x + 96, 105], fill="black", width=2)
            d.polygon([(x + 98, 105), (x + 88, 100), (x + 88, 110)], fill="black")
    img.save(RECURSOS / "diagrama_flujo.png")


def diagrama_pasos(nombre, pasos):
    img = Image.new("RGB", (800, 220), "white")
    d = ImageDraw.Draw(img)
    for i, texto in enumerate(pasos):
        x = 80 + i * 160
        d.rounded_rectangle([x - 62, 75, x + 62, 135], radius=8, fill=(205, 222, 242), outline="black")
        d.multiline_text((x, 105), texto, fill="black", font=fuente(14), anchor="mm", align="center")
        if i < len(pasos) - 1:
            d.line([x + 62, 105, x + 96, 105], fill="black", width=2)
            d.polygon([(x + 98, 105), (x + 88, 100), (x + 88, 110)], fill="black")
    img.save(RECURSOS / f"{nombre}.png")


def foto_carnet():
    img = Image.new("RGB", (200, 250), (222, 222, 222))
    d = ImageDraw.Draw(img)
    d.ellipse((60, 40, 140, 120), fill=(105, 105, 105))
    d.polygon([(40, 250), (160, 250), (140, 140), (60, 140)], fill=(105, 105, 105))
    img.save(RECURSOS / "foto_carnet.png")


def preparar_recursos():
    global LOGO
    LOGO = preparar_logo()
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


# ---------- escritura de archivos ----------
def limpiar(t):
    # la Helvetica del pdf solo traga latin-1
    for a, b in {"\u2022": "-", "\u2013": "-", "\u2014": "-", "\u2018": "'", "\u2019": "'",
                 "\u201c": '"', "\u201d": '"', "\u2026": "...", "\u00a0": " "}.items():
        t = t.replace(a, b)
    return t.encode("latin-1", "replace").decode("latin-1")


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
        self.image(str(LOGO), x=20, y=9, h=12)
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


def guardar_pdf(ruta, d, bloques):
    pdf = PDF(d["id"])
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 14)
    pdf.multi_cell(0, 7, limpiar(d["titulo"]), new_x="LMARGIN", new_y="NEXT")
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
            ruta_img = RECURSOS / f"{b[1]}.png"
            if ruta_img.exists():
                pdf.ln(2)
                if len(b) > 2:
                    pdf.image(str(ruta_img), x=pdf.l_margin, w=b[2] * 25.4)
                else:
                    pdf.image(str(ruta_img), x=pdf.l_margin + 10, w=pdf.epw - 20)
                pdf.ln(3)
    pdf.output(str(ruta))


def campo_pagina(par):
    r = par.add_run()
    ini, ins, fin = OxmlElement("w:fldChar"), OxmlElement("w:instrText"), OxmlElement("w:fldChar")
    ini.set(qn("w:fldCharType"), "begin")
    ins.set(qn("xml:space"), "preserve")
    ins.text = "PAGE"
    fin.set(qn("w:fldCharType"), "end")
    for e in (ini, ins, fin):
        r._r.append(e)


def guardar_docx(ruta, d, bloques):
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
    cabecera.add_run().add_picture(str(LOGO), height=Cm(1.1))
    cabecera.add_run("    AKROS Cía. Ltda.").font.size = Pt(8)
    pie = sec.footer.paragraphs[0]
    pie.add_run(f"{d['id']} - Documento simulado, sin validez legal      Página ").font.size = Pt(8)
    campo_pagina(pie)

    doc.add_heading(d["titulo"], level=1)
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
            ruta_img = RECURSOS / f"{b[1]}.png"
            if ruta_img.exists():
                doc.add_picture(str(ruta_img), width=Inches(b[2] if len(b) > 2 else 5.2))
    doc.save(str(ruta))


def guardar_eml(ruta, d, cuerpo, adjuntos):
    mm = d["mail"]
    msg = EmailMessage()
    msg["From"] = con_correo(mm["de"])
    msg["To"] = ", ".join(con_correo(i) for i in mm["para"])
    if mm["cc"]:
        msg["Cc"] = ", ".join(con_correo(i) for i in mm["cc"])
    msg["Date"] = format_datetime(mm["fecha"])
    msg["Subject"] = mm["asunto"]
    msg.set_content(cuerpo)
    tipos = {".docx": ("application", "vnd.openxmlformats-officedocument.wordprocessingml.document"),
             ".pdf": ("application", "pdf")}
    for a in adjuntos:
        mt, st = tipos.get(a.suffix, ("application", "octet-stream"))
        msg.add_attachment(a.read_bytes(), maintype=mt, subtype=st, filename=a.name)
    ruta.write_bytes(bytes(msg))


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


def slug(t):
    return re.sub(r"[^A-Za-z0-9]+", "_", sin_tildes(t)).strip("_")[:55]


def guardar(d, cuerpo, bloques, rutas):
    carpeta = CORREOS if d["tipo"] == "T16" else REPO
    base = f"{d['id']}_{slug(d['titulo'])}"
    fmt = d["fmt"]
    if fmt == "eml":
        cuerpo = cuerpo.rstrip() + firma_correo(d["mail"]["de"])
    if fmt == "docx":
        ruta = carpeta / f"{base}.docx"
        guardar_docx(ruta, d, bloques)
    elif fmt == "pdf":
        ruta = carpeta / f"{base}.pdf"
        guardar_pdf(ruta, d, bloques)
    elif fmt == "pdf_escaneado":
        ruta = carpeta / f"{base}.pdf"
        temporal = RECURSOS / f"{d['id']}_tmp.pdf"
        guardar_pdf(temporal, d, bloques)
        if ESCANEAR_CERTIFICADOS:
            escanear(temporal, ruta)
            temporal.unlink()
        else:
            temporal.replace(ruta)
    elif fmt == "txt":
        ruta = carpeta / f"{base}.txt"
        ruta.write_text(a_texto(d["titulo"], bloques), encoding="utf-8")
    elif fmt == "eml":
        ruta = carpeta / f"{base}.eml"
        guardar_eml(ruta, d, cuerpo, [rutas[i] for i in d["mail"]["adj"] if i in rutas])
    if fmt != "txt":                       # copia en .txt al lado de cada documento
        if fmt == "eml":
            mm = d["mail"]
            plano = (f"De: {con_correo(mm['de'])}\nPara: {', '.join(con_correo(i) for i in mm['para'])}\n"
                     f"Cc: {', '.join(con_correo(i) for i in mm['cc'])}\nFecha: {d['fecha']}\n"
                     f"Asunto: {mm['asunto']}\n\n{cuerpo}\n")
        else:
            plano = a_texto(d["titulo"], bloques)
        ruta.with_suffix(".txt").write_text(plano, encoding="utf-8")
    rutas[d["id"]] = ruta


# ---------- main ----------
def main():
    inicio = time.time()
    validar()
    try:
        ollama.list()
    except Exception as e:
        raise SystemExit(f"ollama no responde: {e}")
    for carpeta in (REPO, CORREOS, CACHE, FIRMAS):
        carpeta.mkdir(parents=True, exist_ok=True)
    preparar_recursos()

    textos, rutas = {}, {}
    orden = orden_generacion()
    for n, d in enumerate(orden, 1):
        print(f"[{n}/{len(orden)}] {d['id']} ({d['tipo']}) {d['titulo']}")
        t0 = time.time()
        try:
            cuerpo = obtener_cuerpo(d, textos, rutas)
            bloques = [] if d["fmt"] == "eml" else componer(d, cuerpo)
            guardar(d, cuerpo, bloques, rutas)
        except Exception as e:
            print(f"    FALLÓ {d['id']}: {e}")
            continue
        textos[d["id"]] = f"{d['hechos']} {cuerpo}".strip()
        print(f"    listo en {time.time() - t0:.0f}s")

    print(f"\nTerminado en {(time.time() - inicio) / 60:.1f} min. Revisa {RAIZ}")
    faltan = [d["id"] for d in INVENTARIO if d["id"] not in rutas]
    if faltan:
        print("Sin generar:", ", ".join(faltan))


if __name__ == "__main__":
    main()
