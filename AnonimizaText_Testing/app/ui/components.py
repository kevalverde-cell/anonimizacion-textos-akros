# ============================================================
# Widgets reutilizables. Los estilos viven en la hoja de estilos;
# aquí solo se arman los componentes
# ============================================================
import os

from PySide6.QtCore import QSize, Qt
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import (QCheckBox, QFrame, QHBoxLayout, QHeaderView, QLabel,
                               QLineEdit, QProgressBar, QPushButton, QTableWidget,
                               QVBoxLayout, QWidget)


class Card(QFrame):
    """Tarjeta con un número y un título arriba; el contenido se agrega debajo."""

    def __init__(self, number, title):
        super().__init__()
        self.setObjectName("Card")
        self.layout = QVBoxLayout(self)
        self.layout.setContentsMargins(20, 20, 20, 20)
        self.layout.setSpacing(15)

        encabezado = QHBoxLayout()

        etiqueta_numero = QLabel(str(number))
        etiqueta_numero.setObjectName("CardNumber")
        etiqueta_numero.setFixedSize(24, 24)
        etiqueta_numero.setAlignment(Qt.AlignCenter)

        etiqueta_titulo = QLabel(title)
        etiqueta_titulo.setObjectName("CardTitle")

        encabezado.addWidget(etiqueta_numero)
        encabezado.addWidget(etiqueta_titulo)
        encabezado.addStretch()
        self.layout.addLayout(encabezado)

    def add_widget(self, widget):
        self.layout.addWidget(widget)

    def add_layout(self, layout):
        self.layout.addLayout(layout)


class InfoBlock(QWidget):
    """Bloque con un título y un valor que se puede actualizar."""

    def __init__(self, title, value, icon=""):
        super().__init__()
        disposicion = QVBoxLayout(self)
        disposicion.setContentsMargins(0, 0, 0, 0)
        disposicion.setSpacing(2)

        self.lbl_title = QLabel(f"{icon} {title}" if icon else title)
        self.lbl_title.setObjectName("InfoBlockTitle")

        self.lbl_value = QLabel(value)
        self.lbl_value.setObjectName("InfoBlockValue")

        disposicion.addWidget(self.lbl_title)
        disposicion.addWidget(self.lbl_value)


def create_info_block(title, value, icon=""):
    return InfoBlock(title, value, icon)


def create_folder_selector(label_text, ruta_actual, btn_text, on_browse, ruta_icono=None):
    """Arma un selector de carpeta.

    Devuelve (layout, campo_de_texto). El layout tiene el título arriba y,
    debajo, el campo con el botón para examinar ya conectado a on_browse."""
    columna = QVBoxLayout()
    columna.setSpacing(4)
    columna.addWidget(QLabel(label_text))

    fila = QHBoxLayout()
    fila.setSpacing(6)

    campo_ruta = QLineEdit(ruta_actual)
    campo_ruta.setReadOnly(True)

    boton = QPushButton(btn_text, objectName="Primary")
    if ruta_icono and os.path.exists(ruta_icono):
        boton.setIcon(QIcon(ruta_icono))
        boton.setIconSize(QSize(16, 16))
    elif ruta_icono:
        print(f"⚠️ No se encontró el ícono: {ruta_icono}")

    boton.clicked.connect(lambda: on_browse(campo_ruta))

    fila.addWidget(campo_ruta, stretch=1)
    fila.addWidget(boton)
    columna.addLayout(fila)

    return columna, campo_ruta


def create_actions_widget(on_check, on_edit, on_delete):
    """Botones Comprobar, Editar y Eliminar para cada fila de la tabla de soluciones.

    Recibe las funciones que se ejecutan al hacer clic."""
    contenedor = QWidget()
    disposicion = QHBoxLayout(contenedor)
    disposicion.setContentsMargins(6, 4, 6, 4)
    disposicion.setSpacing(8)

    botones = []
    acciones = (("Comprobar", "Secondary", on_check),
                ("Editar", "Secondary", on_edit),
                ("Eliminar", "Danger", on_delete))
    for texto, estilo, accion in acciones:
        boton = QPushButton(texto)
        boton.setObjectName(estilo)
        boton.setMinimumSize(100, 32)
        boton.setCursor(Qt.PointingHandCursor)
        # El parámetro por defecto evita que todos los botones usen la última acción
        boton.clicked.connect(lambda checked=False, funcion=accion: funcion())
        disposicion.addWidget(boton)
        botones.append(boton)

    contenedor.btn_check, contenedor.btn_edit, contenedor.btn_delete = botones
    return contenedor


def create_centered_checkbox(marcado=True):
    """Checkbox centrado dentro de un contenedor (útil para celdas de tabla)."""
    contenedor = QWidget()
    disposicion = QHBoxLayout(contenedor)
    disposicion.setContentsMargins(0, 0, 0, 0)
    disposicion.setAlignment(Qt.AlignCenter)

    casilla = QCheckBox()
    casilla.setChecked(marcado)
    disposicion.addWidget(casilla)
    return contenedor


def create_table(headers, rows=0, height=None):
    """Tabla con columnas que se reparten el ancho y sin numeración de filas."""
    tabla = QTableWidget(rows, len(headers))
    tabla.setHorizontalHeaderLabels(headers)
    tabla.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
    tabla.verticalHeader().setVisible(False)
    if height:
        tabla.setFixedHeight(height)
    return tabla


def create_action_buttons(textos):
    """Columna vertical de botones secundarios, uno por cada texto."""
    columna = QVBoxLayout()
    for texto in textos:
        columna.addWidget(QPushButton(texto, objectName="Secondary"))
    return columna


def create_analysis_block():
    """Bloque con el porcentaje verificado y su barra de progreso.

    Devuelve (widget, barra, etiqueta_porcentaje)."""
    contenedor = QWidget()
    disposicion = QVBoxLayout(contenedor)
    disposicion.setContentsMargins(0, 0, 0, 0)
    disposicion.setSpacing(4)

    etiqueta_porcentaje = QLabel("0 % Verificado")
    etiqueta_porcentaje.setObjectName("AnalysisPercent")
    disposicion.addWidget(etiqueta_porcentaje)

    barra = QProgressBar()
    barra.setObjectName("AnalysisBar")
    barra.setTextVisible(False)
    barra.setValue(0)
    barra.setFixedHeight(10)
    disposicion.addWidget(barra)

    return contenedor, barra, etiqueta_porcentaje