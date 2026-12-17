import os

from PySide6.QtCore import Qt
from PySide6.QtGui import QFontDatabase
from PySide6.QtWidgets import (QApplication, QDialog, QHBoxLayout, QLabel, QListWidget,
                               QPlainTextEdit, QPushButton, QVBoxLayout)

from app.core.file_manager import FileManager


class TextPreviewDialog(QDialog):
    """Muestra el texto extraído de cada documento (solo lectura, no se guarda)."""
    LIMITE = 200_000   # máximo de caracteres que se muestran en pantalla

    def __init__(self, parent, titulo, carpeta, archivos):
        super().__init__(parent)
        self.setWindowTitle(titulo)
        self.resize(1000, 620)
        self.carpeta = carpeta

        # Lista de documentos a la izquierda
        self.lista = QListWidget()
        self.lista.setMaximumWidth(300)
        self.lista.addItems(archivos)
        self.lista.currentItemChanged.connect(self._mostrar)

        # A la derecha: datos del documento, visor y botón de cerrar
        self.lbl_info = QLabel("Selecciona un documento de la lista.")
        self.lbl_info.setWordWrap(True)

        self.visor = QPlainTextEdit()
        self.visor.setReadOnly(True)
        self.visor.setFont(QFontDatabase.systemFont(QFontDatabase.FixedFont))

        boton_cerrar = QPushButton("Cerrar", objectName="Secondary")
        boton_cerrar.setMinimumHeight(34)
        boton_cerrar.clicked.connect(self.accept)

        columna_derecha = QVBoxLayout()
        columna_derecha.addWidget(self.lbl_info)
        columna_derecha.addWidget(self.visor, stretch=1)
        columna_derecha.addWidget(boton_cerrar, alignment=Qt.AlignRight)

        disposicion = QHBoxLayout(self)
        disposicion.addWidget(self.lista)
        disposicion.addLayout(columna_derecha, stretch=1)

        if archivos:
            self.lista.setCurrentRow(0)

    def _mostrar(self, elemento, _anterior=None):
        if elemento is None:
            return

        ruta = os.path.join(self.carpeta, elemento.text())
        # Leer un PDF escaneado puede tardar por el OCR, así que se muestra el cursor de espera
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            texto = FileManager.leer_documento(ruta)
        finally:
            QApplication.restoreOverrideCursor()

        if not texto.strip():
            self.lbl_info.setText(
                "⚠️ No se extrajo texto. Puede ser un PDF escaneado (imagen), "
                "un archivo protegido, dañado o vacío. "
                "Este documento se omitiría en la evaluación.")
            self.visor.clear()
            return

        cantidad_palabras = len(texto.split())
        self.lbl_info.setText(f"{len(texto):,} caracteres · {cantidad_palabras:,} palabras")

        # Los conteos de arriba son del texto completo; solo se recorta lo que se ve
        if len(texto) > self.LIMITE:
            texto = texto[:self.LIMITE] + "\n\n[... texto recortado en pantalla ...]"
        self.visor.setPlainText(texto)

    def done(self, resultado):
        # Al cerrar se vacía el visor para no dejar el texto en memoria
        self.visor.clear()
        super().done(resultado)