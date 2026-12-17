from PySide6.QtGui import QFontDatabase
from PySide6.QtWidgets import (QComboBox, QDialog, QFormLayout, QHBoxLayout, QLabel,
                               QLineEdit, QMessageBox, QPlainTextEdit, QPushButton,
                               QVBoxLayout)

EJEMPLO_INIT = ("pip install docx2txt\n"
                "pip install -i https://test.pypi.org/simple/ python-anonimiza-pt-br==0.0.1")
EJEMPLO_CODIGO = ("from python_anonimiza_pt_br import Anonimizador\n"
                  "anon = Anonimizador()\n"
                  "resultado = texto\n"
                  'for tipo in ("CPF", "Telefone", "Email", "Data", "CEP"):\n'
                  "    resultado = anon.anonimiza_string(resultado, tipo)")


class SolutionDialog(QDialog):
    """Formulario para añadir o editar una solución de anonimización."""

    def __init__(self, parent=None, datos=None, nombres_existentes=()):
        super().__init__(parent)
        self.setWindowTitle("Editar solución" if datos else "Añadir solución")
        self.setMinimumWidth(640)
        self.nombres_existentes = {n.strip().lower() for n in nombres_existentes}

        fuente_monoespaciada = QFontDatabase.systemFont(QFontDatabase.FixedFont)

        # Datos básicos
        self.txt_nombre = QLineEdit()
        self.txt_nombre.setPlaceholderText("Ej.: python-anonimiza-pt-br")
        self.txt_creador = QLineEdit()
        self.txt_creador.setPlaceholderText("Ej.: Github - Rayxan")

        # Cómo se inicializa la solución: comandos o código Python
        self.cmb_tipo = QComboBox()
        self.cmb_tipo.addItem("Comando CMD (una línea por comando)", "cmd")
        self.cmb_tipo.addItem("Código Python", "python")
        self.cmb_tipo.currentIndexChanged.connect(self._actualizar_ayuda)

        self.txt_init = QPlainTextEdit()
        self.txt_init.setFont(fuente_monoespaciada)
        self.txt_init.setFixedHeight(110)
        self.lbl_ayuda_init = QLabel()
        self.lbl_ayuda_init.setWordWrap(True)
        self.lbl_ayuda_init.setObjectName("MainSubtitle")

        # Código que anonimiza cada documento
        self.txt_codigo = QPlainTextEdit()
        self.txt_codigo.setFont(fuente_monoespaciada)
        self.txt_codigo.setFixedHeight(150)
        self.txt_codigo.setPlaceholderText("resultado = texto  # tu código aquí")
        ayuda_codigo = QLabel(
            "En este código, la variable <b>texto</b> contiene el documento. "
            "Debes asignar el texto anonimizado a la variable <b>resultado</b>.")
        ayuda_codigo.setWordWrap(True)
        ayuda_codigo.setObjectName("MainSubtitle")

        aviso = QLabel("⚠️ Este código se ejecuta en tu equipo con tus permisos. "
                       "Pega solo código de fuentes en las que confíes.")
        aviso.setObjectName("WarningBox")
        aviso.setWordWrap(True)

        formulario = QFormLayout()
        formulario.addRow("Nombre", self.txt_nombre)
        formulario.addRow("Creador", self.txt_creador)
        formulario.addRow("Inicialización", self.cmb_tipo)

        boton_ejemplo = QPushButton("Cargar ejemplo (python-anonimiza-pt-br)",
                                    objectName="Secondary")
        boton_ejemplo.clicked.connect(self._cargar_ejemplo)
        boton_guardar = QPushButton("Guardar", objectName="Primary")
        boton_guardar.clicked.connect(self._validar)
        boton_cancelar = QPushButton("Cancelar", objectName="Secondary")
        boton_cancelar.clicked.connect(self.reject)
        for boton in (boton_ejemplo, boton_guardar, boton_cancelar):
            boton.setMinimumHeight(34)

        fila_botones = QHBoxLayout()
        fila_botones.addWidget(boton_ejemplo)
        fila_botones.addStretch()
        fila_botones.addWidget(boton_cancelar)
        fila_botones.addWidget(boton_guardar)

        disposicion = QVBoxLayout(self)
        disposicion.addLayout(formulario)
        disposicion.addWidget(self.txt_init)
        disposicion.addWidget(self.lbl_ayuda_init)
        disposicion.addWidget(QLabel("<b>Código para anonimizar (Python)</b>"))
        disposicion.addWidget(self.txt_codigo)
        disposicion.addWidget(ayuda_codigo)
        disposicion.addWidget(aviso)
        disposicion.addLayout(fila_botones)

        # Si se está editando, se rellenan los campos con lo guardado
        if datos:
            self.txt_nombre.setText(datos.get("nombre", ""))
            self.txt_creador.setText(datos.get("creador", ""))
            indice = self.cmb_tipo.findData(datos.get("tipo_init", "cmd"))
            self.cmb_tipo.setCurrentIndex(max(indice, 0))
            self.txt_init.setPlainText(datos.get("init", ""))
            self.txt_codigo.setPlainText(datos.get("codigo", ""))
            # Su propio nombre no cuenta como repetido
            self.nombres_existentes.discard(datos.get("nombre", "").strip().lower())
        self._actualizar_ayuda()

    def _actualizar_ayuda(self):
        if self.cmb_tipo.currentData() == "cmd":
            self.txt_init.setPlaceholderText("pip install paquete")
            self.lbl_ayuda_init.setText(
                "Los comandos se ejecutan al pulsar «Comprobar». Los que empiezan con "
                "<b>pip</b> usan el Python de esta aplicación. Pon los <b>import</b> "
                "en el código de abajo.")
        else:
            self.txt_init.setPlaceholderText("from paquete import Clase\nobj = Clase()")
            self.lbl_ayuda_init.setText(
                "Este código Python se ejecuta una vez antes de anonimizar; lo que cree "
                "queda disponible en el código de abajo.")

    def _cargar_ejemplo(self):
        self.txt_nombre.setText("python-anonimiza-pt-br")
        self.txt_creador.setText("Github - Rayxan")
        self.cmb_tipo.setCurrentIndex(self.cmb_tipo.findData("cmd"))
        self.txt_init.setPlainText(EJEMPLO_INIT)
        self.txt_codigo.setPlainText(EJEMPLO_CODIGO)

    def _validar(self):
        nombre = self.txt_nombre.text().strip()
        codigo = self.txt_codigo.toPlainText().strip()
        inicializacion = self.txt_init.toPlainText().strip()

        if not nombre:
            return self._error("Escribe un nombre para la solución.")
        if nombre.lower() in self.nombres_existentes:
            return self._error("Ya existe una solución con ese nombre.")
        if not codigo:
            return self._error("Escribe el código de anonimización.")

        # Solo se comprueba la sintaxis; el código no se ejecuta aquí
        try:
            compile(codigo, "<anonimizar>", "exec")
            if self.cmb_tipo.currentData() == "python" and inicializacion:
                compile(inicializacion, "<inicializacion>", "exec")
        except SyntaxError as error:
            return self._error(
                f"Error de sintaxis en el código Python:\nlínea {error.lineno}: {error.msg}")
        self.accept()

    def _error(self, mensaje):
        QMessageBox.warning(self, "Revisa los datos", mensaje)

    def datos(self):
        return {
            "nombre": self.txt_nombre.text().strip(),
            "creador": self.txt_creador.text().strip(),
            "tipo_init": self.cmb_tipo.currentData(),
            "init": self.txt_init.toPlainText().strip(),
            "codigo": self.txt_codigo.toPlainText().strip(),
        }