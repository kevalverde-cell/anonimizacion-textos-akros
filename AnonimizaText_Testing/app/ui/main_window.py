# ============================================================
# VENTANA PRINCIPAL: contiene la estructura, la lógica
# y todos los textos visibles de la interfaz.
# Los estilos vienen de styles.py; los widgets de components.py.
# ============================================================
import os
from datetime import datetime
from functools import partial

from PySide6.QtCore import (QEasingCurve, QEvent, QFileSystemWatcher, QPropertyAnimation,
                            QSettings, QSize, Qt, QTimer, QUrl)
from PySide6.QtGui import QColor, QDesktopServices, QIcon, QPixmap
from PySide6.QtWidgets import (QAbstractItemView, QApplication, QCheckBox, QDialog,
                               QFileDialog, QFrame, QHBoxLayout, QHeaderView, QLabel,
                               QMainWindow, QMessageBox, QPlainTextEdit, QProgressBar,
                               QPushButton, QScrollArea, QTableWidget, QTableWidgetItem,
                               QVBoxLayout, QWidget)

from app.core import solution_store
from app.core.anotaciones import extraer_anotaciones
from app.core.file_manager import FileManager
from app.core.historial import cargar_historial, guardar_historial
from app.core.metricas import calcular_prf
from app.core.reportes import exportar_excel, generar_pdf
from app.ui.components import (Card, create_actions_widget, create_analysis_block,
                               create_centered_checkbox, create_folder_selector,
                               create_info_block, create_table)
from app.ui.solution_dialog import SolutionDialog
from app.ui.styles import STYLESHEET
from app.ui.text_preview_dialog import TextPreviewDialog
from app.workers.check_worker import CheckWorker
from app.workers.process_worker import ProcessWorker

# --- Rutas base del proyecto ---
base_dir = os.path.dirname(os.path.abspath(__file__))
ASSETS_DIR = os.path.join(base_dir, "assets")

# --- Caché global de imágenes ---
_cache_pixmaps = {}


def load_pixmap(nombre_archivo, size=None):
    """Carga una imagen de assets/ y la guarda en caché."""
    ruta = os.path.join(ASSETS_DIR, nombre_archivo)
    if not os.path.exists(ruta):
        print(f"⚠️ No se encontró la imagen: {ruta}")
        return None

    clave = (ruta, size)
    if clave not in _cache_pixmaps:
        pixmap = QPixmap(ruta)
        if size:
            pixmap = pixmap.scaled(size[0], size[1],
                                   Qt.KeepAspectRatio,
                                   Qt.SmoothTransformation)
        _cache_pixmaps[clave] = pixmap
    return _cache_pixmaps[clave]


class MainWindow(QMainWindow):
    TOPBAR_ALTO = 44
    SIDEBAR_WIDTH = 250
    MARGEN_BORDE = 6
    ALTO_FILA_SOL = 48
    EXT_SOPORTADAS = FileManager.EXTENSIONES_SOPORTADAS

    def __init__(self):
        super().__init__()
        self.setWindowFlags(Qt.Window | Qt.FramelessWindowHint)
        self.setWindowTitle("AnonimizaText Testing")
        self.resize(1280, 800)
        self.setMinimumSize(900, 600)
        self.setStyleSheet(STYLESHEET)
        self.settings = QSettings("ECOTEC", "AnonimizaText")
        self.setMouseTracking(True)

        ruta_logo = os.path.join(ASSETS_DIR, "color.png")
        if os.path.exists(ruta_logo):
            self.setWindowIcon(QIcon(ruta_logo))

        # --- Referencias a widgets (se crean al construir cada sección) ---
        self.path_originales_input = None
        self.path_anotados_input = None
        self.path_salida_input = None
        self.progress_bar = None
        self.progress_label = None
        self.status_label = None
        self.btn_start = None
        self.btn_stop = None
        self.btn_reset = None
        self.btn_add = None
        self.btn_exportar = None
        self.btn_informe = None
        self.btn_abrir_salida = None
        self.lbl_conclusion = None
        self.lbl_cambio = None
        self.lbl_resumen_eval = None
        self.fila_botones_sol = None
        self.tabla_resultados = None
        self.tabla_soluciones = None
        self.sidebar = None
        self.sidebar_visible = True

        # --- Soluciones (guardadas en %APPDATA%) ---
        self.soluciones = solution_store.cargar()
        self.estados_sol = {}        # id -> (texto del estado, tooltip)
        self.check_workers = {}      # id -> CheckWorker en curso

        # --- Estado de selección y ejecución ---
        self.orig_seleccionada = False
        self.anot_seleccionada = False
        self.evaluando = False
        self.hay_resultado = False
        self.snapshot_orig = []     # nombres evaluados (se congelan al iniciar)
        self.snapshot_anot = []
        self.acumulado = {}         # solución -> {"tp","fp","fn","t","docs","parciales"}
        self.detalle = {}           # solución -> archivo -> detalle de palabras
        self.n_evaluables = 0       # parejas que realmente se evalúan
        self.worker = None

        # --- Datos para el Excel y el informe ---
        self.resumen_eval = {"entidades": 0, "pareja_sin_marcas": [],
                             "sin_pareja": [], "sin_texto": []}
        self.fecha_inicio = None
        self.fecha_fin = None
        self.rutas_eval = {"orig": "", "anot": "", "sal": ""}
        self.advertencias = []

        # --- Vigilancia de carpetas ---
        self.watcher = QFileSystemWatcher(self)
        self.watcher.directoryChanged.connect(self._on_carpeta_cambio)
        self.timer_refresco = QTimer(self)
        self.timer_refresco.setSingleShot(True)
        self.timer_refresco.setInterval(400)   # espera a que termine de copiarse
        self.timer_refresco.timeout.connect(self._refrescar_carpetas)

        # --- Marco exterior (azul, sirve de borde para redimensionar) ---
        central = QWidget()
        central.setObjectName("Frame")
        central.setMouseTracking(True)
        self.setCentralWidget(central)
        self.frame_layout = QVBoxLayout(central)
        margen = self.MARGEN_BORDE
        self.frame_layout.setContentsMargins(margen, margen, margen, margen)
        self.frame_layout.setSpacing(0)

        raiz = QWidget()
        raiz.setObjectName("Root")
        raiz.setCursor(Qt.ArrowCursor)
        self.frame_layout.addWidget(raiz)

        principal = QVBoxLayout(raiz)
        principal.setContentsMargins(0, 0, 0, 0)
        principal.setSpacing(0)
        principal.addWidget(self._build_topbar())

        cuerpo = QHBoxLayout()
        cuerpo.setContentsMargins(0, 0, 0, 0)
        cuerpo.setSpacing(0)
        cuerpo.addWidget(self._build_sidebar())
        cuerpo.addWidget(self._build_content())
        principal.addLayout(cuerpo)

        self.restablecer_campos()

    # =========================================================
    # BARRA SUPERIOR (barra de título propia)
    # =========================================================
    def _build_topbar(self):
        barra = QFrame()
        barra.setObjectName("TopBar")
        barra.setFixedHeight(self.TOPBAR_ALTO)
        disposicion = QHBoxLayout(barra)
        disposicion.setContentsMargins(10, 0, 0, 0)
        disposicion.setSpacing(6)

        self.btn_toggle_sidebar = QPushButton("☰")
        self.btn_toggle_sidebar.setObjectName("MenuToggle")
        self.btn_toggle_sidebar.setFixedSize(36, 36)
        self.btn_toggle_sidebar.setCursor(Qt.PointingHandCursor)
        self.btn_toggle_sidebar.setToolTip("Mostrar/ocultar menú lateral")
        self.btn_toggle_sidebar.clicked.connect(self.toggle_sidebar)
        disposicion.addWidget(self.btn_toggle_sidebar)

        disposicion.addWidget(QLabel("🛡️ AnonimizaText Testing", objectName="TopBarTitle"))
        disposicion.addStretch()

        # Minimizar, maximizar y cerrar
        for texto, estilo, accion in (("—", "WinBtn", self.showMinimized),
                                      ("☐", "WinBtn", self._toggle_maximizar),
                                      ("✕", "WinBtnClose", self.close)):
            boton = QPushButton(texto, objectName=estilo)
            boton.setFixedSize(46, self.TOPBAR_ALTO)
            boton.clicked.connect(accion)
            disposicion.addWidget(boton)

        barra.mousePressEvent = self._topbar_press
        barra.mouseDoubleClickEvent = lambda evento: self._toggle_maximizar()
        self.topbar = barra
        return barra

    def _toggle_maximizar(self):
        if self.isMaximized():
            self.showNormal()
        else:
            self.showMaximized()

    def _topbar_press(self, evento):
        if evento.button() == Qt.LeftButton:
            self.windowHandle().startSystemMove()

    def changeEvent(self, evento):
        """Quita el marco azul al maximizar y lo restaura al volver."""
        if evento.type() == QEvent.WindowStateChange and hasattr(self, "frame_layout"):
            margen = 0 if self.isMaximized() else self.MARGEN_BORDE
            self.frame_layout.setContentsMargins(margen, margen, margen, margen)
        super().changeEvent(evento)

    def toggle_sidebar(self):
        destino = 0 if self.sidebar_visible else self.SIDEBAR_WIDTH
        self.sidebar.setMinimumWidth(0)

        self.anim_sidebar = QPropertyAnimation(self.sidebar, b"maximumWidth", self)
        self.anim_sidebar.setDuration(220)
        self.anim_sidebar.setEasingCurve(QEasingCurve.InOutCubic)
        self.anim_sidebar.setStartValue(self.sidebar.width())
        self.anim_sidebar.setEndValue(destino)
        self.anim_sidebar.start()

        self.sidebar_visible = not self.sidebar_visible

    # =========================================================
    # BARRA LATERAL
    # =========================================================
    def _build_sidebar(self):
        sidebar = QFrame()
        sidebar.setObjectName("Sidebar")
        self.sidebar = sidebar
        sidebar.setMaximumWidth(self.SIDEBAR_WIDTH)
        sidebar.setMinimumWidth(self.SIDEBAR_WIDTH)
        self.sidebar_visible = True

        disposicion = QVBoxLayout(sidebar)
        disposicion.setContentsMargins(15, 20, 15, 20)

        boton = QPushButton("Evaluación comparativa")
        boton.setObjectName("NavButtonActive")
        pixmap_boton = load_pixmap("doc_blanco.png", size=(16, 16))
        if pixmap_boton:
            boton.setIcon(QIcon(pixmap_boton))
            boton.setIconSize(QSize(16, 16))
        else:
            boton.setText("📊 Evaluación comparativa")
        disposicion.addWidget(boton)
        disposicion.addStretch()

        fila_titulo = QHBoxLayout()
        fila_titulo.setContentsMargins(0, 0, 0, 0)
        fila_titulo.setSpacing(6)

        etiqueta_icono = QLabel()
        pixmap_info = load_pixmap("icono_acerca_de.png", size=(16, 16))
        if pixmap_info:
            etiqueta_icono.setPixmap(pixmap_info)
        else:
            etiqueta_icono.setText("ℹ️")

        fila_titulo.addWidget(etiqueta_icono)
        fila_titulo.addWidget(QLabel("Acerca de", objectName="AboutTitle"))
        fila_titulo.addStretch()
        disposicion.addLayout(fila_titulo)

        acerca_de = QLabel(
            "AnonimizaText Testing<br>"
            "Evaluación comparativa de soluciones de anonimización de textos.<br>"
            "Versión 1.0 - Prototipo académico<br>"
            "Universidad Tecnológica ECOTEC<br>"
            "Facultad de Ingeniería, Arquitectura y Ciencias de la Naturaleza.<br><br>"
            "<b>Desarrollado por:</b><br>"
            "Tiffany Andrea Jordán Uquillas<br>"
            "Kevin Eduardo Valverde Mullo<br><br>"
            "<b>Tutor:</b> Mgtr. Otto Villa<br>"
            "Trabajo de grado - 2026"
        )
        acerca_de.setObjectName("AboutText")
        acerca_de.setWordWrap(True)
        disposicion.addWidget(acerca_de)
        return sidebar

    # =========================================================
    # CONTENIDO
    # =========================================================
    def _build_content(self):
        desplazable = QScrollArea()
        desplazable.setWidgetResizable(True)
        desplazable.setFrameShape(QFrame.NoFrame)

        contenido = QWidget()
        self.content_layout = QVBoxLayout(contenido)
        self.content_layout.setContentsMargins(30, 30, 30, 30)
        self.content_layout.setSpacing(20)

        self.content_layout.addLayout(self._build_title_row())

        self.build_section_1()
        self.build_section_2()
        self.build_section_3()
        self.build_section_4()
        self.build_section_5()

        self.content_layout.addStretch()
        desplazable.setWidget(contenido)
        return desplazable

    def _build_title_row(self):
        fila = QHBoxLayout()
        columna = QVBoxLayout()
        columna.addWidget(QLabel("Evaluación comparativa", objectName="MainTitle"))
        columna.addWidget(QLabel("Comparación de soluciones de anonimización de texto.",
                                 objectName="MainSubtitle"))
        fila.addLayout(columna)
        fila.addStretch()

        ALTO = 32

        self.btn_reset = QPushButton(" Restablecer campos", objectName="Secondary")
        self.btn_reset.setFixedHeight(ALTO)
        self.btn_reset.clicked.connect(self.restablecer_campos)

        pixmap_reset = load_pixmap("recargar.png", size=(16, 16))
        if pixmap_reset:
            self.btn_reset.setIcon(QIcon(pixmap_reset))
            self.btn_reset.setIconSize(QSize(16, 16))
        else:
            self.btn_reset.setText("🔄 Restablecer campos")
        fila.addWidget(self.btn_reset)

        ruta_local = os.path.join(ASSETS_DIR, "procesamiento_local.png").replace("\\", "/")
        if os.path.exists(ruta_local):
            html_local = (f'<img src="{ruta_local}" width="16" height="16" '
                          f'style="vertical-align: middle;"> Procesamiento local')
        else:
            html_local = "💻 Procesamiento local"
        insignia_local = QLabel(html_local, objectName="BadgeGreen")
        insignia_local.setFixedHeight(ALTO)
        insignia_local.setAlignment(Qt.AlignCenter)
        fila.addWidget(insignia_local)

        ruta_formatos = os.path.join(ASSETS_DIR, "doc_azul.png").replace("\\", "/")
        if os.path.exists(ruta_formatos):
            html_formatos = (f'<img src="{ruta_formatos}" width="16" height="16" '
                             f'style="vertical-align: middle;"> '
                             f'Formatos admitidos: PDF, DOCX, TXT, EML')
        else:
            html_formatos = "📄 Formatos admitidos: PDF, DOCX, TXT, EML"
        insignia_formatos = QLabel(html_formatos, objectName="BadgeBlue")
        insignia_formatos.setFixedHeight(ALTO)
        insignia_formatos.setAlignment(Qt.AlignCenter)
        fila.addWidget(insignia_formatos)

        return fila

    # =========================================================
    # SECCIÓN 1: Documentos originales
    # =========================================================
    def build_section_1(self):
        tarjeta = Card(1, "Documentos originales")

        fila = QHBoxLayout()
        fila.setSpacing(20)

        columna_carpeta, self.path_originales_input = create_folder_selector(
            "Ruta de documentos originales",
            self.settings.value("ruta_originales", "C:\\Evaluacion\\Originales"),
            "Examinar",
            self.browse_folder_originales,
            ruta_icono=os.path.join(ASSETS_DIR, "folder.png")
        )
        fila.addLayout(columna_carpeta, stretch=3)

        self.info_orig_formato = create_info_block("Formato", "-", "")
        self.info_orig_docs = create_info_block("Documentos", "-", "")
        self.info_orig_estado = create_info_block("Estado", "", "")
        self.info_orig_estado.setMinimumWidth(190)
        self.info_orig_estado.lbl_value.setText(
            self._html_icono("advertencia.png", "Por validar"))

        fila.addWidget(self.info_orig_formato)
        fila.addWidget(self.info_orig_docs)
        fila.addWidget(self.info_orig_estado)

        bloque_analisis, self.bar_orig, self.lbl_orig_percent = create_analysis_block()
        self.bar_orig.setValue(0)
        self.lbl_orig_percent.setText("0 % Verificado")
        fila.addWidget(bloque_analisis, stretch=2)

        tarjeta.add_layout(fila)
        boton_ver = QPushButton("Ver texto extraído", objectName="Secondary")
        boton_ver.setFixedWidth(190)
        boton_ver.clicked.connect(lambda: self._ver_texto("orig"))
        tarjeta.add_widget(boton_ver)
        self.card_orig = tarjeta
        self.content_layout.addWidget(tarjeta)

    # =========================================================
    # SECCIÓN 2: Anotaciones de referencia
    # =========================================================
    def build_section_2(self):
        tarjeta = Card(2, "Anotaciones de referencia")

        fila = QHBoxLayout()
        fila.setSpacing(20)

        columna_carpeta, self.path_anotados_input = create_folder_selector(
            "Ruta de documentos anotados",
            self.settings.value("ruta_anotados", "C:\\Evaluacion\\Anotados"),
            "Examinar",
            self.browse_folder_anotados,
            ruta_icono=os.path.join(ASSETS_DIR, "folder.png")
        )
        fila.addLayout(columna_carpeta, stretch=3)

        self.info_anot_formato = create_info_block("Formato", "", "")
        self.info_anot_docs = create_info_block("Documentos", "", "")
        self.info_anot_estado = create_info_block("Estado", "", "")
        self.info_anot_estado.setMinimumWidth(190)

        fila.addWidget(self.info_anot_formato)
        fila.addWidget(self.info_anot_docs)
        fila.addWidget(self.info_anot_estado)

        bloque_analisis, self.bar_anot, self.lbl_anot_percent = create_analysis_block()
        fila.addWidget(bloque_analisis, stretch=2)
        tarjeta.add_layout(fila)

        self.lbl_anot_alerta = QLabel("", objectName="WarningBox")
        self.lbl_anot_alerta.setWordWrap(True)
        self.lbl_anot_alerta.hide()
        tarjeta.add_widget(self.lbl_anot_alerta)

        boton_ver = QPushButton("Ver texto extraído", objectName="Secondary")
        boton_ver.setFixedWidth(190)
        boton_ver.clicked.connect(lambda: self._ver_texto("anot"))
        tarjeta.add_widget(boton_ver)
        self.card_anot = tarjeta
        self.content_layout.addWidget(tarjeta)
        self._anot_estado_inicial()

    # =========================================================
    # SECCIÓN 3: Soluciones a evaluar
    # =========================================================
    def build_section_3(self):
        tarjeta = Card(3, "Soluciones a evaluar")

        self.tabla_soluciones = create_table(
            ["Seleccionar", "Solución", "Creador", "Estado", "Acciones"], rows=0)
        tabla = self.tabla_soluciones
        tabla.setEditTriggers(QAbstractItemView.NoEditTriggers)
        tabla.setSelectionMode(QAbstractItemView.NoSelection)
        tabla.setFocusPolicy(Qt.NoFocus)
        tabla.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        tabla.verticalHeader().setDefaultSectionSize(self.ALTO_FILA_SOL)

        cabecera = tabla.horizontalHeader()
        cabecera.setSectionResizeMode(0, QHeaderView.Fixed)
        tabla.setColumnWidth(0, 100)
        cabecera.setSectionResizeMode(4, QHeaderView.Fixed)
        tabla.setColumnWidth(4, 360)

        tarjeta.add_widget(tabla)

        self.btn_add = QPushButton("➕ Añadir solución", objectName="Secondary")
        self.btn_add.setFixedWidth(170)
        self.btn_add.clicked.connect(self._añadir_solucion)
        tarjeta.add_widget(self.btn_add)

        self.card_soluciones = tarjeta
        self.content_layout.addWidget(tarjeta)
        self._cargar_tabla_soluciones()

    # =========================================================
    # SECCIÓN 4: Salida y ejecución
    # =========================================================
    def build_section_4(self):
        tarjeta = Card(4, "Salida y ejecución")

        selector_salida, self.path_salida_input = create_folder_selector(
            "Ruta de carpeta de salida",
            self.settings.value("ruta_salida", "C:\\Evaluacion\\Salida"),
            " Examinar",
            self.browse_folder,
            ruta_icono=os.path.join(ASSETS_DIR, "folder.png")
        )
        tarjeta.add_layout(selector_salida)

        tarjeta.add_widget(QLabel(
            "ℹ️ Se creará 1 subcarpeta por cada solución seleccionada dentro de la carpeta de salida.",
            objectName="InfoBox"
        ))

        # Resumen de parejas (aparece al iniciar la evaluación)
        self.lbl_resumen_eval = QLabel("", objectName="InfoBox")
        self.lbl_resumen_eval.setWordWrap(True)
        self.lbl_resumen_eval.hide()
        tarjeta.add_widget(self.lbl_resumen_eval)

        fila_progreso = QHBoxLayout()
        self.progress_bar = QProgressBar()
        self.progress_bar.setValue(0)
        self.progress_label = QLabel("0 / 0 · 0 %")
        fila_progreso.addWidget(self.progress_bar, stretch=1)
        fila_progreso.addWidget(self.progress_label)
        tarjeta.add_layout(fila_progreso)

        fila_acciones = QHBoxLayout()
        self.status_label = QLabel("🟢 Listo para iniciar", objectName="StatusLabel")
        fila_acciones.addWidget(self.status_label)
        fila_acciones.addStretch()

        self.btn_stop = QPushButton("⏹ Detener", objectName="Danger")
        self.btn_stop.setFixedHeight(38)
        self.btn_stop.clicked.connect(self.detener_evaluacion)
        self.btn_stop.hide()
        fila_acciones.addWidget(self.btn_stop)

        self.btn_start = QPushButton("▶ Iniciar evaluación", objectName="Primary")
        self.btn_start.setFixedHeight(38)
        self.btn_start.clicked.connect(self.iniciar_evaluacion)
        fila_acciones.addWidget(self.btn_start)

        tarjeta.add_layout(fila_acciones)
        self.content_layout.addWidget(tarjeta)

    # =========================================================
    # SECCIÓN 5: Resultados e informe
    # =========================================================
    def build_section_5(self):
        tarjeta = Card(5, "Resultados e informe")

        self.tabla_resultados = create_table(
            ["Solución", "Precision", "Recall", "F1-Score",
             "Tiempo de ejecución", "Estado"],
            rows=0
        )
        self.tabla_resultados.setMinimumHeight(150)
        tarjeta.add_widget(self.tabla_resultados)

        # Un botón "Palabras anonimizadas" por herramienta evaluada
        self.fila_botones_sol = QHBoxLayout()
        self.fila_botones_sol.addStretch()
        tarjeta.add_layout(self.fila_botones_sol)

        # Aviso de cambios en las carpetas (después de evaluar)
        self.lbl_cambio = QLabel("", objectName="WarningBox")
        self.lbl_cambio.setWordWrap(True)
        self.lbl_cambio.hide()
        tarjeta.add_widget(self.lbl_cambio)

        pie = QHBoxLayout()
        self.lbl_conclusion = QLabel(
            "ℹ️ Conclusión comparativa: pendiente de finalizar la evaluación.\n"
            "Aquí se mostrará la solución con mejor rendimiento según las métricas."
        )
        pie.addWidget(self.lbl_conclusion)
        pie.addStretch()

        columna_botones = QVBoxLayout()
        self.btn_exportar = QPushButton("⬇ Exportar resultados detallados",
                                        objectName="Secondary")
        self.btn_exportar.clicked.connect(self.exportar_resultados)
        self.btn_informe = QPushButton("📄 Generar informe", objectName="Secondary")
        self.btn_informe.clicked.connect(self.generar_informe)
        self.btn_abrir_salida = QPushButton("📂 Abrir carpeta de salida",
                                            objectName="Secondary")
        self.btn_abrir_salida.clicked.connect(self.abrir_carpeta_salida)
        for boton in (self.btn_exportar, self.btn_informe, self.btn_abrir_salida):
            columna_botones.addWidget(boton)
        pie.addLayout(columna_botones)

        tarjeta.add_layout(pie)
        self.content_layout.addWidget(tarjeta)

    # =========================================================
    # GESTIÓN DE SOLUCIONES (añadir / editar / eliminar / comprobar)
    # =========================================================
    def _buscar_solucion(self, id_solucion):
        return next((s for s in self.soluciones if s["id"] == id_solucion), None)

    def _ids_marcados(self):
        ids = set()
        for fila in range(self.tabla_soluciones.rowCount()):
            contenedor = self.tabla_soluciones.cellWidget(fila, 0)
            casilla = contenedor.findChild(QCheckBox) if contenedor else None
            item = self.tabla_soluciones.item(fila, 1)
            if casilla and casilla.isChecked() and item:
                ids.add(item.data(Qt.UserRole))
        return ids

    def _soluciones_seleccionadas(self):
        marcados = self._ids_marcados()
        return [s["id"] for s in self.soluciones if s["id"] in marcados]

    def _cargar_tabla_soluciones(self):
        tabla = self.tabla_soluciones
        marcados = self._ids_marcados()
        tabla.setRowCount(0)
        tabla.setRowCount(len(self.soluciones))

        for fila, solucion in enumerate(self.soluciones):
            id_solucion = solucion["id"]
            tabla.setCellWidget(fila, 0, create_centered_checkbox(id_solucion in marcados))

            item_nombre = QTableWidgetItem(solucion["nombre"])
            item_nombre.setData(Qt.UserRole, id_solucion)
            tabla.setItem(fila, 1, item_nombre)
            tabla.setItem(fila, 2, QTableWidgetItem(solucion.get("creador", "")))

            texto, tooltip = self.estados_sol.get(id_solucion, ("⚪ Sin comprobar", ""))
            item_estado = QTableWidgetItem(texto)
            item_estado.setToolTip(tooltip)
            tabla.setItem(fila, 3, item_estado)

            tabla.setCellWidget(fila, 4, create_actions_widget(
                partial(self._comprobar_solucion, id_solucion),
                partial(self._editar_solucion, id_solucion),
                partial(self._eliminar_solucion, id_solucion)))

        # La tabla ajusta su alto al número de filas
        alto_cabecera = tabla.horizontalHeader().height() or 32
        filas = max(len(self.soluciones), 1)
        tabla.setFixedHeight(max(alto_cabecera + filas * self.ALTO_FILA_SOL + 4, 90))

    def _set_estado(self, id_solucion, texto, tooltip=""):
        self.estados_sol[id_solucion] = (texto, tooltip)
        for fila in range(self.tabla_soluciones.rowCount()):
            item = self.tabla_soluciones.item(fila, 1)
            if item and item.data(Qt.UserRole) == id_solucion:
                estado = self.tabla_soluciones.item(fila, 3)
                estado.setText(texto)
                estado.setToolTip(tooltip)
                return

    def _añadir_solucion(self):
        dialogo = SolutionDialog(
            self, nombres_existentes=[s["nombre"] for s in self.soluciones])
        if dialogo.exec() == QDialog.Accepted:
            datos = dialogo.datos()
            datos["id"] = solution_store.nueva_id()
            self.soluciones.append(datos)
            solution_store.guardar(self.soluciones)
            self._cargar_tabla_soluciones()

    def _editar_solucion(self, id_solucion):
        solucion = self._buscar_solucion(id_solucion)
        if not solucion:
            return
        otros_nombres = [s["nombre"] for s in self.soluciones if s["id"] != id_solucion]
        dialogo = SolutionDialog(self, datos=solucion, nombres_existentes=otros_nombres)
        if dialogo.exec() == QDialog.Accepted:
            solucion.update(dialogo.datos())
            solution_store.guardar(self.soluciones)
            self.estados_sol.pop(id_solucion, None)     # vuelve a "Sin comprobar"
            self._cargar_tabla_soluciones()

    def _eliminar_solucion(self, id_solucion):
        solucion = self._buscar_solucion(id_solucion)
        if not solucion:
            return
        respuesta = QMessageBox.question(
            self, "Eliminar solución",
            f"¿Seguro que quieres eliminar «{solucion['nombre']}»?\n\n"
            "Se quitará de la lista y de tu configuración guardada. "
            "Para usarla de nuevo tendrás que añadirla otra vez.",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if respuesta != QMessageBox.Yes:
            return
        self.soluciones = [s for s in self.soluciones if s["id"] != id_solucion]
        solution_store.guardar(self.soluciones)
        self.estados_sol.pop(id_solucion, None)
        self._cargar_tabla_soluciones()

    def _comprobar_solucion(self, id_solucion):
        solucion = self._buscar_solucion(id_solucion)
        if not solucion or id_solucion in self.check_workers:
            return
        self._set_estado(id_solucion, "🟡 Comprobando...", "")

        hilo = CheckWorker(solucion)
        hilo.terminado.connect(self._on_comprobada)
        hilo.finished.connect(lambda i=id_solucion: self.check_workers.pop(i, None))
        self.check_workers[id_solucion] = hilo
        hilo.start()

    def _on_comprobada(self, id_solucion, ok, mensaje):
        solucion = self._buscar_solucion(id_solucion)
        nombre = solucion["nombre"] if solucion else id_solucion
        if ok:
            self._set_estado(id_solucion, "🟢 Inicializada", mensaje[:600])
            QMessageBox.information(
                self, f"Comprobación: {nombre}",
                "La solución se inicializó correctamente.\n\n" + mensaje)
        else:
            self._set_estado(id_solucion, "🔴 Error", mensaje[:600])
            QMessageBox.critical(self, f"Comprobación: {nombre}", mensaje)

    # =========================================================
    # UTILIDADES VISUALES
    # =========================================================
    def _html_icono(self, nombre_icono, texto, tamano=14):
        """Devuelve texto enriquecido con un ícono de assets/ al inicio."""
        ruta = os.path.join(ASSETS_DIR, nombre_icono).replace("\\", "/")
        if os.path.exists(ruta):
            return (f'<img src="{ruta}" width="{tamano}" height="{tamano}" '
                    f'style="vertical-align: middle;"> {texto}')
        return f"⚠ {texto}"

    def _item_con_icono(self, nombre_icono, texto):
        item = QTableWidgetItem(texto)
        pixmap = load_pixmap(nombre_icono, size=(16, 16))
        if pixmap:
            item.setIcon(QIcon(pixmap))
        item.setTextAlignment(Qt.AlignCenter)
        return item

    @staticmethod
    def _formato_tiempo(segundos):
        if segundos < 60:
            return f"{segundos:.1f} s"
        return f"{int(segundos // 60)} min {int(segundos % 60)} s"

    # =========================================================
    # ESCANEO Y VALIDACIÓN DE CARPETAS
    # =========================================================
    def _escanear_carpeta(self, ruta):
        """Lista de archivos compatibles, o None si no se pudo leer la carpeta."""
        if not ruta or not os.path.isdir(ruta):
            return None
        try:
            return [nombre for nombre in os.listdir(ruta)
                    if os.path.isfile(os.path.join(ruta, nombre))
                    and nombre.lower().endswith(self.EXT_SOPORTADAS)
                    and not nombre.startswith(("~$", "."))]   # temporales de Office y ocultos
        except OSError:
            return None

    @staticmethod
    def _stem(nombre):
        return os.path.splitext(nombre)[0].strip().lower()

    @staticmethod
    def _formatos_de(archivos):
        return ", ".join(sorted({os.path.splitext(a)[1][1:].upper() for a in archivos}))

    def _listar_nombres(self, nombres, max_mostrar=3):
        nombres = sorted(nombres)
        texto = ", ".join(nombres[:max_mostrar])
        if len(nombres) > max_mostrar:
            texto += f" y {len(nombres) - max_mostrar} más"
        return texto

    def _lista_html(self, nombres, max_mostrar=30):
        nombres = sorted(nombres)
        if not nombres:
            return "<i>ninguno</i>"
        html = "<br>".join(f"• {n}" for n in nombres[:max_mostrar])
        if len(nombres) > max_mostrar:
            html += f"<br>… y {len(nombres) - max_mostrar} más"
        return html

    def _analizar_carpeta_originales(self, ruta):
        archivos = self._escanear_carpeta(ruta)

        if archivos is None:
            formato, docs = "-", "-"
            estado = self._html_icono("error.png", "Error al obtener documentos")
            porcentaje = 0
        elif not archivos:
            formato, docs = "-", "0"
            estado = self._html_icono("error.png", "Sin documentos compatibles")
            porcentaje = 0
        else:
            formato = self._html_icono("doc_azul.png", self._formatos_de(archivos))
            docs = self._html_icono("doc_azul.png", str(len(archivos)))
            estado = self._html_icono("validado.png", "Validado")
            porcentaje = 100

        self.info_orig_formato.lbl_value.setText(formato)
        self.info_orig_docs.lbl_value.setText(docs)
        self.info_orig_estado.lbl_value.setText(estado)
        self.bar_orig.setValue(porcentaje)
        self.lbl_orig_percent.setText(f"{porcentaje} % Verificado")

        self._validar_anotaciones()

    def _anot_estado_inicial(self):
        self.info_anot_formato.lbl_value.setText("-")
        self.info_anot_docs.lbl_value.setText("-")
        self.info_anot_estado.lbl_value.setText(
            self._html_icono("advertencia.png", "Por validar"))
        self.bar_anot.setValue(0)
        self.lbl_anot_percent.setText("0 % Emparejado")
        self.lbl_anot_alerta.hide()

    def _anot_error(self, icono, mensaje):
        self.info_anot_formato.lbl_value.setText("-")
        self.info_anot_docs.lbl_value.setText("-")
        self.info_anot_estado.lbl_value.setText(self._html_icono(icono, mensaje))
        self.bar_anot.setValue(0)
        self.lbl_anot_percent.setText("0 % Emparejado")
        self.lbl_anot_alerta.hide()

    def _validar_anotaciones(self):
        """Compara los nombres de anotados con los originales y actualiza la sección 2."""
        if not self.anot_seleccionada:
            self._anot_estado_inicial()
            return

        anotados = self._escanear_carpeta(self.path_anotados_input.text().strip())
        if anotados is None:
            self._anot_error("error.png", "Error al obtener documentos")
            return
        if not anotados:
            self._anot_error("error.png", "Sin documentos compatibles")
            return

        self.info_anot_formato.lbl_value.setText(
            self._html_icono("doc_azul.png", self._formatos_de(anotados)))
        self.info_anot_docs.lbl_value.setText(
            self._html_icono("doc_azul.png", str(len(anotados))))

        originales = self._escanear_carpeta(self.path_originales_input.text().strip())
        if not originales:
            self.info_anot_estado.lbl_value.setText(
                self._html_icono("advertencia.png", "Sin originales para comparar"))
            self.bar_anot.setValue(0)
            self.lbl_anot_percent.setText("0 % Emparejado")
            self.lbl_anot_alerta.setText(
                "⚠️ Selecciona primero una carpeta de documentos originales válida "
                "para validar las parejas.")
            self.lbl_anot_alerta.show()
            return

        # Se empareja por nombre sin extensión
        por_original = {self._stem(a): a for a in originales}
        por_anotado = {self._stem(a): a for a in anotados}
        comunes = por_original.keys() & por_anotado.keys()
        sin_anotacion = [por_original[k] for k in por_original.keys() - por_anotado.keys()]
        sin_original = [por_anotado[k] for k in por_anotado.keys() - por_original.keys()]

        if not comunes:
            self._anot_error("error.png", "Sin coincidencias")
            self.info_anot_formato.lbl_value.setText(
                self._html_icono("doc_azul.png", self._formatos_de(anotados)))
            self.info_anot_docs.lbl_value.setText(
                self._html_icono("doc_azul.png", str(len(anotados))))
            self.lbl_anot_alerta.setText(
                "⚠️ Ningún nombre de anotación coincide con los documentos originales.")
            self.lbl_anot_alerta.show()
            return

        total_nombres = len(por_original.keys() | por_anotado.keys())
        porcentaje = round(len(comunes) / total_nombres * 100)
        self.bar_anot.setValue(porcentaje)
        self.lbl_anot_percent.setText(
            f"{porcentaje} % Emparejado ({len(comunes)}/{total_nombres})")

        if not sin_anotacion and not sin_original:
            self.info_anot_estado.lbl_value.setText(
                self._html_icono("validado.png", "Validado"))
            self.lbl_anot_alerta.hide()
            return

        self.info_anot_estado.lbl_value.setText(
            self._html_icono("advertencia.png", "Validado parcialmente"))
        avisos = []
        if sin_anotacion:
            n = len(sin_anotacion)
            avisos.append(
                f"⚠️ {n} documento{'s' if n > 1 else ''} original{'es' if n > 1 else ''} "
                f"sin anotación: {self._listar_nombres(sin_anotacion)}.")
        if sin_original:
            n = len(sin_original)
            avisos.append(
                f"⚠️ {n} anotación{'es' if n > 1 else ''} sin documento original "
                f"(de más respecto a originales): {self._listar_nombres(sin_original)}.")
        self.lbl_anot_alerta.setText("\n".join(avisos))
        self.lbl_anot_alerta.show()

    def _ver_texto(self, tipo):
        if tipo == "orig":
            ruta = self.path_originales_input.text().strip()
            titulo = "Texto extraído: documentos originales"
        else:
            ruta = self.path_anotados_input.text().strip()
            titulo = "Anotaciones de referencia"

        archivos = self._escanear_carpeta(ruta)
        if not archivos:
            QMessageBox.information(
                self, "Sin documentos",
                "Selecciona una carpeta con documentos compatibles (PDF, DOCX, TXT o EML).")
            return

        if tipo == "anot":
            self.ver_anotaciones(ruta, sorted(archivos))
            return
        TextPreviewDialog(self, titulo, ruta, sorted(archivos)).exec()

    # =========================================================
    # SELECCIÓN DE CARPETAS
    # =========================================================
    def browse_folder(self, campo_texto):
        """Selector genérico (carpeta de salida)."""
        carpeta = QFileDialog.getExistingDirectory(self, "Seleccionar carpeta")
        if carpeta:
            campo_texto.setText(carpeta)

    def browse_folder_originales(self, campo_texto):
        carpeta = QFileDialog.getExistingDirectory(self, "Seleccionar carpeta")
        if carpeta:
            campo_texto.setText(carpeta)
            self.orig_seleccionada = True
            self._descartar_resultado_previo()
            self._analizar_carpeta_originales(carpeta)
            self._vigilar_carpetas()

    def browse_folder_anotados(self, campo_texto):
        carpeta = QFileDialog.getExistingDirectory(self, "Seleccionar carpeta")
        if carpeta:
            campo_texto.setText(carpeta)
            self.anot_seleccionada = True
            self._descartar_resultado_previo()
            self._validar_anotaciones()
            self._vigilar_carpetas()

    def _descartar_resultado_previo(self):
        """Al elegir otra carpeta, deja de comparar contra la evaluación anterior."""
        self.hay_resultado = False
        self.lbl_cambio.hide()
        self.lbl_cambio.setToolTip("")

    # =========================================================
    # VIGILANCIA AUTOMÁTICA DE LAS CARPETAS
    # =========================================================
    def _vigilar_carpetas(self):
        """Observa las carpetas seleccionadas (no durante la evaluación)."""
        rutas = self.watcher.directories()
        if rutas:
            self.watcher.removePaths(rutas)
        if self.evaluando:
            return
        candidatas = []
        if self.orig_seleccionada:
            candidatas.append(self.path_originales_input.text().strip())
        if self.anot_seleccionada:
            candidatas.append(self.path_anotados_input.text().strip())
        for ruta in candidatas:
            if os.path.isdir(ruta):
                self.watcher.addPath(ruta)

    def _on_carpeta_cambio(self, ruta):
        if not self.evaluando:
            self.timer_refresco.start()      # se espera un poco antes de refrescar

    def _refrescar_carpetas(self):
        if self.evaluando:
            return
        if self.hay_resultado:
            # El resultado no se toca: solo se avisa de los cambios
            self._verificar_cambios_post_evaluacion()
        elif self.orig_seleccionada:
            self._analizar_carpeta_originales(self.path_originales_input.text().strip())
        else:
            self._validar_anotaciones()
        self._vigilar_carpetas()

    def _verificar_cambios_post_evaluacion(self):
        """Compara las carpetas actuales con lo que se evaluó y avisa si cambiaron."""
        evaluados_orig, evaluados_anot = set(self.snapshot_orig), set(self.snapshot_anot)
        actuales_orig = set(self._escanear_carpeta(self.path_originales_input.text().strip()) or [])
        actuales_anot = (set(self._escanear_carpeta(self.path_anotados_input.text().strip()) or [])
                         if self.anot_seleccionada else set())

        añadidos_orig, eliminados_orig = actuales_orig - evaluados_orig, evaluados_orig - actuales_orig
        añadidos_anot, eliminados_anot = actuales_anot - evaluados_anot, evaluados_anot - actuales_anot

        if not (añadidos_orig or eliminados_orig or añadidos_anot or eliminados_anot):
            self.lbl_cambio.hide()
            self.lbl_cambio.setToolTip("")
            return

        def resumen(titulo, añadidos, eliminados):
            partes = []
            if añadidos:
                partes.append(f"{len(añadidos)} añadido(s): {self._listar_nombres(añadidos)}")
            if eliminados:
                partes.append(f"{len(eliminados)} eliminado(s): {self._listar_nombres(eliminados)}")
            return f"{titulo}: " + "; ".join(partes) + "." if partes else ""

        lineas = [linea for linea in (resumen("Originales", añadidos_orig, eliminados_orig),
                                      resumen("Anotaciones", añadidos_anot, eliminados_anot))
                  if linea]
        self.lbl_cambio.setText(
            "⚠️ Hubo cambios en las carpetas después de la evaluación.\n"
            + "\n".join(lineas)
            + "\nLos resultados mostrados corresponden a lo que se evaluó al iniciar. "
              "Pasa el cursor para ver el detalle.")

        nombres_anotados = {self._stem(a) for a in evaluados_anot}
        pares = [o for o in evaluados_orig if self._stem(o) in nombres_anotados]
        self.lbl_cambio.setToolTip(
            f"<b>Originales añadidos ({len(añadidos_orig)}):</b><br>{self._lista_html(añadidos_orig)}<br><br>"
            f"<b>Originales eliminados ({len(eliminados_orig)}):</b><br>{self._lista_html(eliminados_orig)}<br><br>"
            f"<b>Anotaciones añadidas ({len(añadidos_anot)}):</b><br>{self._lista_html(añadidos_anot)}<br><br>"
            f"<b>Anotaciones eliminadas ({len(eliminados_anot)}):</b><br>{self._lista_html(eliminados_anot)}<br><br>"
            f"<b>Originales evaluados ({len(evaluados_orig)}):</b><br>{self._lista_html(evaluados_orig)}<br><br>"
            f"<b>Pares evaluados ({len(pares)}):</b><br>{self._lista_html(pares)}"
        )
        self.lbl_cambio.show()

    # =========================================================
    # RESTABLECER
    # =========================================================
    def restablecer_campos(self):
        if self.evaluando:
            return

        self.timer_refresco.stop()

        rutas_por_defecto = {
            "ruta_originales": "C:\\Evaluacion\\Originales",
            "ruta_anotados": "C:\\Evaluacion\\Anotados",
            "ruta_salida": "C:\\Evaluacion\\Salida",
        }
        self.path_originales_input.setText(rutas_por_defecto["ruta_originales"])
        self.path_anotados_input.setText(rutas_por_defecto["ruta_anotados"])
        self.path_salida_input.setText(rutas_por_defecto["ruta_salida"])
        for clave, valor in rutas_por_defecto.items():
            self.settings.setValue(clave, valor)

        self.hay_resultado = False
        self.snapshot_orig, self.snapshot_anot = [], []
        self.acumulado = {}
        self.detalle = {}
        self.n_evaluables = 0
        self.advertencias = []
        self.lbl_cambio.hide()
        self.lbl_cambio.setToolTip("")

        # --- Sección 1 ---
        self.orig_seleccionada = False
        self.info_orig_formato.lbl_value.setText("-")
        self.info_orig_docs.lbl_value.setText("-")
        self.info_orig_estado.lbl_value.setText(
            self._html_icono("advertencia.png", "Por validar"))
        self.bar_orig.setValue(0)
        self.lbl_orig_percent.setText("0 % Verificado")

        # --- Sección 2 ---
        self.anot_seleccionada = False
        self._anot_estado_inicial()

        # --- Sección 3: desmarcar todas las soluciones ---
        for fila in range(self.tabla_soluciones.rowCount()):
            contenedor = self.tabla_soluciones.cellWidget(fila, 0)
            casilla = contenedor.findChild(QCheckBox) if contenedor else None
            if casilla:
                casilla.setChecked(False)

        # --- Sección 4 ---
        self.btn_start.setEnabled(True)
        self.btn_start.setText("▶ Iniciar evaluación")
        self.btn_stop.hide()
        self.progress_bar.setValue(0)
        self.progress_label.setText("0 / 0 · 0 %")
        self.status_label.setText("🟢 Listo para iniciar")
        self.lbl_resumen_eval.hide()

        # --- Sección 5: tabla con filas vacías ---
        self._limpiar_botones_palabras()
        FILAS_VACIAS = 3
        self.tabla_resultados.setRowCount(FILAS_VACIAS)
        for fila in range(FILAS_VACIAS):
            for columna in range(5):
                item = QTableWidgetItem("-")
                item.setTextAlignment(Qt.AlignCenter)
                self.tabla_resultados.setItem(fila, columna, item)
            self.tabla_resultados.setItem(
                fila, 5, self._item_con_icono("advertencia.png", "Por validar"))

        self.lbl_conclusion.setText(
            "ℹ️ Conclusión comparativa: pendiente de finalizar la evaluación.\n"
            "Aquí se mostrará la solución con mejor rendimiento según las métricas."
        )

        self._vigilar_carpetas()

    # =========================================================
    # EVALUACIÓN (ProcessWorker)
    # =========================================================
    def _bloquear_ui(self, bloquear):
        self.card_orig.setEnabled(not bloquear)
        self.card_anot.setEnabled(not bloquear)
        self.card_soluciones.setEnabled(not bloquear)
        self.btn_reset.setEnabled(not bloquear)

    def iniciar_evaluacion(self):
        if self.evaluando:
            return

        ruta_orig = self.path_originales_input.text().strip()
        ruta_anot = self.path_anotados_input.text().strip()
        ruta_salida = self.path_salida_input.text().strip()

        # --- Validaciones ---
        if not self.anot_seleccionada:
            QMessageBox.warning(
                self, "Aviso",
                "Selecciona la carpeta de documentos anotados: la evaluación "
                "se hace por parejas original-anotación.")
            return
        if self._escanear_carpeta(ruta_orig) is None:
            QMessageBox.warning(self, "Aviso", "Selecciona una carpeta de documentos originales válida.")
            return
        if not ruta_salida:
            QMessageBox.warning(self, "Aviso", "Selecciona una carpeta de salida.")
            return
        ids_seleccionados = self._soluciones_seleccionadas()
        if not ids_seleccionados:
            QMessageBox.warning(self, "Aviso", "Selecciona al menos una solución.")
            return
        if self.check_workers:
            QMessageBox.information(self, "Aviso", "Espera a que terminen las comprobaciones de soluciones en curso.")
            return

        # --- Se actualizan los números con la carpeta tal como está ahora ---
        self.hay_resultado = False
        self._analizar_carpeta_originales(ruta_orig)

        # --- Se congela la lista de documentos ---
        self.snapshot_orig = self._escanear_carpeta(ruta_orig) or []
        if not self.snapshot_orig:
            QMessageBox.warning(self, "Aviso", "La carpeta de originales no tiene documentos compatibles.")
            return
        self.snapshot_anot = self._escanear_carpeta(ruta_anot) or []

        archivos_orig = [os.path.join(ruta_orig, f) for f in self.snapshot_orig]
        archivos_anot = [os.path.join(ruta_anot, f) for f in self.snapshot_anot]

        # --- Se guardan las rutas ---
        self.settings.setValue("ruta_originales", ruta_orig)
        self.settings.setValue("ruta_anotados", ruta_anot)
        self.settings.setValue("ruta_salida", ruta_salida)

        # --- Estado de ejecución ---
        self.evaluando = True
        self.acumulado = {}
        self.detalle = {}
        self.n_evaluables = 0
        self.advertencias = []
        self.fecha_inicio = datetime.now()
        self.fecha_fin = None
        self.rutas_eval = {"orig": ruta_orig, "anot": ruta_anot, "sal": ruta_salida}
        self._vigilar_carpetas()            # apaga la vigilancia mientras se evalúa
        self._bloquear_ui(True)
        self.lbl_cambio.hide()
        self.lbl_resumen_eval.hide()
        self._limpiar_botones_palabras()
        self.tabla_resultados.setRowCount(0)

        self.btn_start.setEnabled(False)
        self.btn_start.setText("⏳ Procesando...")
        self.btn_stop.setEnabled(True)
        self.btn_stop.show()
        self.status_label.setText("🟡 Procesando...")
        self.progress_bar.setValue(0)
        self.progress_label.setText("0 / 0 · 0 %")

        # --- Se lanza el hilo ---
        self.worker = ProcessWorker(ruta_salida, ids_seleccionados,
                                    archivos_orig, archivos_anot)
        self.worker.progreso_actualizado.connect(self._on_progreso)
        self.worker.resultado_listo.connect(self._on_resultado)
        self.worker.detalle_listo.connect(self._on_detalle)
        self.worker.resumen.connect(self._on_resumen)
        self.worker.advertencia.connect(self._on_advertencia)
        self.worker.error_ocurrido.connect(self._on_error)
        self.worker.cancelado.connect(lambda: self._cerrar_ejecucion("cancelada"))
        self.worker.finalizado.connect(lambda: self._cerrar_ejecucion("ok"))
        self.worker.start()

    def detener_evaluacion(self):
        if self.worker and self.worker.isRunning():
            self.btn_stop.setEnabled(False)
            self.status_label.setText("🟡 Deteniendo...")
            self.worker.requestInterruption()

    def _on_progreso(self, actual, total):
        porcentaje = int(actual / total * 100) if total else 0
        self.progress_bar.setValue(porcentaje)
        self.progress_label.setText(f"{actual} / {total} · {porcentaje} %")

    def _on_resumen(self, resumen):
        """Mensaje al iniciar: parejas que se evalúan y las que se excluyen."""
        n_evaluables = resumen["evaluables"]
        n_sin_marcas = len(resumen["pareja_sin_marcas"])
        n_sin_pareja = len(resumen["sin_pareja"])
        n_sin_texto = len(resumen["sin_texto"])
        self.n_evaluables = n_evaluables
        self.resumen_eval = resumen

        lineas = [f"📋 Se evaluarán {n_evaluables} pareja(s) original–anotación."]
        if resumen["con_pareja"]:
            lineas.append(
                f"{resumen['con_pareja']} archivo(s) tuvieron pareja de anotaciones; "
                f"{n_sin_marcas} no tenían ninguna palabra marcada, por lo que quedaron "
                f"{n_evaluables} y se excluyeron {n_sin_marcas}.")
        if n_sin_pareja:
            lineas.append(f"{n_sin_pareja} original(es) sin archivo de anotaciones también se excluyeron.")
        if n_sin_texto:
            lineas.append(f"{n_sin_texto} original(es) sin texto extraíble se excluyeron.")
        self.lbl_resumen_eval.setText("\n".join(lineas))
        self.lbl_resumen_eval.setToolTip(
            f"<b>Con pareja sin palabras marcadas ({n_sin_marcas}):</b><br>{self._lista_html(resumen['pareja_sin_marcas'])}<br><br>"
            f"<b>Sin pareja de anotaciones ({n_sin_pareja}):</b><br>{self._lista_html(resumen['sin_pareja'])}<br><br>"
            f"<b>Sin texto extraíble ({n_sin_texto}):</b><br>{self._lista_html(resumen['sin_texto'])}")
        self.lbl_resumen_eval.show()

    def _on_detalle(self, solucion, archivo, detalle):
        self.detalle.setdefault(solucion, {})[archivo] = detalle

    # --- Botones "Palabras anonimizadas" (uno por herramienta) ---
    def _agregar_boton_palabras(self, solucion):
        boton = QPushButton(f"🔎 Palabras anonimizadas: {solucion}", objectName="Secondary")
        boton.setFixedHeight(32)
        boton.clicked.connect(partial(self._ver_palabras, solucion))
        # Se inserta antes del espacio flexible que está al final
        self.fila_botones_sol.insertWidget(self.fila_botones_sol.count() - 1, boton)

    def _limpiar_botones_palabras(self):
        if self.fila_botones_sol is None:
            return
        while self.fila_botones_sol.count() > 1:
            item = self.fila_botones_sol.takeAt(0)
            if item.widget():
                item.widget().deleteLater()

    def _ver_palabras(self, solucion):
        datos = self.detalle.get(solucion, {})
        filas = []
        n_detectadas = n_omitidas = 0
        for archivo in sorted(datos):
            detalle_doc = datos[archivo]
            for deteccion in detalle_doc["detecciones"]:
                n_detectadas += 1
                estado = ("Detectada (anotada)" if deteccion["anotada"]
                          else "Detectada (no anotada)")
                filas.append((archivo, estado, deteccion["original"],
                              deteccion["reemplazo"], str(deteccion["aplicado"])))
            for texto in detalle_doc["no_detectadas"]:
                n_omitidas += 1
                filas.append((archivo, "Anotada no detectada", texto, "", ""))

        dialogo = QDialog(self)
        dialogo.setWindowTitle(f"Palabras anonimizadas · {solucion}")
        dialogo.resize(980, 600)
        disposicion = QVBoxLayout(dialogo)
        disposicion.addWidget(QLabel(
            f"{len(datos)} documento(s) · {n_detectadas} cambio(s) detectado(s) · "
            f"{n_omitidas} palabra(s) anotada(s) no detectada(s)"))

        tabla = QTableWidget(len(filas), 5)
        tabla.setHorizontalHeaderLabels(
            ["Documento", "Estado", "Palabra original", "Reemplazo", "Veces aplicado"])
        tabla.setEditTriggers(QAbstractItemView.NoEditTriggers)
        tabla.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        colores = {"Detectada (anotada)": "#e6f4ea",
                   "Detectada (no anotada)": "#fff4e0",
                   "Anotada no detectada": "#fde8e8"}
        for numero_fila, fila in enumerate(filas):
            for columna, valor in enumerate(fila):
                item = QTableWidgetItem(valor)
                item.setBackground(QColor(colores[fila[1]]))
                item.setForeground(QColor("#222222"))
                tabla.setItem(numero_fila, columna, item)
        disposicion.addWidget(tabla)
        dialogo.exec()

    # --- Resultados ---
    def _on_resultado(self, solucion, metricas, segundos):
        if solucion not in self.acumulado:
            self._agregar_boton_palabras(solucion)
        acumulado = self.acumulado.setdefault(
            solucion, {"tp": 0, "fp": 0, "fn": 0, "t": 0.0, "docs": 0, "parciales": 0})
        acumulado["t"] += segundos
        acumulado["docs"] += 1
        acumulado["tp"] += int(metricas.get("tp", 0))
        acumulado["fp"] += int(metricas.get("fp", 0))
        acumulado["fn"] += int(metricas.get("fn", 0))
        acumulado["parciales"] += int(metricas.get("parciales", 0))
        self._poblar_resultados(en_curso=True)

    def _poblar_resultados(self, parcial=False, en_curso=False):
        filas = []
        for nombre, acumulado in self.acumulado.items():
            precision, recall, f1 = calcular_prf(
                acumulado["tp"], acumulado["fp"], acumulado["fn"])
            if en_curso:
                estado = "⏳ En curso"
            elif parcial:
                estado = "⏹ Parcial"
            else:
                estado = "✔ Completado"
            filas.append((nombre, precision, recall, f1, acumulado["t"], estado))

        self.tabla_resultados.setRowCount(len(filas))
        for numero_fila, (nombre, precision, recall, f1, tiempo, estado) in enumerate(filas):
            valores = (nombre, f"{precision:.3f}", f"{recall:.3f}", f"{f1:.3f}",
                       self._formato_tiempo(tiempo), estado)
            for columna, valor in enumerate(valores):
                item = QTableWidgetItem(valor)
                if columna > 0:
                    item.setTextAlignment(Qt.AlignCenter)
                self.tabla_resultados.setItem(numero_fila, columna, item)

        if filas and not en_curso:
            mejor = max(filas, key=lambda fila: fila[3])    # mayor F1-Score
            sufijo = " (resultados parciales: evaluación detenida)" if parcial else ""
            self.lbl_conclusion.setText(
                f"ℹ️ Conclusión comparativa: {mejor[0]} obtuvo el mayor F1-Score "
                f"({mejor[3]:.3f}){sufijo}.\n"
                "Revisa Precision, Recall y el tiempo de ejecución para el análisis completo."
            )

    def _on_advertencia(self, mensaje):
        self.advertencias.append(mensaje)
        QMessageBox.warning(self, "Aviso de la evaluación", mensaje)

    def _on_error(self, mensaje):
        QMessageBox.critical(self, "Error", mensaje)
        self._cerrar_ejecucion("error")

    def _cerrar_ejecucion(self, estado):
        """estado: 'ok' | 'cancelada' | 'error'. Deja el resultado fijo."""
        if not self.evaluando:
            return
        self.evaluando = False
        self.fecha_fin = datetime.now()
        self._bloquear_ui(False)
        self.btn_start.setEnabled(True)
        self.btn_start.setText("▶ Iniciar evaluación")
        self.btn_stop.hide()

        n = self.n_evaluables
        if estado == "ok":
            self.status_label.setText(f"🟢 Evaluación completada ({n} parejas evaluadas)")
        elif estado == "cancelada":
            self.status_label.setText(f"🟡 Evaluación detenida ({n} parejas en la ejecución)")
        else:
            self.status_label.setText("🔴 Error en la evaluación")

        self._poblar_resultados(parcial=(estado != "ok"))

        # Solo las evaluaciones completas se guardan para compararlas en informes futuros
        if estado == "ok":
            for nombre, acumulado in self.acumulado.items():
                guardar_historial(nombre, acumulado["tp"], acumulado["fp"],
                                  acumulado["fn"], acumulado["t"], acumulado["docs"])

        self.hay_resultado = bool(self.acumulado) or estado == "ok"
        self._verificar_cambios_post_evaluacion()   # cambios ocurridos durante la ejecución
        self._vigilar_carpetas()                    # sigue vigilando solo para avisar

    # =========================================================
    # EXPORTAR EXCEL E INFORME PDF
    # =========================================================
    def _datos_reporte(self):
        creadores = {s["nombre"]: s.get("creador", "") for s in self.soluciones}
        soluciones = []
        for nombre, acumulado in self.acumulado.items():
            precision, recall, f1 = calcular_prf(
                acumulado["tp"], acumulado["fp"], acumulado["fn"])
            docs = acumulado["docs"]
            soluciones.append({
                "nombre": nombre,
                "creador": creadores.get(nombre, ""),
                "tp": acumulado["tp"], "fp": acumulado["fp"], "fn": acumulado["fn"],
                "parciales": acumulado.get("parciales", 0),
                "precision": precision, "recall": recall, "f1": f1,
                "tiempo_total": acumulado["t"],
                "tiempo_medio": (acumulado["t"] / docs) if docs else 0.0,
                "docs": docs,
                "detalle": self.detalle.get(nombre, {}),
            })
        excluidos = self.resumen_eval
        return {
            "fecha_inicio": self.fecha_inicio or datetime.now(),
            "fecha_fin": self.fecha_fin or datetime.now(),
            "n_evaluables": self.n_evaluables,
            "n_originales": len(self.snapshot_orig),
            "entidades": excluidos.get("entidades", 0),
            "ruta_orig": self.rutas_eval.get("orig", ""),
            "ruta_anot": self.rutas_eval.get("anot", ""),
            "ruta_sal": self.rutas_eval.get("sal", ""),
            "excluidos": {
                "pareja_sin_marcas": excluidos.get("pareja_sin_marcas", []),
                "sin_pareja": excluidos.get("sin_pareja", []),
                "sin_texto": excluidos.get("sin_texto", []),
            },
            "soluciones": soluciones,
            "historial": cargar_historial(),
            "advertencias": list(self.advertencias),
        }

    def _hay_resultados_para_exportar(self):
        if self.evaluando:
            QMessageBox.information(self, "Aviso", "Espera a que termine la evaluación.")
            return False
        if not self.acumulado:
            QMessageBox.information(
                self, "Sin resultados",
                "Primero ejecuta una evaluación para poder generar este archivo.")
            return False
        return True

    def _guardar_archivo(self, titulo, nombre_sugerido, filtro, extension, funcion):
        carpeta = self.rutas_eval.get("sal") or self.path_salida_input.text().strip()
        sugerido = os.path.join(carpeta, nombre_sugerido) if carpeta else nombre_sugerido
        ruta, _ = QFileDialog.getSaveFileName(self, titulo, sugerido, filtro)
        if not ruta:
            return
        if not ruta.lower().endswith(extension):
            ruta += extension
        try:
            funcion(ruta, self._datos_reporte())
        except ImportError as error:
            libreria = "openpyxl" if extension == ".xlsx" else "reportlab"
            QMessageBox.critical(
                self, "Falta una librería",
                f"No se pudo generar el archivo: {error}\n\n"
                f"Instálala con:\npython -m pip install {libreria}")
            return
        except PermissionError:
            QMessageBox.critical(
                self, "No se pudo guardar",
                "El archivo está abierto en otro programa o no tienes permiso.\n"
                "Ciérralo o elige otro nombre.")
            return
        except Exception as error:
            QMessageBox.critical(self, "Error", f"No se pudo generar el archivo:\n{error}")
            return
        QMessageBox.information(self, "Archivo generado", f"Se guardó en:\n{ruta}")
        QDesktopServices.openUrl(QUrl.fromLocalFile(ruta))

    def exportar_resultados(self):
        if not self._hay_resultados_para_exportar():
            return
        fecha = (self.fecha_fin or datetime.now()).strftime("%Y-%m-%d")
        self._guardar_archivo(
            "Exportar resultados detallados",
            f"Resultados_detallados_{fecha}.xlsx",
            "Excel (*.xlsx)", ".xlsx", exportar_excel)

    def generar_informe(self):
        if not self._hay_resultados_para_exportar():
            return
        fecha = (self.fecha_fin or datetime.now()).strftime("%Y-%m-%d")
        self._guardar_archivo(
            "Generar informe",
            f"Informe_evaluacion_comparativa_{fecha}.pdf",
            "PDF (*.pdf)", ".pdf", generar_pdf)

    # =========================================================
    # ABRIR CARPETA DE SALIDA
    # =========================================================
    def abrir_carpeta_salida(self):
        ruta = self.path_salida_input.text().strip()
        if not ruta:
            QMessageBox.warning(self, "Aviso", "Selecciona una carpeta de salida.")
            return
        if not os.path.isdir(ruta):
            respuesta = QMessageBox.question(
                self, "Carpeta no encontrada",
                f"La carpeta no existe:\n{ruta}\n\n¿Deseas crearla?"
            )
            if respuesta != QMessageBox.Yes:
                return
            try:
                os.makedirs(ruta, exist_ok=True)
            except OSError as error:
                QMessageBox.critical(self, "Error", f"No se pudo crear la carpeta:\n{error}")
                return
        QDesktopServices.openUrl(QUrl.fromLocalFile(ruta))

    def closeEvent(self, evento):
        self.timer_refresco.stop()
        if self.worker and self.worker.isRunning():
            self.worker.requestInterruption()
            self.worker.wait(3000)
        for hilo in list(self.check_workers.values()):
            hilo.wait(3000)
        self.settings.setValue("ruta_originales", self.path_originales_input.text())
        self.settings.setValue("ruta_anotados", self.path_anotados_input.text())
        self.settings.setValue("ruta_salida", self.path_salida_input.text())
        super().closeEvent(evento)

    # =========================================================
    # REDIMENSIONAR DESDE LOS BORDES (ventana sin marco)
    # =========================================================
    def _borde(self, posicion):
        margen, ancho, alto = self.MARGEN_BORDE, self.width(), self.height()
        bordes = Qt.Edges()
        if posicion.x() <= margen:
            bordes |= Qt.LeftEdge
        if posicion.x() >= ancho - margen:
            bordes |= Qt.RightEdge
        if posicion.y() <= margen:
            bordes |= Qt.TopEdge
        if posicion.y() >= alto - margen:
            bordes |= Qt.BottomEdge
        return bordes

    def mouseMoveEvent(self, evento):
        if not self.isMaximized():
            bordes = self._borde(evento.position().toPoint())
            if bordes in (Qt.LeftEdge, Qt.RightEdge):
                self.setCursor(Qt.SizeHorCursor)
            elif bordes in (Qt.TopEdge, Qt.BottomEdge):
                self.setCursor(Qt.SizeVerCursor)
            elif bordes in (Qt.LeftEdge | Qt.TopEdge, Qt.RightEdge | Qt.BottomEdge):
                self.setCursor(Qt.SizeFDiagCursor)
            elif bordes in (Qt.RightEdge | Qt.TopEdge, Qt.LeftEdge | Qt.BottomEdge):
                self.setCursor(Qt.SizeBDiagCursor)
            else:
                self.unsetCursor()
        super().mouseMoveEvent(evento)

    def mousePressEvent(self, evento):
        if evento.button() == Qt.LeftButton and not self.isMaximized():
            bordes = self._borde(evento.position().toPoint())
            if bordes:
                self.windowHandle().startSystemResize(bordes)
                return
        super().mousePressEvent(evento)

    # =========================================================
    # VER ANOTACIONES DE REFERENCIA (solo palabras marcadas)
    # =========================================================
    def ver_anotaciones(self, ruta, archivos):
        """Muestra solo las palabras marcadas de cada documento de la carpeta."""
        QApplication.setOverrideCursor(Qt.WaitCursor)
        bloques, total = [], 0
        try:
            for nombre in archivos:
                try:
                    palabras = extraer_anotaciones(os.path.join(ruta, nombre))
                except Exception as error:
                    bloques.append(f"■ {nombre}\n   (error al leer: {type(error).__name__}: {error})")
                    continue
                total += len(palabras)
                if palabras:
                    lineas = "\n".join(f"   {i}. {p}" for i, p in enumerate(palabras, 1))
                else:
                    lineas = "   (sin anotaciones)"
                bloques.append(f"■ {nombre}  —  {len(palabras)} anotación(es)\n{lineas}")
        finally:
            QApplication.restoreOverrideCursor()

        dialogo = QDialog(self)
        dialogo.setWindowTitle("Anotaciones de referencia")
        dialogo.resize(700, 550)
        disposicion = QVBoxLayout(dialogo)

        visor = QPlainTextEdit()
        visor.setReadOnly(True)
        visor.setPlainText(
            f"{len(archivos)} documento(s) · {total} anotación(es) en total\n\n"
            + "\n\n".join(bloques))
        disposicion.addWidget(visor)
        dialogo.exec()