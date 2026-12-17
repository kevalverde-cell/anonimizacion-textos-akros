# ============================================================
# SOLO estilos (QSS). Ningún texto de la interfaz aquí.
# ============================================================

STYLESHEET = """
/* ---- Base ---- */
QWidget { font-family: 'Segoe UI', Arial, sans-serif; font-size: 13px; color: #333; }
QMainWindow { background-color: #1a4b8c; }
QWidget#Frame { background-color: #1a4b8c; }
QWidget#Root { background-color: #f4f7f9; }


/* ---- Barra superior ---- */
QFrame#TopBar { background-color: #1a4b8c; }
QLabel#TopBarTitle { color: white; font-size: 16px; font-weight: bold; }

QPushButton#MenuToggle {
    background: transparent; color: white; border: none;
    font-size: 18px; border-radius: 4px; padding: 0;
}
QPushButton#MenuToggle:hover { background-color: rgba(255,255,255,0.15); }

QPushButton#WinBtn, QPushButton#WinBtnClose {
    background: transparent; color: white; border: none;
    border-radius: 0; font-size: 14px; padding: 0;
}
QPushButton#WinBtn:hover { background-color: rgba(255,255,255,0.18); }
QPushButton#WinBtnClose:hover { background-color: #e81123; }


/* ---- Menú lateral ---- */
QFrame#Sidebar { background-color: #eef3f8; border-right: 1px solid #dcdcdc; }
QPushButton#NavButtonActive {
    text-align: left; padding: 12px 15px; border: none;
    background-color: #1a73e8; color: white; font-weight: bold; border-radius: 5px;
}
QLabel#AboutTitle { font-weight: bold; font-size: 14px; }
QLabel#AboutText { color: #555; font-size: 11px; }


/* ---- Títulos de la sección principal ---- */
QLabel#MainTitle { font-size: 24px; font-weight: bold; color: #333; }
QLabel#MainSubtitle { color: #666; }


/* ---- Tarjetas ---- */
QFrame#Card { background-color: white; border: 1px solid #e0e0e0; border-radius: 8px; }
QLabel#CardTitle { font-size: 15px; font-weight: bold; color: #1a4b8c; }
QLabel#CardNumber { background-color: #1a73e8; color: white; border-radius: 12px; font-weight: bold; }


/* ---- Botones ---- */
QPushButton { border-radius: 4px; padding: 6px 12px; }
QPushButton#Primary { background-color: #1a73e8; color: white; border: none; font-weight: bold; }
QPushButton#Primary:hover { background-color: #1557b0; }
QPushButton#Primary:disabled { background-color: #a0b8d8; }
QPushButton#Secondary { background-color: white; color: #1a73e8; border: 1px solid #1a73e8; }
QPushButton#Secondary:hover { background-color: #eef3f8; }
QPushButton#Danger { background-color: white; color: #d32f2f; border: 1px solid #d32f2f; }
QPushButton#Danger:hover { background-color: #ffebee; }

QPushButton#DetailsButton {
    background-color: white;
    color: #1a73e8;
    border: 1px solid #90caf9;
    border-radius: 4px;
    padding: 6px 12px;
    font-weight: bold;
}
QPushButton#DetailsButton:hover { background-color: #e3f2fd; }


/* ---- Campos de texto y barras de progreso ---- */
QLineEdit { padding: 6px; border: 1px solid #ccc; border-radius: 4px; background-color: #fafafa; }
QLineEdit:read-only { background-color: #f0f0f0; }
QProgressBar { border: 1px solid #ccc; border-radius: 4px; text-align: center; background-color: #e0e0e0; height: 14px; }
QProgressBar::chunk { background-color: #00bcd4; border-radius: 3px; }

QProgressBar#AnalysisBar {
    border: none;
    border-radius: 4px;
    background-color: #e0e0e0;
}
QProgressBar#AnalysisBar::chunk {
    background-color: #00bcd4;
    border-radius: 4px;
}
QLabel#AnalysisPercent {
    color: #00bcd4;
    font-weight: bold;
    font-size: 12px;
}


/* ---- Tablas ---- */
QTableWidget { border: none; gridline-color: #eee; background-color: white; }
QHeaderView::section { background-color: #f4f7f9; border: none; font-weight: bold; padding: 5px; }


/* ---- Avisos, estado e información ---- */
QLabel#WarningBox { background-color: #fff8e1; color: #f57c00; padding: 10px; border-radius: 4px; }
QLabel#InfoBox { background-color: #e3f2fd; color: #1565c0; padding: 10px; border-radius: 4px; }
QLabel#StatusLabel { font-weight: bold; }
QLabel#InfoBlockTitle { color: #666; font-size: 11px; }
QLabel#InfoBlockValue { font-weight: bold; font-size: 13px; }


/* ---- Insignias (parecen botones, pero sin borde) ---- */
QLabel#BadgeGreen {
    background-color: #e8f5e9;
    color: #2e7d32;
    border: none;
    border-radius: 4px;
    padding: 6px 12px;
    font-weight: bold;
}
QLabel#BadgeBlue {
    background-color: #e3f2fd;
    color: #1565c0;
    border: none;
    border-radius: 4px;
    padding: 6px 12px;
    font-weight: bold;
}
"""