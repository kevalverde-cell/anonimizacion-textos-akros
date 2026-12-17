from PySide6.QtCore import QThread, Signal

from app.core.anonymizer import ejecutar_comandos, SolucionPersonalizada

# Texto de prueba con nombre, correo, teléfono y CPF
MUESTRA = ("Mi nombre es Juan Pérez, mi correo es juan.perez@example.com, "
           "mi teléfono 0991234567 y mi CPF es 123.456.789-09.")


class CheckWorker(QThread):
    terminado = Signal(str, bool, str)   # (id, ok, mensaje)

    def __init__(self, datos):
        super().__init__()
        self.datos = datos

    def run(self):
        identificador = self.datos["id"]
        try:
            # Si la inicialización son comandos, se corren antes de crear la solución
            necesita_comandos = (self.datos.get("tipo_init") == "cmd"
                                 and self.datos.get("init", "").strip())
            if necesita_comandos:
                ok, registro = ejecutar_comandos(self.datos["init"])
                if not ok:
                    self.terminado.emit(identificador, False,
                                        "Falló la inicialización:\n" + registro[-1500:])
                    return

            solucion = SolucionPersonalizada(self.datos)
            resultado = solucion.anonimizar(MUESTRA)
            self.terminado.emit(identificador, True,
                                f"Entrada:\n{MUESTRA}\n\nSalida:\n{resultado[:600]}")
        except Exception as error:
            self.terminado.emit(identificador, False, f"{type(error).__name__}: {error}")