"""Registro (log) en archivo de cada ejecución. No guarda datos de pacientes."""
from __future__ import annotations

import logging
import os
import sys
import tempfile
from datetime import datetime
from pathlib import Path

NOMBRE_LOGGER = "honorarios"
MAX_ARCHIVOS = 30


def _carpeta_base_app() -> Path:
    """Carpeta de la aplicación: junto al .exe si está empaquetada; la raíz del proyecto si no."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[2]


def _carpeta_escribible(carpeta: Path) -> bool:
    try:
        carpeta.mkdir(parents=True, exist_ok=True)
        prueba = carpeta / ".escritura"
        prueba.write_text("ok", encoding="utf-8")
        prueba.unlink()
        return True
    except OSError:
        return False


def carpeta_logs() -> Path:
    """Carpeta de logs.

    Orden: HONORARIOS_LOG_DIR; carpeta "logs" junto al .exe (o a la app en desarrollo);
    si no se puede escribir ahí, %LOCALAPPDATA%\\HONORARIOS_VISTO\\logs; y por último la temporal.
    """
    personalizada = os.environ.get("HONORARIOS_LOG_DIR")
    candidatas = []
    if personalizada:
        candidatas.append(Path(personalizada))
    else:
        candidatas.append(_carpeta_base_app() / "logs")
        raiz = os.environ.get("LOCALAPPDATA")
        if raiz:
            candidatas.append(Path(raiz) / "HONORARIOS_VISTO" / "logs")
    candidatas.append(Path(tempfile.gettempdir()) / "HONORARIOS_VISTO_logs")
    for carpeta in candidatas:
        if _carpeta_escribible(carpeta):
            return carpeta
    raise OSError("No se encontró una carpeta donde guardar los registros.")


def _limpiar_antiguos(carpeta: Path) -> None:
    archivos = sorted(carpeta.glob("liquidacion_*.log"), key=lambda p: p.name)
    for viejo in archivos[:-MAX_ARCHIVOS]:
        try:
            viejo.unlink()
        except OSError:
            pass


class RegistroEjecucion:
    """Un archivo de log por ejecución. Usar como contexto o llamar a cerrar()."""

    def __init__(self, especialidad: str) -> None:
        self.ruta: Path | None = None
        self._handler: logging.Handler | None = None
        self.logger = logging.getLogger(NOMBRE_LOGGER)
        self.logger.setLevel(logging.INFO)
        try:
            carpeta = carpeta_logs()
            _limpiar_antiguos(carpeta)
            marca = datetime.now().strftime("%Y%m%d_%H%M%S")
            seguro = "".join(c if c.isalnum() else "_" for c in especialidad) or "especialidad"
            self.ruta = carpeta / f"liquidacion_{marca}_{seguro}.log"
            self._handler = logging.FileHandler(self.ruta, encoding="utf-8")
            self._handler.setFormatter(
                logging.Formatter("%(asctime)s %(levelname)s %(message)s", "%H:%M:%S")
            )
            self.logger.addHandler(self._handler)
        except OSError:
            self.ruta = None
            self._handler = None

    def info(self, mensaje: str) -> None:
        self.logger.info(mensaje)

    def error(self, mensaje: str) -> None:
        self.logger.error(mensaje)

    def cerrar(self) -> None:
        if self._handler is not None:
            self.logger.removeHandler(self._handler)
            self._handler.close()
            self._handler = None
