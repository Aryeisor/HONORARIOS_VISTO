"""Errores de la liquidación y traducción a mensajes claros para el usuario."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import PurePath


class HonorariosError(Exception):
    """Error propio de la aplicación: ya trae una causa legible para el usuario."""

    def __init__(self, causa: str, sugerencia: str = "", paso: str = "") -> None:
        super().__init__(causa)
        self.causa = causa
        self.sugerencia = sugerencia
        self.paso = paso


class ArchivoInvalidoError(HonorariosError):
    """El archivo de entrada no se puede leer o no es un Excel válido."""


class HojaFaltanteError(HonorariosError):
    """Falta una hoja obligatoria en el Excel de entrada."""


class ColumnaFaltanteError(HonorariosError):
    """Falta una columna obligatoria dentro de una hoja."""


class ReglaNegocioError(HonorariosError):
    """Los datos no permiten aplicar una regla de liquidación."""


@dataclass
class ErrorLiquidacion:
    """Error ya traducido: qué paso falló, por qué y qué hacer."""

    paso: str
    causa: str
    sugerencia: str = ""
    detalle: str = ""
    ubicacion: str = ""

    def mensaje_usuario(self) -> str:
        lineas = []
        if self.paso:
            lineas.append(f"Paso: {self.paso}")
        if self.ubicacion:
            lineas.append(f"Dónde: {self.ubicacion}")
        lineas.append(f"Causa: {self.causa}")
        if self.sugerencia:
            lineas.append(f"Qué hacer: {self.sugerencia}")
        return "\n".join(lineas)


def _ubicacion(exc: BaseException) -> str:
    """Archivo, función y línea del código donde se originó el error (sin datos del usuario)."""
    candidatos = []
    tb = exc.__traceback__
    while tb is not None:
        codigo = tb.tb_frame.f_code
        ruta = codigo.co_filename.replace("\\", "/")
        if "honorarios_app/" in ruta:
            candidatos.append((ruta, codigo.co_name, tb.tb_lineno))
        tb = tb.tb_next
    if not candidatos:
        return ""
    # Se prefiere el último punto dentro de una especialidad; si no hay, el último de la app.
    de_especialidad = [c for c in candidatos if "/specialties/" in c[0]]
    ruta, funcion, linea = (de_especialidad or candidatos)[-1]
    return f"{PurePath(ruta).name}, función {funcion}, línea {linea}"


def traducir_error(exc: BaseException, paso: str = "") -> ErrorLiquidacion:
    """Convierte cualquier excepción en un ErrorLiquidacion en español."""
    traducido = _traducir(exc, paso)
    traducido.ubicacion = _ubicacion(exc)
    return traducido


def _traducir(exc: BaseException, paso: str = "") -> ErrorLiquidacion:
    detalle = f"{type(exc).__name__}: {exc}"
    paso = getattr(exc, "paso", "") or paso

    if isinstance(exc, HonorariosError):
        return ErrorLiquidacion(paso, exc.causa, exc.sugerencia, detalle)

    if isinstance(exc, PermissionError):
        return ErrorLiquidacion(
            paso,
            "No se pudo leer o escribir un archivo porque está bloqueado.",
            "Cierre en Excel el archivo de entrada y el de salida (si existe) e intente de nuevo.",
            detalle,
        )

    if isinstance(exc, FileNotFoundError):
        return ErrorLiquidacion(
            paso,
            "No se encontró un archivo o carpeta.",
            "Verifique que el archivo de entrada y la carpeta de salida existan.",
            detalle,
        )

    if isinstance(exc, ImportError):
        nombre = getattr(exc, "name", "") or "un componente"
        return ErrorLiquidacion(
            paso,
            f"Falta el componente '{nombre}' necesario para leer el archivo.",
            "Reinstale la aplicación o avise al administrador del sistema.",
            detalle,
        )

    if isinstance(exc, KeyError):
        clave = exc.args[0] if exc.args else ""
        return ErrorLiquidacion(
            paso,
            f"No se encontró la columna '{clave}'. Suele pasar cuando una hoja viene vacía "
            "o sin esa columna.",
            "Revise las hojas del Excel de entrada (relación del médico y PRE) y confirme "
            "que traen sus encabezados y datos.",
            detalle,
        )

    if isinstance(exc, (NotImplementedError, ValueError)):
        return ErrorLiquidacion(paso, str(exc), "", detalle)

    return ErrorLiquidacion(
        paso,
        f"Ocurrió un error inesperado ({type(exc).__name__}).",
        "Envíe el archivo de registro de esta ejecución a soporte.",
        detalle,
    )
