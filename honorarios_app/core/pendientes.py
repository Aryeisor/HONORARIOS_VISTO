"""Lee la hoja PENDIENTES X FACT de un Excel de salida para mostrarla dentro del programa (Fase 5E).

Solo lectura: nunca modifica el archivo. Cada especialidad arma la hoja a su manera (una tabla simple,
varias tablas con su título o, en Urology, una primera columna con marcas TITLE/HEADER/DATA/BLANK);
aquí todo se convierte en secciones limpias: título, encabezados y filas.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

from honorarios_app.core.tarifas import ErrorTarifas

NOMBRE_HOJA = "PENDIENTES X FACT"
_MARCAS = {"TITLE", "BLANK", "HEADER", "DATA"}


@dataclass
class SeccionPendientes:
    titulo: str = ""
    encabezados: list[str] = field(default_factory=list)
    filas: list[list[str]] = field(default_factory=list)
    aviso: str = ""  # por ejemplo "SIN REGISTROS"


@dataclass(frozen=True)
class HojaPendientes:
    secciones: list[SeccionPendientes]

    @property
    def total_filas(self) -> int:
        return sum(len(s.filas) for s in self.secciones)


def _texto(valor: object) -> str:
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    if hasattr(valor, "strftime"):
        return valor.strftime("%d/%m/%Y")
    return str(valor).strip()


def _quitar_marcas(filas: list[list[str]]) -> tuple[list[tuple[str, list[str]]], bool]:
    """Si la primera columna trae marcas (Urology), devuelve (marca, celdas) sin esa columna."""
    primeras = {f[0].upper() for f in filas if f and f[0]}
    if primeras and primeras <= _MARCAS and "HEADER" in primeras:
        return [((f[0].upper() if f[0] else "BLANK"), f[1:]) for f in filas], True
    return [("", f) for f in filas], False


def _recortar(celdas: list[str]) -> list[str]:
    celdas = list(celdas)
    while celdas and not celdas[-1]:
        celdas.pop()
    return celdas


def secciones_de_filas(filas: list[list[str]]) -> list[SeccionPendientes]:
    """Agrupa las filas de la hoja en secciones (título, encabezados, filas con datos)."""
    marcadas, con_marcas = _quitar_marcas(filas)
    secciones: list[SeccionPendientes] = []
    actual: SeccionPendientes | None = None
    espera_encabezado = True
    for marca, celdas in marcadas:
        llenas = [c for c in celdas if c]
        if not llenas:
            continue
        if con_marcas:
            tipo = {"TITLE": "titulo", "HEADER": "encabezado", "DATA": "dato"}.get(marca, "")
            if not tipo:
                continue
        elif len(llenas) == 1:
            tipo = "titulo"
        elif espera_encabezado:
            tipo = "encabezado"
        else:
            tipo = "dato"

        if tipo == "titulo":
            texto = " ".join(llenas)
            if actual is not None and not actual.encabezados and not actual.filas and not actual.aviso:
                actual.aviso = texto  # p. ej. «SIN REGISTROS» justo debajo del título
            else:
                actual = SeccionPendientes(titulo=texto)
                secciones.append(actual)
            espera_encabezado = True
        elif tipo == "encabezado":
            if actual is None or actual.encabezados or actual.filas:
                actual = SeccionPendientes()
                secciones.append(actual)
            actual.encabezados = _recortar(celdas)
            espera_encabezado = False
        else:
            if actual is None:
                actual = SeccionPendientes()
                secciones.append(actual)
            actual.filas.append(_recortar(celdas))
            espera_encabezado = False

    for s in secciones:
        ancho = max([len(s.encabezados), *(len(f) for f in s.filas)] or [0])
        s.encabezados = s.encabezados + [""] * (ancho - len(s.encabezados))
        s.filas = [f + [""] * (ancho - len(f)) for f in s.filas]
    return secciones


def leer_pendientes(ruta: str | Path) -> HojaPendientes:
    """Devuelve el contenido de la hoja PENDIENTES X FACT del archivo, ordenado por secciones."""
    from openpyxl import load_workbook

    ruta = Path(ruta)
    if not ruta.is_file():
        raise ErrorTarifas("No se encontró el archivo de esta liquidación. ¿Lo moviste o lo borraste?")
    try:
        libro = load_workbook(ruta, read_only=True, data_only=True)
    except Exception as exc:  # noqa: BLE001 - archivo abierto, dañado o que no es Excel
        raise ErrorTarifas(f"No se pudo abrir el archivo: {exc}") from exc
    try:
        hoja = next((libro[n] for n in libro.sheetnames if n.strip().upper() == NOMBRE_HOJA), None)
        if hoja is None:
            raise ErrorTarifas(f"Este archivo no tiene la hoja {NOMBRE_HOJA}.")
        filas = [[_texto(c) for c in fila] for fila in hoja.iter_rows(values_only=True)]
    finally:
        libro.close()
    return HojaPendientes(secciones_de_filas(filas))
