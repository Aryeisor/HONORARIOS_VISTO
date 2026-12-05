"""Importa un tarifario desde la hoja de un Excel a la base local de tarifas.

Uso (desde la carpeta del proyecto):
    python -m honorarios_app.core.importar_tarifas "ARCHIVO.xlsx" Pediatría 2026-11-01
    python -m honorarios_app.core.importar_tarifas "ARCHIVO.xlsx" Urology 2000-01-01 --solo-nuevos

El tarifario queda vigente desde la fecha indicada. Solo se guardan los códigos
cuyo valor cambió o que son nuevos; el historial anterior no se borra.
Con --solo-nuevos solo se agregan los códigos que la base todavía no tiene (no toca los demás).
Los códigos que el Excel trae sin valor ("NO OFERTADO" o $ 0) se guardan con valor 0.
"""
from __future__ import annotations

import sys
from datetime import date

from honorarios_app.core.tarifas import TARIFARIO_NORMAL, AlmacenTarifas, ErrorTarifas
from honorarios_app.specialties.registro import buscar_especialidad


def especialidad_importa_tarifas(especialidad: str) -> bool:
    """True si la especialidad sabe leer su tarifario desde un Excel."""
    ficha = buscar_especialidad(especialidad)
    return ficha is not None and hasattr(ficha.cargar_clase(), "leer_tarifario_excel")


def leer_filas_excel(especialidad: str, ruta_excel: str) -> tuple:
    """Lee el tarifario de un Excel sin guardar nada.

    Devuelve (nombre de la especialidad, filas, repetidos). "repetidos" lista los códigos
    que el Excel trae más de una vez con valores distintos (la última fila es la que ganaba).
    """
    ficha = buscar_especialidad(especialidad)
    if ficha is None:
        raise ErrorTarifas(f"Especialidad desconocida: {especialidad!r}.")
    clase = ficha.cargar_clase()
    if not hasattr(clase, "leer_tarifario_excel"):
        raise ErrorTarifas(f"{ficha.nombre} todavía no tiene importador de tarifario desde Excel.")

    lector = clase(ruta_excel, "", progress_cb=lambda *a: None)
    repetidos: list = []
    filas = lector.leer_tarifario_excel(repetidos)
    if not filas:
        raise ErrorTarifas("La hoja del tarifario no tiene códigos con valor.")
    return ficha.nombre, filas, repetidos


def importar_tarifario_excel(
    especialidad: str,
    ruta_excel: str,
    vigente_desde: date | str,
    almacen: AlmacenTarifas | None = None,
    solo_nuevos: bool = False,
) -> dict:
    """Lee el tarifario del Excel y lo guarda en la base. Devuelve un resumen."""
    nombre_especialidad, filas, _repetidos = leer_filas_excel(especialidad, ruta_excel)
    ficha = buscar_especialidad(nombre_especialidad)

    almacen = almacen or AlmacenTarifas()
    for fila in filas:
        fila["especialidad"] = ficha.nombre
        fila["vigente_desde"] = vigente_desde
    a_guardar = filas
    if solo_nuevos:
        a_guardar = [
            f for f in filas
            if not almacen.historial(ficha.nombre, f["codigo"], f.get("tarifario", TARIFARIO_NORMAL))
        ]
    cambiadas = almacen.establecer_varios(a_guardar)
    return {
        "especialidad": ficha.nombre,
        "leidas": len(filas),
        "guardadas": cambiadas,
        "sin_valor": sum(1 for f in filas if float(f["valor"]) <= 0),
    }


def _principal(argv: list[str]) -> int:
    solo_nuevos = "--solo-nuevos" in argv
    argv = [a for a in argv if a != "--solo-nuevos"]
    if len(argv) != 4:
        print(__doc__)
        return 2
    try:
        r = importar_tarifario_excel(argv[2], argv[1], argv[3], solo_nuevos=solo_nuevos)
    except (ErrorTarifas, ValueError, OSError) as exc:
        print(f"No se pudo importar: {exc}")
        return 1
    print(
        f"{r['especialidad']}: {r['leidas']} códigos leídos ({r['sin_valor']} sin valor), "
        f"{r['guardadas']} guardados (los demás ya estaban en la base)."
    )
    return 0


if __name__ == "__main__":
    sys.exit(_principal(sys.argv))
