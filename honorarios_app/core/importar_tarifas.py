"""Importa un tarifario desde la hoja de un Excel a la base local de tarifas.

Uso (desde la carpeta del proyecto):
    python -m honorarios_app.core.importar_tarifas "ARCHIVO.xlsx" Pediatría 2026-11-01

El tarifario queda vigente desde la fecha indicada. Solo se guardan los códigos
cuyo valor cambió o que son nuevos; el historial anterior no se borra.
"""
from __future__ import annotations

import sys
from datetime import date

from honorarios_app.core.tarifas import AlmacenTarifas, ErrorTarifas
from honorarios_app.specialties.registro import buscar_especialidad


def importar_tarifario_excel(
    especialidad: str,
    ruta_excel: str,
    vigente_desde: date | str,
    almacen: AlmacenTarifas | None = None,
) -> dict:
    """Lee el tarifario del Excel y lo guarda en la base. Devuelve un resumen."""
    ficha = buscar_especialidad(especialidad)
    if ficha is None:
        raise ErrorTarifas(f"Especialidad desconocida: {especialidad!r}.")
    clase = ficha.cargar_clase()
    if not hasattr(clase, "leer_tarifario_excel"):
        raise ErrorTarifas(f"{ficha.nombre} todavía no tiene importador de tarifario desde Excel.")

    lector = clase(ruta_excel, "", progress_cb=lambda *a: None)
    filas = lector.leer_tarifario_excel()
    if not filas:
        raise ErrorTarifas("La hoja del tarifario no tiene códigos con valor.")

    almacen = almacen or AlmacenTarifas()
    for fila in filas:
        fila["especialidad"] = ficha.nombre
        fila["vigente_desde"] = vigente_desde
    cambiadas = almacen.establecer_varios(filas)
    return {"especialidad": ficha.nombre, "leidas": len(filas), "guardadas": cambiadas}


def _principal(argv: list[str]) -> int:
    if len(argv) != 4:
        print(__doc__)
        return 2
    try:
        r = importar_tarifario_excel(argv[2], argv[1], argv[3])
    except (ErrorTarifas, ValueError, OSError) as exc:
        print(f"No se pudo importar: {exc}")
        return 1
    print(
        f"{r['especialidad']}: {r['leidas']} códigos leídos, {r['guardadas']} guardados "
        f"(los demás ya tenían ese valor)."
    )
    return 0


if __name__ == "__main__":
    sys.exit(_principal(sys.argv))
