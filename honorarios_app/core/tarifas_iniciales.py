"""Valores de tarifa que traía el código antes de la Fase 4B.

Se cargan UNA vez en la base local (con vigencia desde el año 2000, para que
cualquier mes pasado dé el mismo resultado de siempre). Si el área de
contratación cambia un valor, se cambia en la base, no aquí.
Un código que ya tiene historial en la base NO se vuelve a sembrar.
"""
from __future__ import annotations

from honorarios_app.core.tarifas import TARIFARIO_FIJO, AlmacenTarifas

FECHA_SEMILLA = "2000-01-01"

# (especialidad, código) -> (nombre, valor)
VALORES_FIJOS: dict[tuple[str, str], tuple[str, float]] = {
    ("Nefrología", "VALOR_BASE"): ("Valor fijo por consulta", 37000.0),
    ("Neumología", "VALOR_BASE"): ("Valor fijo por consulta", 44000.0),
    ("Pediatría", "PREPAGADA"): ("Valor fijo prepagadas", 76755.0),
}


def sembrar_valores_fijos(almacen: AlmacenTarifas) -> int:
    """Carga los valores fijos que aún no existen en la base. Devuelve cuántos cargó."""
    nuevas = [
        {
            "especialidad": esp,
            "codigo": cod,
            "nombre": nombre,
            "valor": valor,
            "vigente_desde": FECHA_SEMILLA,
            "tarifario": TARIFARIO_FIJO,
        }
        for (esp, cod), (nombre, valor) in VALORES_FIJOS.items()
        if not almacen.historial(esp, cod, TARIFARIO_FIJO)
    ]
    return almacen.establecer_varios(nuevas)
