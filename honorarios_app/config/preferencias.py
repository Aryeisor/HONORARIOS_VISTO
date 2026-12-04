"""Preferencias de la persona que usa el programa (hoy: modo claro u oscuro).

Se guardan en la carpeta de datos (junto a la base de tarifas), no en settings.json, para no
modificar archivos del repositorio cada vez que alguien cambia el modo. Si no se puede leer o
escribir, el programa sigue con los valores por defecto.
"""
from __future__ import annotations

import json
from pathlib import Path

from honorarios_app.core.tarifas import carpeta_datos

MODOS_VALIDOS = ("claro", "oscuro")
PREFERENCIAS_POR_DEFECTO = {"modo": "claro"}


def ruta_preferencias() -> Path:
    return carpeta_datos() / "preferencias.json"


def cargar_preferencias() -> dict:
    preferencias = dict(PREFERENCIAS_POR_DEFECTO)
    try:
        with open(ruta_preferencias(), "r", encoding="utf-8") as archivo:
            datos = json.load(archivo)
    except Exception:  # noqa: BLE001 - archivo ausente, vacío o dañado: se usan los valores por defecto
        return preferencias
    if isinstance(datos, dict) and datos.get("modo") in MODOS_VALIDOS:
        preferencias["modo"] = datos["modo"]
    return preferencias


def guardar_preferencias(preferencias: dict) -> bool:
    """Guarda las preferencias; devuelve False (sin lanzar error) si no fue posible."""
    try:
        ruta = ruta_preferencias()
        ruta.parent.mkdir(parents=True, exist_ok=True)
        with open(ruta, "w", encoding="utf-8") as archivo:
            json.dump(preferencias, archivo, ensure_ascii=False, indent=2)
        return True
    except Exception:  # noqa: BLE001
        return False
