"""Tamaño y posición de la ventana según la pantalla (sin tkinter, para poder probarlo)."""
from __future__ import annotations

from dataclasses import dataclass

ANCHO_MINIMO = 900
ALTO_MINIMO = 560
# Parte de la pantalla que puede ocupar la ventana: deja libre la barra de tareas y los bordes.
FRACCION_ANCHO = 0.94
FRACCION_ALTO = 0.88


@dataclass(frozen=True)
class Geometria:
    ancho: int
    alto: int
    x: int
    y: int
    min_ancho: int
    min_alto: int

    def cadena(self) -> str:
        return f"{self.ancho}x{self.alto}+{self.x}+{self.y}"


def calcular_geometria(
    pantalla_ancho: int,
    pantalla_alto: int,
    ancho_preferido: int = 1366,
    alto_preferido: int = 768,
) -> Geometria:
    """Ventana centrada que nunca es más grande que la pantalla.

    En un portátil de 1366x768 la ventana se reduce para que se vea completa; en un monitor
    grande conserva el tamaño preferido. El tamaño mínimo también se limita a la pantalla,
    para que un portátil con escalado alto no obligue a una ventana que no cabe.
    """
    pantalla_ancho = max(int(pantalla_ancho), 640)
    pantalla_alto = max(int(pantalla_alto), 480)

    maximo_ancho = int(pantalla_ancho * FRACCION_ANCHO)
    maximo_alto = int(pantalla_alto * FRACCION_ALTO)

    ancho = max(min(int(ancho_preferido), maximo_ancho), min(ANCHO_MINIMO, maximo_ancho))
    alto = max(min(int(alto_preferido), maximo_alto), min(ALTO_MINIMO, maximo_alto))

    x = max(0, (pantalla_ancho - ancho) // 2)
    y = max(0, (pantalla_alto - alto) // 2 - 20)
    return Geometria(
        ancho=ancho,
        alto=alto,
        x=x,
        y=y,
        min_ancho=min(ANCHO_MINIMO, ancho),
        min_alto=min(ALTO_MINIMO, alto),
    )
