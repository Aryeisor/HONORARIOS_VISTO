"""Comparador de libros Excel para las pruebas de liquidación.

Compara hoja por hoja y celda por celda. Ignora colores, anchos de columna y demás
estilos; solo importan los valores (y las fórmulas, tal como están escritas).

Equivalencias que NO se consideran diferencia:
- 5 y 5.0 (número entero guardado como decimal).
- Decimales que difieren en menos de 0.005.
- Espacios sobrantes al inicio o al final de un texto, y texto vacío frente a celda vacía.
- Fecha a medianoche frente a fecha sin hora.
- Filas o columnas vacías al final de la hoja.
"""
from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

TOLERANCIA = 0.005


def _normalizar(valor: Any) -> Any:
    if valor is None:
        return None
    if isinstance(valor, bool):
        return valor
    if isinstance(valor, (int, float)):
        numero = float(valor)
        return int(numero) if numero.is_integer() else numero
    if isinstance(valor, dt.datetime):
        return valor.date() if valor.time() == dt.time(0, 0) else valor
    if isinstance(valor, str):
        texto = valor.strip()
        return texto or None
    return valor


def _iguales(esperado: Any, obtenido: Any) -> bool:
    es_num = lambda x: isinstance(x, (int, float)) and not isinstance(x, bool)  # noqa: E731
    if es_num(esperado) and es_num(obtenido):
        return abs(esperado - obtenido) <= TOLERANCIA
    return esperado == obtenido


def _filas(hoja) -> list[list[Any]]:
    """Valores normalizados de la hoja, sin filas ni columnas vacías al final."""
    filas = [[_normalizar(c) for c in fila] for fila in hoja.iter_rows(values_only=True)]
    while filas and all(c is None for c in filas[-1]):
        filas.pop()
    ancho = 0
    for fila in filas:
        for i in range(len(fila) - 1, -1, -1):
            if fila[i] is not None:
                ancho = max(ancho, i + 1)
                break
    return [fila[:ancho] + [None] * (ancho - len(fila[:ancho])) for fila in filas]


def comparar_libros(
    obtenido: str | Path,
    esperado: str | Path,
    max_diferencias: int = 25,
) -> list[str]:
    """Devuelve la lista de diferencias entre dos libros (vacía si son equivalentes)."""
    libro_obt = load_workbook(obtenido)
    libro_esp = load_workbook(esperado)
    diferencias: list[str] = []

    nombres_obt, nombres_esp = libro_obt.sheetnames, libro_esp.sheetnames
    if nombres_obt != nombres_esp:
        faltan = [n for n in nombres_esp if n not in nombres_obt]
        sobran = [n for n in nombres_obt if n not in nombres_esp]
        if faltan:
            diferencias.append(f"Hojas que faltan en la salida: {faltan}")
        if sobran:
            diferencias.append(f"Hojas de más en la salida: {sobran}")
        if not faltan and not sobran:
            diferencias.append(
                f"Las hojas están en distinto orden. Esperado: {nombres_esp}. Obtenido: {nombres_obt}"
            )

    for nombre in nombres_esp:
        if nombre not in nombres_obt:
            continue
        filas_obt = _filas(libro_obt[nombre])
        filas_esp = _filas(libro_esp[nombre])
        if len(filas_obt) != len(filas_esp):
            diferencias.append(
                f"Hoja '{nombre}': filas con datos esperadas={len(filas_esp)}, obtenidas={len(filas_obt)}"
            )
        ancho_obt = len(filas_obt[0]) if filas_obt else 0
        ancho_esp = len(filas_esp[0]) if filas_esp else 0
        if ancho_obt != ancho_esp:
            diferencias.append(
                f"Hoja '{nombre}': columnas con datos esperadas={ancho_esp}, obtenidas={ancho_obt}"
            )
        for r in range(min(len(filas_obt), len(filas_esp))):
            for c in range(min(ancho_obt, ancho_esp)):
                if not _iguales(filas_esp[r][c], filas_obt[r][c]):
                    diferencias.append(
                        f"Hoja '{nombre}' celda {get_column_letter(c + 1)}{r + 1}: "
                        f"esperado={filas_esp[r][c]!r}, obtenido={filas_obt[r][c]!r}"
                    )
                    if len(diferencias) >= max_diferencias:
                        diferencias.append("... (se omiten más diferencias)")
                        return diferencias
    return diferencias
