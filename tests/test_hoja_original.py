"""Todas las especialidades entregan la hoja original de Hosvital (Sheet0) primero y sin modificar."""
from __future__ import annotations

import pytest
from openpyxl import load_workbook

from tests.ayuda_liquidacion import buscar_unico, liquidar

CASOS = [
    ("Nefrología", "Nefrologia"),
    ("Neumología", "Neumologia"),
    ("Neurocirugía", "Neurocirugia"),
    ("Pediatría", "Pediatria"),
    ("Urology", "Urology"),
]


def _valores(ws):
    filas = [[c.value for c in fila] for fila in ws.iter_rows()]
    while filas and all(v is None for v in filas[-1]):
        filas.pop()
    return filas


@pytest.mark.parametrize("especialidad,carpeta", CASOS, ids=[c[1] for c in CASOS])
def test_sheet0_es_la_primera_hoja_y_no_se_modifica(especialidad, carpeta, tmp_path):
    resultado, salida = liquidar(especialidad, carpeta, tmp_path)
    assert resultado.success, resultado.error
    entrada = load_workbook(buscar_unico(carpeta, "*_entrada.xlsx"))
    libro = load_workbook(salida)
    assert libro.sheetnames[0] == "Sheet0"
    assert _valores(libro["Sheet0"]) == _valores(entrada["Sheet0"])
