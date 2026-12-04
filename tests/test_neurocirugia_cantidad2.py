"""Neurocirugía: procedimientos que el médico marca como CANTIDAD #2 (archivo de marzo, DR GOMEZ).

Caso real: NELSON FERNANDO MUÑOZ (88197121), código 53202, marcado CANTIDAD #2 y facturado
dos veces el mismo día.
- Mismo valor en las dos facturas: una sola fila, valor neto x 2, y a eso se le aplica el 60%.
- Valores distintos: una fila por cada factura, cada una con su valor.
- Si el médico repite la línea de ese procedimiento en la relación, no debe pagarse una tercera unidad.
"""
from __future__ import annotations

import shutil

import pandas as pd
import pytest
from openpyxl import load_workbook

from honorarios_app.core.processor import Processor
from tests.ayuda_liquidacion import buscar_unico, liquidar

CARPETA = "NeurocirugiaMarzo"
CEDULA = "88197121"


def _filas_53202(salida) -> pd.DataFrame:
    cirugia = pd.read_excel(salida, sheet_name="CIRUGIA", header=0)
    cirugia = cirugia[cirugia["DOCUMENTO"].astype(str).str.startswith(CEDULA)]
    return cirugia[cirugia["CODIGO"] == 53202].reset_index(drop=True)


def test_cantidad2_con_el_mismo_valor_es_una_fila_por_dos(tmp_path):
    resultado, salida = liquidar("Neurocirugía", CARPETA, tmp_path)
    assert resultado.success, resultado.error
    filas = _filas_53202(salida)
    assert len(filas) == 1
    fila = filas.iloc[0]
    assert fila["VALOR NETO"] == 214032
    assert fila["CANTIDAD 2"] == 2
    assert fila["%"] == 60
    assert fila["VALOR A PAGAR"] == pytest.approx(214032 * 2 * 0.6, abs=0.01)


def test_cantidad2_con_valores_distintos_es_una_fila_por_factura(tmp_path):
    original = buscar_unico(CARPETA, "*_entrada.xlsx")
    variante = tmp_path / "distinto_valor_entrada.xlsx"
    shutil.copy(original, variante)

    libro = load_workbook(variante)
    hoja = libro["Sheet0"]
    encabezado = next(
        fila for fila in hoja.iter_rows(min_row=1, max_row=15)
        if any(str(c.value).strip().upper() == "CODIGO PROCEDIMIENTO" for c in fila)
    )
    columnas = {str(c.value).strip().upper(): c.column for c in encabezado if c.value is not None}
    fila_encabezado = encabezado[0].row
    col_id, col_cod, col_saldo = (
        columnas["IDENTIFICACION PACIENTE"], columnas["CODIGO PROCEDIMIENTO"], columnas["SALDO"],
    )
    objetivo = [
        r for r in range(fila_encabezado + 1, hoja.max_row + 1)
        if str(hoja.cell(r, col_id).value).strip() == CEDULA
        and str(hoja.cell(r, col_cod).value).strip().lstrip("0") == "53202"
    ]
    assert len(objetivo) == 2
    hoja.cell(objetivo[1], col_saldo).value = 100000
    libro.save(variante)

    resultado = Processor().run(
        specialty_name="Neurocirugía",
        input_file=str(variante),
        output_dir=str(tmp_path),
        output_filename="salida_distinto_valor.xlsx",
    )
    assert resultado.success, resultado.error
    filas = _filas_53202(tmp_path / "salida_distinto_valor.xlsx")
    assert len(filas) == 2
    assert sorted(filas["VALOR NETO"]) == [100000, 214032]
    assert (filas["CANTIDAD 2"] == 1).all()
    assert filas["VALOR A PAGAR"].sum() == pytest.approx((214032 + 100000) * 0.6, abs=0.01)


def test_cantidad2_con_una_sola_factura_tambien_se_multiplica_por_dos(tmp_path):
    """Decisión del usuario: si el médico marca CANTIDAD #2, siempre se paga x2, aunque haya una sola factura."""
    original = buscar_unico(CARPETA, "*_entrada.xlsx")
    variante = tmp_path / "una_factura_entrada.xlsx"
    shutil.copy(original, variante)

    libro = load_workbook(variante)
    hoja = libro["Sheet0"]
    filas = [
        r for r in range(1, hoja.max_row + 1)
        if str(hoja.cell(r, 12).value).strip() == CEDULA
        and str(hoja.cell(r, 14).value).strip().lstrip("0") == "53202"
    ]
    assert len(filas) == 2
    hoja.delete_rows(filas[1])  # deja una sola factura del 53202
    libro.save(variante)

    resultado = Processor().run(
        specialty_name="Neurocirugía",
        input_file=str(variante),
        output_dir=str(tmp_path),
        output_filename="salida_una_factura.xlsx",
    )
    assert resultado.success, resultado.error
    filas = _filas_53202(tmp_path / "salida_una_factura.xlsx")
    assert len(filas) == 1
    assert filas.iloc[0]["CANTIDAD 2"] == 2
    assert filas.iloc[0]["VALOR A PAGAR"] == pytest.approx(214032 * 2 * 0.6, abs=0.01)
