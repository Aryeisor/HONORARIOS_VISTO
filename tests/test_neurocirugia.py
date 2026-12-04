"""Neurocirugía: la liquidación termina con la hoja CONSULTA EXTERNA vacía o ausente.

Valores esperados (archivo DR GOMEZ, septiembre 2026). Reglas validadas por el usuario:
- La cirugía solo se paga el día en que está facturada en Sheet0 y relacionada por el médico.
- El 100% / 60% se aplica por paciente y por día.
- La hoja Sheet0 original va primera en la salida, sin modificar.
"""
from __future__ import annotations

import shutil

import pandas as pd
import pytest
from openpyxl import load_workbook

from honorarios_app.core.processor import Processor
from tests.ayuda_liquidacion import buscar_unico, liquidar

HOJAS_ESPERADAS = [
    "Sheet0",
    "ANULADOS",
    "DUPLICADOS",
    "sheet(2)",
    "HOSVIREPORT",
    "PRE CIRUGIA",
    "CIRUGIA",
    "PRE INTERCONSULTAS",
    "INTERCONSULTAS Y EVOLUCIONES",
    "PRE CONSULTA",
    "CONSULTA EXTERNA",
    "PENDIENTES X FACT",
]


def _filas(ruta, hoja: str) -> int:
    return len(pd.read_excel(ruta, sheet_name=hoja, header=0).dropna(how="all"))


def _verificar(salida) -> None:
    libro = load_workbook(salida, read_only=True)
    assert libro.sheetnames == HOJAS_ESPERADAS
    libro.close()
    assert _filas(salida, "ANULADOS") == 4
    assert _filas(salida, "sheet(2)") == 14
    assert _filas(salida, "PRE CIRUGIA") == 8
    pendientes = pd.read_excel(salida, sheet_name="PENDIENTES X FACT", header=None)[0].astype(str)
    assert (pendientes == "INTERCONSULTA / CUIDADO").sum() == 8
    # Día 5 de ASTRID CLAVIJO: está en la relación del médico y no se facturó -> pendiente.
    assert (pendientes == "PROCEDIMIENTO").sum() == 4
    assert (pendientes == "CONSULTA EXTERNA").sum() == 0
    assert (pendientes == "SIN REGISTROS").sum() == 1  # solo consulta externa, sin pendientes
    cirugia = pd.read_excel(salida, sheet_name="CIRUGIA", header=0)
    pagos = pd.to_numeric(cirugia["VALOR A PAGAR"], errors="coerce")
    assert pagos[: 15].sum() == pytest.approx(5774242.4, abs=0.5)


def test_neurocirugia_con_consulta_externa_vacia(tmp_path):
    resultado, salida = liquidar("Neurocirugía", "Neurocirugia", tmp_path)
    assert resultado.success, resultado.error
    _verificar(salida)


def test_neurocirugia_sin_hoja_consulta_externa(tmp_path):
    original = buscar_unico("Neurocirugia", "*_entrada.xlsx")
    sin_hoja = tmp_path / "sin_consulta_entrada.xlsx"
    shutil.copy(original, sin_hoja)
    libro = load_workbook(sin_hoja)
    for nombre in list(libro.sheetnames):
        if "consulta" in nombre.lower() and "externa" in nombre.lower():
            del libro[nombre]
    libro.save(sin_hoja)

    resultado = Processor().run(
        specialty_name="Neurocirugía",
        input_file=str(sin_hoja),
        output_dir=str(tmp_path),
        output_filename="salida_sin_consulta.xlsx",
    )
    assert resultado.success, resultado.error
    _verificar(tmp_path / "salida_sin_consulta.xlsx")


def test_fecha_atencion_siempre_esta_en_cirugia_e_interconsultas(tmp_path):
    """Si la relación trae la fecha con el encabezado 'FECHA', la columna FECHA ATENCION no se pierde."""
    original = buscar_unico("Neurocirugia", "*_entrada.xlsx")

    # Salida normal (encabezado "FECHA ATENCION" en la relación).
    resultado, normal = liquidar("Neurocirugía", "Neurocirugia", tmp_path)
    assert resultado.success, resultado.error

    # Misma entrada, pero la fecha de la relación se llama solo "FECHA".
    variante = tmp_path / "fecha_corta_entrada.xlsx"
    shutil.copy(original, variante)
    libro = load_workbook(variante)
    for nombre in libro.sheetnames:
        n = nombre.lower()
        if "cirugia" in n or ("interconsultas" in n and "evoluciones" in n):
            hoja = libro[nombre]
            for fila in hoja.iter_rows(min_row=1, max_row=15):
                for celda in fila:
                    if str(celda.value).strip().upper() == "FECHA ATENCION":
                        celda.value = "FECHA"
    libro.save(variante)

    resultado = Processor().run(
        specialty_name="Neurocirugía",
        input_file=str(variante),
        output_dir=str(tmp_path),
        output_filename="salida_fecha_corta.xlsx",
    )
    assert resultado.success, resultado.error
    corta = tmp_path / "salida_fecha_corta.xlsx"

    for hoja in ("CIRUGIA", "INTERCONSULTAS Y EVOLUCIONES"):
        a = pd.read_excel(normal, sheet_name=hoja)
        b = pd.read_excel(corta, sheet_name=hoja)
        assert list(b.columns) == list(a.columns), hoja
        assert "FECHA ATENCION" in b.columns
        assert b["FECHA ATENCION"].astype(str).tolist() == a["FECHA ATENCION"].astype(str).tolist()


def test_cirugia_solo_paga_los_dias_facturados_y_el_porcentaje_es_por_dia(tmp_path):
    _, salida = liquidar("Neurocirugía", "Neurocirugia", tmp_path)
    cirugia = pd.read_excel(salida, sheet_name="CIRUGIA", header=0).iloc[:15]
    cirugia["dia"] = pd.to_datetime(cirugia["FECHA ATENCION"]).dt.day
    astrid = cirugia[cirugia["DOCUMENTO"].astype(str).str.startswith("37254584")]

    # Día 5: está en la relación del médico pero no está facturado en Sheet0 -> no se paga nada.
    dia5 = astrid[astrid["dia"] == 5]
    assert len(dia5) == 4
    assert (pd.to_numeric(dia5["VALOR NETO"]) == 0).all()
    assert (pd.to_numeric(dia5["VALOR A PAGAR"]) == 0).all()
    assert dia5["PREAUTORIZACION"].isna().all()  # pandas lee #N/A como vacío

    # Días facturados (4, 16 y 17): el 21201 paga 100% y el 385107 paga 60%, cada día.
    for dia in (4, 16, 17):
        filas = astrid[astrid["dia"] == dia]
        porcentajes = {
            int(r["CODIGO"]): r["%"] for _, r in filas.iterrows() if r["PREAUTORIZACION"] == "PREAUTORIZACION"
        }
        assert porcentajes == {21201: 100, 385107: 60}, dia


def test_la_hoja_sheet0_original_va_primera_y_sin_modificar(tmp_path):
    entrada = buscar_unico("Neurocirugia", "*_entrada.xlsx")
    resultado, salida = liquidar("Neurocirugía", "Neurocirugia", tmp_path)
    assert resultado.success, resultado.error

    original = load_workbook(entrada)["Sheet0"]
    copia_libro = load_workbook(salida)
    assert copia_libro.sheetnames[0] == "Sheet0"
    copia = copia_libro["Sheet0"]

    ultima = max(c.row for f in original.iter_rows() for c in f if c.value is not None)
    assert copia.max_row >= ultima
    for fila in original.iter_rows(max_row=ultima):
        for celda in fila:
            otra = copia.cell(row=celda.row, column=celda.column)
            assert otra.value == celda.value, celda.coordinate
            assert otra.number_format == celda.number_format, celda.coordinate
            assert otra.font.b == celda.font.b, celda.coordinate
    assert {str(r) for r in copia.merged_cells.ranges} == {str(r) for r in original.merged_cells.ranges}
    assert copia.auto_filter.ref == original.auto_filter.ref
    assert {i: d.hidden for i, d in copia.row_dimensions.items() if d.hidden} == {
        i: d.hidden for i, d in original.row_dimensions.items() if d.hidden and i <= ultima
    }
    assert {k: d.width for k, d in copia.column_dimensions.items()} == {
        k: d.width for k, d in original.column_dimensions.items()
    }


def test_pendientes_de_cirugia_son_los_dias_sin_nada_facturado(tmp_path):
    _, salida = liquidar("Neurocirugía", "Neurocirugia", tmp_path)
    hoja = pd.read_excel(salida, sheet_name="PENDIENTES X FACT", header=None)
    filas = hoja[hoja[0].astype(str) == "PROCEDIMIENTO"]
    assert sorted(filas[1].astype(str)) == ["05/09/2026"] * 4
    assert sorted(filas[5].astype(int)) == [17004, 21201, 383108, 385107]
    # Los días 4, 16 y 17 sí tienen facturado: 22201 y 24203 no se envían a pendientes.
    assert not set(filas[5].astype(int)) & {22201, 24203}


def test_pre_interconsultas_se_genera_con_codigos_leidos_como_numero(tmp_path):
    """Marzo: Excel lee la columna de códigos como número (890473.0) y PRE INTERCONSULTAS salía vacía,
    con INTERCONSULTAS en cero. Debe generarse con los pacientes facturados y vistos."""
    resultado, salida = liquidar("Neurocirugía", "NeurocirugiaMarzo", tmp_path)
    assert resultado.success, resultado.error
    pre = pd.read_excel(salida, sheet_name="PRE INTERCONSULTAS")
    assert len(pre) > 0
    inter = pd.read_excel(salida, sheet_name="INTERCONSULTAS Y EVOLUCIONES")
    assert (inter["VALOR BRUTO 100%"] > 0).any()
