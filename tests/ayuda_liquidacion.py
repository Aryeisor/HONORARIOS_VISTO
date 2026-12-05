"""Ayudas compartidas por las pruebas de cada especialidad."""
from __future__ import annotations

from fnmatch import fnmatchcase
from pathlib import Path

import pytest

from honorarios_app.core.processor import Processor, ProcessResult
from tests.comparar_excel import comparar_libros

DATOS = Path(__file__).resolve().parent / "datos"


def buscar_unico(carpeta: str, patron: str) -> Path:
    """Busca un único archivo en tests/datos/<carpeta>. Si no hay datos, salta la prueba."""
    base = DATOS / carpeta
    # fnmatchcase: en Windows glob ignora mayúsculas y "..._ENTRADA.xlsx" se confundiría con "..._entrada.xlsx".
    encontrados = (
        sorted(p for p in base.glob(patron) if fnmatchcase(p.name, patron)) if base.is_dir() else []
    )
    if not encontrados:
        pytest.skip(f"Faltan datos de prueba: {base / patron}")
    assert len(encontrados) == 1, f"Se esperaba un solo archivo {patron} en {base}, hay {len(encontrados)}"
    return encontrados[0]


HOJA_TARIFARIO_PEDIATRIA = "CIRUGIA PEDIATRICA"


def fuente_tarifario_pediatria() -> tuple[Path, bool]:
    """Archivo del que salen las tarifas de Pediatría en las pruebas y si es la propia entrada.

    La entrada puede traer la hoja «CIRUGIA PEDIATRICA» (como antes) o no traerla, porque el
    tarifario ya vive en la base. En ese caso se usa tests/datos/Pediatria/CIRUGIA PEDIATRICA.xlsx.
    """
    from openpyxl import load_workbook

    entrada = buscar_unico("Pediatria", "*_entrada.xlsx")
    libro = load_workbook(entrada, read_only=True)
    try:
        if HOJA_TARIFARIO_PEDIATRIA in libro.sheetnames:
            return entrada, True
    finally:
        libro.close()
    aparte = DATOS / "Pediatria" / "CIRUGIA PEDIATRICA.xlsx"
    if not aparte.is_file():
        pytest.skip(f"Faltan datos de prueba: la entrada no trae la hoja del tarifario y no existe {aparte}")
    return aparte, False


def preparar_tarifario_pediatria() -> None:
    """Si la entrada no trae el tarifario, lo carga en la base de pruebas desde su archivo aparte."""
    from honorarios_app.core.importar_tarifas import importar_tarifario_excel
    from honorarios_app.core.tarifas import AlmacenTarifas

    fuente, es_la_entrada = fuente_tarifario_pediatria()
    almacen = AlmacenTarifas()
    if not es_la_entrada and len(almacen.mapa("Pediatría", "2026-08-01")) < 10:  # < 10: la base solo tiene valores sueltos
        importar_tarifario_excel("Pediatría", str(fuente), "2000-01-01", almacen)


def liquidar(especialidad: str, carpeta: str, tmp_path: Path, medico: str = "") -> tuple[ProcessResult, Path]:
    """Corre la liquidación completa (igual que la interfaz) con la entrada de tests/datos/<carpeta>."""
    entrada = buscar_unico(carpeta, "*_entrada.xlsx")
    if carpeta == "Pediatria":
        preparar_tarifario_pediatria()
    resultado = Processor().run(
        specialty_name=especialidad,
        input_file=str(entrada),
        output_dir=str(tmp_path),
        output_filename="salida_prueba.xlsx",
        doctor_name=medico,
        progress_callback=lambda porcentaje, mensaje: None,
    )
    return resultado, tmp_path / "salida_prueba.xlsx"


def verificar_contra_referencia(especialidad: str, carpeta: str, tmp_path: Path) -> None:
    """Liquida y exige que el Excel generado sea idéntico (valor por valor) a *_salida.xlsx."""
    esperado = buscar_unico(carpeta, "*_salida.xlsx")
    resultado, generado = liquidar(especialidad, carpeta, tmp_path)
    assert resultado.success, f"La liquidación de {especialidad} falló: {resultado.error}"
    diferencias = comparar_libros(generado, esperado)
    assert not diferencias, "La salida cambió respecto a la referencia:\n" + "\n".join(diferencias)
