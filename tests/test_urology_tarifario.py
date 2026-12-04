"""Los tarifarios de Urology salen de la base de tarifas (Fase 4D)."""
from __future__ import annotations

import pytest
from openpyxl import load_workbook

from honorarios_app.core.importar_tarifas import importar_tarifario_excel
from honorarios_app.core.processor import Processor
from honorarios_app.core.tarifas import TARIFARIO_COOSALUD, TARIFARIO_NORMAL, AlmacenTarifas
from tests.ayuda_liquidacion import buscar_unico, liquidar
from tests.comparar_excel import comparar_libros

HOJA_TARIFARIO = "UROLOGY CENTER TARIFARIO"


def _liquidar_archivo(archivo, carpeta):
    return Processor().run(
        specialty_name="Urology",
        input_file=str(archivo),
        output_dir=str(carpeta),
        output_filename="salida_prueba.xlsx",
        doctor_name="",
        progress_callback=lambda p, m: None,
    )


@pytest.fixture
def entrada_sin_tarifario(tmp_path):
    origen = buscar_unico("Urology", "*_entrada.xlsx")
    libro = load_workbook(origen)
    del libro[HOJA_TARIFARIO]
    destino = tmp_path / "entrada_sin_tarifario.xlsx"
    libro.save(destino)
    return destino


def test_primera_corrida_carga_las_dos_tablas_en_la_base(tmp_path):
    resultado, _ = liquidar("Urology", "Urology", tmp_path)
    assert resultado.success, resultado.error
    base = AlmacenTarifas()
    assert len(base.mapa("Urology", "2026-08-01", TARIFARIO_NORMAL)) == 97
    assert len(base.mapa("Urology", "2026-08-01", TARIFARIO_COOSALUD)) == 10


def test_sin_la_hoja_de_tarifario_la_salida_es_la_misma(tmp_path, entrada_sin_tarifario):
    carpeta_a = tmp_path / "a"
    carpeta_a.mkdir()
    resultado_a, salida_a = liquidar("Urology", "Urology", carpeta_a)
    assert resultado_a.success, resultado_a.error

    carpeta_b = tmp_path / "b"
    carpeta_b.mkdir()
    resultado_b = _liquidar_archivo(entrada_sin_tarifario, carpeta_b)
    assert resultado_b.success, resultado_b.error
    diferencias = comparar_libros(carpeta_b / "salida_prueba.xlsx", salida_a)
    diferencias = [d for d in diferencias if "SHEET0" not in d.upper() and "SHEET(2)" not in d.upper()]
    assert not diferencias, "\n".join(diferencias[:20])


def test_base_vacia_y_sin_hoja_da_un_error_claro(tmp_path, entrada_sin_tarifario):
    resultado = _liquidar_archivo(entrada_sin_tarifario, tmp_path)
    assert not resultado.success
    assert "tarifario" in str(resultado.error).lower()


def test_un_cambio_en_la_base_cambia_el_pago(tmp_path):
    carpeta_a = tmp_path / "a"
    carpeta_a.mkdir()
    resultado_a, salida_a = liquidar("Urology", "Urology", carpeta_a)
    assert resultado_a.success, resultado_a.error

    base = AlmacenTarifas()
    antes = base.mapa("Urology", "2026-08-01")
    base.establecer_varios(
        [
            {"especialidad": "Urology", "codigo": c, "valor": v + 1000, "vigente_desde": "2026-08-01"}
            for c, v in antes.items()
        ]
    )
    carpeta_b = tmp_path / "b"
    carpeta_b.mkdir()
    resultado_b, salida_b = liquidar("Urology", "Urology", carpeta_b)
    assert resultado_b.success, resultado_b.error
    assert comparar_libros(salida_b, salida_a), "El cambio de tarifa no se reflejó en el pago"
    assert base.mapa("Urology", "2026-07-31") == antes


def test_importar_las_dos_tablas_desde_excel(tmp_path):
    entrada = buscar_unico("Urology", "*_entrada.xlsx")
    base = AlmacenTarifas(tmp_path / "t.db")
    primero = importar_tarifario_excel("Urology", str(entrada), "2026-08-01", base)
    assert primero["leidas"] == 97 + 10 and primero["guardadas"] == primero["leidas"]
    assert len(base.mapa("Urology", "2026-09-01", TARIFARIO_COOSALUD)) == 10
    segundo = importar_tarifario_excel("urologia", str(entrada), "2026-09-01", base)
    assert segundo["guardadas"] == 0
