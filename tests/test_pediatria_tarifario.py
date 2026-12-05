"""El tarifario de Pediatría sale de la base de tarifas (Fase 4C)."""
from __future__ import annotations

import pytest
from openpyxl import load_workbook

from honorarios_app.core.importar_tarifas import importar_tarifario_excel
from honorarios_app.core.processor import Processor
from honorarios_app.core.tarifas import AlmacenTarifas
from tests.ayuda_liquidacion import buscar_unico, fuente_tarifario_pediatria, liquidar
from tests.comparar_excel import comparar_libros

HOJA_TARIFARIO = "CIRUGIA PEDIATRICA"


@pytest.fixture
def entrada_sin_tarifario(tmp_path):
    origen = buscar_unico("Pediatria", "*_entrada.xlsx")
    libro = load_workbook(origen, data_only=True)
    if HOJA_TARIFARIO in libro.sheetnames:
        del libro[HOJA_TARIFARIO]
    destino = tmp_path / "entrada_sin_tarifario.xlsx"
    libro.save(destino)
    return destino


def _liquidar_archivo(archivo, carpeta):
    return Processor().run(
        specialty_name="Pediatría",
        input_file=str(archivo),
        output_dir=str(carpeta),
        output_filename="salida_prueba.xlsx",
        doctor_name="",
        progress_callback=lambda p, m: None,
    )


def test_sin_la_hoja_de_tarifario_la_salida_es_la_misma(tmp_path, entrada_sin_tarifario):
    # 1ª corrida con la hoja: carga el tarifario en la base la primera vez.
    carpeta_a = tmp_path / "a"
    carpeta_a.mkdir()
    resultado_a, salida_a = liquidar("Pediatría", "Pediatria", carpeta_a)
    assert resultado_a.success, resultado_a.error
    # 2ª corrida sin la hoja: usa lo que quedó en la base.
    carpeta_b = tmp_path / "b"
    carpeta_b.mkdir()
    resultado_b = _liquidar_archivo(entrada_sin_tarifario, carpeta_b)
    assert resultado_b.success, resultado_b.error
    diferencias = comparar_libros(carpeta_b / "salida_prueba.xlsx", salida_a)
    # La hoja Sheet0 copiada puede variar por haber re-guardado el Excel de prueba.
    diferencias = [d for d in diferencias if "Sheet0" not in d and "SHEET0" not in d.upper()]
    assert not diferencias, "\n".join(diferencias[:20])


def test_base_vacia_y_sin_hoja_da_un_error_claro(tmp_path, entrada_sin_tarifario):
    resultado = _liquidar_archivo(entrada_sin_tarifario, tmp_path)
    assert not resultado.success
    assert "tarifario" in str(resultado.error).lower()


def test_un_cambio_en_la_base_cambia_el_pago(tmp_path):
    carpeta_a = tmp_path / "a"
    carpeta_a.mkdir()
    resultado_a, salida_a = liquidar("Pediatría", "Pediatria", carpeta_a)
    assert resultado_a.success, resultado_a.error

    almacen = AlmacenTarifas()
    antes = almacen.mapa("Pediatría", "2026-08-01")
    almacen.establecer_varios(
        [
            {"especialidad": "Pediatría", "codigo": c, "valor": v + 1000, "vigente_desde": "2026-08-01"}
            for c, v in antes.items()
        ]
    )

    carpeta_b = tmp_path / "b"
    carpeta_b.mkdir()
    resultado_b, salida_b = liquidar("Pediatría", "Pediatria", carpeta_b)
    assert resultado_b.success, resultado_b.error
    assert comparar_libros(salida_b, salida_a), "El cambio de tarifa no se reflejó en el pago"
    # y un mes anterior al cambio conserva la tarifa vieja
    assert almacen.mapa("Pediatría", "2026-07-31") == antes


def test_importar_tarifario_desde_excel(tmp_path):
    fuente, _ = fuente_tarifario_pediatria()
    almacen = AlmacenTarifas(tmp_path / "t.db")
    primero = importar_tarifario_excel("Pediatría", str(fuente), "2026-08-01", almacen)
    assert primero["leidas"] > 0 and primero["guardadas"] == primero["leidas"]
    segundo = importar_tarifario_excel("pediatria", str(fuente), "2026-09-01", almacen)
    assert segundo["guardadas"] == 0  # mismos valores: no se crean vigencias nuevas
    assert almacen.mapa("Pediatría", "2026-10-01")


def test_valores_fijos_viejos_en_el_tarifario_normal_no_estorban(tmp_path):
    """Si una base creada con la primera versión de 4B dejó PREPAGADA en el tarifario normal."""
    AlmacenTarifas().establecer("Pediatría", "PREPAGADA", 76755, "2000-01-01")
    resultado, _ = liquidar("Pediatría", "Pediatria", tmp_path)
    assert resultado.success, resultado.error
