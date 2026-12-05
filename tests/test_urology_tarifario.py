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
    # 97 con valor + 5 sin valor (4 NO OFERTADO y uno en $ 0) + 10 de Coosalud
    assert primero["leidas"] == 97 + 5 + 10 and primero["guardadas"] == primero["leidas"]
    assert primero["sin_valor"] == 5
    assert len(base.mapa("Urology", "2026-09-01", TARIFARIO_COOSALUD)) == 10
    segundo = importar_tarifario_excel("urologia", str(entrada), "2026-09-01", base)
    assert segundo["guardadas"] == 0


# ---------- códigos sin valor (NO OFERTADO / $ 0) ----------
def _urology_con_hoja(filas):
    """Urology sin archivo real: solo lo necesario para leer la tabla del tarifario normal."""
    import pandas as pd

    from honorarios_app.specialties.urology import UrologyVistos

    u = UrologyVistos.__new__(UrologyVistos)
    columnas = 12
    datos = []
    for fila in filas:
        linea = [None] * columnas
        linea[4], linea[6], linea[7] = fila
        datos.append(linea)
    u.df_tarifario = pd.DataFrame(datos)
    return u


FILAS_HOJA = [
    ("RESOLUCION \n 2336/2023", "DESCRIPCION DEL PROCEDIMIENTO", "HONORARIOS DE ESPECIALISTA VIG.2025"),
    (890294, "CONSULTA", 100000),
    (577312, "CISTOPROSTATECTOMIA RADICAL", "NO OFERTADO"),
    (976102, "EXTRACCION DE DISPOSITIVOS DE NEFROSTOMIA", 0),
    (625104, "FIJACION TESTICULAR", 99431),
    (625104, "FIJACION TESTICULAR (REPETIDA SIN VALOR)", "NO OFERTADO"),
    ("UROLOGY CENTER", None, None),
]


def test_la_lectura_normal_ignora_los_codigos_sin_valor():
    normal, _ = _urology_con_hoja(FILAS_HOJA)._leer_tarifario_hoja()
    assert sorted(normal) == ["625104", "890294"]


def test_la_lectura_para_importar_incluye_los_codigos_sin_valor_pero_no_los_encabezados():
    normal, _ = _urology_con_hoja(FILAS_HOJA)._leer_tarifario_hoja(incluir_sin_valor=True)
    assert sorted(normal) == ["577312", "625104", "890294", "976102"]
    assert normal["577312"]["valor"] == 0 and normal["976102"]["valor"] == 0
    # un código repetido con valor no se pisa con su fila sin valor
    assert normal["625104"]["valor"] == 99431


def test_guardar_codigos_sin_valor_no_cambia_la_liquidacion(tmp_path):
    carpeta_a = tmp_path / "a"
    carpeta_a.mkdir()
    resultado_a, salida_a = liquidar("Urology", "Urology", carpeta_a)
    assert resultado_a.success, resultado_a.error

    base = AlmacenTarifas()
    base.establecer_varios(
        [
            {"especialidad": "Urology", "codigo": c, "nombre": "SIN VALOR", "valor": 0, "vigente_desde": "2000-01-01"}
            for c in ("577312", "577315", "584601", "584603", "976102")
        ]
    )
    carpeta_b = tmp_path / "b"
    carpeta_b.mkdir()
    resultado_b, salida_b = liquidar("Urology", "Urology", carpeta_b)
    assert resultado_b.success, resultado_b.error
    assert resultado_b.avisos == resultado_a.avisos
    assert not comparar_libros(salida_b, salida_a)


def test_un_codigo_sin_valor_se_sigue_avisando_como_sin_tarifa(tmp_path):
    from honorarios_app.specialties.urology import UrologyVistos

    base = AlmacenTarifas()
    base.establecer("Urology", "577312", 0, "2000-01-01", nombre="NO OFERTADO")
    u = UrologyVistos.__new__(UrologyVistos)
    u.codigos_sin_tarifa = set()
    u.tarifario_proc_map = {}
    u._cargar_desde = None
    # el mapa de pago solo recibe valores positivos
    u._tarifario_desde_base = lambda hoja, tarifario="NORMAL", nombre_hoja="", obligatorio=True: {
        "577312": {"descripcion": "NO OFERTADO", "valor": 0.0},
        "890294": {"descripcion": "CONSULTA", "valor": 100.0},
    }
    u.tarifario_hoja_normal, u.tarifario_hoja_coosalud, u.SHEET_TARIFARIO = {}, {}, "X"
    u._cargar_tarifario()
    assert u.tarifario_proc_map == {"890294": 100.0}
    assert u._get_tarifa_procedimiento("577312") == 0
    assert "577312" in u.codigos_sin_tarifa


def test_importar_solo_los_codigos_nuevos(tmp_path):
    entrada = buscar_unico("Urology", "*_entrada.xlsx")
    base = AlmacenTarifas(tmp_path / "t.db")
    base.establecer("Urology", "890294", 1, "2000-01-01")  # ya existe con otro valor: no se toca
    resumen = importar_tarifario_excel("Urology", str(entrada), "2000-01-01", base, solo_nuevos=True)
    assert resumen["guardadas"] == resumen["leidas"] - 1
    assert base.valor("Urology", "890294", "2026-08-01") == 1
