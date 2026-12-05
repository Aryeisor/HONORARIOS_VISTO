"""Consulta de tarifas de la pantalla Tarifas (Fase 5B): solo lectura."""
from __future__ import annotations

from datetime import date

import pytest

from honorarios_app.core.consulta_tarifas import (
    ConsultaTarifas,
    fecha_de_mes,
    formatear_valor,
    meses_para_elegir,
    texto_mes,
)
from honorarios_app.core.tarifas import (
    TARIFARIO_COOSALUD,
    TARIFARIO_FIJO,
    TARIFARIO_NORMAL,
    AlmacenTarifas,
)


@pytest.fixture
def consulta(tmp_path):
    almacen = AlmacenTarifas(tmp_path / "tarifas.db")
    almacen.establecer("Pediatría", "890201", 76755, "2000-01-01", nombre="CONSULTA PRIMERA VEZ PEDIATRIA")
    almacen.establecer("Pediatría", "890301", 61400, "2000-01-01", nombre="CONSULTA CONTROL PEDIATRIA")
    almacen.establecer("Pediatría", "640200", 412300, "2026-03-01", nombre="CIRCUNCISIÓN")
    almacen.establecer("Pediatría", "640200", 430000, "2026-09-01")  # el cambio no trae nombre
    almacen.establecer("Urology", "890294", 100, "2000-01-01", nombre="CONSULTA UROLOGÍA")
    almacen.establecer("Urology", "890294", 90, "2000-01-01", tarifario=TARIFARIO_COOSALUD, nombre="CONSULTA")
    almacen.establecer("Urology", "AAA1", 5, "2000-01-01", nombre="CÓDIGO CON LETRAS")
    return ConsultaTarifas(almacen)


# ---------- formato ----------
@pytest.mark.parametrize(
    "valor, esperado",
    [(76755, "$ 76.755"), (0, "$ 0"), (412300.0, "$ 412.300"), (1234567, "$ 1.234.567"),
     (1234.5, "$ 1.234,50"), (None, "")],
)
def test_formato_de_pesos(valor, esperado):
    assert formatear_valor(valor) == esperado


def test_meses_ofrecidos_incluyen_el_actual_y_van_del_futuro_al_pasado():
    meses = meses_para_elegir(date(2026, 12, 5))
    assert texto_mes(2026, 12) in meses
    assert meses[0] == "06/2027" and meses[-1] == "12/2024"
    assert len(meses) == len(set(meses))


def test_mes_a_fecha_es_el_primer_dia():
    assert fecha_de_mes("09/2026") == date(2026, 9, 1)
    assert fecha_de_mes(" 1/2027 ") == date(2027, 1, 1)
    with pytest.raises(ValueError):
        fecha_de_mes("2026-09")


# ---------- consulta ----------
def test_muestra_el_valor_vigente_del_mes_elegido(consulta):
    antes = {f.codigo: f.valor for f in consulta.filas("Pediatría", TARIFARIO_NORMAL, date(2026, 8, 1))}
    despues = {f.codigo: f.valor for f in consulta.filas("Pediatría", TARIFARIO_NORMAL, date(2026, 9, 1))}
    assert antes["640200"] == 412300 and despues["640200"] == 430000
    assert antes["890201"] == despues["890201"] == 76755


def test_un_codigo_no_aparece_antes_de_su_primera_vigencia(consulta):
    codigos = {f.codigo for f in consulta.filas("Pediatría", TARIFARIO_NORMAL, date(2026, 1, 1))}
    assert "640200" not in codigos and "890201" in codigos


def test_el_cambio_de_valor_conserva_el_nombre(consulta):
    fila = next(f for f in consulta.filas("Pediatría", TARIFARIO_NORMAL, date(2026, 9, 1)) if f.codigo == "640200")
    assert fila.nombre == "CIRCUNCISIÓN" and fila.desde == "2026-09-01" and fila.hasta is None


def test_orden_por_codigo_numerico_y_luego_letras(consulta):
    codigos = [f.codigo for f in consulta.filas("Urology", TARIFARIO_NORMAL, date(2026, 9, 1))]
    assert codigos == ["890294", "AAA1"]
    pedi = [f.codigo for f in consulta.filas("Pediatría", TARIFARIO_NORMAL, date(2026, 9, 1))]
    assert pedi == ["640200", "890201", "890301"]


@pytest.mark.parametrize(
    "texto, esperados",
    [("circuncision", ["640200"]), ("CIRCUNCISIÓN", ["640200"]), ("8902", ["890201"]),
     ("consulta pediatria", ["890201", "890301"]), ("control", ["890301"]), ("nada", [])],
)
def test_busqueda_por_codigo_o_nombre_sin_importar_acentos(consulta, texto, esperados):
    filas = consulta.filas("Pediatría", TARIFARIO_NORMAL, date(2026, 9, 1), texto)
    assert [f.codigo for f in filas] == esperados


def test_los_tarifarios_estan_separados(consulta):
    assert consulta.tarifarios("Urology") == [TARIFARIO_NORMAL, TARIFARIO_COOSALUD]
    normal = consulta.filas("Urology", TARIFARIO_NORMAL, date(2026, 9, 1))
    coosalud = consulta.filas("Urology", TARIFARIO_COOSALUD, date(2026, 9, 1))
    assert normal[0].valor == 100 and coosalud[0].valor == 90


def test_especialidad_sin_tarifas_devuelve_lista_vacia_y_tarifario_normal(consulta):
    assert consulta.filas("Neurocirugía", TARIFARIO_NORMAL, date(2026, 9, 1)) == []
    assert consulta.tarifarios("Neurocirugía") == [TARIFARIO_NORMAL]


def test_los_valores_fijos_se_ven_aunque_no_se_haya_liquidado(consulta):
    assert TARIFARIO_FIJO in consulta.tarifarios("Nefrología")
    fijo = consulta.filas("Nefrología", TARIFARIO_FIJO, date(2026, 9, 1))
    assert [(f.codigo, f.valor) for f in fijo] == [("VALOR_BASE", 37000)]
    assert [(f.codigo, f.valor) for f in consulta.filas("Pediatría", TARIFARIO_FIJO, date(2026, 9, 1))] == [
        ("PREPAGADA", 76755)
    ]


def test_los_valores_fijos_no_se_mezclan_con_el_tarifario_normal(consulta):
    codigos = {f.codigo for f in consulta.filas("Pediatría", TARIFARIO_NORMAL, date(2026, 9, 1))}
    assert "PREPAGADA" not in codigos


def test_historial_del_codigo_de_la_mas_nueva_a_la_mas_antigua(consulta):
    hist = consulta.historial("Pediatría", TARIFARIO_NORMAL, "640200")
    assert [(h.valor, h.desde, h.hasta_texto) for h in hist] == [
        (430000, "2026-09-01", "Vigente"),
        (412300, "2026-03-01", "2026-09-01"),
    ]
    assert all(h.nombre == "CIRCUNCISIÓN" for h in hist)


def test_consultar_no_modifica_la_base(consulta):
    antes = consulta.almacen.historial("Pediatría", "640200")
    consulta.filas("Pediatría", TARIFARIO_NORMAL, date(2026, 9, 1), "x")
    consulta.historial("Pediatría", TARIFARIO_NORMAL, "640200")
    assert consulta.almacen.historial("Pediatría", "640200") == antes


def test_abrir_la_consulta_dos_veces_no_duplica_los_valores_fijos(tmp_path):
    almacen = AlmacenTarifas(tmp_path / "t.db")
    ConsultaTarifas(almacen)
    ConsultaTarifas(almacen)
    assert len(almacen.historial("Nefrología", "VALOR_BASE", TARIFARIO_FIJO)) == 1


def test_resumen(consulta):
    assert consulta.resumen(3, 3, TARIFARIO_NORMAL, "09/2026") == "3 códigos · Normal · vigentes en 09/2026"
    assert "1 de 3" in consulta.resumen(1, 3, TARIFARIO_NORMAL, "09/2026", "circ")


def test_un_codigo_sin_valor_se_muestra_como_sin_valor(consulta):
    consulta.almacen.establecer("Urology", "577312", 0, "2000-01-01", nombre="CISTOPROSTATECTOMIA NO OFERTADA")
    fila = next(f for f in consulta.filas("Urology", TARIFARIO_NORMAL, date(2026, 9, 1)) if f.codigo == "577312")
    assert fila.valor == 0 and fila.valor_texto == "Sin valor"
