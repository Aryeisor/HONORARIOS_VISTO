"""Pruebas del almacén de tarifas (Fase 4A)."""
from __future__ import annotations

from datetime import date, datetime

import pytest

from honorarios_app.core.tarifas import (
    AlmacenTarifas,
    ErrorTarifas,
    TARIFARIO_COOSALUD,
    carpeta_datos,
)


@pytest.fixture
def almacen(tmp_path):
    return AlmacenTarifas(tmp_path / "datos" / "tarifas.db")


def test_valor_segun_la_fecha(almacen):
    almacen.establecer("Nefrología", "VALOR_BASE", 37000, "2026-01-01")
    almacen.establecer("Nefrología", "VALOR_BASE", 40000, "2027-01-01")
    assert almacen.valor("Nefrología", "VALOR_BASE", "2026-12-31") == 37000
    assert almacen.valor("Nefrología", "VALOR_BASE", "2027-01-01") == 40000
    assert almacen.valor("Nefrología", "VALOR_BASE", date(2026, 6, 15)) == 37000
    assert almacen.valor("Nefrología", "VALOR_BASE", datetime(2027, 3, 1, 10, 0)) == 40000


def test_antes_de_la_primera_vigencia_no_hay_tarifa(almacen):
    almacen.establecer("Nefrología", "VALOR_BASE", 37000, "2026-01-01")
    assert almacen.valor("Nefrología", "VALOR_BASE", "2025-12-31") is None
    assert almacen.valor("Nefrología", "OTRO", "2026-06-01") is None


def test_nunca_se_borra_el_historial(almacen):
    almacen.establecer("Urology", "890294", 100, "2026-01-01", nombre="CONSULTA")
    almacen.establecer("Urology", "890294", 120, "2026-07-01")
    hist = almacen.historial("Urology", "890294")
    assert [(h["valor"], h["vigente_desde"], h["vigente_hasta"]) for h in hist] == [
        (100.0, "2026-01-01", "2026-07-01"),
        (120.0, "2026-07-01", None),
    ]


def test_mismo_valor_no_crea_otra_vigencia(almacen):
    almacen.establecer("Urology", "890294", 100, "2026-01-01")
    assert almacen.establecer_varios(
        [{"especialidad": "Urology", "codigo": "890294", "valor": 100, "vigente_desde": "2026-05-01"}]
    ) == 0
    assert len(almacen.historial("Urology", "890294")) == 1


def test_no_se_puede_retroceder_una_vigencia(almacen):
    almacen.establecer("Urology", "890294", 100, "2026-05-01")
    with pytest.raises(ErrorTarifas):
        almacen.establecer("Urology", "890294", 90, "2026-01-01")
    assert almacen.valor("Urology", "890294", "2026-06-01") == 100


def test_tarifarios_separados_por_normal_y_coosalud(almacen):
    almacen.establecer("Urology", "890294", 100, "2026-01-01")
    almacen.establecer("Urology", "890294", 80, "2026-01-01", tarifario=TARIFARIO_COOSALUD)
    assert almacen.valor("Urology", "890294", "2026-02-01") == 100
    assert almacen.valor("Urology", "890294", "2026-02-01", TARIFARIO_COOSALUD) == 80
    assert almacen.mapa("Urology", "2026-02-01", "coosalud") == {"890294": 80.0}


def test_especialidades_separadas(almacen):
    almacen.establecer("Pediatría", "X1", 10, "2026-01-01")
    almacen.establecer("Urology", "X1", 20, "2026-01-01")
    assert almacen.valor("Pediatría", "X1", "2026-02-01") == 10
    assert almacen.valor("Urology", "X1", "2026-02-01") == 20


def test_codigo_numerico_de_excel_se_normaliza(almacen):
    almacen.establecer("Pediatría", 890294.0, 55, "2026-01-01")
    assert almacen.valor("Pediatría", "890294", "2026-02-01") == 55
    assert almacen.valor("Pediatría", " 890294 ", "2026-02-01") == 55


def test_desactivar_cierra_la_vigencia(almacen):
    almacen.establecer("Pediatría", "X1", 10, "2026-01-01")
    assert almacen.desactivar("Pediatría", "X1", "2026-06-01") is True
    assert almacen.valor("Pediatría", "X1", "2026-05-31") == 10
    assert almacen.valor("Pediatría", "X1", "2026-06-01") is None
    assert almacen.desactivar("Pediatría", "X1", "2026-07-01") is False
    # y se puede volver a activar con un valor nuevo
    almacen.establecer("Pediatría", "X1", 12, "2026-09-01")
    assert almacen.valor("Pediatría", "X1", "2026-10-01") == 12
    assert almacen.valor("Pediatría", "X1", "2026-07-15") is None


def test_lote_invalido_no_guarda_nada(almacen):
    filas = [
        {"especialidad": "Pediatría", "codigo": "A", "valor": 10, "vigente_desde": "2026-01-01"},
        {"especialidad": "Pediatría", "codigo": "B", "valor": "abc", "vigente_desde": "2026-01-01"},
    ]
    with pytest.raises(ErrorTarifas):
        almacen.establecer_varios(filas)
    assert almacen.mapa("Pediatría", "2026-02-01") == {}


@pytest.mark.parametrize("valor", [-1, float("nan"), None])
def test_valores_invalidos(almacen, valor):
    with pytest.raises(ErrorTarifas):
        almacen.establecer("Pediatría", "A", valor, "2026-01-01")


def test_fecha_invalida(almacen):
    with pytest.raises(ErrorTarifas):
        almacen.establecer("Pediatría", "A", 10, "31/12/2026")


def test_respaldo_antes_de_cada_cambio(almacen):
    almacen.establecer("Pediatría", "A", 10, "2026-01-01")  # respalda la base vacía
    almacen.establecer("Pediatría", "A", 11, "2026-02-01")
    copias = sorted(almacen.carpeta_respaldos.glob("tarifas_*.db"))
    assert len(copias) == 2
    # la copia guarda el estado ANTERIOR al cambio
    anterior = AlmacenTarifas(copias[-1])
    assert anterior.valor("Pediatría", "A", "2026-03-01") == 10


def test_lote_hace_un_solo_respaldo(almacen):
    almacen.establecer("Pediatría", "A", 10, "2026-01-01")
    antes = len(list(almacen.carpeta_respaldos.glob("tarifas_*.db")))
    almacen.establecer_varios(
        [{"especialidad": "Pediatría", "codigo": str(i), "valor": i, "vigente_desde": "2026-01-01"} for i in range(30)]
    )
    despues = len(list(almacen.carpeta_respaldos.glob("tarifas_*.db")))
    assert despues - antes == 1


def test_los_datos_sobreviven_al_reabrir(tmp_path):
    ruta = tmp_path / "t.db"
    AlmacenTarifas(ruta).establecer("Nefrología", "VALOR_BASE", 37000, "2026-01-01")
    assert AlmacenTarifas(ruta).valor("Nefrología", "VALOR_BASE", "2026-02-01") == 37000


def test_nombres_vigentes(almacen):
    almacen.establecer("Pediatría", "A", 10, "2026-01-01", nombre="CONSULTA")
    assert almacen.nombres("Pediatría", "2026-02-01") == {"A": "CONSULTA"}


def test_carpeta_datos_personalizada(tmp_path, monkeypatch):
    monkeypatch.setenv("HONORARIOS_DATA_DIR", str(tmp_path / "mis_datos"))
    assert carpeta_datos() == tmp_path / "mis_datos"
    assert AlmacenTarifas().ruta == tmp_path / "mis_datos" / "tarifas.db"
