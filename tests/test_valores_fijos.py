"""Pruebas de los valores fijos leídos de la base de tarifas (Fase 4B)."""
from __future__ import annotations

import pytest

from honorarios_app.core import tarifas_iniciales as ini
from honorarios_app.core.tarifas import TARIFARIO_FIJO, AlmacenTarifas
from honorarios_app.specialties.nefrologia import NefrologiaVistos
from honorarios_app.specialties.neumologia import NeumologiaVistos
from honorarios_app.specialties.pediatria import PediatriaVistos


def _especialidad(clase, tmp_path, anio=2026, mes=10):
    e = clase("entrada.xlsx", str(tmp_path / "salida.xlsx"), progress_cb=lambda *a: None)
    e.year, e.month = anio, mes
    return e


def test_valores_iniciales_son_los_que_traia_el_codigo(tmp_path):
    assert _especialidad(NefrologiaVistos, tmp_path)._valor_fijo("VALOR_BASE") == 37000
    assert _especialidad(NeumologiaVistos, tmp_path)._valor_fijo("VALOR_BASE") == 44000
    assert _especialidad(PediatriaVistos, tmp_path)._valor_fijo("PREPAGADA") == 76755


def test_sembrar_no_pisa_valores_ya_editados(tmp_path):
    almacen = AlmacenTarifas(tmp_path / "t.db")
    assert ini.sembrar_valores_fijos(almacen) == 3
    almacen.establecer("Nefrología", "VALOR_BASE", 40000, "2027-01-01", TARIFARIO_FIJO)
    assert ini.sembrar_valores_fijos(almacen) == 0
    assert almacen.valor("Nefrología", "VALOR_BASE", "2027-02-01", TARIFARIO_FIJO) == 40000
    assert almacen.valor("Nefrología", "VALOR_BASE", "2026-12-31", TARIFARIO_FIJO) == 37000


def test_un_cambio_en_la_base_se_aplica_desde_su_fecha(tmp_path):
    base = AlmacenTarifas()  # la base temporal que fija conftest
    ini.sembrar_valores_fijos(base)
    base.establecer("Neumología", "VALOR_BASE", 46000, "2027-01-01", TARIFARIO_FIJO)
    assert _especialidad(NeumologiaVistos, tmp_path, 2026, 12)._valor_fijo("VALOR_BASE") == 44000
    assert _especialidad(NeumologiaVistos, tmp_path, 2027, 1)._valor_fijo("VALOR_BASE") == 46000


def test_si_la_base_falla_se_usa_el_valor_inicial_y_se_avisa(tmp_path, monkeypatch):
    def falla(*a, **k):
        raise OSError("disco no disponible")

    monkeypatch.setattr("honorarios_app.core.tarifas.AlmacenTarifas.__init__", falla)
    mensajes: list[str] = []
    e = NefrologiaVistos("entrada.xlsx", str(tmp_path / "s.xlsx"), progress_cb=mensajes.append)
    assert e._valor_fijo("VALOR_BASE") == 37000
    assert any("base de tarifas" in m for m in mensajes)


def test_sin_mes_conocido_usa_la_fecha_de_hoy(tmp_path):
    e = NefrologiaVistos("entrada.xlsx", str(tmp_path / "s.xlsx"), progress_cb=lambda *a: None)
    assert e._valor_fijo("VALOR_BASE") == 37000
