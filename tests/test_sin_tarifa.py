"""Aviso de códigos sin tarifa al terminar la liquidación (Fase 4E)."""
from __future__ import annotations

import pytest

from honorarios_app.core.tarifas import AlmacenTarifas
from honorarios_app.specialties.pediatria import PediatriaVistos
from honorarios_app.specialties.urology import UrologyVistos
from tests.ayuda_liquidacion import liquidar

CASOS = [
    ("Pediatría", "Pediatria", PediatriaVistos, "_tarifa_value"),
    ("Urology", "Urology", UrologyVistos, "_get_tarifa_procedimiento"),
]


@pytest.mark.parametrize("especialidad,carpeta,clase,metodo", CASOS, ids=[c[1] for c in CASOS])
def test_con_el_tarifario_completo_no_hay_avisos(especialidad, carpeta, clase, metodo, tmp_path):
    resultado, _ = liquidar(especialidad, carpeta, tmp_path)
    assert resultado.success, resultado.error
    assert resultado.avisos == []
    assert "sin tarifa" not in resultado.summary


@pytest.mark.parametrize("especialidad,carpeta,clase,metodo", CASOS, ids=[c[1] for c in CASOS])
def test_un_codigo_sin_tarifa_se_avisa_con_su_codigo(especialidad, carpeta, clase, metodo, tmp_path, monkeypatch):
    usados: list[str] = []
    original = getattr(clase, metodo)

    def espia(self, code, *args, **kwargs):
        valor = original(self, code, *args, **kwargs)
        if valor:
            usados.append(self._normalize_code(code))
        return valor

    monkeypatch.setattr(clase, metodo, espia)
    carpeta_a = tmp_path / "a"
    carpeta_a.mkdir()
    resultado_a, _ = liquidar(especialidad, carpeta, carpeta_a)
    assert resultado_a.success, resultado_a.error
    assert usados, "la prueba necesita al menos un código con tarifa"

    codigo = usados[0]
    almacen = AlmacenTarifas()
    assert almacen.desactivar(especialidad, codigo, "2026-01-01") or almacen.valor(especialidad, codigo, "2026-08-01") is None

    carpeta_b = tmp_path / "b"
    carpeta_b.mkdir()
    resultado_b, _ = liquidar(especialidad, carpeta, carpeta_b)
    assert resultado_b.success, resultado_b.error
    assert len(resultado_b.avisos) == 1
    assert codigo in resultado_b.avisos[0]
    assert "sin tarifa" in resultado_b.summary
