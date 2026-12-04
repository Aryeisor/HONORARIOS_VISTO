"""El resumen que se muestra en pantalla (registros, no facturables, hojas) no cambia al mover el código."""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from tests.ayuda_liquidacion import liquidar
from tests.test_estilos import CASOS

REFERENCIA = Path(__file__).with_name("metricas_referencia.json")


@pytest.mark.parametrize("especialidad,carpeta", CASOS, ids=[c[1] for c in CASOS])
def test_resumen_de_la_liquidacion_no_cambia(especialidad, carpeta, tmp_path):
    esperado = json.loads(REFERENCIA.read_text(encoding="utf-8"))[carpeta]
    resultado, _ = liquidar(especialidad, carpeta, tmp_path)
    assert resultado.success, resultado.error
    assert resultado.registros == esperado["registros"]
    assert resultado.no_facturables == esperado["no_facturables"]
    assert resultado.hojas_generadas == esperado["hojas_generadas"]
    resumen = [l for l in resultado.summary.splitlines() if not l.startswith(("Archivo", "Hojas detectadas"))]
    assert resumen == esperado["summary_sin_rutas"]
