"""El aspecto (colores, anchos, bordes) de cada hoja de salida no debe cambiar al refactorizar."""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from tests.ayuda_liquidacion import liquidar
from tests.huella_estilos import huella_libro

REFERENCIA = Path(__file__).with_name("estilos_referencia.json")

CASOS = [
    ("Nefrología", "Nefrologia"),
    ("Neumología", "Neumologia"),
    ("Neurocirugía", "Neurocirugia"),
    ("Neurocirugía", "NeurocirugiaMarzo"),
    ("Pediatría", "Pediatria"),
    ("Urology", "Urology"),
]


@pytest.mark.parametrize("especialidad,carpeta", CASOS, ids=[c[1] for c in CASOS])
def test_el_aspecto_de_las_hojas_no_cambia(especialidad, carpeta, tmp_path):
    esperado = json.loads(REFERENCIA.read_text(encoding="utf-8"))[carpeta]
    resultado, salida = liquidar(especialidad, carpeta, tmp_path)
    assert resultado.success, resultado.error
    obtenido = huella_libro(salida)
    assert list(obtenido) == list(esperado), "Cambió el orden o el nombre de las hojas"
    cambiadas = [hoja for hoja in esperado if obtenido[hoja] != esperado[hoja]]
    assert not cambiadas, f"Cambió el aspecto de las hojas: {cambiadas}"
