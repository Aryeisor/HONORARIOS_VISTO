"""El número "Pendientes x fact" del Historial es el que da la hoja PENDIENTES X FACT de cada especialidad."""
from __future__ import annotations

import pytest

from honorarios_app.core.pendientes import leer_pendientes
from tests.ayuda_liquidacion import liquidar
from tests.test_estilos import CASOS

# carpeta -> (pendientes x fact que debe mostrar el Historial, ¿coincide con las filas de la hoja?)
ESPERADO = {
    "Nefrologia": (237, True),
    "Neumologia": (84, False),  # hoja PENDIENTES X FACT (59) + hoja OBSERVACION (25)
    "Neurocirugia": (12, True),
    "NeurocirugiaMarzo": (60, True),
    "Pediatria": (14, True),
    "Urology": (28, True),
}


@pytest.mark.parametrize("especialidad,carpeta", CASOS, ids=[c[1] for c in CASOS])
def test_pendientes_x_fact_del_historial(especialidad, carpeta, tmp_path):
    esperado, igual_a_la_hoja = ESPERADO[carpeta]
    resultado, _ = liquidar(especialidad, carpeta, tmp_path)
    assert resultado.success, resultado.error
    assert resultado.pendientes == esperado
    if igual_a_la_hoja:
        assert leer_pendientes(resultado.output_file).total_filas == esperado
