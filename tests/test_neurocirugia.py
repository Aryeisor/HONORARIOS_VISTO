import pytest

from tests.ayuda_liquidacion import liquidar


@pytest.mark.xfail(
    strict=True,
    reason=(
        "Falla conocida (se corrige en la fase 1): KeyError 'FECHA' en NeurocirugiaVistos.build_pendientes "
        "cuando la hoja CONSULTA EXTERNA no tiene pacientes."
    ),
)
def test_neurocirugia_liquida_sin_errores(tmp_path):
    resultado, _ = liquidar("Neurocirugía", "Neurocirugia", tmp_path)
    assert resultado.success, resultado.error
