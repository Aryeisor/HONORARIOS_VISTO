import pytest

from honorarios_app.specialties.urology import UrologyVistos
from tests.ayuda_liquidacion import liquidar


@pytest.fixture
def sin_pago_de_equipos():
    """El sistema ya no liquida equipos. Se restaura el valor original al terminar."""
    anterior = UrologyVistos._pagar_equipos_configurado
    UrologyVistos.configurar_pago_equipos(False)
    yield
    UrologyVistos.configurar_pago_equipos(anterior)


@pytest.mark.xfail(
    strict=True,
    reason=(
        "Falla conocida (se corrige en la fase 1): KeyError 'IDENTIFICACION' en UrologyVistos._build_pre_from_main. "
        "En la hoja CONSULTA EXTERNA los encabezados están corridos una columna respecto a los datos, "
        "no se reconoce ninguna fecha y todas las filas se descartan."
    ),
)
def test_urology_liquida_sin_errores(tmp_path, sin_pago_de_equipos):
    resultado, _ = liquidar("Urology", "Urology", tmp_path)
    assert resultado.success, resultado.error
