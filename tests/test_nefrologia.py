from tests.ayuda_liquidacion import verificar_contra_referencia


def test_nefrologia_liquidacion_igual_a_la_referencia(tmp_path):
    verificar_contra_referencia("Nefrología", "Nefrologia", tmp_path)
