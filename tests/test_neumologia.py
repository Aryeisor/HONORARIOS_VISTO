from tests.ayuda_liquidacion import verificar_contra_referencia


def test_neumologia_liquidacion_igual_a_la_referencia(tmp_path):
    verificar_contra_referencia("Neumología", "Neumologia", tmp_path)
