from tests.ayuda_liquidacion import buscar_unico, liquidar, verificar_contra_referencia
from tests.comparar_excel import comparar_libros


def test_pediatria_liquidacion_igual_a_la_referencia(tmp_path):
    verificar_contra_referencia("Pediatría", "Pediatria", tmp_path)


def test_pediatria_genera_auditoria_match_igual_a_la_referencia(tmp_path):
    """Pediatría escribe además auditoria_match.xlsx junto a la salida."""
    esperado = buscar_unico("Pediatria", "auditoria_match.xlsx")
    resultado, _ = liquidar("Pediatría", "Pediatria", tmp_path)
    assert resultado.success, resultado.error
    generado = tmp_path / "auditoria_match.xlsx"
    assert generado.exists(), "No se generó auditoria_match.xlsx"
    diferencias = comparar_libros(generado, esperado)
    assert not diferencias, "auditoria_match.xlsx cambió:\n" + "\n".join(diferencias)
