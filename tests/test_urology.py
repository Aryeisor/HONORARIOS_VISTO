import pandas as pd

from tests.ayuda_liquidacion import liquidar


def test_urology_liquida_sin_errores(tmp_path):
    """Antes fallaba con KeyError 'IDENTIFICACION': en CONSULTA EXTERNA los encabezados vienen
    corridos y FECHA_ESTADO trae la EPS. La fecha de la consulta es la columna FECHA."""
    resultado, salida = liquidar("Urology", "Urology", tmp_path)
    assert resultado.success, resultado.error
    consulta = pd.read_excel(salida, sheet_name="CONSULTA EXTERNA")
    pacientes = consulta[consulta["RELACION MEDICO"] == "RELACION MEDICO"]
    assert len(pacientes) == 9
    total = consulta[consulta["FECHA"] == "TOTAL"]["VALOR"].iloc[0]
    assert total == 389331


def test_urology_no_pregunta_ni_paga_equipos(tmp_path):
    from honorarios_app.specialties.urology import UrologyVistos

    assert UrologyVistos._pagar_equipos_configurado is False


def test_urology_cirugia_sin_columnas_de_equipos_y_con_sheet0(tmp_path):
    from openpyxl import load_workbook

    resultado, salida = liquidar("Urology", "Urology", tmp_path)
    assert resultado.success, resultado.error
    libro = load_workbook(salida)
    assert libro.sheetnames[0] == "Sheet0"
    encabezados = [c.value for c in libro["CIRUGIA"][1]]
    assert "EQUIPO AUTORIZADO" not in encabezados
    assert "VALOR" not in encabezados
    assert "TOTAL" in encabezados
    ultima = [c.value for c in libro["CIRUGIA"][libro["CIRUGIA"].max_row]]
    assert ultima[encabezados.index("VALOR CLINICA")] == ultima[encabezados.index("TOTAL")]


def test_urology_liquidacion_igual_a_la_referencia(tmp_path):
    """Referencia = salida del sistema validada por Miguel (4-dic-2026), no el archivo editado a mano."""
    from tests.ayuda_liquidacion import verificar_contra_referencia

    verificar_contra_referencia("Urology", "Urology", tmp_path)
