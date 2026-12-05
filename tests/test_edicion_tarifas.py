"""Edición de tarifas de la pantalla Tarifas (Fase 5C): cambiar, agregar, desactivar e importar."""
from __future__ import annotations

from datetime import date

import pytest

from honorarios_app.core import edicion_tarifas as modulo
from honorarios_app.core.edicion_tarifas import (
    EdicionTarifas,
    formatear_fecha,
    parsear_fecha,
    parsear_valor,
    primer_mes_que_aplica,
    texto_aplicacion,
)
from honorarios_app.core.tarifas import (
    TARIFARIO_COOSALUD,
    TARIFARIO_FIJO,
    AlmacenTarifas,
    ErrorTarifas,
    repetidos_con_valores_distintos,
)

HOY = date(2026, 12, 5)


@pytest.fixture
def almacen(tmp_path):
    a = AlmacenTarifas(tmp_path / "tarifas.db")
    a.establecer("Urology", "890294", 100000, "2000-01-01", nombre="CONSULTA UROLOGÍA")
    a.establecer("Urology", "623001", 500000, "2000-01-01", nombre="CIRUGÍA X")
    a.establecer("Urology", "890294", 90000, "2000-01-01", tarifario=TARIFARIO_COOSALUD, nombre="CONSULTA")
    a.establecer("Nefrología", "VALOR_BASE", 37000, "2000-01-01", tarifario=TARIFARIO_FIJO, nombre="Valor fijo")
    return a


@pytest.fixture
def edicion(almacen):
    return EdicionTarifas(almacen, hoy=lambda: HOY)


# ---------- lo que escribe la persona ----------
@pytest.mark.parametrize(
    "texto, esperado",
    [("01/12/2026", date(2026, 12, 1)), ("1/2/2027", date(2027, 2, 1)), ("2026-12-01", date(2026, 12, 1)),
     (" 15-03-2026 ", date(2026, 3, 15))],
)
def test_fechas_aceptadas(texto, esperado):
    assert parsear_fecha(texto) == esperado


@pytest.mark.parametrize("texto", ["", "31/02/2026", "diciembre", "12/2026", "2026/12/01", None])
def test_fechas_invalidas_dan_error_claro(texto):
    with pytest.raises(ErrorTarifas):
        parsear_fecha(texto)


def test_formato_de_fecha():
    assert formatear_fecha(date(2026, 1, 5)) == "05/01/2026"
    assert formatear_fecha("2026-12-01") == "01/12/2026"
    assert formatear_fecha(None) == ""


@pytest.mark.parametrize(
    "texto, esperado",
    [("76755", 76755), ("$ 76.755", 76755), ("1.234.567", 1234567), ("1234,50", 1234.5),
     ("1.234,50", 1234.5), ("1,234.50", 1234.5), ("12.50", 12.5), ("76,755", 76755), (" 980000 ", 980000)],
)
def test_valores_aceptados(texto, esperado):
    assert parsear_valor(texto) == pytest.approx(esperado)


@pytest.mark.parametrize("texto", ["", "abc", "0", "-5", "1.23.4", "12a", None])
def test_valores_invalidos_dan_error_claro(texto):
    with pytest.raises(ErrorTarifas):
        parsear_valor(texto)


def test_la_liquidacion_mira_el_dia_uno_del_mes():
    assert primer_mes_que_aplica(date(2026, 12, 1)) == date(2026, 12, 1)
    assert primer_mes_que_aplica(date(2026, 12, 15)) == date(2027, 1, 1)
    assert primer_mes_que_aplica(date(2026, 3, 2)) == date(2026, 4, 1)
    assert "enero de 2027" in texto_aplicacion(date(2026, 12, 15))


# ---------- cambiar valor ----------
def test_cambiar_valor_guarda_con_fecha_y_conserva_el_anterior(edicion, almacen):
    propuesta = edicion.preparar_cambio("Urology", "NORMAL", "890294", "$ 110.000", "01/10/2026")
    texto = propuesta.texto_confirmacion()
    assert "Valor actual: $ 100.000" in texto and "$ 110.000" in texto and "01/10/2026" in texto
    assert "copia de respaldo" in texto
    assert almacen.valor("Urology", "890294", "2026-10-01") == 100000  # todavía no se guardó
    propuesta.aplicar()
    assert almacen.valor("Urology", "890294", "2026-09-30") == 100000
    assert almacen.valor("Urology", "890294", "2026-10-01") == 110000
    assert almacen.valor("Urology", "890294", "2026-10-01", TARIFARIO_COOSALUD) == 90000  # el otro tarifario no cambia
    assert list(almacen.carpeta_respaldos.glob("tarifas_*.db"))


def test_cambiar_valor_de_un_valor_fijo(edicion, almacen):
    edicion.preparar_cambio("Nefrología", TARIFARIO_FIJO, "VALOR_BASE", "38000", "01/01/2027").aplicar()
    assert almacen.valor("Nefrología", "VALOR_BASE", "2026-12-31", TARIFARIO_FIJO) == 37000
    assert almacen.valor("Nefrología", "VALOR_BASE", "2027-01-01", TARIFARIO_FIJO) == 38000


@pytest.mark.parametrize(
    "codigo, valor, fecha, parte",
    [("999999", "100", "01/10/2026", "no existe"),
     ("890294", "100000", "01/10/2026", "igual"),
     ("890294", "110000", "01/01/2000", "posterior"),
     ("890294", "110000", "31/12/1999", "posterior"),
     ("890294", "0", "01/10/2026", "mayor que cero"),
     ("890294", "110000", "mañana", "no es válida")],
)
def test_cambios_invalidos_no_se_preparan(edicion, codigo, valor, fecha, parte):
    with pytest.raises(ErrorTarifas, match=parte):
        edicion.preparar_cambio("Urology", "NORMAL", codigo, valor, fecha)


def test_fecha_pasada_trae_aviso_pero_se_puede_guardar(edicion):
    propuesta = edicion.preparar_cambio("Urology", "NORMAL", "890294", "110000", "01/03/2026")
    assert propuesta.avisos and "ya pasó" in propuesta.texto_confirmacion()
    sin_aviso = edicion.preparar_cambio("Urology", "NORMAL", "890294", "110000", "01/12/2026")
    assert not sin_aviso.avisos


def test_una_fecha_a_mitad_de_mes_avisa_desde_que_liquidacion_aplica(edicion):
    texto = edicion.preparar_cambio("Urology", "NORMAL", "890294", "110000", "15/12/2026").texto_confirmacion()
    assert "enero de 2027" in texto


# ---------- agregar ----------
def test_agregar_codigo_nuevo(edicion, almacen):
    edicion.preparar_alta("Urology", "NORMAL", "577777", "PROCEDIMIENTO NUEVO", "250.000", "01/12/2026").aplicar()
    assert almacen.valor("Urology", "577777", "2026-12-01") == 250000
    assert almacen.valor("Urology", "577777", "2026-11-30") is None
    assert almacen.nombres("Urology", "2026-12-01")["577777"] == "PROCEDIMIENTO NUEVO"


@pytest.mark.parametrize(
    "tarifario, codigo, nombre, valor, parte",
    [("NORMAL", "890294", "X", "100", "ya existe"),
     ("NORMAL", "", "X", "100", "Falta el código"),
     ("NORMAL", "5", "", "100", "Falta el nombre"),
     ("NORMAL", "5", "X", "", "Falta el valor"),
     (TARIFARIO_FIJO, "5", "X", "100", "valores fijos")],
)
def test_altas_invalidas(edicion, tarifario, codigo, nombre, valor, parte):
    with pytest.raises(ErrorTarifas, match=parte):
        edicion.preparar_alta("Urology", tarifario, codigo, nombre, valor, "01/12/2026")


def test_agregar_en_coosalud_no_toca_el_normal(edicion, almacen):
    edicion.preparar_alta("Urology", TARIFARIO_COOSALUD, "623001", "CIRUGÍA X", "400000", "01/12/2026").aplicar()
    assert almacen.valor("Urology", "623001", "2026-12-01", TARIFARIO_COOSALUD) == 400000
    assert almacen.valor("Urology", "623001", "2026-12-01") == 500000


# ---------- desactivar y reactivar ----------
def test_desactivar_y_reactivar(edicion, almacen):
    edicion.preparar_baja("Urology", "NORMAL", "623001", "01/11/2026").aplicar()
    assert almacen.valor("Urology", "623001", "2026-10-31") == 500000
    assert almacen.valor("Urology", "623001", "2026-11-01") is None
    with pytest.raises(ErrorTarifas, match="ya estaba desactivado"):
        edicion.preparar_baja("Urology", "NORMAL", "623001", "01/12/2026")
    with pytest.raises(ErrorTarifas, match="ese día o después"):
        edicion.preparar_cambio("Urology", "NORMAL", "623001", "520000", "15/10/2026")
    texto = edicion.preparar_cambio("Urology", "NORMAL", "623001", "520000", "01/12/2026").texto_confirmacion()
    assert "Sin tarifa desde el 01/11/2026" in texto
    edicion.preparar_cambio("Urology", "NORMAL", "623001", "520000", "01/12/2026").aplicar()
    assert almacen.valor("Urology", "623001", "2026-11-15") is None
    assert almacen.valor("Urology", "623001", "2026-12-01") == 520000


def test_desactivar_invalidos(edicion):
    with pytest.raises(ErrorTarifas, match="no existe"):
        edicion.preparar_baja("Urology", "NORMAL", "999999", "01/12/2026")
    with pytest.raises(ErrorTarifas, match="posterior"):
        edicion.preparar_baja("Urology", "NORMAL", "623001", "01/01/2000")
    with pytest.raises(ErrorTarifas, match="valores fijos"):
        edicion.preparar_baja("Nefrología", TARIFARIO_FIJO, "VALOR_BASE", "01/12/2026")


def test_la_nueva_vigencia_no_puede_solaparse_con_una_cerrada(almacen):
    almacen.desactivar("Urology", "623001", "2026-06-01")
    with pytest.raises(ErrorTarifas, match="dejó de tener tarifa"):
        almacen.establecer("Urology", "623001", 1, "2026-03-01")
    almacen.establecer("Urology", "623001", 600000, "2026-06-01")  # el mismo día del cierre sí se puede
    assert almacen.valor("Urology", "623001", "2026-06-01") == 600000


# ---------- códigos repetidos en el Excel ----------
def test_repetidos_solo_cuando_los_valores_son_distintos():
    ocurrencias = {
        ("NORMAL", "1"): [{"nombre": "A", "valor": 10}, {"nombre": "B", "valor": 20}],
        ("NORMAL", "2"): [{"nombre": "A", "valor": 10}, {"nombre": "A", "valor": 10}],
        ("NORMAL", "3"): [{"nombre": "A", "valor": 10}],
    }
    r = repetidos_con_valores_distintos(ocurrencias)
    assert [x["codigo"] for x in r] == ["1"] and len(r[0]["opciones"]) == 2


def _urology_con_hoja(filas):
    import pandas as pd

    from honorarios_app.specialties.urology import UrologyVistos

    u = UrologyVistos.__new__(UrologyVistos)
    datos = []
    for fila in filas:
        linea = [None] * 12
        linea[4], linea[6], linea[7] = fila[:3]
        if len(fila) > 3:
            linea[9], linea[10], linea[11] = fila[3:]
        datos.append(linea)
    u.df_tarifario = pd.DataFrame(datos)
    return u


def test_urology_detecta_repetidos_sin_cambiar_lo_que_lee():
    filas = [
        (570503, "CON EQUIPO", 1000000),
        (570503, "SIN EQUIPO", 350000),
        (890294, "CONSULTA", 100000),
        (890294, "CONSULTA", 100000),
    ]
    u = _urology_con_hoja(filas)
    ocurrencias: dict = {}
    con, _ = u._leer_tarifario_hoja(ocurrencias=ocurrencias)
    sin, _ = _urology_con_hoja(filas)._leer_tarifario_hoja()
    assert con == sin and con["570503"]["valor"] == 350000  # gana la última, como siempre
    r = repetidos_con_valores_distintos(ocurrencias)
    assert [x["codigo"] for x in r] == ["570503"]
    assert [o["valor"] for o in r[0]["opciones"]] == [1000000, 350000]


# ---------- importar desde Excel ----------
@pytest.fixture
def excel_falso(tmp_path, monkeypatch):
    ruta = tmp_path / "tarifario.xlsx"
    ruta.write_bytes(b"x")
    filas = [
        {"codigo": "890294", "nombre": "CONSULTA UROLOGÍA", "valor": 100000.0, "tarifario": "NORMAL"},  # igual
        {"codigo": "623001", "nombre": "CIRUGÍA X", "valor": 550000.0, "tarifario": "NORMAL"},  # cambia
        {"codigo": "570503", "nombre": "SIN EQUIPO", "valor": 350000.0, "tarifario": "NORMAL"},  # nuevo, repetido
        {"codigo": "577312", "nombre": "NO OFERTADO", "valor": 0.0, "tarifario": "NORMAL"},  # nuevo sin valor
    ]
    repetidos = [{
        "tarifario": "NORMAL", "codigo": "570503",
        "opciones": [{"nombre": "CON EQUIPO", "valor": 1000000.0}, {"nombre": "SIN EQUIPO", "valor": 350000.0}],
    }]
    monkeypatch.setattr(modulo, "leer_filas_excel", lambda esp, r: ("Urology", [dict(f) for f in filas], repetidos))
    return ruta


def test_importar_clasifica_y_avisa_de_los_repetidos(edicion, excel_falso):
    previa = edicion.previsualizar_importacion("Urology", excel_falso, "01/12/2026")
    c = previa.clasificar()
    assert [n.codigo for n in c.nuevos] == ["570503", "577312"]
    assert [x.codigo for x in c.cambios] == ["623001"] and c.cambios[0].actual == 500000
    assert c.iguales == 1 and not c.conflictos
    assert len(previa.repetidos) == 1 and previa.repetidos[0].elegido == 1  # por defecto, la última fila
    assert "$ 1.000.000" in previa.repetidos[0].texto_opcion(0)


def test_importar_usa_el_valor_que_elige_la_persona(edicion, almacen, excel_falso):
    previa = edicion.previsualizar_importacion("Urology", excel_falso, "01/12/2026")
    previa.elegir("NORMAL", "570503", 0)
    propuesta = previa.propuesta()
    assert "repetidos" in propuesta.texto_confirmacion()
    assert almacen.valor("Urology", "570503", "2026-12-01") is None  # nada se guarda antes de confirmar
    mensaje = propuesta.aplicar()
    assert "3 códigos guardados" in mensaje
    assert almacen.valor("Urology", "570503", "2026-12-01") == 1000000
    assert almacen.valor("Urology", "623001", "2026-11-30") == 500000
    assert almacen.valor("Urology", "623001", "2026-12-01") == 550000
    assert almacen.valor("Urology", "577312", "2026-12-01") == 0  # nuevo y sin valor: queda guardado como "Sin valor"


def test_importar_por_defecto_gana_la_ultima_fila(edicion, almacen, excel_falso):
    edicion.previsualizar_importacion("Urology", excel_falso, "01/12/2026").propuesta().aplicar()
    assert almacen.valor("Urology", "570503", "2026-12-01") == 350000


def test_importar_dos_veces_no_repite_nada(edicion, excel_falso):
    edicion.previsualizar_importacion("Urology", excel_falso, "01/12/2026").propuesta().aplicar()
    segunda = edicion.previsualizar_importacion("Urology", excel_falso, "01/01/2027")
    assert not segunda.puede_aplicar()
    with pytest.raises(ErrorTarifas, match="nada nuevo"):
        segunda.propuesta()


def test_importar_con_fecha_anterior_a_una_vigencia_existente_no_guarda_nada(edicion, almacen, excel_falso):
    almacen.establecer("Urology", "623001", 520000, "2026-11-01")
    previa = edicion.previsualizar_importacion("Urology", excel_falso, "01/10/2026")
    assert previa.clasificar().conflictos and not previa.puede_aplicar()
    with pytest.raises(ErrorTarifas, match="623001"):
        previa.propuesta()
    with pytest.raises(ErrorTarifas):
        previa.aplicar()
    assert almacen.valor("Urology", "570503", "2026-10-01") is None


def test_un_codigo_existente_sin_valor_en_el_excel_no_se_toca(edicion, almacen, monkeypatch, tmp_path):
    ruta = tmp_path / "t.xlsx"
    ruta.write_bytes(b"x")
    filas = [{"codigo": "890294", "nombre": "CONSULTA UROLOGÍA", "valor": 0.0, "tarifario": "NORMAL"}]
    monkeypatch.setattr(modulo, "leer_filas_excel", lambda esp, r: ("Urology", filas, []))
    previa = edicion.previsualizar_importacion("Urology", ruta, "01/12/2026")
    assert previa.clasificar().sin_valor_ignorados == ["890294"]
    assert not previa.puede_aplicar()
    assert almacen.valor("Urology", "890294", "2026-12-01") == 100000


def test_importar_errores_claros(edicion, tmp_path):
    with pytest.raises(ErrorTarifas, match="No se encontró"):
        edicion.previsualizar_importacion("Urology", tmp_path / "no_existe.xlsx", "01/12/2026")
    malo = tmp_path / "malo.xlsx"
    malo.write_bytes(b"no es un excel")
    with pytest.raises(ErrorTarifas):
        edicion.previsualizar_importacion("Urology", malo, "01/12/2026")
    with pytest.raises(ErrorTarifas, match="fecha"):
        edicion.previsualizar_importacion("Urology", malo, "ayer")


def test_solo_algunas_especialidades_importan_desde_excel():
    assert EdicionTarifas.importa_desde_excel("Urology") and EdicionTarifas.importa_desde_excel("Pediatría")
    assert not EdicionTarifas.importa_desde_excel("Nefrología")
