"""Historial de liquidaciones, Total pagado, Terminado, clave y auditoría (Fase 5E)."""
from __future__ import annotations

from datetime import datetime

import pytest
from openpyxl import Workbook

from honorarios_app.core.liquidaciones import (
    ESTADO_EDICION,
    ESTADO_TERMINADO,
    AlmacenLiquidaciones,
    mes_para_guardar,
    mes_para_mostrar,
)
from honorarios_app.core.pendientes import leer_pendientes
from honorarios_app.core.tarifas import ErrorTarifas


@pytest.fixture
def almacen(tmp_path):
    return AlmacenLiquidaciones(tmp_path / "liquidaciones.db", usuario="contadora")


def _liquidar(almacen, esp="Urology", mes="08/2026", **kw):
    return almacen.registrar(esp, mes, "entrada.xlsx", "salida.xlsx", registros=10, no_facturables=2, **kw)


# ---------- registrar y filtrar ----------
def test_se_guarda_y_sobrevive_a_reabrir_la_base(tmp_path):
    a = AlmacenLiquidaciones(tmp_path / "x.db", usuario="ana")
    liq_id = _liquidar(a, pendientes=3)
    b = AlmacenLiquidaciones(tmp_path / "x.db")
    liq = b.obtener(liq_id)
    assert (liq.especialidad, liq.mes_texto, liq.registros, liq.no_facturables, liq.pendientes) == ("Urology", "08/2026", 10, 2, 3)
    assert liq.total_pagado is None and liq.estado == ESTADO_EDICION and liq.usuario == "ana"


def test_meses():
    assert mes_para_guardar("08/2026") == "2026-08" and mes_para_guardar("x") == ""
    assert mes_para_mostrar("2026-08") == "08/2026" and mes_para_mostrar("") == ""


def test_filtros_y_totales(almacen):
    a = _liquidar(almacen, "Urology", "08/2026")
    b = _liquidar(almacen, "Pediatría", "08/2026")
    c = _liquidar(almacen, "Urology", "09/2026")
    almacen.establecer_total_pagado(a, "1.500.000")
    almacen.establecer_total_pagado(b, "500000")
    almacen.terminar(b)
    assert [x.id for x in almacen.listar()] == [c, b, a]  # la más reciente primero
    assert {x.id for x in almacen.listar(especialidad="Urology")} == {a, c}
    assert [x.id for x in almacen.listar(mes="08/2026", especialidad="Urology")] == [a]
    assert [x.id for x in almacen.listar(estado=ESTADO_TERMINADO)] == [b]
    assert {x.id for x in almacen.listar(estado=ESTADO_EDICION)} == {a, c}
    t = almacen.totales(almacen.listar())
    assert (t.cantidad, t.con_total, t.sin_total, t.total_pagado) == (3, 2, 1, 2_000_000)
    assert "1 sin total pagado" in t.texto() and "$ 2.000.000" in t.texto()
    assert almacen.especialidades() == ["Pediatría", "Urology"] and almacen.meses() == ["09/2026", "08/2026"]


# ---------- total pagado ----------
def test_el_total_se_puede_cambiar_las_veces_que_haga_falta_y_queda_en_la_auditoria(almacen):
    liq = _liquidar(almacen)
    almacen.establecer_total_pagado(liq, "$ 1.000.000")
    almacen.establecer_total_pagado(liq, "1.250.500,50")
    assert almacen.obtener(liq).total_pagado == pytest.approx(1250500.5)
    cambios = [r for r in almacen.auditoria(liq) if r.accion == "Total pagado cambiado"]
    assert [(r.anterior, r.nuevo) for r in reversed(cambios)] == [("", "1000000.00"), ("1000000.00", "1250500.50")]
    assert all(r.usuario == "contadora" and r.fecha_hora for r in cambios)


@pytest.mark.parametrize("texto", ["", "abc", "-5", "12a"])
def test_totales_invalidos(almacen, texto):
    liq = _liquidar(almacen)
    with pytest.raises(ErrorTarifas):
        almacen.establecer_total_pagado(liq, texto)
    assert almacen.obtener(liq).total_pagado is None


def test_cero_es_un_total_valido_y_el_mismo_valor_no_cambia_nada(almacen):
    liq = _liquidar(almacen)
    almacen.establecer_total_pagado(liq, "0")
    assert almacen.obtener(liq).total_pagado == 0
    with pytest.raises(ErrorTarifas, match="igual"):
        almacen.establecer_total_pagado(liq, "0")


# ---------- terminado y reapertura ----------
def test_terminado_bloquea_el_total(almacen):
    liq = _liquidar(almacen)
    with pytest.raises(ErrorTarifas, match="antes de marcarla"):
        almacen.terminar(liq)
    almacen.establecer_total_pagado(liq, "100000")
    terminada = almacen.terminar(liq)
    assert terminada.terminado and terminada.terminado_por == "contadora" and terminada.terminado_en
    with pytest.raises(ErrorTarifas, match="Terminada"):
        almacen.establecer_total_pagado(liq, "200000")
    with pytest.raises(ErrorTarifas, match="ya está Terminada"):
        almacen.terminar(liq)
    assert almacen.obtener(liq).total_pagado == 100000


def test_reabrir_pide_la_clave_y_anota_los_intentos(almacen):
    liq = _liquidar(almacen)
    almacen.establecer_total_pagado(liq, "100000")
    almacen.terminar(liq)
    with pytest.raises(ErrorTarifas, match="no se ha creado la clave"):
        almacen.reabrir(liq, "lo-que-sea")
    almacen.crear_clave("clave-segura", "clave-segura")
    with pytest.raises(ErrorTarifas, match="no es correcta"):
        almacen.reabrir(liq, "mal")
    assert almacen.obtener(liq).terminado
    reabierta = almacen.reabrir(liq, "clave-segura")
    assert not reabierta.terminado and reabierta.terminado_en is None and reabierta.total_pagado == 100000
    almacen.establecer_total_pagado(liq, "120000")  # ya se puede volver a editar
    acciones = [r.accion for r in reversed(almacen.auditoria(liq))]
    assert acciones == ["Liquidación creada", "Total pagado cambiado", "Terminado",
                        "Intento fallido de clave", "Reabierto", "Total pagado cambiado"]


def test_no_se_reabre_lo_que_no_esta_terminado(almacen):
    liq = _liquidar(almacen)
    almacen.crear_clave("clave-segura", "clave-segura")
    with pytest.raises(ErrorTarifas, match="no está Terminada"):
        almacen.reabrir(liq, "clave-segura")


# ---------- clave ----------
def test_la_clave_se_guarda_cifrada_nunca_en_texto(tmp_path):
    a = AlmacenLiquidaciones(tmp_path / "x.db")
    assert not a.hay_clave()
    a.crear_clave("MiClave2026", "MiClave2026")
    assert a.hay_clave()
    assert b"MiClave2026" not in (tmp_path / "x.db").read_bytes()
    with a._conectar() as con:
        valor = con.execute("SELECT valor FROM configuracion").fetchone()["valor"]
    assert valor.startswith("pbkdf2$")
    # dos bases con la misma clave no dan la misma huella (cada una tiene su sal)
    b = AlmacenLiquidaciones(tmp_path / "y.db")
    b.crear_clave("MiClave2026", "MiClave2026")
    with b._conectar() as con:
        assert con.execute("SELECT valor FROM configuracion").fetchone()["valor"] != valor


@pytest.mark.parametrize("clave, confirmacion, parte", [("corta", "corta", "al menos"), ("clave-larga", "otra-clave", "no son iguales")])
def test_claves_invalidas(almacen, clave, confirmacion, parte):
    with pytest.raises(ErrorTarifas, match=parte):
        almacen.crear_clave(clave, confirmacion)
    assert not almacen.hay_clave()


def test_cambiar_la_clave(almacen):
    almacen.crear_clave("clave-uno", "clave-uno")
    with pytest.raises(ErrorTarifas, match="Ya existe"):
        almacen.crear_clave("otra-clave", "otra-clave")
    with pytest.raises(ErrorTarifas, match="actual no es correcta"):
        almacen.cambiar_clave("mala", "clave-dos", "clave-dos")
    almacen.cambiar_clave("clave-uno", "clave-dos", "clave-dos")
    liq = _liquidar(almacen)
    almacen.establecer_total_pagado(liq, "5")
    almacen.terminar(liq)
    with pytest.raises(ErrorTarifas):
        almacen.reabrir(liq, "clave-uno")
    almacen.reabrir(liq, "clave-dos")
    acciones = {r.accion for r in almacen.auditoria()}
    assert {"Clave creada", "Clave cambiada", "Intento fallido de clave"} <= acciones


# ---------- hoja PENDIENTES X FACT ----------
def test_pendientes_de_una_tabla_simple(tmp_path):
    from honorarios_app.core.pendientes import secciones_de_filas

    s = secciones_de_filas([
        ["IDENTIFICACION", "NOMBRE", "FECHA", "OBSERVACION"],
        ["1", "ANA", "01/08/2026", ""],
        ["2", "LUIS", "02/08/2026", ""],
    ])
    assert len(s) == 1 and s[0].titulo == "" and s[0].encabezados[0] == "IDENTIFICACION" and len(s[0].filas) == 2


def test_pendientes_de_urology_sin_las_marcas_title_header_data_blank():
    from honorarios_app.core.pendientes import secciones_de_filas

    filas = [
        ["TITLE", "PENDIENTES X FACTURAR INTERCONSULTAS UROLOGY AGOSTO 2026", "", ""],
        ["BLANK", "", "", ""],
        ["HEADER", "FECHA", "NOMBRE", "OBSERVACION"],
        ["DATA", "16/08/2026", "MARIA", ""],
        ["DATA", "17/08/2026", "LUIS", ""],
        ["BLANK", "", "", ""],
        ["TITLE", "PENDIENTES X FACTURAR CIRUGIA UROLOGY AGOSTO 2026", "", ""],
        ["BLANK", "", "", ""],
        ["HEADER", "FECHA", "NOMBRE", "OBSERVACION"],
        ["DATA", "19/08/2026", "ANA", ""],
    ]
    s = secciones_de_filas(filas)
    assert [x.titulo for x in s] == [
        "PENDIENTES X FACTURAR INTERCONSULTAS UROLOGY AGOSTO 2026",
        "PENDIENTES X FACTURAR CIRUGIA UROLOGY AGOSTO 2026",
    ]
    assert s[0].encabezados == ["FECHA", "NOMBRE", "OBSERVACION"]
    assert s[0].filas == [["16/08/2026", "MARIA", ""], ["17/08/2026", "LUIS", ""]] and len(s[1].filas) == 1
    todo = [c for sec in s for f in [sec.encabezados, *sec.filas] for c in f]
    assert not {"TITLE", "BLANK", "HEADER", "DATA"} & set(todo)


def test_pendientes_con_varias_tablas_y_sin_registros_como_neurocirugia_y_pediatria():
    from honorarios_app.core.pendientes import secciones_de_filas

    filas = [
        ["PROCEDIMIENTOS PENDIENTES X FACTURAR-NEUROCIRUGIA", "", "", ""],
        ["TIPO", "FECHA", "CC", "NOMBRE"],
        ["PROCEDIMIENTO", "05/09/2026", "37254584", "ASTRID"],
        ["PENDIENTES X FACTURAR CONSULTA EXTERNA-NEUROCIRUGIA", "", "", ""],
        ["SIN REGISTROS", "", "", ""],
    ]
    s = secciones_de_filas(filas)
    assert len(s) == 2 and len(s[0].filas) == 1
    assert s[1].aviso == "SIN REGISTROS" and not s[1].filas and not s[1].encabezados


def test_leer_la_hoja_de_pendientes(tmp_path):
    libro = Workbook()
    libro.active.title = "TOTAL"
    hoja = libro.create_sheet("PENDIENTES X FACT")
    hoja.append(["PENDIENTES X FACTURAR UROLOGY AGOSTO 2026"])
    hoja.append([])
    hoja.append(["FECHA", "PACIENTE", "CÓDIGO", "VALOR"])
    hoja.append(["01/08/2026", "ANA", 890294, 100000.0])
    hoja.append([None, None, None, None])
    hoja.append(["02/08/2026", "LUIS", 623001, 500000])
    ruta = tmp_path / "salida.xlsx"
    libro.save(ruta)
    h = leer_pendientes(ruta)
    assert h.total_filas == 2 and len(h.secciones) == 1
    assert h.secciones[0].titulo == "PENDIENTES X FACTURAR UROLOGY AGOSTO 2026"
    assert h.secciones[0].encabezados == ["FECHA", "PACIENTE", "CÓDIGO", "VALOR"]
    assert h.secciones[0].filas == [["01/08/2026", "ANA", "890294", "100000"], ["02/08/2026", "LUIS", "623001", "500000"]]


def test_pendientes_errores_claros(tmp_path):
    with pytest.raises(ErrorTarifas, match="No se encontró"):
        leer_pendientes(tmp_path / "no_existe.xlsx")
    libro = Workbook()
    ruta = tmp_path / "sin_hoja.xlsx"
    libro.save(ruta)
    with pytest.raises(ErrorTarifas, match="no tiene la hoja"):
        leer_pendientes(ruta)
    malo = tmp_path / "malo.xlsx"
    malo.write_bytes(b"no es excel")
    with pytest.raises(ErrorTarifas, match="No se pudo abrir"):
        leer_pendientes(malo)


# ---------- mes liquidado vs mes en que se hizo ----------
def test_filtro_por_mes_en_que_se_hizo_la_liquidacion(almacen):
    a = _liquidar(almacen, "Urology", "08/2026")   # liquidada ahora
    b = _liquidar(almacen, "Pediatría", "07/2026")
    with almacen._conectar() as con:  # b se hizo en otro mes
        con.execute("UPDATE liquidaciones SET creado_en='2026-09-15T10:00:00' WHERE id=?", (b,))
    este_mes = mes_para_mostrar(datetime.now().strftime("%Y-%m"))
    assert set(almacen.meses_hechas()) == {este_mes, "09/2026"}
    assert [x.id for x in almacen.listar(mes_hecha="09/2026")] == [b]
    assert [x.id for x in almacen.listar(mes_hecha=este_mes)] == [a]
    # son filtros distintos: el mes liquidado (período del Excel) no es el mes en que se hizo
    assert [x.id for x in almacen.listar(mes="07/2026")] == [b]
    assert almacen.listar(mes="07/2026", mes_hecha="08/2026") == []


# ---------- propuestas (lo que la pantalla confirma antes de guardar) ----------
def test_propuestas_de_total_terminar_y_reabrir(almacen):
    liq = _liquidar(almacen)
    propuesta = almacen.preparar_total(liq, "1.000.000")
    texto = propuesta.texto_confirmacion()
    assert "Total pagado actual: —" in texto and "$ 1.000.000" in texto and "copia de respaldo" not in texto
    assert almacen.obtener(liq).total_pagado is None  # nada se guarda antes de confirmar
    assert "$ 1.000.000" in propuesta.aplicar()
    almacen.preparar_terminar(liq).aplicar()
    assert almacen.obtener(liq).terminado
    almacen.crear_clave("clave-segura", "clave-segura")
    with pytest.raises(ErrorTarifas, match="no es correcta"):
        almacen.preparar_reabrir(liq, "mal")
    assert [r.accion for r in almacen.auditoria(liq)].count("Intento fallido de clave") == 1  # una sola vez
    almacen.preparar_reabrir(liq, "clave-segura").aplicar()
    assert not almacen.obtener(liq).terminado


def test_propuestas_de_clave(almacen):
    with pytest.raises(ErrorTarifas, match="al menos"):
        almacen.preparar_crear_clave("abc", "abc")
    almacen.preparar_crear_clave("clave-uno", "clave-uno").aplicar()
    assert almacen.hay_clave()
    with pytest.raises(ErrorTarifas, match="actual no es correcta"):
        almacen.preparar_cambiar_clave("mala", "clave-dos", "clave-dos")
    almacen.preparar_cambiar_clave("clave-uno", "clave-dos", "clave-dos").aplicar()
    assert almacen._clave_correcta("clave-dos") and not almacen._clave_correcta("clave-uno")


def test_valores_del_registro_se_muestran_en_pesos():
    from honorarios_app.core.liquidaciones import valor_de_auditoria

    assert valor_de_auditoria("1250500.50") == "$ 1.250.500,50" and valor_de_auditoria("") == ""
    assert valor_de_auditoria("texto") == "texto"
