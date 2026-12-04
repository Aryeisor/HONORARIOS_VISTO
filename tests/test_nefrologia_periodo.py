"""Mes liquidado de Nefrología, tomado de la relación del médico (Fase 4B)."""
from __future__ import annotations

from datetime import datetime

import pandas as pd

from honorarios_app.specialties.nefrologia import NefrologiaVistos


def _con_relacion(filas, tmp_path):
    e = NefrologiaVistos("entrada.xlsx", str(tmp_path / "s.xlsx"), progress_cb=lambda *a: None)
    e.df_relacion = pd.DataFrame(filas)
    e._infer_period_from_relacion()
    return e


def test_mes_sale_de_las_fechas_de_la_relacion(tmp_path):
    filas = [
        ["ATENCIONES DR X - NEFROLOGIA OCTUBRE-2026", None, None],
        [None, None, None],
        ["N°", "FECHA", "DOCUMENTO"],
        [1, datetime(2026, 10, 1), 111],
        [2, datetime(2026, 10, 2), 222],
        [3, datetime(2026, 11, 1), 333],  # una fecha suelta no cambia el mes
    ]
    e = _con_relacion(filas, tmp_path)
    assert (e.year, e.month) == (2026, 10)
    assert e._fecha_tarifa().isoformat() == "2026-10-01"


def test_fechas_escritas_como_texto_dia_mes_ano(tmp_path):
    filas = [
        ["N°", "FECHA", "DOCUMENTO"],
        [1, "01/10/2026", 111],
        [2, "15/10/2026", 222],
    ]
    e = _con_relacion(filas, tmp_path)
    assert (e.year, e.month) == (2026, 10)


def test_sin_fechas_usa_el_mes_del_titulo(tmp_path):
    filas = [
        ["ATENCIONES DR X NEFROLOGIA MARZO-2026", None],
        ["N°", "NOMBRE"],
        [1, "ANA"],
    ]
    e = _con_relacion(filas, tmp_path)
    assert (e.year, e.month) == (2026, 3)


def test_sin_nada_legible_usa_el_mes_actual_como_antes(tmp_path):
    e = _con_relacion([["N°", "NOMBRE"], [1, "ANA"]], tmp_path)
    assert e.month == datetime.now().month
