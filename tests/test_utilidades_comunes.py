"""Fase 2A: las utilidades movidas a la clase base dan lo mismo que las versiones que tenía cada especialidad.

Las funciones `_antes_*` son copias literales del código anterior a la Fase 2A.
"""
from __future__ import annotations

import re

import numpy as np
import pandas as pd
import pytest

from honorarios_app.specialties.nefrologia import NefrologiaVistos
from honorarios_app.specialties.neumologia import NeumologiaVistos
from honorarios_app.specialties.neurocirugia import NeurocirugiaVistos
from honorarios_app.specialties.pediatria import PediatriaVistos
from honorarios_app.specialties.urology import UrologyVistos

MUESTRAS = [
    None, np.nan, pd.NA, "", " ", "  ", "nan", "NaN", "Ana  María", "  ana\tmaría\n", "NO. FAC", "No.  Fac ",
    "VLR. A AUTORIZAR", "Identificación", "IDENTIFICACIÓN", "Peña  Núñez", 123, 12.0, 1234567890.0, "0012", "a\nb",
    "ÁÉÍÓÚ (x).", "  Fecha  del servicio ",
]
ALIAS = [
    ["FECHA"], ["IDENTIFICACION", "CEDULA"], ["NO FAC", "FACTURA"], ["NOMBRE"], ["VLR. A AUTORIZAR", "SALDO"],
    ["CODIGO PROCEDIMIENTO", "CUPS"], ["XYZ"],
]
COLUMNAS = [
    ["TIPO FAC", "No FAC", "FECHA", "IDENTIFICACION PACIENTE", "NOMBRE PACIENTE", "SALDO", "VLR. A AUTORIZAR"],
    ["Fecha  del servicio", "No. FAC", "Cedula", "Nombres", "Código  Procedimiento", "FECHA_ESTADO"],
    ["Unnamed: 0", "IDENTIFICACION", "FECHA DE ATENCION", "FECHA"],
]


def _crear(clase):
    return object.__new__(clase)


def _antes_neuro_clean(self, value):
    if pd.isna(value):
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def _antes_pedi_uro_clean(self, value):
    txt = self._safe_str(value)
    txt = re.sub(r"\s+", " ", txt)
    return txt.strip()


def _antes_nefro_neumo_clean(self, value):
    if pd.isna(value):
        return ""
    return str(value).strip()


def _antes_neuro_find(self, columns, aliases):
    normalized = {self._clean_col_name(c).upper(): c for c in columns}
    for alias in aliases:
        alias_u = self._clean_col_name(alias).upper()
        for norm, original in normalized.items():
            if norm == alias_u or alias_u in norm:
                return original
    return None


def _antes_neuro_name(self, value):
    txt = self._safe_str(value).upper()
    return re.sub(r"\s+", " ", txt).strip()


def _antes_pedi_name(self, value):
    txt = self._safe_str(value)
    txt = re.sub(r"\s+", " ", txt)
    return txt.strip().upper()


def _antes_uro_name(self, value):
    txt = self._safe_str(value).upper().replace("\n", " ").replace("\t", " ")
    txt = re.sub(r"\s+", " ", txt)
    return txt.strip()


@pytest.mark.parametrize("valor", MUESTRAS, ids=repr)
def test_clean_col_name_igual_que_antes(valor):
    for clase, antes in (
        (NeurocirugiaVistos, _antes_neuro_clean),
        (PediatriaVistos, _antes_pedi_uro_clean),
        (UrologyVistos, _antes_pedi_uro_clean),
        (NefrologiaVistos, _antes_nefro_neumo_clean),
        (NeumologiaVistos, _antes_nefro_neumo_clean),
    ):
        obj = _crear(clase)
        assert obj._clean_col_name(valor) == antes(obj, valor), clase.__name__


@pytest.mark.parametrize("valor", MUESTRAS, ids=repr)
def test_normalize_name_igual_que_antes(valor):
    for clase, antes in (
        (NeurocirugiaVistos, _antes_neuro_name),
        (PediatriaVistos, _antes_pedi_name),
        (UrologyVistos, _antes_uro_name),
    ):
        obj = _crear(clase)
        assert obj._normalize_name(valor) == antes(obj, valor), clase.__name__


@pytest.mark.parametrize("aliases", ALIAS, ids=repr)
@pytest.mark.parametrize("columnas", COLUMNAS, ids=lambda c: c[0])
def test_find_matching_column_igual_que_antes(columnas, aliases):
    for clase in (NeurocirugiaVistos, PediatriaVistos):
        obj = _crear(clase)
        assert obj._find_matching_column(columnas, aliases) == _antes_neuro_find(obj, columnas, aliases)


# ---------------------------------------------------------------- Fase 2B: depuración común
def _base_de_prueba():
    df = pd.DataFrame(
        {
            "ID": ["1", "", None, "4", "5", "6"],
            "NOMBRE": ["ANA", "BETO", "CARLA", " ", None, "FELIPE"],
            "SALDO": [10, 20, 30, 40, 50, 60],
        }
    )
    df["_source_row_id"] = range(len(df))
    return df


def _antes_working_base_nefro_neuro(self, dfs):
    work = self.df_main.copy()
    ids = set()
    for df in dfs:
        if df is not None and not df.empty and "_source_row_id" in df.columns:
            ids.update(df["_source_row_id"].tolist())
    return work[~work["_source_row_id"].isin(ids)]


@pytest.mark.parametrize("clase", [NefrologiaVistos, NeurocirugiaVistos, PediatriaVistos, UrologyVistos])
def test_base_de_trabajo_igual_que_antes(clase):
    obj = _crear(clase)
    obj.df_main = _base_de_prueba()
    apartadas = [obj.df_main.iloc[[1]], None, pd.DataFrame(), obj.df_main.iloc[[3, 4]], pd.DataFrame({"x": [1]})]
    pd.testing.assert_frame_equal(
        obj._get_working_base_excluding(apartadas), _antes_working_base_nefro_neuro(obj, apartadas)
    )


@pytest.mark.parametrize("clase", [PediatriaVistos, UrologyVistos])
def test_sin_nombre_igual_que_antes(clase):
    obj = _crear(clase)
    obj.df_main = _base_de_prueba()
    obj.colmap_main = {"identificacion": "ID", "nombre": "NOMBRE"}
    obj.process_sin_nombre()
    assert list(obj.df_sin_nombre["_source_row_id"]) == [1, 2, 3, 4]


# ---------------------------------------------------------------- Fase 2C: preparar tablas para Excel
def _antes_prepare_neumo(df):
    if df is None or df.empty:
        return pd.DataFrame()
    cols = [c for c in df.columns if c != "_NO_VISTO" and not str(c).startswith("_")]
    return df[cols].copy()


def _antes_clean_neuro(df):
    if df is None or df.empty:
        return pd.DataFrame()
    return df[[c for c in df.columns if not str(c).startswith("_")]]


@pytest.mark.parametrize("clase", [NeumologiaVistos, UrologyVistos, NeurocirugiaVistos])
def test_preparar_tabla_para_excel_igual_que_antes(clase):
    obj = _crear(clase)
    tabla = pd.DataFrame({"A": [1, 2], "_NO_VISTO": [True, False], "_x": [0, 0], "FECHA": ["a", "b"], "NO_VISTO": [1, 2]})
    for entrada in (tabla, pd.DataFrame(), None):
        esperado = _antes_clean_neuro(entrada) if clase is NeurocirugiaVistos else _antes_prepare_neumo(entrada)
        pd.testing.assert_frame_equal(obj._prepare_output_df(entrada), esperado)
        pd.testing.assert_frame_equal(obj._clean(entrada), esperado)
