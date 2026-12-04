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
