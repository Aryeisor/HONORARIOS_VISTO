"""Configuración común de pytest: deja la raíz del proyecto disponible para importar."""
from __future__ import annotations

import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[1]
if str(RAIZ) not in sys.path:
    sys.path.insert(0, str(RAIZ))


import pytest


@pytest.fixture(autouse=True)
def _logs_en_carpeta_temporal(monkeypatch, tmp_path_factory):
    """Las pruebas no deben dejar registros dentro del proyecto."""
    monkeypatch.setenv("HONORARIOS_LOG_DIR", str(tmp_path_factory.mktemp("logs")))


@pytest.fixture(autouse=True)
def _tarifas_en_carpeta_temporal(monkeypatch, tmp_path_factory):
    """Las pruebas usan su propia base de tarifas, nunca la real de la aplicación."""
    monkeypatch.setenv("HONORARIOS_DATA_DIR", str(tmp_path_factory.mktemp("datos")))
