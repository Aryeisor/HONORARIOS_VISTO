"""Partes de la ventana que no necesitan pantalla: colores, tamaño y preferencias."""
from __future__ import annotations

import json
import sys
import types

try:  # el controlador importa tkinter solo para los diálogos de archivo
    import tkinter  # noqa: F401
except ImportError:  # pragma: no cover - entornos sin Tk
    _tk = types.ModuleType("tkinter")
    _tk.filedialog = types.SimpleNamespace()
    sys.modules["tkinter"] = _tk

import pytest

from honorarios_app.config import preferencias
from honorarios_app.ui.controller import AppController
from honorarios_app.ui.paleta import (
    MODOS,
    PALETAS,
    PARES_DE_LECTURA,
    contraste,
    paleta,
    tema_de_modo,
)
from honorarios_app.ui.pantalla import calcular_geometria


# ---------- paleta ----------
def test_las_dos_paletas_tienen_los_mismos_colores():
    assert set(PALETAS["claro"]) == set(PALETAS["oscuro"])


@pytest.mark.parametrize("modo", MODOS)
def test_los_textos_se_leen_bien_sobre_su_fondo_en_cada_modo(modo):
    colores = paleta(modo)
    mal = [
        (texto, fondo, round(contraste(colores[texto], colores[fondo]), 2))
        for texto, fondo in PARES_DE_LECTURA
        if contraste(colores[texto], colores[fondo]) < 4.5
    ]
    assert not mal, mal


def test_contraste_de_referencia():
    assert contraste("#000000", "#FFFFFF") == pytest.approx(21.0)
    assert contraste("#777777", "#777777") == pytest.approx(1.0)


def test_modo_desconocido_cae_en_el_claro():
    assert paleta("morado") == PALETAS["claro"]


def test_tema_de_cada_modo():
    assert tema_de_modo("oscuro") == "darkly"
    assert tema_de_modo("claro") == "flatly"
    assert tema_de_modo("claro", "cosmo") == "cosmo"
    # un tema oscuro guardado como "claro" no debe dejar la ventana oscura en modo claro
    assert tema_de_modo("claro", "darkly") == "flatly"


# ---------- tamaño de la ventana ----------
@pytest.mark.parametrize(
    "pantalla",
    [(1366, 768), (1280, 720), (1536, 864), (1920, 1080), (2560, 1440), (3840, 2160)],
)
def test_la_ventana_siempre_cabe_en_la_pantalla(pantalla):
    ancho, alto = pantalla
    g = calcular_geometria(ancho, alto)
    assert g.x >= 0 and g.y >= 0
    assert g.x + g.ancho <= ancho and g.y + g.alto <= alto
    assert g.min_ancho <= g.ancho and g.min_alto <= g.alto


def test_en_un_portatil_pequeno_se_reduce_y_en_un_monitor_grande_conserva_su_tamano():
    portatil = calcular_geometria(1366, 768)
    assert portatil.ancho < 1366 and portatil.alto < 768
    monitor = calcular_geometria(1920, 1080)
    assert (monitor.ancho, monitor.alto) == (1366, 768)


def test_escalado_alto_de_windows_pantalla_logica_pequena():
    # 1920x1080 al 150 % = 1280x720 útiles: la ventana debe caber igual
    g = calcular_geometria(1280, 720)
    assert g.ancho <= 1280 and g.alto <= 720


# ---------- preferencias ----------
@pytest.fixture()
def carpeta_datos(tmp_path, monkeypatch):
    monkeypatch.setenv("HONORARIOS_DATA_DIR", str(tmp_path))
    return tmp_path


def test_sin_archivo_el_modo_es_claro(carpeta_datos):
    assert preferencias.cargar_preferencias()["modo"] == "claro"


def test_el_modo_elegido_se_guarda_y_se_recuerda(carpeta_datos):
    assert preferencias.guardar_preferencias({"modo": "oscuro"}) is True
    assert preferencias.cargar_preferencias()["modo"] == "oscuro"
    assert json.loads((carpeta_datos / "preferencias.json").read_text(encoding="utf-8")) == {"modo": "oscuro"}


@pytest.mark.parametrize("contenido", ["", "no es json", '{"modo": "rojo"}', "[1, 2]"])
def test_un_archivo_danado_no_rompe_el_arranque(carpeta_datos, contenido):
    (carpeta_datos / "preferencias.json").write_text(contenido, encoding="utf-8")
    assert preferencias.cargar_preferencias()["modo"] == "claro"


# ---------- revisión automática del archivo ----------
class VentanaRevision:
    def __init__(self, especialidad, archivo):
        self.especialidad, self.archivo = especialidad, archivo
        self.revisiones, self.registros = [], []

    def get_especialidad(self): return self.especialidad
    def get_archivo(self): return self.archivo
    def set_revision(self, tipo, texto): self.revisiones.append((tipo, texto))
    def log(self, mensaje, tipo="info"): self.registros.append((tipo, mensaje))


def test_sin_especialidad_o_archivo_la_revision_vuelve_al_mensaje_inicial():
    vista = VentanaRevision("", "")
    AppController(vista).revisar_archivo_automatico()
    assert vista.revisiones == [("info", "")]


def test_archivo_inexistente_se_avisa_sin_romper(tmp_path):
    vista = VentanaRevision("Pediatría", str(tmp_path / "no_existe.xlsx"))
    AppController(vista).revisar_archivo_automatico()
    assert vista.revisiones[-1][0] == "error"


def test_archivo_que_no_es_excel_se_avisa_sin_romper(tmp_path):
    archivo = tmp_path / "malo.xlsx"
    archivo.write_text("esto no es un excel", encoding="utf-8")
    vista = VentanaRevision("Pediatría", str(archivo))
    AppController(vista).revisar_archivo_automatico()
    assert vista.revisiones[-1][0] == "error"


def test_archivo_sin_las_hojas_obligatorias_dice_cuales_faltan(tmp_path):
    import pandas as pd

    archivo = tmp_path / "incompleto.xlsx"
    pd.DataFrame({"a": [1]}).to_excel(archivo, index=False, sheet_name="Otra")
    vista = VentanaRevision("Neurocirugía", str(archivo))
    AppController(vista).revisar_archivo_automatico()
    tipo, texto = vista.revisiones[-1]
    assert tipo == "error" and "Faltan hojas obligatorias" in texto


def test_archivo_correcto_se_marca_listo_para_liquidar():
    from tests.ayuda_liquidacion import buscar_unico

    entrada = buscar_unico("NeurocirugiaMarzo", "*_entrada.xlsx")
    vista = VentanaRevision("Neurocirugía", str(entrada))
    AppController(vista).revisar_archivo_automatico()
    assert vista.revisiones[-1][0] == "ok"
