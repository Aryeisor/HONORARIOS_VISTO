"""Pruebas de la Fase 6: revisión del paquete, copia de tarifas, versión y .zip."""
from __future__ import annotations

import importlib.util
import sqlite3
import zipfile
from pathlib import Path

import pytest

RAIZ = Path(__file__).resolve().parent.parent


def _cargar(nombre: str):
    spec = importlib.util.spec_from_file_location(nombre, RAIZ / "tools" / f"{nombre}.py")
    modulo = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(modulo)
    return modulo


verificar_paquete = _cargar("verificar_paquete")


def _base_tarifas(ruta: Path, filas: int = 1) -> None:
    ruta.parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(ruta)
    con.execute("CREATE TABLE tarifas (id INTEGER PRIMARY KEY, codigo TEXT)")
    for i in range(filas):
        con.execute("INSERT INTO tarifas (codigo) VALUES (?)", (f"C{i}",))
    con.commit()
    con.close()


@pytest.fixture
def paquete(tmp_path):
    p = tmp_path / "HONORARIOS_APP_VISTO"
    (p / "_internal").mkdir(parents=True)
    (p / "_internal" / "lib.dll").write_bytes(b"x")
    (p / verificar_paquete.NOMBRE_EXE).write_bytes(b"exe")
    _base_tarifas(p / "datos" / "tarifas.db")
    return p


def test_un_paquete_limpio_no_tiene_problemas(paquete):
    assert verificar_paquete.verificar(paquete) == []


def test_no_existe_la_carpeta(tmp_path):
    assert verificar_paquete.verificar(tmp_path / "nada")


@pytest.mark.parametrize("quitar", ["exe", "interno", "datos", "tarifas"])
def test_detecta_lo_que_falta(paquete, quitar):
    import shutil
    if quitar == "exe":
        (paquete / verificar_paquete.NOMBRE_EXE).unlink()
    elif quitar == "interno":
        shutil.rmtree(paquete / "_internal")
    elif quitar == "datos":
        shutil.rmtree(paquete / "datos")
    else:
        (paquete / "datos" / "tarifas.db").unlink()
    assert verificar_paquete.verificar(paquete)


def test_tarifas_vacias_o_dañadas_se_rechazan(paquete):
    (paquete / "datos" / "tarifas.db").unlink()
    _base_tarifas(paquete / "datos" / "tarifas.db", filas=0)
    assert any("ninguna tarifa" in p for p in verificar_paquete.verificar(paquete))
    (paquete / "datos" / "tarifas.db").write_bytes(b"esto no es sqlite" * 50)
    assert verificar_paquete.verificar(paquete)


@pytest.mark.parametrize("nombre", ["liquidaciones.db", "preferencias.json", "respaldos"])
def test_datos_solo_puede_traer_tarifas(paquete, nombre):
    destino = paquete / "datos" / nombre
    destino.mkdir() if nombre == "respaldos" else destino.write_bytes(b"x")
    assert any("solo debe tener tarifas.db" in p for p in verificar_paquete.verificar(paquete))


@pytest.mark.parametrize("ruta", ["paciente.xlsx", "logs/x.log", "capturas/a.png", "liquidaciones.db", "datos_viejos/p.xls"])
def test_detecta_datos_de_pruebas_colados(paquete, ruta):
    destino = paquete / ruta
    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_bytes(b"x")
    assert verificar_paquete.verificar(paquete)


def test_los_excel_dentro_de_internal_no_se_consideran_datos(paquete):
    (paquete / "_internal" / "plantilla.xlsx").write_bytes(b"x")
    assert verificar_paquete.verificar(paquete) == []


def test_copiar_tarifas_y_comprimir(tmp_path):
    empaquetar = _cargar("empaquetar")
    origen = tmp_path / "origen" / "tarifas.db"
    _base_tarifas(origen, filas=3)
    destino = tmp_path / "paquete" / "datos" / "tarifas.db"
    empaquetar.copiar_tarifas(origen, destino)
    assert verificar_paquete._tarifas_en_base(destino) == 3

    paquete = tmp_path / "paquete"
    (paquete / "_internal").mkdir()
    (paquete / "HONORARIOS_APP_VISTO.exe").write_bytes(b"exe")
    zip_final = tmp_path / "salida.zip"
    empaquetar.comprimir(paquete, zip_final)
    with zipfile.ZipFile(zip_final) as zf:
        nombres = set(zf.namelist())
    assert "HONORARIOS_APP_VISTO/HONORARIOS_APP_VISTO.exe" in nombres
    assert "HONORARIOS_APP_VISTO/datos/tarifas.db" in nombres


def test_la_version_sale_de_un_solo_lugar():
    from honorarios_app.config.constants import APP_VERSION

    assert APP_VERSION
    principal = (RAIZ / "honorarios_app" / "ui" / "main_window.py").read_text(encoding="utf-8")
    controlador = (RAIZ / "honorarios_app" / "ui" / "controller.py").read_text(encoding="utf-8")
    assert "APP_VERSION" in principal and "APP_VERSION" in controlador
    assert "VERSION 1\"" not in principal


def test_el_spec_declara_todas_las_especialidades_porque_se_cargan_por_nombre():
    """Las especialidades se importan con importlib: sin esto el .exe no las incluye y la app falla."""
    from honorarios_app.specialties.registro import ESPECIALIDADES

    spec = (RAIZ / "HONORARIOS_APP_VISTO.spec").read_text(encoding="utf-8")
    for esp in ESPECIALIDADES:
        assert f"'{esp.modulo}'" in spec, f"Falta {esp.modulo} en hiddenimports del .spec"
