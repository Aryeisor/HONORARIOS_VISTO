"""Pruebas de la traducción de errores, el seguimiento de pasos y el registro en archivo."""
from __future__ import annotations

from pathlib import Path

import pytest

from honorarios_app.core.errores import (
    ColumnaFaltanteError,
    traducir_error,
)
from honorarios_app.core.processor import Processor
from honorarios_app.core.registro import RegistroEjecucion


def test_keyerror_se_traduce_a_mensaje_claro():
    traducido = traducir_error(KeyError("FECHA"), "Calcular pendientes por facturar")
    assert traducido.paso == "Calcular pendientes por facturar"
    assert "FECHA" in traducido.causa
    assert "Paso: Calcular pendientes por facturar" in traducido.mensaje_usuario()


def test_archivo_abierto_en_excel_se_explica():
    traducido = traducir_error(PermissionError(13, "denegado"), "Generar el Excel de salida")
    assert "Excel" in traducido.sugerencia


def test_falta_xlrd_se_explica():
    traducido = traducir_error(ImportError("falta", name="xlrd"), "Cargar")
    assert "xlrd" in traducido.causa


def test_error_propio_conserva_causa_y_sugerencia():
    exc = ColumnaFaltanteError("Falta la columna SALDO.", "Revise la hoja principal.")
    traducido = traducir_error(exc, "Cargar")
    assert traducido.causa == "Falta la columna SALDO."
    assert traducido.sugerencia == "Revise la hoja principal."


def test_error_desconocido_pide_enviar_el_registro():
    traducido = traducir_error(ZeroDivisionError("x"), "Paso")
    assert "inesperado" in traducido.causa
    assert "registro" in traducido.sugerencia.lower()


class _EspecialidadFalsa:
    """Imita una especialidad: sus pasos tienen los nombres reales y el tercero falla."""

    def __init__(self, input_path, output_path, progress_cb=None):
        self.progress_cb = progress_cb

    def _log(self, msg):
        self.progress_cb(msg)

    def process(self):
        self._log("Iniciando procesamiento falso")
        self.load_data()
        self.process_anulados()
        self.build_pendientes()

    def load_data(self):
        self._log("Cargando")

    def process_anulados(self):
        self._log("Anulados")

    def build_pendientes(self):
        raise KeyError("FECHA")


@pytest.fixture
def procesador_falso(monkeypatch, tmp_path):
    monkeypatch.setenv("HONORARIOS_LOG_DIR", str(tmp_path / "logs"))
    proc = Processor()
    monkeypatch.setattr(proc, "_validate_inputs", lambda **kw: None)
    monkeypatch.setattr(proc, "_validate_input_workbook", lambda **kw: {})
    monkeypatch.setattr(proc, "_resolve_specialty_processor", lambda **kw: _EspecialidadFalsa)
    return proc


def test_un_error_en_un_paso_dice_cual_paso_fallo(procesador_falso, tmp_path):
    avances: list[tuple[int, str]] = []
    resultado = procesador_falso.run(
        specialty_name="Falsa",
        input_file=str(tmp_path / "entrada.xlsx"),
        output_dir=str(tmp_path),
        output_filename="salida.xlsx",
        progress_callback=lambda p, m: avances.append((p, m)),
    )
    assert not resultado.success
    assert resultado.paso == "Calcular pendientes por facturar"
    assert "FECHA" in resultado.causa
    assert "Paso: Calcular pendientes por facturar" in resultado.error
    # el progreso nunca queda en 0 ni en un mensaje sin texto
    assert all(m for _, m in avances)
    assert all(p > 0 for p, _ in avances)
    # los mensajes de la especialidad llegan con su propio texto
    assert any(m == "Cargando" for _, m in avances)


def test_el_progreso_avanza_entre_pasos(procesador_falso, tmp_path):
    avances: list[tuple[int, str]] = []
    procesador_falso.run(
        specialty_name="Falsa",
        input_file=str(tmp_path / "entrada.xlsx"),
        output_dir=str(tmp_path),
        output_filename="salida.xlsx",
        progress_callback=lambda p, m: avances.append((p, m)),
    )
    porcentajes = [p for p, _ in avances]
    assert porcentajes == sorted(porcentajes)
    assert 45 < porcentajes[-1] < 100


def test_se_crea_un_archivo_de_registro_con_el_fallo(procesador_falso, tmp_path):
    resultado = procesador_falso.run(
        specialty_name="Falsa",
        input_file=str(tmp_path / "entrada.xlsx"),
        output_dir=str(tmp_path),
        output_filename="salida.xlsx",
    )
    assert resultado.log_file
    contenido = Path(resultado.log_file).read_text(encoding="utf-8")
    assert "Calcular pendientes por facturar" in contenido
    assert "KeyError" in contenido


def test_registro_conserva_solo_los_ultimos_30(monkeypatch, tmp_path):
    carpeta = tmp_path / "logs"
    carpeta.mkdir()
    for i in range(40):
        (carpeta / f"liquidacion_20260101_0000{i:02d}_X.log").write_text("x")
    monkeypatch.setenv("HONORARIOS_LOG_DIR", str(carpeta))
    registro = RegistroEjecucion("Prueba")
    registro.cerrar()
    assert len(list(carpeta.glob("liquidacion_*.log"))) <= 31


def test_el_error_indica_archivo_funcion_y_linea():
    # Se simula un fallo dentro de un archivo de especialidad de la app.
    codigo = compile(
        "def build_pendientes():\n    raise KeyError('FECHA')\n",
        "C:/app/honorarios_app/specialties/neurocirugia.py",
        "exec",
    )
    espacio: dict = {}
    exec(codigo, espacio)
    with pytest.raises(KeyError) as info:
        espacio["build_pendientes"]()
    traducido = traducir_error(info.value, "Cruzar la relación con lo facturado (PRE)")
    assert traducido.ubicacion == "neurocirugia.py, función build_pendientes, línea 2"
    assert "Dónde: neurocirugia.py, función build_pendientes, línea 2" in traducido.mensaje_usuario()


def test_logs_junto_a_la_app_cuando_no_hay_variable(monkeypatch, tmp_path):
    from honorarios_app.core import registro

    monkeypatch.delenv("HONORARIOS_LOG_DIR", raising=False)
    monkeypatch.setattr(registro, "_carpeta_base_app", lambda: tmp_path)
    assert registro.carpeta_logs() == tmp_path / "logs"


def test_logs_usan_alternativa_si_junto_a_la_app_no_se_puede_escribir(monkeypatch, tmp_path):
    from honorarios_app.core import registro

    monkeypatch.delenv("HONORARIOS_LOG_DIR", raising=False)
    monkeypatch.setattr(registro, "_carpeta_base_app", lambda: tmp_path)
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "local"))
    original = registro._carpeta_escribible
    monkeypatch.setattr(
        registro, "_carpeta_escribible", lambda c: False if c == tmp_path / "logs" else original(c)
    )
    assert registro.carpeta_logs() == tmp_path / "local" / "HONORARIOS_VISTO" / "logs"
