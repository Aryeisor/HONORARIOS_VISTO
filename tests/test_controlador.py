"""Controlador de la ventana: el proceso corre en un hilo y la ventana solo se toca desde el principal."""
from __future__ import annotations

import sys
import threading
import time
import types

try:  # el controlador importa tkinter solo para los diálogos de archivo; no hace falta una pantalla
    import tkinter  # noqa: F401
except ImportError:  # pragma: no cover - entornos sin Tk
    _tk = types.ModuleType("tkinter")
    _tk.filedialog = types.SimpleNamespace()
    sys.modules["tkinter"] = _tk

from honorarios_app.ui.controller import AppController  # noqa: E402
from tests.ayuda_liquidacion import buscar_unico  # noqa: E402


class VentanaFalsa:
    """Imita lo que usa el controlador y registra qué hilo llamó a cada método."""

    def __init__(self, archivo, carpeta):
        self.hilo_principal = threading.get_ident()
        self.llamadas_desde_otro_hilo = []
        self.progresos = []
        self.errores = []
        self.infos = []
        self.pendientes = []
        self.metricas = {}
        self.procesando = []
        self.paneles = []
        self.archivo, self.carpeta = archivo, carpeta

    def _marca(self, nombre):
        if threading.get_ident() != self.hilo_principal:
            self.llamadas_desde_otro_hilo.append(nombre)

    # lectura del formulario
    def get_especialidad(self): return "Neurocirugía"
    def get_archivo(self): return self.archivo
    def get_carpeta_salida(self): return self.carpeta
    def get_output_filename(self): return "salida.xlsx"

    # escritura en la ventana
    def log(self, *a, **k): self._marca("log")
    def set_estado(self, *a): self._marca("set_estado")
    def set_progreso(self, valor, texto):
        self._marca("set_progreso"); self.progresos.append((valor, texto))
    def set_especialidad_metric(self, v): self.metricas["especialidad"] = v
    def set_registros_metric(self, v): self.metricas["registros"] = v
    def set_no_fact_metric(self, v): self.metricas["no_fact"] = v
    def set_procesando(self, v): self.procesando.append(v)
    def programar(self, ms, funcion): self.pendientes.append(funcion)
    def mostrar_error(self, m): self.errores.append(m)
    def mostrar_error_detallado(self, **datos): self.errores.append(datos)
    def mostrar_info(self, t, m): self.infos.append((t, m))
    def mostrar_panel_resultado(self, panel): self.paneles.append(panel)
    def ocultar_panel_resultado(self): self.paneles.append(None)


def _correr(vista, controlador, limite=120):
    controlador.procesar()
    inicio = time.time()
    while vista.pendientes and time.time() - inicio < limite:
        vista.pendientes.pop(0)()
        time.sleep(0.02)


def test_el_proceso_corre_en_segundo_plano_y_la_ventana_se_actualiza_solo_desde_el_hilo_principal(tmp_path):
    entrada = buscar_unico("NeurocirugiaMarzo", "*_entrada.xlsx")
    vista = VentanaFalsa(str(entrada), str(tmp_path))
    controlador = AppController(vista)
    _correr(vista, controlador)

    assert not vista.errores, vista.errores
    assert (tmp_path / "salida.xlsx").exists()
    assert vista.llamadas_desde_otro_hilo == []
    assert vista.procesando == [True, False]
    assert vista.progresos and vista.progresos[-1][0] == 100
    # Neurocirugía de marzo tiene procedimientos relacionados sin facturar: la métrica ya no sale en 0
    assert vista.metricas["no_fact"] > 0


def test_un_error_se_muestra_con_paso_causa_y_registro(tmp_path):
    archivo = tmp_path / "vacio.xlsx"
    import pandas as pd
    pd.DataFrame({"a": [1]}).to_excel(archivo, index=False)
    vista = VentanaFalsa(str(archivo), str(tmp_path))
    controlador = AppController(vista)
    _correr(vista, controlador)

    assert vista.procesando == [True, False]
    assert len(vista.errores) == 1
    error = vista.errores[0]
    assert isinstance(error, dict)
    assert error["causa"]
    assert error["log_file"]


def test_los_avisos_de_codigos_sin_tarifa_se_muestran_al_terminar(tmp_path, monkeypatch):
    from honorarios_app.core.processor import ProcessResult

    vista = VentanaFalsa("x.xlsx", str(tmp_path))
    registros = []
    vista.log = lambda mensaje, tipo="info": registros.append((tipo, mensaje))
    controlador = AppController(vista)
    monkeypatch.setattr(controlador, "_guardar_historial", lambda **k: None)

    resultado = ProcessResult(
        success=True, specialty="Pediatría", output_file="s.xlsx",
        avisos=["2 código(s) sin tarifa en la base: 111111, 222222."],
    )
    controlador._terminar_proceso(resultado)

    assert ("warn", resultado.avisos[0]) in registros
    titulo, mensaje = vista.infos[-1]
    assert "Atención" in mensaje and "111111" in mensaje


def test_al_terminar_se_muestra_el_panel_de_resultado_y_se_oculta_al_empezar(tmp_path):
    entrada = buscar_unico("NeurocirugiaMarzo", "*_entrada.xlsx")
    vista = VentanaFalsa(str(entrada), str(tmp_path))
    controlador = AppController(vista)
    _correr(vista, controlador)

    assert vista.paneles[0] is None  # al empezar se oculta el panel de la liquidación anterior
    panel = vista.paneles[-1]
    assert panel is not None and panel.especialidad == "Neurocirugía"
    assert any(linea.startswith("Pendientes x fact:") for linea in panel.lineas)


def test_una_liquidacion_terminada_queda_en_el_historial_guardado(tmp_path):
    from honorarios_app.core.processor import ProcessResult

    vista = VentanaFalsa("x.xlsx", str(tmp_path))
    controlador = AppController(vista)
    resultado = ProcessResult(
        success=True, specialty="Pediatría", input_file="e.xlsx", output_file="s.xlsx",
        registros=7, no_facturables=1, mes_tarifa="08/2026", pendientes=2,
    )
    controlador._terminar_proceso(resultado)

    guardadas = controlador.almacen_liquidaciones().listar()
    assert len(guardadas) == 1
    assert (guardadas[0].especialidad, guardadas[0].mes_texto, guardadas[0].registros, guardadas[0].pendientes) == ("Pediatría", "08/2026", 7, 2)
    assert guardadas[0].total_pagado is None and not guardadas[0].terminado


def test_si_el_historial_falla_la_liquidacion_igual_termina_y_se_avisa(tmp_path, monkeypatch):
    from honorarios_app.core.processor import ProcessResult

    vista = VentanaFalsa("x.xlsx", str(tmp_path))
    registros = []
    vista.log = lambda mensaje, tipo="info": registros.append((tipo, mensaje))
    controlador = AppController(vista)
    monkeypatch.setattr(controlador, "almacen_liquidaciones", lambda: (_ for _ in ()).throw(OSError("disco lleno")))
    controlador._terminar_proceso(ProcessResult(success=True, specialty="Pediatría", output_file="s.xlsx"))
    assert any(tipo == "warn" and "historial" in m for tipo, m in registros)
    assert vista.infos and vista.infos[-1][0] == "Proceso completado"
