"""Pasos de la liquidación: nombres legibles y seguimiento del paso en curso.

Las especialidades definen sus pasos como métodos (load_data, build_pre, ...).
Aquí se envuelven en tiempo de ejecución para saber en qué paso ocurrió un error
y para avanzar la barra de progreso, sin tocar la lógica de cada especialidad.
"""
from __future__ import annotations

from typing import Callable

# Orden de referencia (también define el avance de la barra de progreso).
ETIQUETAS_PASOS: dict[str, str] = {
    "load_data": "Cargar el archivo de Hosvital y la relación del médico",
    "process_sin_nombre": "Separar filas sin nombre",
    "process_amarillo": "Revisar filas marcadas en amarillo",
    "process_anulados": "Detectar facturas anuladas",
    "process_duplicados": "Detectar duplicados",
    "build_sheet2": "Armar la base de pagos (sheet(2))",
    "_infer_period_from_pre_urology": "Detectar el periodo del archivo PRE",
    "parse_relacion_medico": "Leer la relación del médico",
    "_mark_no_vistos": "Marcar pacientes no vistos",
    "_marcar_no_vistos_sheet2": "Marcar pacientes no vistos",
    "build_pre": "Cruzar la relación con lo facturado (PRE)",
    "build_pendientes": "Calcular pendientes por facturar",
    "build_observacion": "Preparar observaciones",
    "export": "Generar el Excel de salida",
}

PORCENTAJE_INICIO = 45
PORCENTAJE_FIN = 84


class SeguimientoPasos:
    """Envuelve los pasos de una especialidad y recuerda cuál está en curso."""

    def __init__(
        self,
        instancia: object,
        al_cambiar: Callable[[int, str], None] | None = None,
    ) -> None:
        self.paso_actual = ""
        self.porcentaje = PORCENTAJE_INICIO
        self._profundidad = 0
        self._indice = 0
        self._al_cambiar = al_cambiar
        presentes = [n for n in ETIQUETAS_PASOS if callable(getattr(instancia, n, None))]
        self._total = max(len(presentes), 1)
        for nombre in presentes:
            setattr(instancia, nombre, self._envolver(nombre, getattr(instancia, nombre)))

    def _envolver(self, nombre: str, metodo: Callable) -> Callable:
        etiqueta = ETIQUETAS_PASOS[nombre]

        def paso(*args, **kwargs):
            if self._profundidad == 0:
                self.paso_actual = etiqueta
                self.porcentaje = PORCENTAJE_INICIO + int(
                    (PORCENTAJE_FIN - PORCENTAJE_INICIO) * self._indice / self._total
                )
                self._indice += 1
                if self._al_cambiar:
                    self._al_cambiar(self.porcentaje, etiqueta)
            self._profundidad += 1
            try:
                return metodo(*args, **kwargs)
            finally:
                self._profundidad -= 1

        paso.__name__ = nombre
        return paso
