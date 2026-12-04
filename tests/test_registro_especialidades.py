"""Prueba de contrato del registro central de especialidades (Fase 3C)."""
from __future__ import annotations

import pytest

from honorarios_app.config import specialty_requirements as req
from honorarios_app.core.processor import Processor
from honorarios_app.services import specialty_factory
from honorarios_app.specialties import registro
from honorarios_app.specialties.registro import (
    ESPECIALIDADES,
    EspecialidadSpec,
    buscar_especialidad,
    listar_nombres,
    requiere_prevalidacion_formulario,
)

ORDEN_ESPERADO = ["Nefrología", "Neumología", "Neurocirugía", "Pediatría", "Urology"]


def test_orden_de_especialidades_se_conserva():
    assert listar_nombres() == ORDEN_ESPERADO
    assert specialty_factory.get_all_specialties() == ORDEN_ESPERADO


@pytest.mark.parametrize("ficha", ESPECIALIDADES, ids=lambda f: f.nombre)
def test_cada_ficha_cumple_el_contrato(ficha):
    clase = ficha.cargar_clase()
    assert callable(getattr(clase, "process", None))
    assert callable(getattr(clase, "resumen_metricas", None))
    assert ficha.requisitos["required_rules"], "debe tener hojas obligatorias"
    assert ficha.requisitos["notes"], "debe tener observaciones para el usuario"
    assert buscar_especialidad(ficha.nombre) is ficha
    for alias in ficha.alias:
        assert buscar_especialidad(alias) is ficha
        assert buscar_especialidad(alias.lower()) is ficha
    assert Processor()._resolve_specialty_processor(ficha.nombre) is clase


def test_nombres_y_alias_no_se_repiten():
    vistos: set[str] = set()
    for ficha in ESPECIALIDADES:
        nombres = ficha.nombres_aceptados()
        assert not (vistos & nombres)
        vistos |= nombres


def test_solo_urology_prevalida_formulario():
    activas = [e.nombre for e in ESPECIALIDADES if requiere_prevalidacion_formulario(e.nombre)]
    assert activas == ["Urology"]
    assert not requiere_prevalidacion_formulario("Inexistente")


def test_especialidad_desconocida_da_el_mismo_error():
    with pytest.raises(NotImplementedError):
        Processor()._resolve_specialty_processor("Inexistente")


def test_especialidad_nueva_aparece_sin_tocar_nada_mas(monkeypatch):
    nueva = EspecialidadSpec(
        nombre="Cardiología Prueba",
        modulo="honorarios_app.specialties.nefrologia",
        clase="NefrologiaVistos",
        alias=("CARDIOLOGIA PRUEBA",),
        requisitos={
            "display_name": "Cardiología Prueba",
            "required_rules": [{"type": "exact", "label": "HOJA X", "value": "HOJA X"}],
            "optional_rules": [],
            "notes": ["Especialidad de prueba."],
        },
    )
    monkeypatch.setattr(registro, "ESPECIALIDADES", ESPECIALIDADES + (nueva,))

    assert specialty_factory.get_all_specialties()[-1] == "Cardiología Prueba"
    assert buscar_especialidad("cardiologia prueba") is nueva
    assert Processor()._resolve_specialty_processor("Cardiología Prueba").__name__ == "NefrologiaVistos"
