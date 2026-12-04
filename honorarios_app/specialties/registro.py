"""Registro central de especialidades.

Cada especialidad se declara UNA sola vez aquí (nombre, alias, clase
procesadora y reglas de hojas). Para agregar una especialidad nueva:
1. Crear su módulo en honorarios_app/specialties/.
2. Agregar su ficha a ESPECIALIDADES.
El resto de la aplicación (procesador, validaciones, lista de la interfaz)
lee de este registro.
"""
from __future__ import annotations

import importlib
from dataclasses import dataclass, field
from typing import Any


@dataclass(frozen=True)
class EspecialidadSpec:
    nombre: str
    modulo: str
    clase: str
    alias: tuple[str, ...] = ()
    requiere_medico: bool = False
    medicos: tuple[str, ...] = ()
    prevalidar_formulario: bool = False  # revisar archivo/carpeta/nombre antes de procesar
    requisitos: dict[str, Any] = field(default_factory=dict)

    def nombres_aceptados(self) -> set[str]:
        return {self.nombre.strip().upper(), *(a.strip().upper() for a in self.alias)}

    def cargar_clase(self) -> type:
        """Importa la clase procesadora solo cuando se necesita."""
        return getattr(importlib.import_module(self.modulo), self.clase)


# Reglas de hojas (movidas tal cual desde config/specialty_requirements.py).
_REQUISITOS_HOJAS: dict[str, dict[str, Any]] = {
    "Nefrología": {
        "display_name": "Nefrología",
        "required_rules": [
            {
                "type": "contains",
                "label": "Relación médico",
                "value": "RELACION MEDICO",
            },
            {
                "type": "main_not_relation",
                "label": "Hoja principal",
                "exclude_exact": ["RELACION MEDICO"],
            },
        ],
        "optional_rules": [],
        "notes": [
            "Debe existir una hoja que contenga 'RELACION MEDICO'.",
            "Además debe existir otra hoja principal distinta de 'RELACION MEDICO'.",
            "La hoja principal no tiene nombre fijo; el sistema toma la otra hoja disponible.",
            "Si falta cualquiera de estas dos condiciones, el archivo debe bloquearse.",
        ],
    },
    "Neumología": {
        "display_name": "Neumología",
        "required_rules": [
            {
                "type": "exact",
                "label": "Relación médico",
                "value": "RELACION MEDICO",
            },
            {
                "type": "main_not_excluded",
                "label": "Hoja principal",
                "exclude_exact": [
                    "RELACION MEDICO",
                    "SIN NOMBRE",
                    "DUPLICADOS",
                    "ANULADOS",
                    "SHEET(2)",
                    "PRE",
                    "PENDIENTES X FACT",
                    "OBSERVACION",
                ],
            },
        ],
        "optional_rules": [],
        "notes": [
            "Debe existir la hoja exacta 'RELACION MEDICO'.",
            "Además debe existir una hoja principal distinta de las hojas técnicas o de salida.",
            "Si falta cualquiera de estas dos condiciones, el archivo debe bloquearse.",
        ],
    },
    "Neurocirugía": {
        "display_name": "Neurocirugía",
        "required_rules": [
            {
                "type": "workbook_not_empty",
                "label": "Hoja principal",
            },
            {
                "type": "contains",
                "label": "CIRUGIA",
                "value": "CIRUGIA",
            },
            {
                "type": "contains_all",
                "label": "INTERCONSULTAS Y EVOLUCIONES",
                "parts": ["INTERCONSULTAS", "EVOLUCIONES"],
            },
        ],
        "optional_rules": [
            {
                "type": "contains",
                "label": "HOSVIREPORT",
                "value": "HOSVIREPORT",
            },
            {
                "type": "contains_all",
                "label": "CONSULTA EXTERNA",
                "parts": ["consulta", "externa"],
            },
        ],
        "notes": [
            "El código busca primero 'SHEET0' o 'SHEET(0)'.",
            "Si no las encuentra, toma la primera hoja del libro como hoja principal.",
            "Para que el proceso funcione correctamente, deben existir también las hojas 'CIRUGIA' e 'INTERCONSULTAS Y EVOLUCIONES'.",
            "'HOSVIREPORT' queda como opcional/recomendado.",
            "Si falta una sola hoja obligatoria, el proceso debe bloquearse.",
        ],
    },
    "Pediatría": {
        "display_name": "Pediatría",
        "required_rules": [
            {
                "type": "any_of",
                "label": "Hoja principal",
                "options": ["SHEET0", "SHEET(0)", "SHEET(2)"],
            },
            {
                "type": "cirugia_or_period",
                "label": "CIRUGIA o alias mensual",
            },
            {
                "type": "exact",
                "label": "CONSULTA",
                "value": "CONSULTA",
            },
            {
                "type": "any_of",
                "label": "INTERCONSULTA",
                "options": ["INTERCONSULTA", "INTERCONS"],
            },
        ],
        "optional_rules": [
            {
                "type": "exact",
                "label": "HOSVIREPORT",
                "value": "HOSVIREPORT",
            },
            {
                "type": "exact",
                "label": "CIRUGIA PEDIATRICA (tarifario)",
                "value": "CIRUGIA PEDIATRICA",
            },
        ],
        "notes": [
            "La hoja principal puede llamarse 'Sheet0', 'Sheet(0)' o 'Sheet(2)'.",
            "La hoja 'CIRUGIA PEDIATRICA' (tarifario) ya no es obligatoria: las tarifas se leen de la base local.",
            "La hoja de cirugía puede llamarse 'CIRUGIA' o usar alias mensual como 'ENE26', 'FEB26', etc.",
            "Debe existir la hoja 'CONSULTA'.",
            "Debe existir 'INTERCONSULTA' o 'INTERCONS'.",
            "'HOSVIREPORT' queda como opcional/recomendado.",
            "Si falta una sola hoja obligatoria, el proceso debe bloquearse.",
        ],
    },
    "Urology": {
        "display_name": "Urology",
        "required_rules": [
            {
                "type": "any_of",
                "label": "Hoja principal",
                "options": ["SHEET0", "SHEET(0)", "SHEET(2)"],
            },
            {
                "type": "exact",
                "label": "HOSVIREPORT",
                "value": "HOSVIREPORT",
            },
            {
                "type": "exact",
                "label": "CIRUGIA",
                "value": "CIRUGIA",
            },
            {
                "type": "exact",
                "label": "INTERCONSULTA",
                "value": "INTERCONSULTA",
            },
            {
                "type": "exact",
                "label": "SEGUIMIENTO",
                "value": "SEGUIMIENTO",
            },
            {
                "type": "exact",
                "label": "CONSULTA EXTERNA",
                "value": "CONSULTA EXTERNA",
            },
            {
                "type": "exact",
                "label": "TOTAL",
                "value": "TOTAL",
            },
        ],
        "optional_rules": [
            {
                "type": "exact",
                "label": "UROLOGY CENTER TARIFARIO (tarifario)",
                "value": "UROLOGY CENTER TARIFARIO",
            },
        ],
        "notes": [
            "La hoja principal puede llamarse 'SHEET0', 'SHEET(0)' o 'SHEET(2)'.",
            "Todas las demás hojas listadas son obligatorias para que el procesamiento funcione correctamente.",
            "La hoja 'UROLOGY CENTER TARIFARIO' ya no es obligatoria: las tarifas se leen de la base local.",
            "Si falta una sola hoja obligatoria, el proceso debe bloquearse.",
        ],
    },
}


ESPECIALIDADES: tuple[EspecialidadSpec, ...] = (
    EspecialidadSpec(
        nombre="Nefrología",
        modulo="honorarios_app.specialties.nefrologia",
        clase="NefrologiaVistos",
        alias=("NEFROLOGIA",),
        requisitos=_REQUISITOS_HOJAS["Nefrología"],
    ),
    EspecialidadSpec(
        nombre="Neumología",
        modulo="honorarios_app.specialties.neumologia",
        clase="NeumologiaVistos",
        alias=("NEUMOLOGIA",),
        requisitos=_REQUISITOS_HOJAS["Neumología"],
    ),
    EspecialidadSpec(
        nombre="Neurocirugía",
        modulo="honorarios_app.specialties.neurocirugia",
        clase="NeurocirugiaVistos",
        alias=("NEUROCIRUGIA",),
        requisitos=_REQUISITOS_HOJAS["Neurocirugía"],
    ),
    EspecialidadSpec(
        nombre="Pediatría",
        modulo="honorarios_app.specialties.pediatria",
        clase="PediatriaVistos",
        alias=("PEDIATRIA",),
        requisitos=_REQUISITOS_HOJAS["Pediatría"],
    ),
    EspecialidadSpec(
        nombre="Urology",
        modulo="honorarios_app.specialties.urology",
        clase="UrologyVistos",
        alias=("UROLOGIA", "UROLOGÍA"),
        prevalidar_formulario=True,
        requisitos=_REQUISITOS_HOJAS["Urology"],
    ),
)


def listar_nombres() -> list[str]:
    return [e.nombre for e in ESPECIALIDADES]


def buscar_especialidad(nombre: str) -> EspecialidadSpec | None:
    """Busca por nombre visible o alias, sin distinguir mayúsculas."""
    clave = str(nombre).strip().upper()
    for e in ESPECIALIDADES:
        if clave in e.nombres_aceptados():
            return e
    return None


def requiere_prevalidacion_formulario(nombre: str) -> bool:
    ficha = buscar_especialidad(nombre)
    return bool(ficha and ficha.prevalidar_formulario)
