from __future__ import annotations

from honorarios_app.config.specialty_requirements import (
    build_specialty_requirements_message,
    get_doctors_for_specialty,
    get_optional_sheet_labels,
    get_required_sheet_labels,
    get_specialty_requirements,
    specialty_requires_doctor,
    validate_workbook_for_specialty,
)


SPECIALTY_ORDER = [
    "Cardiosync",
    "Nefrología",
    "Neumología",
    "Neurocirugía",
    "Pediatría",
    "Urology",
    "Medicina Interna",
]


def get_all_specialties() -> list[str]:
    return SPECIALTY_ORDER.copy()


def get_specialty_metadata(specialty_name: str) -> dict:
    req = get_specialty_requirements(specialty_name)
    return {
        "name": specialty_name,
        "requires_doctor": specialty_requires_doctor(specialty_name),
        "doctors": get_doctors_for_specialty(specialty_name),
        "required_sheets": get_required_sheet_labels(specialty_name),
        "optional_sheets": get_optional_sheet_labels(specialty_name),
        "notes": req.get("notes", []),
    }


def validate_input_file_for_specialty(
    specialty_name: str,
    file_path: str,
) -> dict:
    return validate_workbook_for_specialty(specialty_name, file_path)


def build_specialty_help_message(specialty_name: str) -> str:
    return build_specialty_requirements_message(specialty_name)


__all__ = [
    "get_all_specialties",
    "get_doctors_for_specialty",
    "specialty_requires_doctor",
    "get_specialty_metadata",
    "validate_input_file_for_specialty",
    "build_specialty_help_message",
]