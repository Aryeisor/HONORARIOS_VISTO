from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import pandas as pd

from honorarios_app.specialties.registro import ESPECIALIDADES


SPECIALTY_REQUIREMENTS: dict[str, dict[str, Any]] = {
    e.nombre: e.requisitos for e in ESPECIALIDADES
}


# Ya no hay especialidades que requieran seleccionar médico (Medicina Interna se retiró).
# Se conserva el mecanismo por si una especialidad futura lo necesita.
DOCTORS_BY_SPECIALTY: dict[str, list[str]] = {}


def normalize_sheet_name(name: str) -> str:
    return str(name).strip().upper()


def list_workbook_sheets(file_path: str | Path) -> list[str]:
    xls = pd.ExcelFile(file_path)
    return list(xls.sheet_names)


def get_specialty_requirements(specialty_name: str) -> dict[str, Any]:
    return SPECIALTY_REQUIREMENTS.get(
        specialty_name,
        {
            "display_name": specialty_name,
            "required_rules": [],
            "optional_rules": [],
            "notes": ["No hay matriz configurada para esta especialidad."],
        },
    )


def get_required_sheet_labels(specialty_name: str) -> list[str]:
    req = get_specialty_requirements(specialty_name)
    return [rule.get("label", "Hoja requerida") for rule in req.get("required_rules", [])]


def get_optional_sheet_labels(specialty_name: str) -> list[str]:
    req = get_specialty_requirements(specialty_name)
    return [rule.get("label", "Hoja opcional") for rule in req.get("optional_rules", [])]


def specialty_requires_doctor(specialty_name: str) -> bool:
    return specialty_name in DOCTORS_BY_SPECIALTY


def get_doctors_for_specialty(specialty_name: str) -> list[str]:
    return DOCTORS_BY_SPECIALTY.get(specialty_name, [])


def build_specialty_requirements_message(specialty_name: str) -> str:
    req = get_specialty_requirements(specialty_name)

    lines: list[str] = [f"Especialidad: {req.get('display_name', specialty_name)}", ""]

    lines.append("Hojas obligatorias:")
    for rule in req.get("required_rules", []):
        lines.append(f"• {describe_rule(rule)}")

    optional_rules = req.get("optional_rules", [])
    if optional_rules:
        lines.append("")
        lines.append("Hojas opcionales o recomendadas:")
        for rule in optional_rules:
            lines.append(f"• {describe_rule(rule)}")

    notes = req.get("notes", [])
    if notes:
        lines.append("")
        lines.append("Observaciones:")
        for note in notes:
            lines.append(f"• {note}")

    return "\n".join(lines)


def validate_workbook_for_specialty(
    specialty_name: str,
    file_path: str | Path,
) -> dict[str, Any]:
    sheets = list_workbook_sheets(file_path)
    normalized = [normalize_sheet_name(s) for s in sheets]
    req = get_specialty_requirements(specialty_name)

    required_results = [
        evaluate_rule(rule, sheets, normalized)
        for rule in req.get("required_rules", [])
    ]
    optional_results = [
        evaluate_rule(rule, sheets, normalized)
        for rule in req.get("optional_rules", [])
    ]

    missing_required = [
        r["label"] for r in required_results if not r["matched"]
    ]

    return {
        "success": len(missing_required) == 0,
        "specialty": specialty_name,
        "detected_sheets": sheets,
        "missing_required": missing_required,
        "required_results": required_results,
        "optional_results": optional_results,
        "notes": req.get("notes", []),
    }


def evaluate_rule(rule: dict[str, Any], sheets: list[str], normalized: list[str]) -> dict[str, Any]:
    rule_type = rule.get("type", "")
    label = rule.get("label", "Hoja")

    matched = False
    detail = ""

    if rule_type == "exact":
        target = normalize_sheet_name(rule["value"])
        matched = target in normalized
        detail = rule["value"]

    elif rule_type == "contains":
        target = normalize_sheet_name(rule["value"])
        matched_names = [s for s in sheets if target in normalize_sheet_name(s)]
        matched = bool(matched_names)
        detail = rule["value"]

    elif rule_type == "contains_all":
        parts = [normalize_sheet_name(p) for p in rule.get("parts", [])]
        matched_names = [
            s for s in sheets
            if all(part in normalize_sheet_name(s) for part in parts)
        ]
        matched = bool(matched_names)
        detail = " + ".join(rule.get("parts", []))

    elif rule_type == "any_of":
        options = [normalize_sheet_name(x) for x in rule.get("options", [])]
        matched_names = [s for s in sheets if normalize_sheet_name(s) in options]
        matched = bool(matched_names)
        detail = " / ".join(rule.get("options", []))

    elif rule_type == "main_not_relation":
        exclude = {normalize_sheet_name(x) for x in rule.get("exclude_exact", [])}
        candidates = [s for s in sheets if normalize_sheet_name(s) not in exclude]
        matched = bool(candidates)
        detail = "Hoja principal distinta de RELACION MEDICO"

    elif rule_type == "main_not_excluded":
        exclude = {normalize_sheet_name(x) for x in rule.get("exclude_exact", [])}
        candidates = [s for s in sheets if normalize_sheet_name(s) not in exclude]
        matched = bool(candidates)
        detail = "Hoja principal distinta de hojas técnicas/salida"

    elif rule_type == "cirugia_or_period":
        matched_names = []
        period_regex = re.compile(
            r"^(ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|OCT|NOV|DIC)\d{0,2}$"
        )
        for s in sheets:
            up = normalize_sheet_name(s)
            if "CIRUGIA" in up or period_regex.match(up):
                matched_names.append(s)
        matched = bool(matched_names)
        detail = "CIRUGIA o alias mensual como ENE26, FEB26, etc."

    elif rule_type == "workbook_not_empty":
        matched = len(sheets) > 0
        detail = "El archivo debe contener al menos una hoja"

    return {
        "label": label,
        "matched": matched,
        "detail": detail,
    }


def describe_rule(rule: dict[str, Any]) -> str:
    rule_type = rule.get("type", "")
    label = rule.get("label", "Hoja")

    if rule_type == "exact":
        return f"{label}: {rule['value']}"
    if rule_type == "contains":
        return f"{label}: debe contener '{rule['value']}'"
    if rule_type == "contains_all":
        return f"{label}: debe contener {' + '.join(rule.get('parts', []))}"
    if rule_type == "any_of":
        return f"{label}: una de estas hojas -> {', '.join(rule.get('options', []))}"
    if rule_type == "main_not_relation":
        return f"{label}: cualquier hoja distinta de RELACION MEDICO"
    if rule_type == "main_not_excluded":
        return f"{label}: cualquier hoja distinta de las hojas técnicas/salida"
    if rule_type == "cirugia_or_period":
        return f"{label}: hoja CIRUGIA o alias mensual como ENE26/FEB26"
    if rule_type == "workbook_not_empty":
        return f"{label}: el archivo debe contener al menos una hoja"
    return label