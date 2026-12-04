"""Huella de estilos de un libro Excel: colores, fuentes, bordes, alineación, anchos, filtros y paneles.

El comparador de valores (`comparar_excel`) ignora el aspecto; esta huella protege justamente eso:
si un refactor cambia un color, un ancho de columna o un borde, la huella de la hoja cambia.
No guarda ningún dato del paciente: solo el formato.
"""
from __future__ import annotations

import hashlib
import json
from pathlib import Path

from openpyxl import load_workbook


def _color(c) -> str:
    return str(getattr(c, "rgb", None) or getattr(c, "theme", None) or "")


def huella_hoja(ws) -> str:
    partes: list = [ws.freeze_panes, ws.auto_filter.ref, ws.sheet_view.zoomScale, ws.sheet_state]
    partes.append(sorted((k, round(d.width or 0, 2), d.hidden) for k, d in ws.column_dimensions.items()))
    partes.append(sorted((k, round(d.height or 0, 2), d.hidden) for k, d in ws.row_dimensions.items() if d.height or d.hidden))
    partes.append(sorted(str(r) for r in ws.merged_cells.ranges))
    for fila in ws.iter_rows():
        for c in fila:
            b = c.border
            partes.append((
                c.coordinate, c.fill.fill_type, _color(c.fill.fgColor) if c.fill.fill_type else "",
                c.font.b, c.font.i, _color(c.font.color) if c.font.color else "", c.font.sz,
                b.left.style, b.right.style, b.top.style, b.bottom.style,
                c.alignment.horizontal, c.alignment.vertical, c.alignment.wrap_text, c.number_format,
            ))
    return hashlib.sha256(json.dumps(partes, default=str).encode()).hexdigest()[:16]


def huella_libro(ruta: Path) -> dict[str, str]:
    wb = load_workbook(ruta)
    return {ws.title: huella_hoja(ws) for ws in wb.worksheets}
