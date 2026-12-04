"""Copia de la hoja original de Hosvital (Sheet0) al archivo de salida.

La hoja se copia sin modificar: valores, fórmulas, formatos, anchos, filas ocultas,
celdas combinadas y filtro. Queda como primera hoja del libro de salida, así la
contadora no tiene que pasarla a mano desde el archivo de entrada.
"""
from __future__ import annotations

from copy import copy

from openpyxl import load_workbook
from openpyxl.workbook.workbook import Workbook


def copiar_hoja_original(libro_destino: Workbook, ruta_entrada: str, nombre_hoja: str) -> str:
    """Copia la hoja `nombre_hoja` del Excel de entrada como primera hoja de `libro_destino`.

    Devuelve el nombre con el que quedó en el libro de salida.
    """
    origen_libro = load_workbook(ruta_entrada)
    try:
        origen = origen_libro[nombre_hoja]

        nombre = nombre_hoja
        existentes = {n.upper() for n in libro_destino.sheetnames}
        if nombre.upper() in existentes:
            nombre = f"{nombre_hoja} (original)"

        destino = libro_destino.create_sheet(title=nombre, index=0)

        # Hojas de Hosvital traen cientos de filas vacías con formato; se copia hasta la
        # última fila con datos para que la copia sea rápida.
        ultima_fila = 0
        for fila in origen.iter_rows():
            for celda in fila:
                if celda.value is not None:
                    ultima_fila = max(ultima_fila, celda.row)

        for fila in origen.iter_rows(max_row=ultima_fila):
            for celda in fila:
                nueva = destino.cell(row=celda.row, column=celda.column, value=celda.value)
                if celda.has_style:
                    nueva.font = copy(celda.font)
                    nueva.border = copy(celda.border)
                    nueva.fill = copy(celda.fill)
                    nueva.number_format = celda.number_format
                    nueva.protection = copy(celda.protection)
                    nueva.alignment = copy(celda.alignment)

        for letra, dim in origen.column_dimensions.items():
            nueva_dim = destino.column_dimensions[letra]
            nueva_dim.width = dim.width
            nueva_dim.hidden = dim.hidden
            nueva_dim.min = dim.min
            nueva_dim.max = dim.max
        for indice, dim in origen.row_dimensions.items():
            if indice > ultima_fila:
                continue
            nueva_dim = destino.row_dimensions[indice]
            nueva_dim.height = dim.height
            nueva_dim.hidden = dim.hidden

        for rango in origen.merged_cells.ranges:
            destino.merge_cells(str(rango))

        if origen.auto_filter and origen.auto_filter.ref:
            destino.auto_filter.ref = origen.auto_filter.ref
        destino.freeze_panes = origen.freeze_panes
        destino.sheet_properties.tabColor = copy(origen.sheet_properties.tabColor)
        destino.sheet_view.zoomScale = origen.sheet_view.zoomScale
        destino.sheet_view.showGridLines = origen.sheet_view.showGridLines

        libro_destino.active = 0
        return nombre
    finally:
        origen_libro.close()
