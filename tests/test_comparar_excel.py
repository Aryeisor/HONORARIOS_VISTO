"""Pruebas del comparador: si el comparador falla, las pruebas de especialidad no sirven."""
import datetime as dt

from openpyxl import Workbook

from tests.comparar_excel import comparar_libros


def _libro(ruta, hojas):
    libro = Workbook()
    libro.remove(libro.active)
    for nombre, filas in hojas.items():
        hoja = libro.create_sheet(nombre)
        for fila in filas:
            hoja.append(fila)
    libro.save(ruta)
    return ruta


def test_libros_iguales_no_tienen_diferencias(tmp_path):
    a = _libro(tmp_path / "a.xlsx", {"PRE": [["CC", "VALOR"], [123, 1000.5]]})
    b = _libro(tmp_path / "b.xlsx", {"PRE": [["CC", "VALOR"], [123, 1000.5]]})
    assert comparar_libros(a, b) == []


def test_detecta_un_valor_distinto_con_hoja_y_celda(tmp_path):
    a = _libro(tmp_path / "a.xlsx", {"PRE": [["CC", "VALOR"], [123, 1000]]})
    b = _libro(tmp_path / "b.xlsx", {"PRE": [["CC", "VALOR"], [123, 2000]]})
    diferencias = comparar_libros(a, b)
    assert len(diferencias) == 1
    assert "PRE" in diferencias[0] and "B2" in diferencias[0]


def test_detecta_hoja_que_falta_y_hoja_de_mas(tmp_path):
    a = _libro(tmp_path / "a.xlsx", {"PRE": [[1]], "EXTRA": [[1]]})
    b = _libro(tmp_path / "b.xlsx", {"PRE": [[1]], "PENDIENTES X FACT": [[1]]})
    texto = "\n".join(comparar_libros(a, b))
    assert "PENDIENTES X FACT" in texto and "EXTRA" in texto


def test_detecta_fila_de_mas(tmp_path):
    a = _libro(tmp_path / "a.xlsx", {"PRE": [["CC"], [1], [2]]})
    b = _libro(tmp_path / "b.xlsx", {"PRE": [["CC"], [1]]})
    assert any("filas" in d for d in comparar_libros(a, b))


def test_tolera_entero_vs_decimal_espacios_y_vacios_al_final(tmp_path):
    a = _libro(tmp_path / "a.xlsx", {"PRE": [["NOMBRE ", 5, dt.datetime(2026, 8, 1)], [None, None, None]]})
    b = _libro(tmp_path / "b.xlsx", {"PRE": [["NOMBRE", 5.0, dt.date(2026, 8, 1)]]})
    assert comparar_libros(a, b) == []
