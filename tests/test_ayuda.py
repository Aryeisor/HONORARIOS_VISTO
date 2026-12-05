"""Pruebas de la Ayuda (5F): contenido por temas y búsqueda, sin tkinter."""
from __future__ import annotations

from honorarios_app.specialties.registro import ESPECIALIDADES
from honorarios_app.ui.ayuda_texto import buscar, temas


def test_hay_temas_con_titulo_y_texto_y_ids_unicos():
    lista = temas()
    assert len(lista) >= 8
    assert len({t.id for t in lista}) == len(lista)
    for t in lista:
        assert t.titulo.strip() and len(t.texto) > 100


def test_el_tema_del_archivo_nombra_cada_especialidad_y_sus_hojas():
    texto = next(t.texto for t in temas() if t.id == "archivo")
    assert "{requisitos}" not in texto
    for esp in ESPECIALIDADES:
        assert esp.nombre in texto
    assert "CIRUGIA" in texto


def test_la_ayuda_explica_lo_que_se_pregunta_con_frecuencia():
    todo = "\n".join(t.texto for t in temas())
    for palabra in ("Pendientes x fact", "Códigos sin tarifa", "vigente desde", "Terminado", "carpeta «datos»", "logs"):
        assert palabra in todo


def test_los_nombres_de_botones_citados_existen_en_la_pantalla():
    fuente = open("honorarios_app/ui/main_window.py", encoding="utf-8").read()
    for boton in ("Elegir…", "Ver requisitos", "Cambiar valor", "Agregar código", "Desactivar código",
                  "Importar desde Excel", "Editar total", "Clave…", "Pendientes por facturar",
                  "Registro de cambios", "Abrir último archivo", "Abrir carpeta", "Limpiar", "Liquidar"):
        assert f'"{boton}"' in fuente, boton


def test_buscar_ignora_tildes_y_mayusculas_y_combina_palabras():
    lista = temas()
    assert {t.id for t in buscar(lista, "CLAVE")} >= {"historial", "problemas"}
    assert [t.id for t in buscar(lista, "pediatria")] == [t.id for t in buscar(lista, "Pediatría")]
    assert buscar(lista, "") == lista
    assert buscar(lista, "zzzxxyy") == []
    assert all("respaldo" in (t.titulo + t.texto).lower() for t in buscar(lista, "respaldo copia"))
