"""Panel de resultado al terminar una liquidación (Fase 5D)."""
from __future__ import annotations

from honorarios_app.core.panel_resultado import construir_panel
from honorarios_app.core.processor import ProcessResult


def _resultado(**kw):
    base = dict(success=True, specialty="Urology", registros=120, no_facturables=3, output_file="s.xlsx")
    base.update(kw)
    return ProcessResult(**base)


def test_sin_avisos_el_panel_es_verde_y_sin_enlace():
    panel = construir_panel(_resultado())
    assert panel.tipo == "ok" and "sin avisos" in panel.titulo
    assert panel.lineas == ("Registros procesados: 120", "Pendientes x fact: 3")  # sin pendientes, usa lo que había
    assert not panel.tiene_enlace_tarifas


def test_codigos_sin_tarifa_dan_aviso_y_enlace_a_tarifas():
    panel = construir_panel(_resultado(
        codigos_sin_tarifa=["999", "111"], mes_tarifa="08/2026", pendientes=4,
        avisos=["2 código(s) sin tarifa en la base: 111, 999. Quedaron sin valor."],
    ))
    assert panel.tipo == "aviso" and panel.tiene_enlace_tarifas
    assert panel.codigos_sin_tarifa == ("111", "999") and panel.mes == "08/2026"
    assert panel.texto_enlace == "Ver tarifas de Urology"
    texto = "\n".join(panel.lineas)
    assert "Pendientes x fact: 4" in texto and "No facturables" not in texto and "Códigos sin tarifa (2): 111, 999" in texto
    assert "Quedaron sin valor" in texto and texto.count("sin tarifa en la base") == 0  # no se repite el aviso largo


def test_muchos_codigos_se_resumen():
    codigos = [str(1000 + i) for i in range(12)]
    texto = "\n".join(construir_panel(_resultado(codigos_sin_tarifa=codigos)).lineas)
    assert "1000" in texto and "y 4 más" in texto and "1011" not in texto


def test_otros_avisos_tambien_se_muestran_pero_sin_enlace():
    panel = construir_panel(_resultado(avisos=["Hay filas sin cédula."]))
    assert panel.tipo == "aviso" and not panel.tiene_enlace_tarifas
    assert "Hay filas sin cédula." in panel.lineas


def test_el_resultado_del_proceso_trae_los_codigos_y_el_mes(tmp_path):
    from honorarios_app.core.processor import Processor
    from tests.ayuda_liquidacion import buscar_unico, preparar_tarifario_pediatria

    entrada = buscar_unico("Pediatria", "*_entrada.xlsx")
    preparar_tarifario_pediatria()
    resultado = Processor().run(
        specialty_name="Pediatría", input_file=str(entrada), output_dir=str(tmp_path), output_filename="s.xlsx"
    )
    assert resultado.success, resultado.error
    assert resultado.mes_tarifa == "08/2026"
    assert isinstance(resultado.codigos_sin_tarifa, list)
