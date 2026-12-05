"""Panel de resultado que se muestra al terminar una liquidación (Fase 5D), sin tkinter.

Solo resume lo que ya devolvió el proceso (registros, no facturables, pendientes, códigos sin tarifa);
no cambia nada de lo que se liquida ni del Excel de salida.
"""
from __future__ import annotations

from dataclasses import dataclass

MAX_CODIGOS_VISIBLES = 8
_MARCA_SIN_TARIFA = "sin tarifa en la base"


@dataclass(frozen=True)
class PanelResultado:
    tipo: str  # "ok" (todo bien) o "aviso" (terminó, pero hay algo que revisar)
    titulo: str
    lineas: tuple[str, ...]
    especialidad: str
    mes: str  # "MM/AAAA" del mes liquidado, o "" si no se conoce
    codigos_sin_tarifa: tuple[str, ...] = ()

    @property
    def tiene_enlace_tarifas(self) -> bool:
        """Solo hay enlace a Tarifas cuando algún código quedó sin tarifa."""
        return bool(self.codigos_sin_tarifa)

    @property
    def texto_enlace(self) -> str:
        return f"Ver tarifas de {self.especialidad}"


def _lista_codigos(codigos: list[str]) -> str:
    visibles = codigos[:MAX_CODIGOS_VISIBLES]
    texto = ", ".join(visibles)
    if len(codigos) > len(visibles):
        texto += f" y {len(codigos) - len(visibles)} más"
    return texto


def construir_panel(resultado) -> PanelResultado:
    """Arma el panel con un ProcessResult exitoso."""
    codigos = sorted(str(c) for c in (getattr(resultado, "codigos_sin_tarifa", None) or []))
    otros_avisos = [a for a in (resultado.avisos or []) if _MARCA_SIN_TARIFA not in a]

    lineas = [f"Registros procesados: {resultado.registros}"]
    lineas.append(f"No facturables: {resultado.no_facturables}")
    pendientes = getattr(resultado, "pendientes", None)
    if pendientes is not None:
        lineas.append(f"Pendientes por facturar: {pendientes}")
    if codigos:
        lineas.append(
            f"Códigos sin tarifa ({len(codigos)}): {_lista_codigos(codigos)}. "
            "Quedaron sin valor: cárgalos en Tarifas y vuelve a liquidar."
        )
    lineas.extend(otros_avisos)

    hay_aviso = bool(codigos or otros_avisos)
    return PanelResultado(
        tipo="aviso" if hay_aviso else "ok",
        titulo="Liquidación terminada con avisos" if hay_aviso else "Liquidación terminada sin avisos",
        lineas=tuple(lineas),
        especialidad=resultado.specialty,
        mes=getattr(resultado, "mes_tarifa", "") or "",
        codigos_sin_tarifa=tuple(codigos),
    )
