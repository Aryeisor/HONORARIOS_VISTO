"""Consulta de tarifas para la pantalla Tarifas (solo lectura, sin tkinter).

La ventana solo pinta lo que este módulo devuelve; así la lógica se prueba sin pantalla.
"""
from __future__ import annotations

import unicodedata
from dataclasses import dataclass
from datetime import date

from honorarios_app.core.tarifas import (
    TARIFARIO_COOSALUD,
    TARIFARIO_FIJO,
    TARIFARIO_NORMAL,
    AlmacenTarifas,
)
from honorarios_app.core.tarifas_iniciales import sembrar_valores_fijos
from honorarios_app.specialties.registro import listar_nombres

ORDEN_TARIFARIOS = (TARIFARIO_NORMAL, TARIFARIO_COOSALUD, TARIFARIO_FIJO)
NOMBRES_TARIFARIO = {
    TARIFARIO_NORMAL: "Normal",
    TARIFARIO_COOSALUD: "Coosalud",
    TARIFARIO_FIJO: "Valores fijos",
}

_MESES_ATRAS = 24
_MESES_ADELANTE = 6


def formatear_valor(valor: float | None) -> str:
    """Pesos con punto de miles: 76755 -> '$ 76.755'; con centavos: '$ 1.234,50'."""
    if valor is None:
        return ""
    if abs(valor - round(valor)) < 1e-9:
        texto = f"{int(round(valor)):,}".replace(",", ".")
    else:
        texto = f"{valor:,.2f}".replace(",", "#").replace(".", ",").replace("#", ".")
    return f"$ {texto}"


def _sin_acentos(texto: str) -> str:
    normal = unicodedata.normalize("NFKD", str(texto))
    return "".join(c for c in normal if not unicodedata.combining(c)).lower()


def texto_mes(anio: int, mes: int) -> str:
    return f"{mes:02d}/{anio}"


def fecha_de_mes(texto: str) -> date:
    """'09/2026' -> 2026-09-01 (el mismo día que usa la liquidación para buscar la tarifa)."""
    try:
        mes, anio = str(texto).strip().split("/")
        return date(int(anio), int(mes), 1)
    except (ValueError, TypeError) as exc:
        raise ValueError(f"Mes inválido: {texto!r}. Use MM/AAAA.") from exc


def meses_para_elegir(hoy: date | None = None) -> list[str]:
    """Meses ofrecidos en la pantalla: del más futuro al más antiguo, incluido el actual."""
    hoy = hoy or date.today()
    base = hoy.year * 12 + (hoy.month - 1)
    meses = []
    for indice in range(base + _MESES_ADELANTE, base - _MESES_ATRAS - 1, -1):
        meses.append(texto_mes(indice // 12, indice % 12 + 1))
    return meses


@dataclass(frozen=True)
class FilaTarifa:
    codigo: str
    nombre: str
    valor: float
    desde: str
    hasta: str | None

    @property
    def valor_texto(self) -> str:
        """El valor en pesos; los códigos guardados sin valor (NO OFERTADO o $ 0) dicen 'Sin valor'."""
        return "Sin valor" if self.valor <= 0 else formatear_valor(self.valor)

    @property
    def hasta_texto(self) -> str:
        return self.hasta or "Vigente"


def _orden_codigo(codigo: str):
    return (0, int(codigo), codigo) if codigo.isdigit() else (1, 0, codigo)


class ConsultaTarifas:
    """Lo que necesita la pantalla Tarifas para consultar la base."""

    def __init__(self, almacen: AlmacenTarifas | None = None) -> None:
        self.almacen = almacen or AlmacenTarifas()
        # Los valores fijos (Nefrología, Neumología, Pediatría prepagada) se cargan una sola vez;
        # así se ven aunque todavía no se haya liquidado nada.
        sembrar_valores_fijos(self.almacen)

    def especialidades(self) -> list[str]:
        """Especialidades activas, en el orden del registro."""
        return listar_nombres()

    def tarifarios(self, especialidad: str) -> list[str]:
        """Tarifarios con datos para la especialidad (siempre al menos el normal)."""
        presentes = set(self.almacen.tarifarios(especialidad))
        encontrados = [t for t in ORDEN_TARIFARIOS if t in presentes]
        return encontrados or [TARIFARIO_NORMAL]

    def filas(
        self,
        especialidad: str,
        tarifario: str,
        fecha: date,
        texto: str = "",
    ) -> list[FilaTarifa]:
        """Tarifas vigentes en la fecha, filtradas por código o nombre (sin importar acentos ni mayúsculas)."""
        palabras = _sin_acentos(texto).split()
        filas = []
        for f in self.almacen.vigentes(especialidad, fecha, tarifario):
            if palabras:
                pajar = _sin_acentos(f"{f['codigo']} {f['nombre']}")
                if not all(p in pajar for p in palabras):
                    continue
            filas.append(
                FilaTarifa(
                    codigo=f["codigo"],
                    nombre=f["nombre"],
                    valor=float(f["valor"]),
                    desde=f["vigente_desde"],
                    hasta=f["vigente_hasta"],
                )
            )
        filas.sort(key=lambda r: _orden_codigo(r.codigo))
        return filas

    def historial(self, especialidad: str, tarifario: str, codigo: str) -> list[FilaTarifa]:
        """Todas las vigencias del código, de la más nueva a la más antigua."""
        vigencias = self.almacen.historial(especialidad, codigo, tarifario)
        nombre = next((v["nombre"] for v in reversed(vigencias) if v["nombre"]), "")
        filas = [
            FilaTarifa(
                codigo=str(codigo),
                nombre=v["nombre"] or nombre,
                valor=float(v["valor"]),
                desde=v["vigente_desde"],
                hasta=v["vigente_hasta"],
            )
            for v in vigencias
        ]
        return list(reversed(filas))

    def resumen(self, cantidad: int, total: int, tarifario: str, mes: str, texto: str = "") -> str:
        nombre = NOMBRES_TARIFARIO.get(tarifario, tarifario.title())
        if texto.strip():
            return f"{cantidad} de {total} códigos · {nombre} · vigentes en {mes}"
        return f"{total} códigos · {nombre} · vigentes en {mes}"
