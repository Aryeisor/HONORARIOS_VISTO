"""Edición de tarifas para la pantalla Tarifas (Fase 5C), sin tkinter.

Cada acción se prepara primero: se valida lo que escribió la persona y se arma el texto de
confirmación ("Propuesta"). Solo cuando la persona confirma se llama a ``aplicar()``, que guarda en
la base (con copia de respaldo antes de cambiar nada). Nunca se borra un valor anterior: al cambiarlo
se cierra su vigencia y se abre otra, así los meses ya liquidados siguen dando lo mismo.

La liquidación busca la tarifa del DÍA 1 del mes que liquida. Por eso una vigencia que empieza el 15
solo se usa desde la liquidación del mes siguiente; los textos de confirmación lo dicen.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Callable

from honorarios_app.core.consulta_tarifas import _orden_codigo, formatear_valor
from honorarios_app.core.importar_tarifas import especialidad_importa_tarifas, leer_filas_excel
from honorarios_app.core.tarifas import (
    TARIFARIO_FIJO,
    TARIFARIO_NORMAL,
    AlmacenTarifas,
    ErrorTarifas,
)

MESES = (
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre",
)
_EJEMPLO_FECHA = "Escríbela como DD/MM/AAAA, por ejemplo 01/12/2026."


# ---------- lo que escribe la persona ----------
def parsear_fecha(texto: object) -> date:
    """'01/12/2026', '1/12/2026' o '2026-12-01' -> date. Cualquier otra cosa es un error claro."""
    limpio = str(texto or "").strip()
    if not limpio:
        raise ErrorTarifas(f"Falta la fecha. {_EJEMPLO_FECHA}")
    try:
        if re.fullmatch(r"\d{4}-\d{1,2}-\d{1,2}", limpio):
            anio, mes, dia = (int(p) for p in limpio.split("-"))
        elif re.fullmatch(r"\d{1,2}[/-]\d{1,2}[/-]\d{4}", limpio):
            dia, mes, anio = (int(p) for p in re.split(r"[/-]", limpio))
        else:
            raise ValueError(limpio)
        return date(anio, mes, dia)
    except ValueError as exc:
        raise ErrorTarifas(f"La fecha {limpio!r} no es válida. {_EJEMPLO_FECHA}") from exc


def formatear_fecha(valor: date | str | None) -> str:
    """date o 'AAAA-MM-DD' -> 'DD/MM/AAAA'."""
    if valor is None or valor == "":
        return ""
    if isinstance(valor, str):
        valor = date.fromisoformat(valor[:10])
    return f"{valor.day:02d}/{valor.month:02d}/{valor.year}"


def parsear_valor(texto: object) -> float:
    """'76755', '$ 76.755', '1.234.567' o '1234,50' -> número. El valor debe ser mayor que cero."""
    limpio = str(texto or "").replace("$", "").replace(" ", "").replace(" ", "").strip()
    if not limpio:
        raise ErrorTarifas("Falta el valor.")
    if not re.fullmatch(r"[\d.,]+", limpio):
        raise ErrorTarifas(f"El valor {str(texto).strip()!r} no es un número. Escribe solo cifras, por ejemplo 76755.")
    if "," in limpio and "." in limpio:
        decimal = "," if limpio.rfind(",") > limpio.rfind(".") else "."
        entero, _, fraccion = limpio.rpartition(decimal)
        numero = entero.replace(".", "").replace(",", "") + "." + fraccion
    elif "," in limpio or "." in limpio:
        separador = "," if "," in limpio else "."
        partes = limpio.split(separador)
        if len(partes) > 2 or len(partes[1]) == 3:  # separador de miles
            if any(len(p) != 3 for p in partes[1:]):
                raise ErrorTarifas(f"El valor {str(texto).strip()!r} no se entiende. Escribe solo cifras, por ejemplo 76755.")
            numero = "".join(partes)
        else:
            numero = ".".join(partes)
    else:
        numero = limpio
    try:
        valor = float(numero)
    except ValueError as exc:
        raise ErrorTarifas(f"El valor {str(texto).strip()!r} no se entiende.") from exc
    if valor <= 0:
        raise ErrorTarifas("El valor debe ser mayor que cero. Para quitar una tarifa use «Desactivar código».")
    return valor


def primer_mes_que_aplica(desde: date) -> date:
    """Primer mes de liquidación que usa la vigencia: la liquidación mira el día 1 de su mes."""
    if desde.day == 1:
        return desde
    return date(desde.year + (desde.month == 12), desde.month % 12 + 1, 1)


def texto_aplicacion(desde: date) -> str:
    mes = primer_mes_que_aplica(desde)
    return f"Se usará en las liquidaciones de {MESES[mes.month - 1]} de {mes.year} en adelante."


# ---------- propuestas de edición ----------
@dataclass
class Propuesta:
    """Lo que se le muestra a la persona antes de guardar, y la acción que lo guarda."""

    titulo: str
    lineas: list[str]
    avisos: list[str] = field(default_factory=list)
    _guardar: Callable[[], str] | None = None
    pie: str = "Antes de guardar se hace una copia de respaldo de las tarifas."

    def texto_confirmacion(self) -> str:
        partes = list(self.lineas)
        if self.avisos:
            partes += [""] + [f"Ojo: {a}" for a in self.avisos]
        partes += [""] + ([self.pie] if self.pie else []) + ["¿Guardar el cambio?"]
        return "\n".join(partes)

    def aplicar(self) -> str:
        if self._guardar is None:
            raise ErrorTarifas("No hay nada que guardar.")
        return self._guardar()


@dataclass(frozen=True)
class CambioImportacion:
    tarifario: str
    codigo: str
    nombre: str
    actual: float | None  # None: el código estaba desactivado
    nuevo: float
    conflicto: str = ""


@dataclass(frozen=True)
class NuevoImportacion:
    tarifario: str
    codigo: str
    nombre: str
    valor: float


@dataclass
class Repetido:
    """Código que el Excel trae más de una vez con valores distintos."""

    tarifario: str
    codigo: str
    opciones: list[dict]
    elegido: int  # por defecto la última fila, como siempre ha hecho el programa

    def texto_opcion(self, indice: int) -> str:
        o = self.opciones[indice]
        return f"{formatear_valor(float(o['valor']))} · {o['nombre'] or 'sin nombre'}"


@dataclass
class ClasificacionImportacion:
    nuevos: list[NuevoImportacion]
    cambios: list[CambioImportacion]
    iguales: int
    sin_valor_ignorados: list[str]  # códigos existentes que el Excel trae sin valor: no se tocan

    @property
    def conflictos(self) -> list[CambioImportacion]:
        return [c for c in self.cambios if c.conflicto]


class ImportacionPrevia:
    """Resultado de leer un Excel de tarifas: qué traería de nuevo y qué códigos están repetidos."""

    def __init__(
        self,
        almacen: AlmacenTarifas,
        especialidad: str,
        ruta: str,
        desde: date,
        filas: list[dict],
        repetidos: list[dict],
    ) -> None:
        self.almacen = almacen
        self.especialidad = especialidad
        self.ruta = ruta
        self.desde = desde
        self._filas: dict[tuple[str, str], dict] = {}
        for f in filas:
            tarifario = str(f.get("tarifario") or TARIFARIO_NORMAL)
            self._filas[(tarifario, str(f["codigo"]))] = {**f, "tarifario": tarifario, "codigo": str(f["codigo"])}
        self.repetidos = [
            Repetido(r["tarifario"], str(r["codigo"]), r["opciones"], len(r["opciones"]) - 1) for r in repetidos
        ]

    # --- elección de los repetidos ---
    def elegir(self, tarifario: str, codigo: str, indice: int) -> None:
        for r in self.repetidos:
            if r.tarifario == tarifario and r.codigo == str(codigo):
                if not 0 <= indice < len(r.opciones):
                    raise ErrorTarifas("Esa opción no existe.")
                r.elegido = indice
                return
        raise ErrorTarifas(f"El código {codigo} no está repetido en el Excel.")

    def _filas_finales(self) -> list[dict]:
        elegidos = {(r.tarifario, r.codigo): r.opciones[r.elegido] for r in self.repetidos}
        finales = []
        for clave, fila in self._filas.items():
            if clave in elegidos:
                fila = {**fila, "nombre": elegidos[clave]["nombre"], "valor": elegidos[clave]["valor"]}
            finales.append(fila)
        finales.sort(key=lambda f: (f["tarifario"], _orden_codigo(f["codigo"])))
        return finales

    # --- comparación con la base ---
    def clasificar(self) -> ClasificacionImportacion:
        nuevos: list[NuevoImportacion] = []
        cambios: list[CambioImportacion] = []
        iguales = 0
        ignorados: list[str] = []
        desde_iso = self.desde.isoformat()
        for f in self._filas_finales():
            valor = float(f["valor"])
            historial = self.almacen.historial(self.especialidad, f["codigo"], f["tarifario"])
            if not historial:
                nuevos.append(NuevoImportacion(f["tarifario"], f["codigo"], f["nombre"], valor))
                continue
            ultima = historial[-1]
            actual = float(ultima["valor"]) if ultima["vigente_hasta"] is None else None
            if valor <= 0:
                ignorados.append(f["codigo"])
                continue
            if actual is not None and abs(actual - valor) < 1e-9:
                iguales += 1
                continue
            conflicto = ""
            if desde_iso <= ultima["vigente_desde"]:
                conflicto = (
                    f"ya tiene una vigencia desde {formatear_fecha(ultima['vigente_desde'])}; "
                    "la fecha debe ser posterior"
                )
            elif ultima["vigente_hasta"] is not None and desde_iso < ultima["vigente_hasta"]:
                conflicto = f"estuvo sin tarifa desde {formatear_fecha(ultima['vigente_hasta'])}"
            cambios.append(CambioImportacion(f["tarifario"], f["codigo"], f["nombre"], actual, valor, conflicto))
        return ClasificacionImportacion(nuevos, cambios, iguales, ignorados)

    def lineas_resumen(self) -> list[str]:
        c = self.clasificar()
        lineas = [
            f"{len(c.nuevos)} códigos nuevos",
            f"{len(c.cambios)} códigos con valor distinto al de la base",
            f"{c.iguales} códigos sin cambio",
        ]
        if c.sin_valor_ignorados:
            lineas.append(
                f"{len(c.sin_valor_ignorados)} códigos que el Excel trae sin valor y ya existen: no se tocan"
            )
        return lineas

    def puede_aplicar(self) -> bool:
        c = self.clasificar()
        return not c.conflictos and bool(c.nuevos or c.cambios)

    def propuesta(self) -> Propuesta:
        c = self.clasificar()
        if c.conflictos:
            primero = c.conflictos[0]
            raise ErrorTarifas(
                f"El código {primero.codigo} {primero.conflicto}. "
                f"Cambia la fecha «vigente desde» ({len(c.conflictos)} códigos tienen este problema)."
            )
        if not (c.nuevos or c.cambios):
            raise ErrorTarifas("El Excel no trae nada nuevo: todos los códigos ya están en la base con el mismo valor.")
        lineas = [
            f"Importar el tarifario de {self.especialidad} desde el Excel.",
            f"Vigente desde: {formatear_fecha(self.desde)}",
            f"Códigos nuevos: {len(c.nuevos)}",
            f"Códigos con valor cambiado: {len(c.cambios)}",
            texto_aplicacion(self.desde),
            "Los valores anteriores quedan en el historial.",
        ]
        avisos = []
        if self.repetidos:
            avisos.append(
                f"{len(self.repetidos)} códigos estaban repetidos en el Excel; se usará el valor que elegiste para cada uno."
            )
        return Propuesta("Importar tarifas", lineas, avisos, self.aplicar)

    # --- guardar ---
    def aplicar(self) -> str:
        c = self.clasificar()
        if c.conflictos:
            raise ErrorTarifas("Hay códigos cuya fecha «vigente desde» no es válida; no se guardó nada.")
        filas = [
            {
                "especialidad": self.especialidad, "tarifario": n.tarifario, "codigo": n.codigo,
                "nombre": n.nombre, "valor": n.valor, "vigente_desde": self.desde,
            }
            for n in c.nuevos
        ] + [
            {
                "especialidad": self.especialidad, "tarifario": x.tarifario, "codigo": x.codigo,
                "nombre": x.nombre, "valor": x.nuevo, "vigente_desde": self.desde,
            }
            for x in c.cambios
        ]
        guardadas = self.almacen.establecer_varios(filas)
        return (
            f"Listo: {guardadas} códigos guardados ({len(c.nuevos)} nuevos, {len(c.cambios)} con valor cambiado). "
            "Se hizo una copia de respaldo antes de guardar."
        )


# ---------- la clase que usa la pantalla ----------
class EdicionTarifas:
    def __init__(self, almacen: AlmacenTarifas, hoy: Callable[[], date] = date.today) -> None:
        self.almacen = almacen
        self._hoy = hoy

    def _historial(self, especialidad: str, tarifario: str, codigo: str) -> list[dict]:
        return self.almacen.historial(especialidad, codigo, tarifario)

    def _avisos_fecha(self, desde: date) -> list[str]:
        hoy = self._hoy()
        if desde < date(hoy.year, hoy.month, 1):
            return [
                "la fecha es de un mes que ya pasó. Si vuelves a liquidar esos meses, el pago puede cambiar."
            ]
        return []

    @staticmethod
    def _nombre(vigencias: list[dict]) -> str:
        return next((v["nombre"] for v in reversed(vigencias) if v["nombre"]), "")

    def preparar_cambio(
        self, especialidad: str, tarifario: str, codigo: str, valor_texto: object, desde_texto: object
    ) -> Propuesta:
        """Cambiar el valor de un código desde una fecha (también sirve para reactivar uno desactivado)."""
        valor = parsear_valor(valor_texto)
        desde = parsear_fecha(desde_texto)
        vigencias = self._historial(especialidad, tarifario, codigo)
        if not vigencias:
            raise ErrorTarifas(f"El código {codigo} no existe en este tarifario. Use «Agregar código».")
        ultima = vigencias[-1]
        if ultima["vigente_hasta"] is None and abs(float(ultima["valor"]) - valor) < 1e-9:
            raise ErrorTarifas("El valor nuevo es igual al valor actual; no hay nada que cambiar.")
        self._validar_fecha_posterior(codigo, desde, ultima)

        nombre = self._nombre(vigencias)
        if ultima["vigente_hasta"] is None:
            actual = f"Valor actual: {formatear_valor(float(ultima['valor'])) if float(ultima['valor']) > 0 else 'Sin valor'}"
        else:
            actual = f"Sin tarifa desde el {formatear_fecha(ultima['vigente_hasta'])}"
        lineas = [
            f"Código {codigo}" + (f" · {nombre}" if nombre else ""),
            f"{especialidad} · tarifario {tarifario.title()}",
            actual,
            f"Valor nuevo: {formatear_valor(valor)}, desde el {formatear_fecha(desde)}",
            texto_aplicacion(desde),
            "El valor anterior queda en el historial hasta el día anterior.",
        ]

        def guardar() -> str:
            self.almacen.establecer(especialidad, codigo, valor, desde, tarifario)
            return f"Listo: el código {codigo} vale {formatear_valor(valor)} desde el {formatear_fecha(desde)}."

        return Propuesta("Cambiar valor", lineas, self._avisos_fecha(desde), guardar)

    def preparar_alta(
        self,
        especialidad: str,
        tarifario: str,
        codigo: str,
        nombre: str,
        valor_texto: object,
        desde_texto: object,
    ) -> Propuesta:
        """Agregar un código que todavía no existe en el tarifario."""
        if tarifario == TARIFARIO_FIJO:
            raise ErrorTarifas("Los valores fijos no se agregan: solo se cambia su valor.")
        codigo = str(codigo or "").strip()
        nombre = str(nombre or "").strip()
        if not codigo:
            raise ErrorTarifas("Falta el código.")
        if not nombre:
            raise ErrorTarifas("Falta el nombre del procedimiento.")
        valor = parsear_valor(valor_texto)
        desde = parsear_fecha(desde_texto)
        if self._historial(especialidad, tarifario, codigo):
            raise ErrorTarifas(
                f"El código {codigo} ya existe en este tarifario. Selecciónalo en la tabla y use «Cambiar valor»."
            )
        lineas = [
            f"Código nuevo {codigo} · {nombre}",
            f"{especialidad} · tarifario {tarifario.title()}",
            f"Valor: {formatear_valor(valor)}, desde el {formatear_fecha(desde)}",
            texto_aplicacion(desde),
        ]

        def guardar() -> str:
            self.almacen.establecer(especialidad, codigo, valor, desde, tarifario, nombre)
            return f"Listo: el código {codigo} quedó agregado con {formatear_valor(valor)}."

        return Propuesta("Agregar código", lineas, self._avisos_fecha(desde), guardar)

    def preparar_baja(self, especialidad: str, tarifario: str, codigo: str, desde_texto: object) -> Propuesta:
        """Dejar un código sin tarifa desde una fecha. El historial no se borra."""
        if tarifario == TARIFARIO_FIJO:
            raise ErrorTarifas("Los valores fijos no se desactivan: solo se cambia su valor.")
        desde = parsear_fecha(desde_texto)
        vigencias = self._historial(especialidad, tarifario, codigo)
        if not vigencias:
            raise ErrorTarifas(f"El código {codigo} no existe en este tarifario.")
        ultima = vigencias[-1]
        if ultima["vigente_hasta"] is not None:
            raise ErrorTarifas(f"El código {codigo} ya estaba desactivado desde el {formatear_fecha(ultima['vigente_hasta'])}.")
        self._validar_fecha_posterior(codigo, desde, ultima)
        nombre = self._nombre(vigencias)
        lineas = [
            f"Desactivar el código {codigo}" + (f" · {nombre}" if nombre else ""),
            f"{especialidad} · tarifario {tarifario.title()}",
            f"Desde el {formatear_fecha(desde)} el código queda sin tarifa.",
            "Si aparece en una liquidación de esos meses, saldrá como «sin tarifa» y no se pagará.",
            "Los valores anteriores se conservan; se puede volver a activar con «Cambiar valor».",
        ]

        def guardar() -> str:
            if not self.almacen.desactivar(especialidad, codigo, desde, tarifario):
                raise ErrorTarifas(f"El código {codigo} ya no tiene una vigencia abierta.")
            return f"Listo: el código {codigo} quedó desactivado desde el {formatear_fecha(desde)}."

        return Propuesta("Desactivar código", lineas, self._avisos_fecha(desde), guardar)

    @staticmethod
    def _validar_fecha_posterior(codigo: str, desde: date, ultima: dict) -> None:
        if desde.isoformat() <= ultima["vigente_desde"]:
            raise ErrorTarifas(
                f"El código {codigo} ya tiene una vigencia desde el {formatear_fecha(ultima['vigente_desde'])}. "
                "La fecha nueva debe ser posterior a esa."
            )
        if ultima["vigente_hasta"] is not None and desde.isoformat() < ultima["vigente_hasta"]:
            raise ErrorTarifas(
                f"El código {codigo} dejó de tener tarifa el {formatear_fecha(ultima['vigente_hasta'])}. "
                "La fecha nueva debe ser ese día o después."
            )

    # --- importación desde Excel ---
    @staticmethod
    def importa_desde_excel(especialidad: str) -> bool:
        return especialidad_importa_tarifas(especialidad)

    def previsualizar_importacion(self, especialidad: str, ruta_excel: str | Path, desde_texto: object) -> ImportacionPrevia:
        """Lee el Excel (sin guardar nada) y compara con la base."""
        desde = parsear_fecha(desde_texto)
        if not Path(ruta_excel).is_file():
            raise ErrorTarifas("No se encontró el archivo de Excel elegido.")
        try:
            nombre, filas, repetidos = leer_filas_excel(especialidad, str(ruta_excel))
        except ErrorTarifas:
            raise
        except Exception as exc:  # noqa: BLE001 - un Excel mal formado debe dar un mensaje, no cerrar la ventana
            raise ErrorTarifas(
                f"No se pudo leer el tarifario del Excel: {exc}. Revisa que sea el archivo de la especialidad correcta."
            ) from exc
        return ImportacionPrevia(self.almacen, nombre, str(ruta_excel), desde, filas, repetidos)
