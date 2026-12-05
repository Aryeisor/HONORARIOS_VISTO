"""Historial de liquidaciones con Total pagado, Terminado y registro de auditoría (Fase 5E).

Sin tkinter. Se guarda en ``liquidaciones.db`` junto a las tarifas (misma carpeta de datos).
No toca la liquidación ni el Excel de salida: solo recuerda qué se liquidó y el total que escribe la contadora.

Reglas:
- El "Total pagado" lo escribe la persona; se puede cambiar las veces que haga falta mientras la
  liquidación esté "En edición".
- "Terminado" bloquea el total. Solo se reabre con la clave (se guarda cifrada, nunca en texto).
- Todo cambio queda en el registro de auditoría: valor anterior, valor nuevo, fecha, hora y usuario de
  Windows; también cada terminado, reapertura e intento fallido de clave. El registro no se borra.
"""
from __future__ import annotations

import getpass
import hashlib
import hmac
import secrets
import sqlite3
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from honorarios_app.core.consulta_tarifas import formatear_valor
from honorarios_app.core.edicion_tarifas import Propuesta
from honorarios_app.core.tarifas import ErrorTarifas, carpeta_datos

NOMBRE_BD = "liquidaciones.db"
LARGO_MINIMO_CLAVE = 6
_ITERACIONES = 200_000

ESTADO_EDICION = "En edición"
ESTADO_TERMINADO = "Terminado"

_ESQUEMA = """
CREATE TABLE IF NOT EXISTS liquidaciones (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    creado_en       TEXT NOT NULL,
    usuario         TEXT NOT NULL,
    especialidad    TEXT NOT NULL,
    mes             TEXT NOT NULL DEFAULT '',
    archivo_entrada TEXT NOT NULL DEFAULT '',
    archivo_salida  TEXT NOT NULL DEFAULT '',
    registros       INTEGER NOT NULL DEFAULT 0,
    no_facturables  INTEGER NOT NULL DEFAULT 0,
    pendientes      INTEGER,
    total_app       REAL,
    total_pagado    REAL,
    terminado       INTEGER NOT NULL DEFAULT 0,
    terminado_en    TEXT,
    terminado_por   TEXT
);
CREATE TABLE IF NOT EXISTS auditoria (
    id             INTEGER PRIMARY KEY AUTOINCREMENT,
    fecha_hora     TEXT NOT NULL,
    usuario        TEXT NOT NULL,
    liquidacion_id INTEGER,
    accion         TEXT NOT NULL,
    anterior       TEXT NOT NULL DEFAULT '',
    nuevo          TEXT NOT NULL DEFAULT '',
    detalle        TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS configuracion (
    clave TEXT PRIMARY KEY,
    valor TEXT NOT NULL
);
"""


def usuario_windows() -> str:
    try:
        return getpass.getuser() or "desconocido"
    except Exception:  # noqa: BLE001
        return "desconocido"


def _ahora() -> str:
    return datetime.now().isoformat(timespec="seconds")


def mes_para_guardar(texto: str) -> str:
    """'08/2026' -> '2026-08' (ordena bien); lo que no se entienda queda vacío."""
    try:
        mes, anio = str(texto).strip().split("/")
        return f"{int(anio):04d}-{int(mes):02d}"
    except (ValueError, AttributeError):
        return ""


def mes_para_mostrar(guardado: str) -> str:
    try:
        anio, mes = guardado.split("-")
        return f"{int(mes):02d}/{int(anio)}"
    except (ValueError, AttributeError):
        return ""


def fecha_para_mostrar(iso: str | None) -> str:
    if not iso:
        return ""
    try:
        return datetime.fromisoformat(iso).strftime("%d/%m/%Y %H:%M")
    except ValueError:
        return iso


def formatear_total(valor: float | None) -> str:
    return "—" if valor is None else formatear_valor(valor)


@dataclass(frozen=True)
class Liquidacion:
    id: int
    creado_en: str
    usuario: str
    especialidad: str
    mes: str  # 'AAAA-MM' o ''
    archivo_entrada: str
    archivo_salida: str
    registros: int
    no_facturables: int
    pendientes: int | None
    total_app: float | None
    total_pagado: float | None
    terminado: bool
    terminado_en: str | None
    terminado_por: str | None

    @property
    def estado(self) -> str:
        return ESTADO_TERMINADO if self.terminado else ESTADO_EDICION

    @property
    def mes_texto(self) -> str:
        return mes_para_mostrar(self.mes)


@dataclass(frozen=True)
class RegistroAuditoria:
    id: int
    fecha_hora: str
    usuario: str
    liquidacion_id: int | None
    accion: str
    anterior: str
    nuevo: str
    detalle: str


@dataclass(frozen=True)
class TotalesHistorial:
    cantidad: int
    con_total: int
    sin_total: int
    total_pagado: float

    def texto(self) -> str:
        partes = [f"{self.cantidad} liquidaciones", f"Total pagado: {formatear_valor(self.total_pagado)}"]
        if self.sin_total:
            partes.append(f"{self.sin_total} sin total pagado")
        return " · ".join(partes)


def valor_de_auditoria(texto: str) -> str:
    """Muestra en pesos los valores numéricos del registro; deja igual el resto."""
    try:
        return formatear_valor(float(texto)) if texto != "" else ""
    except (TypeError, ValueError):
        return texto


def _valor_o_error(texto: object) -> float:
    """Valor en pesos escrito por la persona (acepta $, puntos y comas). Debe ser mayor o igual a cero."""
    from honorarios_app.core.edicion_tarifas import parsear_valor

    limpio = str(texto or "").replace("$", "").replace(" ", "").strip()
    if limpio in ("0", "0,00", "0.00"):
        return 0.0
    return parsear_valor(texto)


class AlmacenLiquidaciones:
    def __init__(self, ruta: str | Path | None = None, usuario: str | None = None) -> None:
        self.ruta = Path(ruta) if ruta else carpeta_datos() / NOMBRE_BD
        self.ruta.parent.mkdir(parents=True, exist_ok=True)
        self._usuario = usuario
        with self._conectar() as con:
            con.executescript(_ESQUEMA)

    # ---------- infraestructura ----------
    def _conectar(self) -> sqlite3.Connection:
        con = sqlite3.connect(self.ruta)
        con.row_factory = sqlite3.Row
        return con

    @property
    def usuario(self) -> str:
        return self._usuario or usuario_windows()

    def _auditar(
        self, con: sqlite3.Connection, accion: str, liquidacion_id: int | None,
        anterior: str = "", nuevo: str = "", detalle: str = "",
    ) -> None:
        con.execute(
            "INSERT INTO auditoria (fecha_hora, usuario, liquidacion_id, accion, anterior, nuevo, detalle) "
            "VALUES (?,?,?,?,?,?,?)",
            (_ahora(), self.usuario, liquidacion_id, accion, anterior, nuevo, detalle),
        )

    @staticmethod
    def _fila(f: sqlite3.Row) -> Liquidacion:
        return Liquidacion(
            id=f["id"], creado_en=f["creado_en"], usuario=f["usuario"], especialidad=f["especialidad"],
            mes=f["mes"], archivo_entrada=f["archivo_entrada"], archivo_salida=f["archivo_salida"],
            registros=f["registros"], no_facturables=f["no_facturables"], pendientes=f["pendientes"],
            total_app=f["total_app"], total_pagado=f["total_pagado"], terminado=bool(f["terminado"]),
            terminado_en=f["terminado_en"], terminado_por=f["terminado_por"],
        )

    # ---------- registrar y consultar ----------
    def registrar(
        self,
        especialidad: str,
        mes_texto: str = "",
        archivo_entrada: str = "",
        archivo_salida: str = "",
        registros: int = 0,
        no_facturables: int = 0,
        pendientes: int | None = None,
        total_app: float | None = None,
    ) -> int:
        """Guarda una liquidación recién terminada. Devuelve su id."""
        with self._conectar() as con:
            cur = con.execute(
                "INSERT INTO liquidaciones (creado_en, usuario, especialidad, mes, archivo_entrada, "
                "archivo_salida, registros, no_facturables, pendientes, total_app) VALUES (?,?,?,?,?,?,?,?,?,?)",
                (_ahora(), self.usuario, especialidad, mes_para_guardar(mes_texto), archivo_entrada,
                 archivo_salida, int(registros), int(no_facturables), pendientes, total_app),
            )
            nuevo_id = int(cur.lastrowid)
            self._auditar(con, "Liquidación creada", nuevo_id, detalle=f"{especialidad} {mes_texto}".strip())
        return nuevo_id

    def obtener(self, liquidacion_id: int) -> Liquidacion:
        with self._conectar() as con:
            f = con.execute("SELECT * FROM liquidaciones WHERE id=?", (liquidacion_id,)).fetchone()
        if f is None:
            raise ErrorTarifas("Esa liquidación ya no existe en el historial.")
        return self._fila(f)

    def listar(
        self,
        especialidad: str | None = None,
        mes: str | None = None,
        estado: str | None = None,
        texto: str = "",
        mes_hecha: str | None = None,
    ) -> list[Liquidacion]:
        """La más reciente primero.

        mes: el mes que se liquidó (el período del Excel), 'MM/AAAA'.
        mes_hecha: el mes en que se hizo la liquidación en el programa, 'MM/AAAA'.
        estado: ESTADO_EDICION o ESTADO_TERMINADO.
        """
        condiciones, parametros = [], []
        if especialidad:
            condiciones.append("especialidad=?")
            parametros.append(especialidad)
        if mes:
            condiciones.append("mes=?")
            parametros.append(mes_para_guardar(mes))
        if mes_hecha:
            condiciones.append("substr(creado_en, 1, 7)=?")
            parametros.append(mes_para_guardar(mes_hecha))
        if estado == ESTADO_TERMINADO:
            condiciones.append("terminado=1")
        elif estado == ESTADO_EDICION:
            condiciones.append("terminado=0")
        if texto and texto.strip():
            condiciones.append("(archivo_salida LIKE ? OR archivo_entrada LIKE ? OR usuario LIKE ?)")
            parametros += [f"%{texto.strip()}%"] * 3
        donde = ("WHERE " + " AND ".join(condiciones)) if condiciones else ""
        with self._conectar() as con:
            filas = con.execute(
                f"SELECT * FROM liquidaciones {donde} ORDER BY creado_en DESC, id DESC", parametros
            ).fetchall()
        return [self._fila(f) for f in filas]

    @staticmethod
    def totales(liquidaciones: list[Liquidacion]) -> TotalesHistorial:
        con_total = [x for x in liquidaciones if x.total_pagado is not None]
        return TotalesHistorial(
            cantidad=len(liquidaciones),
            con_total=len(con_total),
            sin_total=len(liquidaciones) - len(con_total),
            total_pagado=float(sum(x.total_pagado for x in con_total)),
        )

    def especialidades(self) -> list[str]:
        with self._conectar() as con:
            filas = con.execute("SELECT DISTINCT especialidad FROM liquidaciones ORDER BY especialidad").fetchall()
        return [f["especialidad"] for f in filas]

    def meses(self) -> list[str]:
        """Meses con liquidaciones, del más reciente al más antiguo, como 'MM/AAAA'."""
        with self._conectar() as con:
            filas = con.execute(
                "SELECT DISTINCT mes FROM liquidaciones WHERE mes<>'' ORDER BY mes DESC"
            ).fetchall()
        return [mes_para_mostrar(f["mes"]) for f in filas]

    def meses_hechas(self) -> list[str]:
        """Meses en que se hicieron liquidaciones en el programa, del más reciente al más antiguo ('MM/AAAA')."""
        with self._conectar() as con:
            filas = con.execute(
                "SELECT DISTINCT substr(creado_en, 1, 7) AS m FROM liquidaciones ORDER BY m DESC"
            ).fetchall()
        return [mes_para_mostrar(f["m"]) for f in filas if f["m"]]

    # ---------- total pagado, terminado y reapertura ----------
    def establecer_total_pagado(self, liquidacion_id: int, valor_texto: object) -> Liquidacion:
        valor = _valor_o_error(valor_texto)
        actual = self.obtener(liquidacion_id)
        if actual.terminado:
            raise ErrorTarifas("Esta liquidación está Terminada: el total no se puede cambiar. Reábrela con la clave.")
        if actual.total_pagado is not None and abs(actual.total_pagado - valor) < 1e-9:
            raise ErrorTarifas("El total nuevo es igual al que ya tiene; no hay nada que cambiar.")
        with self._conectar() as con:
            con.execute("UPDATE liquidaciones SET total_pagado=? WHERE id=? AND terminado=0", (valor, liquidacion_id))
            self._auditar(
                con, "Total pagado cambiado", liquidacion_id,
                anterior="" if actual.total_pagado is None else f"{actual.total_pagado:.2f}",
                nuevo=f"{valor:.2f}", detalle=f"{actual.especialidad} {actual.mes_texto}".strip(),
            )
        return self.obtener(liquidacion_id)

    def terminar(self, liquidacion_id: int) -> Liquidacion:
        actual = self.obtener(liquidacion_id)
        if actual.terminado:
            raise ErrorTarifas("Esta liquidación ya está Terminada.")
        if actual.total_pagado is None:
            raise ErrorTarifas("Escribe el total pagado antes de marcarla como Terminada.")
        with self._conectar() as con:
            con.execute(
                "UPDATE liquidaciones SET terminado=1, terminado_en=?, terminado_por=? WHERE id=?",
                (_ahora(), self.usuario, liquidacion_id),
            )
            self._auditar(
                con, "Terminado", liquidacion_id, nuevo=f"{actual.total_pagado:.2f}",
                detalle=f"{actual.especialidad} {actual.mes_texto}".strip(),
            )
        return self.obtener(liquidacion_id)

    def reabrir(self, liquidacion_id: int, clave: str) -> Liquidacion:
        actual = self.obtener(liquidacion_id)
        if not actual.terminado:
            raise ErrorTarifas("Esta liquidación no está Terminada.")
        if not self.hay_clave():
            raise ErrorTarifas("Todavía no se ha creado la clave. Créala primero con «Clave…».")
        if not self._clave_correcta(clave):
            with self._conectar() as con:
                self._auditar(con, "Intento fallido de clave", liquidacion_id,
                              detalle=f"{actual.especialidad} {actual.mes_texto}".strip())
            raise ErrorTarifas("La clave no es correcta. El intento quedó anotado en el registro.")
        with self._conectar() as con:
            con.execute(
                "UPDATE liquidaciones SET terminado=0, terminado_en=NULL, terminado_por=NULL WHERE id=?",
                (liquidacion_id,),
            )
            self._auditar(con, "Reabierto", liquidacion_id,
                          anterior="" if actual.total_pagado is None else f"{actual.total_pagado:.2f}",
                          detalle=f"{actual.especialidad} {actual.mes_texto}".strip())
        return self.obtener(liquidacion_id)

    # ---------- clave ----------
    @staticmethod
    def _huella(clave: str, sal: bytes, iteraciones: int = _ITERACIONES) -> bytes:
        return hashlib.pbkdf2_hmac("sha256", clave.encode("utf-8"), sal, iteraciones)

    def hay_clave(self) -> bool:
        with self._conectar() as con:
            return con.execute("SELECT 1 FROM configuracion WHERE clave='huella_clave'").fetchone() is not None

    def _clave_correcta(self, clave: str) -> bool:
        with self._conectar() as con:
            fila = con.execute("SELECT valor FROM configuracion WHERE clave='huella_clave'").fetchone()
        if fila is None:
            return False
        try:
            _, iteraciones, sal, huella = fila["valor"].split("$")
            esperado = bytes.fromhex(huella)
            return hmac.compare_digest(self._huella(str(clave), bytes.fromhex(sal), int(iteraciones)), esperado)
        except (ValueError, TypeError):
            return False

    def _guardar_clave(self, clave: str) -> None:
        sal = secrets.token_bytes(16)
        valor = f"pbkdf2${_ITERACIONES}${sal.hex()}${self._huella(clave, sal).hex()}"
        with self._conectar() as con:
            con.execute(
                "INSERT INTO configuracion (clave, valor) VALUES ('huella_clave', ?) "
                "ON CONFLICT(clave) DO UPDATE SET valor=excluded.valor",
                (valor,),
            )

    @staticmethod
    def _validar_clave_nueva(clave: str, confirmacion: str) -> None:
        if len(clave or "") < LARGO_MINIMO_CLAVE:
            raise ErrorTarifas(f"La clave debe tener al menos {LARGO_MINIMO_CLAVE} caracteres.")
        if clave != confirmacion:
            raise ErrorTarifas("Las dos claves no son iguales.")

    def crear_clave(self, clave: str, confirmacion: str) -> None:
        if self.hay_clave():
            raise ErrorTarifas("Ya existe una clave. Usa «Cambiar clave».")
        self._validar_clave_nueva(clave, confirmacion)
        self._guardar_clave(clave)
        with self._conectar() as con:
            self._auditar(con, "Clave creada", None)

    def cambiar_clave(self, actual: str, nueva: str, confirmacion: str) -> None:
        if not self.hay_clave():
            raise ErrorTarifas("Todavía no hay clave. Usa «Crear clave».")
        if not self._clave_correcta(actual):
            with self._conectar() as con:
                self._auditar(con, "Intento fallido de clave", None, detalle="al cambiar la clave")
            raise ErrorTarifas("La clave actual no es correcta. El intento quedó anotado en el registro.")
        self._validar_clave_nueva(nueva, confirmacion)
        self._guardar_clave(nueva)
        with self._conectar() as con:
            self._auditar(con, "Clave cambiada", None)

    # ---------- propuestas para la pantalla (confirmar antes de guardar) ----------
    def preparar_total(self, liquidacion_id: int, valor_texto: object) -> "Propuesta":
        valor = _valor_o_error(valor_texto)
        actual = self.obtener(liquidacion_id)
        if actual.terminado:
            raise ErrorTarifas("Esta liquidación está Terminada: el total no se puede cambiar. Reábrela con la clave.")
        if actual.total_pagado is not None and abs(actual.total_pagado - valor) < 1e-9:
            raise ErrorTarifas("El total nuevo es igual al que ya tiene; no hay nada que cambiar.")
        lineas = [
            f"{actual.especialidad} · {actual.mes_texto or 'mes sin definir'}",
            f"Total pagado actual: {formatear_total(actual.total_pagado)}",
            f"Total pagado nuevo: {formatear_valor(valor)}",
            "El cambio queda en el registro con el valor anterior, el nuevo, la fecha y el usuario.",
        ]

        def guardar() -> str:
            self.establecer_total_pagado(liquidacion_id, valor_texto)
            return f"Listo: el total pagado quedó en {formatear_valor(valor)}."

        return Propuesta("Total pagado", lineas, [], guardar, pie="")

    def preparar_terminar(self, liquidacion_id: int) -> "Propuesta":
        actual = self.obtener(liquidacion_id)
        if actual.terminado:
            raise ErrorTarifas("Esta liquidación ya está Terminada.")
        if actual.total_pagado is None:
            raise ErrorTarifas("Escribe el total pagado antes de marcarla como Terminada.")
        lineas = [
            f"Marcar como Terminada: {actual.especialidad} · {actual.mes_texto or 'mes sin definir'}",
            f"Total pagado: {formatear_valor(actual.total_pagado)}",
            "Desde ahora el total queda bloqueado. Solo se puede reabrir con la clave.",
            "El Excel de la liquidación se puede seguir abriendo y modificando.",
        ]

        def guardar() -> str:
            self.terminar(liquidacion_id)
            return "Listo: la liquidación quedó Terminada y su total bloqueado."

        return Propuesta("Terminado", lineas, [], guardar, pie="")

    def preparar_reabrir(self, liquidacion_id: int, clave: str) -> "Propuesta":
        """Comprueba la clave (un intento fallido queda anotado) y prepara la reapertura."""
        actual = self.obtener(liquidacion_id)
        if not actual.terminado:
            raise ErrorTarifas("Esta liquidación no está Terminada.")
        if not self.hay_clave():
            raise ErrorTarifas("Todavía no se ha creado la clave. Créala primero con «Clave…».")
        if not self._clave_correcta(clave):
            with self._conectar() as con:
                self._auditar(con, "Intento fallido de clave", liquidacion_id,
                              detalle=f"{actual.especialidad} {actual.mes_texto}".strip())
            raise ErrorTarifas("La clave no es correcta. El intento quedó anotado en el registro.")
        lineas = [
            f"Reabrir: {actual.especialidad} · {actual.mes_texto or 'mes sin definir'}",
            f"Total pagado: {formatear_total(actual.total_pagado)}",
            "Después de reabrirla se puede volver a cambiar el total. La reapertura queda en el registro.",
        ]

        def guardar() -> str:
            self.reabrir(liquidacion_id, clave)
            return "Listo: la liquidación quedó En edición."

        return Propuesta("Reabrir liquidación", lineas, [], guardar, pie="")

    def preparar_crear_clave(self, clave: str, confirmacion: str) -> "Propuesta":
        if self.hay_clave():
            raise ErrorTarifas("Ya existe una clave. Usa «Cambiar clave».")
        self._validar_clave_nueva(clave, confirmacion)
        lineas = [
            "Crear la clave para reabrir liquidaciones Terminadas.",
            "La conocen solo quienes deben poder reabrir. Se guarda cifrada: ni el programa puede mostrarla después.",
        ]

        def guardar() -> str:
            self.crear_clave(clave, confirmacion)
            return "Listo: la clave quedó creada."

        return Propuesta("Crear clave", lineas, [], guardar, pie="")

    def preparar_cambiar_clave(self, actual: str, nueva: str, confirmacion: str) -> "Propuesta":
        if not self.hay_clave():
            raise ErrorTarifas("Todavía no hay clave. Usa «Crear clave».")
        if not self._clave_correcta(actual):
            with self._conectar() as con:
                self._auditar(con, "Intento fallido de clave", None, detalle="al cambiar la clave")
            raise ErrorTarifas("La clave actual no es correcta. El intento quedó anotado en el registro.")
        self._validar_clave_nueva(nueva, confirmacion)
        lineas = ["Cambiar la clave para reabrir liquidaciones Terminadas.", "Desde ahora vale solo la clave nueva."]

        def guardar() -> str:
            self.cambiar_clave(actual, nueva, confirmacion)
            return "Listo: la clave quedó cambiada."

        return Propuesta("Cambiar clave", lineas, [], guardar, pie="")

    # ---------- auditoría ----------
    def auditoria(self, liquidacion_id: int | None = None, limite: int = 500) -> list[RegistroAuditoria]:
        """Registro de cambios, el más reciente primero (de una liquidación o de todas)."""
        donde, parametros = "", []
        if liquidacion_id is not None:
            donde, parametros = "WHERE liquidacion_id=?", [liquidacion_id]
        with self._conectar() as con:
            filas = con.execute(
                f"SELECT * FROM auditoria {donde} ORDER BY id DESC LIMIT ?", [*parametros, int(limite)]
            ).fetchall()
        return [
            RegistroAuditoria(f["id"], f["fecha_hora"], f["usuario"], f["liquidacion_id"], f["accion"],
                              f["anterior"], f["nuevo"], f["detalle"])
            for f in filas
        ]
