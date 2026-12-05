"""Almacén local de tarifas (SQLite) con historial "vigente desde".

Las tarifas las fija el área de contratación, por eso viven fuera del código.
Reglas:
- Nunca se borra un valor: al cambiarlo se cierra la vigencia anterior y se
  abre una nueva. Así se puede consultar la tarifa de cualquier fecha.
- Una vigencia es [vigente_desde, vigente_hasta): el día de "hasta" ya no aplica.
- Antes de cada cambio se guarda una copia de respaldo en la carpeta "respaldos".
No guarda datos de pacientes.
"""
from __future__ import annotations

import os
import shutil
import sqlite3
import tempfile
from datetime import date, datetime
from pathlib import Path
from typing import Iterable

from honorarios_app.core.registro import _carpeta_base_app, _carpeta_escribible

NOMBRE_BD = "tarifas.db"
MAX_RESPALDOS = 20
TARIFARIO_NORMAL = "NORMAL"
TARIFARIO_COOSALUD = "COOSALUD"
TARIFARIO_FIJO = "FIJO"  # valores únicos por especialidad (p. ej. VALOR_BASE)

_ESQUEMA = """
CREATE TABLE IF NOT EXISTS tarifas (
    id             INTEGER PRIMARY KEY AUTOINCREMENT,
    especialidad   TEXT NOT NULL,
    tarifario      TEXT NOT NULL DEFAULT 'NORMAL',
    codigo         TEXT NOT NULL,
    nombre         TEXT NOT NULL DEFAULT '',
    valor          REAL NOT NULL,
    vigente_desde  TEXT NOT NULL,
    vigente_hasta  TEXT,
    creado_en      TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_tarifas_clave
    ON tarifas (especialidad, tarifario, codigo, vigente_desde);
"""


class ErrorTarifas(ValueError):
    """Error de datos al guardar o consultar tarifas."""


def carpeta_datos() -> Path:
    """Carpeta de la base de tarifas.

    Orden: HONORARIOS_DATA_DIR; carpeta "datos" junto al .exe (o a la app en desarrollo);
    %LOCALAPPDATA%\\HONORARIOS_VISTO\\datos; y por último la temporal.
    """
    personalizada = os.environ.get("HONORARIOS_DATA_DIR")
    candidatas: list[Path] = []
    if personalizada:
        candidatas.append(Path(personalizada))
    else:
        candidatas.append(_carpeta_base_app() / "datos")
        raiz = os.environ.get("LOCALAPPDATA")
        if raiz:
            candidatas.append(Path(raiz) / "HONORARIOS_VISTO" / "datos")
    candidatas.append(Path(tempfile.gettempdir()) / "HONORARIOS_VISTO_datos")
    for carpeta in candidatas:
        if _carpeta_escribible(carpeta):
            return carpeta
    raise OSError("No se encontró una carpeta donde guardar las tarifas.")


def _fecha_iso(valor: date | datetime | str) -> str:
    if isinstance(valor, datetime):
        return valor.date().isoformat()
    if isinstance(valor, date):
        return valor.isoformat()
    try:
        return date.fromisoformat(str(valor).strip()[:10]).isoformat()
    except ValueError as exc:
        raise ErrorTarifas(f"Fecha inválida: {valor!r}. Use el formato AAAA-MM-DD.") from exc


def _codigo(valor: object) -> str:
    texto = str(valor).strip()
    if texto.endswith(".0") and texto[:-2].isdigit():
        texto = texto[:-2]
    if not texto:
        raise ErrorTarifas("El código de la tarifa está vacío.")
    return texto


def repetidos_con_valores_distintos(ocurrencias: dict) -> list[dict]:
    """Códigos que aparecen más de una vez en un Excel con valores distintos.

    ocurrencias: {(tarifario, código): [{"nombre", "valor"}, ...]} en el orden de las filas.
    Devuelve [{"tarifario", "codigo", "opciones": [...]}]; un código repetido con el
    mismo valor en todas sus filas no es un problema y no se incluye.
    """
    resultado = []
    for (tarifario, codigo), opciones in ocurrencias.items():
        valores = {round(float(o["valor"]), 6) for o in opciones}
        if len(opciones) > 1 and len(valores) > 1:
            resultado.append({"tarifario": tarifario, "codigo": codigo, "opciones": list(opciones)})
    return resultado


def _clave(texto: str, campo: str) -> str:
    limpio = str(texto).strip().upper()
    if not limpio:
        raise ErrorTarifas(f"{campo} está vacío.")
    return limpio


class AlmacenTarifas:
    def __init__(self, ruta: str | Path | None = None) -> None:
        self.ruta = Path(ruta) if ruta else carpeta_datos() / NOMBRE_BD
        self.ruta.parent.mkdir(parents=True, exist_ok=True)
        with self._conectar() as con:
            con.executescript(_ESQUEMA)

    # ---------- infraestructura ----------
    def _conectar(self) -> sqlite3.Connection:
        con = sqlite3.connect(self.ruta)
        con.row_factory = sqlite3.Row
        return con

    @property
    def carpeta_respaldos(self) -> Path:
        return self.ruta.parent / "respaldos"

    def respaldar(self) -> Path | None:
        """Copia la base antes de modificarla. Devuelve la ruta de la copia."""
        if not self.ruta.exists() or self.ruta.stat().st_size == 0:
            return None
        self.carpeta_respaldos.mkdir(parents=True, exist_ok=True)
        sello = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        destino = self.carpeta_respaldos / f"tarifas_{sello}.db"
        origen = sqlite3.connect(self.ruta)
        try:
            copia = sqlite3.connect(destino)
            try:
                origen.backup(copia)
            finally:
                copia.close()
        finally:
            origen.close()
        viejos = sorted(self.carpeta_respaldos.glob("tarifas_*.db"))[:-MAX_RESPALDOS]
        for archivo in viejos:
            try:
                archivo.unlink()
            except OSError:
                pass
        return destino

    # ---------- escritura ----------
    def establecer(
        self,
        especialidad: str,
        codigo: object,
        valor: float,
        vigente_desde: date | datetime | str,
        tarifario: str = TARIFARIO_NORMAL,
        nombre: str = "",
    ) -> None:
        """Fija el valor de un código desde una fecha (cierra la vigencia anterior)."""
        self.establecer_varios(
            [
                {
                    "especialidad": especialidad,
                    "codigo": codigo,
                    "valor": valor,
                    "vigente_desde": vigente_desde,
                    "tarifario": tarifario,
                    "nombre": nombre,
                }
            ]
        )

    def establecer_varios(self, filas: Iterable[dict]) -> int:
        """Guarda varias tarifas en una sola operación y con un solo respaldo.

        Si una fila es inválida no se guarda ninguna. Devuelve cuántas filas escribió
        (una fila con el mismo valor y la misma vigencia abierta no cambia nada).
        """
        preparadas = [self._preparar(f) for f in filas]
        if not preparadas:
            return 0
        self.respaldar()
        escritas = 0
        with self._conectar() as con:
            for f in preparadas:
                escritas += self._escribir(con, f)
        return escritas

    def _preparar(self, fila: dict) -> dict:
        try:
            valor = float(fila["valor"])
        except (KeyError, TypeError, ValueError) as exc:
            raise ErrorTarifas(f"Valor inválido para el código {fila.get('codigo')!r}.") from exc
        if valor != valor or valor < 0:
            raise ErrorTarifas(f"Valor inválido para el código {fila.get('codigo')!r}.")
        return {
            "especialidad": _clave(fila.get("especialidad", ""), "La especialidad"),
            "tarifario": _clave(fila.get("tarifario", TARIFARIO_NORMAL), "El tarifario"),
            "codigo": _codigo(fila.get("codigo", "")),
            "nombre": str(fila.get("nombre", "") or "").strip(),
            "valor": valor,
            "desde": _fecha_iso(fila["vigente_desde"]),
        }

    def _escribir(self, con: sqlite3.Connection, f: dict) -> int:
        ultima = con.execute(
            "SELECT id, valor, vigente_desde, vigente_hasta, nombre FROM tarifas "
            "WHERE especialidad=? AND tarifario=? AND codigo=? "
            "ORDER BY vigente_desde DESC, id DESC LIMIT 1",
            (f["especialidad"], f["tarifario"], f["codigo"]),
        ).fetchone()
        if ultima is not None:
            if ultima["vigente_hasta"] is None and abs(ultima["valor"] - f["valor"]) < 1e-9:
                if f["nombre"] and f["nombre"] != ultima["nombre"]:
                    con.execute("UPDATE tarifas SET nombre=? WHERE id=?", (f["nombre"], ultima["id"]))
                return 0
            if f["desde"] <= ultima["vigente_desde"]:
                raise ErrorTarifas(
                    f"El código {f['codigo']} ya tiene una vigencia desde {ultima['vigente_desde']}; "
                    f"la nueva debe empezar después de esa fecha."
                )
            if ultima["vigente_hasta"] is None:
                con.execute(
                    "UPDATE tarifas SET vigente_hasta=? WHERE id=?", (f["desde"], ultima["id"])
                )
            elif f["desde"] < ultima["vigente_hasta"]:
                raise ErrorTarifas(
                    f"El código {f['codigo']} dejó de tener tarifa el {ultima['vigente_hasta']}; "
                    f"la nueva vigencia debe empezar ese día o después."
                )
        con.execute(
            "INSERT INTO tarifas (especialidad, tarifario, codigo, nombre, valor, "
            "vigente_desde, vigente_hasta, creado_en) VALUES (?,?,?,?,?,?,NULL,?)",
            (
                f["especialidad"], f["tarifario"], f["codigo"], f["nombre"], f["valor"],
                f["desde"], datetime.now().isoformat(timespec="seconds"),
            ),
        )
        return 1

    def desactivar(
        self,
        especialidad: str,
        codigo: object,
        desde: date | datetime | str,
        tarifario: str = TARIFARIO_NORMAL,
    ) -> bool:
        """Cierra la vigencia abierta de un código (deja de tener tarifa desde esa fecha)."""
        fecha = _fecha_iso(desde)
        clave = (_clave(especialidad, "La especialidad"), _clave(tarifario, "El tarifario"), _codigo(codigo))
        with self._conectar() as con:
            fila = con.execute(
                "SELECT id, vigente_desde FROM tarifas WHERE especialidad=? AND tarifario=? "
                "AND codigo=? AND vigente_hasta IS NULL",
                clave,
            ).fetchone()
            if fila is None:
                return False
            if fecha <= fila["vigente_desde"]:
                raise ErrorTarifas("La fecha de cierre debe ser posterior al inicio de la vigencia.")
            self.respaldar()
            con.execute("UPDATE tarifas SET vigente_hasta=? WHERE id=?", (fecha, fila["id"]))
        return True

    # ---------- lectura ----------
    def valor(
        self,
        especialidad: str,
        codigo: object,
        fecha: date | datetime | str,
        tarifario: str = TARIFARIO_NORMAL,
    ) -> float | None:
        """Valor vigente en la fecha, o None si el código no tenía tarifa."""
        dia = _fecha_iso(fecha)
        with self._conectar() as con:
            fila = con.execute(
                "SELECT valor FROM tarifas WHERE especialidad=? AND tarifario=? AND codigo=? "
                "AND vigente_desde<=? AND (vigente_hasta IS NULL OR ?<vigente_hasta) "
                "ORDER BY vigente_desde DESC LIMIT 1",
                (_clave(especialidad, "La especialidad"), _clave(tarifario, "El tarifario"), _codigo(codigo), dia, dia),
            ).fetchone()
        return None if fila is None else float(fila["valor"])

    def mapa(
        self,
        especialidad: str,
        fecha: date | datetime | str,
        tarifario: str = TARIFARIO_NORMAL,
    ) -> dict[str, float]:
        """Todas las tarifas vigentes en la fecha: {código: valor}."""
        dia = _fecha_iso(fecha)
        with self._conectar() as con:
            filas = con.execute(
                "SELECT codigo, valor FROM tarifas WHERE especialidad=? AND tarifario=? "
                "AND vigente_desde<=? AND (vigente_hasta IS NULL OR ?<vigente_hasta)",
                (_clave(especialidad, "La especialidad"), _clave(tarifario, "El tarifario"), dia, dia),
            ).fetchall()
        return {f["codigo"]: float(f["valor"]) for f in filas}

    def nombres(
        self,
        especialidad: str,
        fecha: date | datetime | str,
        tarifario: str = TARIFARIO_NORMAL,
    ) -> dict[str, str]:
        """Nombre del procedimiento de cada código vigente en la fecha."""
        dia = _fecha_iso(fecha)
        with self._conectar() as con:
            filas = con.execute(
                "SELECT codigo, nombre FROM tarifas WHERE especialidad=? AND tarifario=? "
                "AND vigente_desde<=? AND (vigente_hasta IS NULL OR ?<vigente_hasta)",
                (_clave(especialidad, "La especialidad"), _clave(tarifario, "El tarifario"), dia, dia),
            ).fetchall()
        return {f["codigo"]: f["nombre"] for f in filas}

    def especialidades(self) -> list[str]:
        """Especialidades (en mayúsculas, como se guardan) que tienen alguna tarifa."""
        with self._conectar() as con:
            filas = con.execute("SELECT DISTINCT especialidad FROM tarifas ORDER BY especialidad").fetchall()
        return [f["especialidad"] for f in filas]

    def tarifarios(self, especialidad: str) -> list[str]:
        """Tarifarios que tienen alguna tarifa para la especialidad."""
        with self._conectar() as con:
            filas = con.execute(
                "SELECT DISTINCT tarifario FROM tarifas WHERE especialidad=? ORDER BY tarifario",
                (_clave(especialidad, "La especialidad"),),
            ).fetchall()
        return [f["tarifario"] for f in filas]

    def vigentes(
        self,
        especialidad: str,
        fecha: date | datetime | str,
        tarifario: str = TARIFARIO_NORMAL,
    ) -> list[dict]:
        """Tarifas vigentes en la fecha, con código, nombre, valor y vigencia, ordenadas por código.

        Si la vigencia actual no trae nombre, se usa el último nombre que tuvo el código.
        """
        dia = _fecha_iso(fecha)
        with self._conectar() as con:
            filas = con.execute(
                "SELECT t.codigo AS codigo, t.valor AS valor, "
                "t.vigente_desde AS vigente_desde, t.vigente_hasta AS vigente_hasta, "
                "COALESCE(NULLIF(t.nombre, ''), (SELECT n.nombre FROM tarifas n "
                "  WHERE n.especialidad=t.especialidad AND n.tarifario=t.tarifario "
                "  AND n.codigo=t.codigo AND n.nombre<>'' "
                "  ORDER BY n.vigente_desde DESC, n.id DESC LIMIT 1), '') AS nombre "
                "FROM tarifas t WHERE t.especialidad=? AND t.tarifario=? "
                "AND t.vigente_desde<=? AND (t.vigente_hasta IS NULL OR ?<t.vigente_hasta)",
                (_clave(especialidad, "La especialidad"), _clave(tarifario, "El tarifario"), dia, dia),
            ).fetchall()
        return [dict(f) for f in filas]

    def hay_tarifas(
        self,
        especialidad: str,
        tarifario: str = TARIFARIO_NORMAL,
        excluir_codigos: Iterable[str] = (),
    ) -> bool:
        """True si la base tiene alguna tarifa (de cualquier fecha) para ese tarifario."""
        excluidos = [_codigo(c) for c in excluir_codigos]
        filtro = f" AND codigo NOT IN ({','.join('?' * len(excluidos))})" if excluidos else ""
        with self._conectar() as con:
            fila = con.execute(
                "SELECT 1 FROM tarifas WHERE especialidad=? AND tarifario=?" + filtro + " LIMIT 1",
                (_clave(especialidad, "La especialidad"), _clave(tarifario, "El tarifario"), *excluidos),
            ).fetchone()
        return fila is not None

    def historial(
        self,
        especialidad: str,
        codigo: object,
        tarifario: str = TARIFARIO_NORMAL,
    ) -> list[dict]:
        """Todas las vigencias de un código, de la más antigua a la más nueva."""
        with self._conectar() as con:
            filas = con.execute(
                "SELECT valor, nombre, vigente_desde, vigente_hasta FROM tarifas "
                "WHERE especialidad=? AND tarifario=? AND codigo=? ORDER BY vigente_desde, id",
                (_clave(especialidad, "La especialidad"), _clave(tarifario, "El tarifario"), _codigo(codigo)),
            ).fetchall()
        return [dict(f) for f in filas]
