"""Revisa que la carpeta que se va a entregar esté limpia (Fase 6).

Uso:  python tools/verificar_paquete.py dist/HONORARIOS_APP_VISTO

Comprueba que el paquete tenga el .exe, _internal/ y una carpeta datos/ con SOLO tarifas.db
(válida y con tarifas), y que no se haya colado nada de pruebas: historial, clave, respaldos,
registros, Excel de pacientes ni capturas. Sale con código 1 si encuentra algún problema.
"""
from __future__ import annotations

import sqlite3
import sys
from pathlib import Path

NOMBRE_EXE = "HONORARIOS_APP_VISTO.exe"
ARCHIVOS_PROHIBIDOS = {"liquidaciones.db", "preferencias.json", "auditoria_match.xlsx"}
CARPETAS_PROHIBIDAS = {"respaldos", "logs", "capturas", "tests"}
EXTENSIONES_EXCEL = {".xlsx", ".xls", ".xlsm", ".csv"}


def _tarifas_en_base(ruta: Path) -> int:
    con = sqlite3.connect(f"file:{ruta.as_posix()}?mode=ro", uri=True)
    try:
        return int(con.execute("SELECT COUNT(*) FROM tarifas").fetchone()[0])
    finally:
        con.close()


def verificar(paquete: str | Path) -> list[str]:
    """Devuelve la lista de problemas (vacía si el paquete está listo para entregar)."""
    paquete = Path(paquete)
    problemas: list[str] = []
    if not paquete.is_dir():
        return [f"No existe la carpeta del paquete: {paquete}"]

    if not (paquete / NOMBRE_EXE).is_file():
        problemas.append(f"Falta {NOMBRE_EXE}.")
    if not (paquete / "_internal").is_dir():
        problemas.append("Falta la carpeta _internal (el .exe no funciona sin ella).")

    datos = paquete / "datos"
    if not datos.is_dir():
        problemas.append("Falta la carpeta datos con tarifas.db: la app arrancaría sin tarifas.")
    else:
        contenido = sorted(p.name for p in datos.iterdir())
        otros = [n for n in contenido if n != "tarifas.db"]
        if otros:
            problemas.append(f"datos/ solo debe tener tarifas.db, pero también tiene: {', '.join(otros)}.")
        base = datos / "tarifas.db"
        if not base.is_file():
            problemas.append("Falta datos/tarifas.db.")
        else:
            try:
                if _tarifas_en_base(base) == 0:
                    problemas.append("datos/tarifas.db no tiene ninguna tarifa cargada.")
            except sqlite3.Error as exc:
                problemas.append(f"datos/tarifas.db no es una base válida: {exc}")

    interno = paquete / "_internal"
    for ruta in paquete.rglob("*"):
        relativa = ruta.relative_to(paquete)
        if relativa.parts and relativa.parts[0] == "datos":
            continue
        if ruta.is_file():
            if ruta.name.lower() in ARCHIVOS_PROHIBIDOS:
                problemas.append(f"No debe viajar: {relativa}")
            elif ruta.suffix.lower() in EXTENSIONES_EXCEL and interno not in ruta.parents:
                problemas.append(f"No debe viajar (posibles datos de pacientes): {relativa}")
        elif ruta.is_dir() and ruta.name.lower() in CARPETAS_PROHIBIDAS and interno not in ruta.parents:
            problemas.append(f"No debe viajar la carpeta: {relativa}")
    return problemas


def main(argumentos: list[str]) -> int:
    if len(argumentos) != 1:
        print("Uso: python tools/verificar_paquete.py <carpeta del paquete>")
        return 2
    problemas = verificar(argumentos[0])
    if problemas:
        print("El paquete NO está listo para entregar:")
        for p in problemas:
            print(f"  - {p}")
        return 1
    print("Paquete limpio: listo para entregar.")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
