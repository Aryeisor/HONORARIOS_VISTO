"""Arma el paquete que se entrega a la contadora (Fase 6).

Uso (desde la raíz del proyecto, con el entorno virtual activo):

    python tools/empaquetar.py
    python tools/empaquetar.py --tarifas "C:\\ruta\\tarifas.db"
    python tools/empaquetar.py --sin-pruebas

Pasos: 1) corre las pruebas, 2) compila con PyInstaller usando el .spec, 3) copia SOLO tarifas.db
a dist/HONORARIOS_APP_VISTO/datos, 4) revisa que no se haya colado nada (historial, clave, Excel,
logs) y 5) crea dist/HONORARIOS_APP_VISTO_v<versión>.zip con la carpeta completa.
No toca ninguna base de tu carpeta datos: la copia de tarifas se hace con la copia segura de SQLite.
"""
from __future__ import annotations

import argparse
import importlib.util
import shutil
import sqlite3
import subprocess
import sys
import zipfile
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
sys.path.insert(0, str(Path(__file__).resolve().parent))

from honorarios_app.config.constants import APP_VERSION  # noqa: E402
from verificar_paquete import verificar  # noqa: E402

NOMBRE = "HONORARIOS_APP_VISTO"


def copiar_tarifas(origen: Path, destino: Path) -> None:
    """Copia la base de tarifas con la API de copia de SQLite (segura aunque esté abierta)."""
    destino.parent.mkdir(parents=True, exist_ok=True)
    if destino.exists():
        destino.unlink()
    con_origen = sqlite3.connect(f"file:{origen.as_posix()}?mode=ro", uri=True)
    con_destino = sqlite3.connect(destino)
    try:
        con_origen.backup(con_destino)
    finally:
        con_destino.close()
        con_origen.close()


def comprimir(paquete: Path, destino: Path) -> None:
    if destino.exists():
        destino.unlink()
    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as zf:
        for ruta in sorted(paquete.rglob("*")):
            if ruta.is_file():
                zf.write(ruta, Path(NOMBRE) / ruta.relative_to(paquete))


def _paso(texto: str) -> None:
    print(f"\n== {texto}")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--tarifas", type=Path, default=RAIZ / "datos" / "tarifas.db",
                        help="tarifas.db que viajará en el paquete (por defecto datos/tarifas.db)")
    parser.add_argument("--sin-pruebas", action="store_true", help="no correr las pruebas antes de compilar")
    args = parser.parse_args()

    if not args.tarifas.is_file():
        print(f"No se encontró la base de tarifas: {args.tarifas}")
        return 1

    if importlib.util.find_spec("PyInstaller") is None:
        print("Falta PyInstaller. Instálalo una vez con este comando y vuelve a correr el script:")
        print(f"    {sys.executable} -m pip install pyinstaller")
        return 1

    if not args.sin_pruebas:
        _paso("1/5 Pruebas")
        if subprocess.call([sys.executable, "-m", "pytest", "-q"], cwd=RAIZ) != 0:
            print("Las pruebas fallaron: no se arma el paquete.")
            return 1
    else:
        _paso("1/5 Pruebas (omitidas)")

    _paso("2/5 Compilar con PyInstaller")
    if subprocess.call([sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", f"{NOMBRE}.spec"], cwd=RAIZ) != 0:
        print("PyInstaller falló. Cierra la aplicación si está abierta y vuelve a intentar.")
        return 1

    paquete = RAIZ / "dist" / NOMBRE
    _paso("3/5 Copiar solo tarifas.db")
    datos = paquete / "datos"
    if datos.exists():
        shutil.rmtree(datos)
    copiar_tarifas(args.tarifas, datos / "tarifas.db")

    _paso("4/5 Revisar el paquete")
    problemas = verificar(paquete)
    if problemas:
        for p in problemas:
            print(f"  - {p}")
        print("El paquete NO está listo para entregar.")
        return 1
    print("Paquete limpio.")

    _paso("5/5 Crear el .zip")
    zip_final = RAIZ / "dist" / f"{NOMBRE}_v{APP_VERSION}.zip"
    comprimir(paquete, zip_final)
    print(f"Listo para entregar: {zip_final}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
