from __future__ import annotations

import os
import sys
import traceback

import ttkbootstrap as tb
from tkinter import messagebox

from honorarios_app.config.constants import (
    APP_TITLE,
    DEFAULT_THEME,
    WINDOW_HEIGHT,
    WINDOW_WIDTH,
)
from honorarios_app.config.preferencias import cargar_preferencias
from honorarios_app.config.settings import load_settings
from honorarios_app.ui.main_window import MainWindow
from honorarios_app.ui.paleta import tema_de_modo
from honorarios_app.ui.pantalla import calcular_geometria


def resource_path(relative_path: str) -> str:
    """
    Devuelve la ruta absoluta a un recurso, compatible con desarrollo y PyInstaller.
    """
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")

    return os.path.join(base_path, relative_path)


def main() -> None:
    try:
        settings = load_settings()

        # El tema sale del modo (claro u oscuro) que la persona eligió la última vez.
        modo = cargar_preferencias().get("modo", "claro")
        theme = tema_de_modo(modo, settings.get("theme", DEFAULT_THEME))
        window_width = settings.get("window_width", WINDOW_WIDTH)
        window_height = settings.get("window_height", WINDOW_HEIGHT)

        app = tb.Window(themename=theme)
        app.title(APP_TITLE)

        # Tamaño según la pantalla: en un portátil se reduce para que quepa completa.
        geometria = calcular_geometria(
            app.winfo_screenwidth(),
            app.winfo_screenheight(),
            window_width,
            window_height,
        )
        app.geometry(geometria.cadena())
        app.minsize(geometria.min_ancho, geometria.min_alto)

        try:
            icon_path = resource_path("honorarios_app/resources/icono_visto.ico")
            if os.path.exists(icon_path):
                app.iconbitmap(icon_path)
        except Exception as e:
            print(f"No se pudo cargar el icono: {e}")

        MainWindow(app, settings=settings)
        app.mainloop()

    except Exception as exc:
        error_trace = traceback.format_exc()
        print("Error al iniciar la aplicación:\n", error_trace, file=sys.stderr)

        try:
            messagebox.showerror(
                "Error de inicio",
                (
                    "Ocurrió un error al iniciar HONORARIOS APP - Módulo 2.\n\n"
                    f"Detalle: {exc}\n\n"
                    "Revise la consola o contacte al soporte técnico."
                ),
            )
        except Exception:
            pass


if __name__ == "__main__":
    main()
