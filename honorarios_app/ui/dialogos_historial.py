"""Ventanas de solo lectura del Historial (Fase 5E): registro de cambios y hoja de pendientes por facturar."""
from __future__ import annotations

import ttkbootstrap as tb
from ttkbootstrap.constants import *

from honorarios_app.core.liquidaciones import RegistroAuditoria, fecha_para_mostrar, valor_de_auditoria
from honorarios_app.core.pendientes import HojaPendientes, SeccionPendientes
from honorarios_app.ui.dialogos_tarifas import _DialogoBase, _centrar


class _DialogoTabla(_DialogoBase):
    """Ventana con un título, una tabla con scroll y un botón Cerrar."""

    def __init__(self, padre, titulo: str, subtitulo: str, columnas: list[tuple[str, int, str]], ancho: int = 900, alto: int = 520):
        super().__init__(padre, titulo)
        self.resizable(True, True)
        self.minsize(520, 320)
        self.marco.rowconfigure(2, weight=1)
        tb.Label(self.marco, text=titulo, style="Titulo.TLabel", font=("Segoe UI", 14, "bold")).grid(row=0, column=0, sticky="w")
        self.lbl_sub = tb.Label(self.marco, text=subtitulo, style="Suave.TLabel", wraplength=ancho - 60, justify="left")
        self.lbl_sub.grid(row=1, column=0, columnspan=2, sticky="w", pady=(2, 8))
        identificadores = [f"c{i}" for i in range(len(columnas))]  # los títulos pueden repetirse
        self.tabla = tb.Treeview(self.marco, columns=identificadores, show="headings")
        for identificador, (titulo_col, ancho_col, ancla) in zip(identificadores, columnas):
            self.tabla.heading(identificador, text=titulo_col, anchor=ancla)
            self.tabla.column(identificador, width=ancho_col, minwidth=60, anchor=ancla, stretch=True)
        self.tabla.grid(row=2, column=0, sticky="nsew")
        vertical = tb.Scrollbar(self.marco, orient=VERTICAL, command=self.tabla.yview)
        vertical.grid(row=2, column=1, sticky="ns")
        horizontal = tb.Scrollbar(self.marco, orient=HORIZONTAL, command=self.tabla.xview)
        horizontal.grid(row=3, column=0, sticky="ew")
        self.tabla.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        pie = tb.Frame(self.marco)
        pie.grid(row=4, column=0, columnspan=2, sticky="e", pady=(10, 0))
        tb.Button(pie, text="Cerrar", style="Primario.TButton", command=self.destroy).pack()
        self.marco.columnconfigure(0, weight=1)
        self.update_idletasks()
        _centrar(self, padre, min(ancho, self.winfo_screenwidth() - 80), min(alto, self.winfo_screenheight() - 120))
        self.grab_set()


class DialogoAuditoria(_DialogoTabla):
    def __init__(self, padre, registros: list[RegistroAuditoria], subtitulo: str) -> None:
        super().__init__(
            padre, "Registro de cambios", subtitulo,
            [("Fecha y hora", 140, "w"), ("Usuario", 110, "w"), ("Acción", 170, "w"),
             ("Valor anterior", 120, "e"), ("Valor nuevo", 120, "e"), ("Detalle", 220, "w")],
        )
        for r in registros:
            self.tabla.insert(
                "", END,
                values=(fecha_para_mostrar(r.fecha_hora), r.usuario, r.accion,
                        valor_de_auditoria(r.anterior), valor_de_auditoria(r.nuevo), r.detalle),
            )
        if not registros:
            self.lbl_sub.config(text=subtitulo + " Todavía no hay cambios anotados.")


def _nombre_de_pestana(titulo: str, numero: int, cantidad: int) -> str:
    """'PENDIENTES X FACTURAR INTERCONSULTAS UROLOGY AGOSTO 2026' -> 'INTERCONSULTAS UROLOGY AGO… (13)'."""
    limpio = titulo.upper()
    for prefijo in ("PENDIENTES X FACTURAR", "PENDIENTES X FACT", "PROCEDIMIENTOS PENDIENTES X FACTURAR-"):
        if limpio.startswith(prefijo):
            limpio = limpio[len(prefijo):].strip(" -")
            break
    limpio = limpio or f"Tabla {numero}"
    if len(limpio) > 26:
        limpio = limpio[:25].rstrip() + "…"
    return f"{limpio} ({cantidad})"


class DialogoPendientes(_DialogoBase):
    """La hoja PENDIENTES X FACT: una tabla por sección (una pestaña cada una si hay varias)."""

    def __init__(self, padre, titulo_liquidacion: str, hoja: HojaPendientes) -> None:
        super().__init__(padre, "Pendientes por facturar")
        self.resizable(True, True)
        self.minsize(560, 340)
        self.marco.columnconfigure(0, weight=1)
        self.marco.rowconfigure(2, weight=1)
        tb.Label(self.marco, text="Pendientes por facturar", style="Titulo.TLabel", font=("Segoe UI", 14, "bold")).grid(
            row=0, column=0, sticky="w"
        )
        tb.Label(
            self.marco,
            text=f"{titulo_liquidacion} · {hoja.total_filas} pendientes. Solo lectura: para cambiar algo, abre el archivo de Excel.",
            style="Suave.TLabel", wraplength=900, justify="left",
        ).grid(row=1, column=0, sticky="w", pady=(2, 8))

        secciones = hoja.secciones
        if not secciones:
            tb.Label(self.marco, text="La hoja no tiene datos: no hay pendientes.", style="Aviso.TLabel").grid(
                row=2, column=0, sticky="nw"
            )
        elif len(secciones) == 1:
            contenedor = tb.Frame(self.marco)
            contenedor.grid(row=2, column=0, sticky="nsew")
            self._tabla_de_seccion(contenedor, secciones[0])
        else:
            cuaderno = tb.Notebook(self.marco)
            cuaderno.grid(row=2, column=0, sticky="nsew")
            for numero, seccion in enumerate(secciones, start=1):
                pagina = tb.Frame(cuaderno, padding=6)
                cuaderno.add(pagina, text=_nombre_de_pestana(seccion.titulo, numero, len(seccion.filas)))
                self._tabla_de_seccion(pagina, seccion)

        pie = tb.Frame(self.marco)
        pie.grid(row=3, column=0, sticky="e", pady=(10, 0))
        tb.Button(pie, text="Cerrar", style="Primario.TButton", command=self.destroy).pack()
        self.update_idletasks()
        _centrar(self, padre, min(1000, self.winfo_screenwidth() - 80), min(540, self.winfo_screenheight() - 120))
        self.grab_set()

    @staticmethod
    def _tabla_de_seccion(contenedor, seccion: SeccionPendientes) -> None:
        contenedor.columnconfigure(0, weight=1)
        contenedor.rowconfigure(1, weight=1)
        titulo = seccion.titulo + (f" · {seccion.aviso}" if seccion.aviso else "")
        if titulo:
            tb.Label(contenedor, text=titulo, style="Suave.TLabel").grid(
                row=0, column=0, columnspan=2, sticky="w", pady=(0, 4)
            )
        if not seccion.encabezados and not seccion.filas:
            tb.Label(contenedor, text=seccion.aviso or "Sin registros.", style="Suave.TLabel").grid(row=1, column=0, sticky="nw")
            return
        columnas = [f"c{i}" for i in range(len(seccion.encabezados))]
        tabla = tb.Treeview(contenedor, columns=columnas, show="headings")
        for identificador, encabezado in zip(columnas, seccion.encabezados):
            tabla.heading(identificador, text=encabezado, anchor="w")
            tabla.column(identificador, width=130, minwidth=60, anchor="w", stretch=True)
        for fila in seccion.filas:
            tabla.insert("", END, values=fila)
        tabla.grid(row=1, column=0, sticky="nsew")
        vertical = tb.Scrollbar(contenedor, orient=VERTICAL, command=tabla.yview)
        vertical.grid(row=1, column=1, sticky="ns")
        horizontal = tb.Scrollbar(contenedor, orient=HORIZONTAL, command=tabla.xview)
        horizontal.grid(row=2, column=0, sticky="ew")
        tabla.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
