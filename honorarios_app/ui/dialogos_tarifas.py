"""Ventanas de edición de la pantalla Tarifas (Fase 5C).

Solo pintan: validar, comparar y guardar lo hace ``core.edicion_tarifas`` (que se prueba sin pantalla).
Todo cambio pasa por una pregunta de confirmación antes de guardarse.
"""
from __future__ import annotations

from tkinter import filedialog, messagebox
from typing import Callable

import ttkbootstrap as tb
from ttkbootstrap.constants import *

from honorarios_app.core.consulta_tarifas import formatear_valor
from honorarios_app.core.edicion_tarifas import (
    EdicionTarifas,
    ImportacionPrevia,
    Propuesta,
    formatear_fecha,
)
from honorarios_app.core.tarifas import ErrorTarifas


def _centrar(ventana, padre, ancho: int | None = None, alto: int | None = None) -> None:
    ventana.update_idletasks()
    ancho = ancho or ventana.winfo_reqwidth()
    alto = alto or ventana.winfo_reqheight()
    x = padre.winfo_rootx() + (padre.winfo_width() - ancho) // 2
    y = padre.winfo_rooty() + (padre.winfo_height() - alto) // 2
    x = max(0, min(x, ventana.winfo_screenwidth() - ancho))
    y = max(0, min(y, ventana.winfo_screenheight() - alto))
    ventana.geometry(f"{ancho}x{alto}+{x}+{y}")


class _DialogoBase(tb.Toplevel):
    def __init__(self, padre, titulo: str) -> None:
        super().__init__(padre)
        self.padre = padre
        self.title(titulo)
        self.transient(padre)
        self.resizable(False, False)
        self.marco = tb.Frame(self, padding=18)
        self.marco.pack(fill=BOTH, expand=YES)
        self.marco.columnconfigure(0, weight=1)
        self.lbl_error = tb.Label(self.marco, text="", style="Error.TLabel", justify="left", wraplength=460)
        self.bind("<Escape>", lambda e: self.destroy())

    def _mostrar_error(self, texto: str) -> None:
        self.lbl_error.config(text=texto)
        if texto:
            self.lbl_error.grid()
        else:
            self.lbl_error.grid_remove()
        self._ajustar_tamano()

    def _ajustar_tamano(self) -> None:
        """Hace que el mensaje de error quepa en el ancho del diálogo y que la ventana crezca
        a lo alto que necesite, para que los botones nunca queden tapados."""
        try:
            self.update_idletasks()
            ancho = self.winfo_width()
            if self.lbl_error.winfo_manager():
                # El ancho útil es el de la etiqueta menos su relleno interno; con holgura
                # para que ninguna letra (p. ej. la «ó») quede cortada en el borde.
                util = self.lbl_error.winfo_width() - 40
                if util < 120:
                    util = ancho - 90
                self.lbl_error.config(wraplength=max(120, util))
                self.update_idletasks()
            alto = max(self.winfo_height(), self.winfo_reqheight())
            if self.winfo_ismapped() and alto != self.winfo_height():
                y = min(self.winfo_y(), max(0, self.winfo_screenheight() - alto - 40))
                self.geometry(f"{ancho}x{alto}+{self.winfo_x()}+{y}")
        except Exception:
            pass

    def _confirmar(self, propuesta: Propuesta) -> bool:
        return messagebox.askyesno(propuesta.titulo, propuesta.texto_confirmacion(), parent=self)

    def _listo(self) -> None:
        self.update_idletasks()
        _centrar(self, self.padre)
        self.grab_set()


class DialogoFormulario(_DialogoBase):
    """Formulario corto: cambiar un valor, agregar un código o desactivarlo."""

    def __init__(
        self,
        padre,
        titulo: str,
        descripcion: str,
        campos: list[tuple],
        preparar: Callable[[dict], Propuesta],
        al_guardar: Callable[[str], None],
        texto_boton: str = "Revisar y guardar",
        ancho_campo: int = 34,
    ) -> None:
        super().__init__(padre, titulo)
        self._preparar = preparar
        self._al_guardar = al_guardar
        self._variables: dict[str, tb.StringVar] = {}

        tb.Label(self.marco, text=titulo, style="Titulo.TLabel", font=("Segoe UI", 14, "bold")).grid(
            row=0, column=0, sticky="w"
        )
        tb.Label(self.marco, text=descripcion, style="Suave.TLabel", wraplength=460, justify="left").grid(
            row=1, column=0, sticky="w", pady=(2, 12)
        )
        fila = 2
        primero = None
        for campo in campos:
            # (clave, etiqueta, valor inicial) y, si el texto no debe verse (claves), un cuarto valor True
            clave, etiqueta, inicial = campo[:3]
            secreto = len(campo) > 3 and bool(campo[3])
            tb.Label(self.marco, text=etiqueta, style="Suave.TLabel").grid(row=fila, column=0, sticky="w")
            variable = tb.StringVar(value=inicial)
            entrada = tb.Entry(self.marco, textvariable=variable, width=ancho_campo, show="•" if secreto else "")
            entrada.grid(row=fila + 1, column=0, sticky="ew", pady=(2, 10))
            entrada.bind("<Return>", lambda e: self._guardar())
            self._variables[clave] = variable
            primero = primero or entrada
            fila += 2
        self.lbl_error.grid(row=fila, column=0, sticky="ew", pady=(0, 8))
        self.lbl_error.grid_remove()

        botones = tb.Frame(self.marco)
        botones.grid(row=fila + 1, column=0, sticky="e")
        tb.Button(botones, text="Cancelar", style="Suave.TButton", command=self.destroy).pack(side=LEFT, padx=(0, 8))
        tb.Button(botones, text=texto_boton, style="Primario.TButton", command=self._guardar).pack(side=LEFT)
        self._listo()
        if primero is not None:
            primero.focus_set()

    def _guardar(self) -> None:
        self._mostrar_error("")
        valores = {k: v.get() for k, v in self._variables.items()}
        try:
            propuesta = self._preparar(valores)
        except ErrorTarifas as exc:
            self._mostrar_error(str(exc))
            return
        if not self._confirmar(propuesta):
            return
        try:
            mensaje = propuesta.aplicar()
        except ErrorTarifas as exc:
            self._mostrar_error(str(exc))
            return
        except Exception as exc:  # noqa: BLE001 - un fallo de la base no debe cerrar el programa
            self._mostrar_error(f"No se pudo guardar: {exc}")
            return
        self.destroy()
        self._al_guardar(mensaje)


class DialogoImportar(_DialogoBase):
    """Importar el tarifario de una especialidad desde su Excel, avisando de los códigos repetidos."""

    def __init__(
        self,
        padre,
        edicion: EdicionTarifas,
        especialidad: str,
        desde_defecto: str,
        al_guardar: Callable[[str], None],
    ) -> None:
        super().__init__(padre, "Importar tarifas desde Excel")
        self.edicion = edicion
        self.especialidad = especialidad
        self._al_guardar = al_guardar
        self.previa: ImportacionPrevia | None = None
        self._combos: list[tuple[object, tb.Combobox]] = []

        self.marco.columnconfigure(0, weight=1)
        tb.Label(self.marco, text=f"Importar tarifas · {especialidad}", style="Titulo.TLabel", font=("Segoe UI", 14, "bold")).grid(
            row=0, column=0, sticky="w"
        )
        tb.Label(
            self.marco,
            text=(
                "Elige el Excel de la especialidad con su tarifario. Primero se revisa y se muestra qué cambiaría; "
                "no se guarda nada hasta que lo confirmes. Los valores anteriores quedan en el historial."
            ),
            style="Suave.TLabel",
            wraplength=720,
            justify="left",
        ).grid(row=1, column=0, sticky="w", pady=(2, 10))

        fila_archivo = tb.Frame(self.marco)
        fila_archivo.grid(row=2, column=0, sticky="ew")
        fila_archivo.columnconfigure(0, weight=1)
        tb.Label(fila_archivo, text="Archivo Excel", style="Suave.TLabel").grid(row=0, column=0, sticky="w")
        tb.Label(fila_archivo, text="Vigente desde (DD/MM/AAAA)", style="Suave.TLabel").grid(row=0, column=2, sticky="w", padx=(12, 0))
        self.var_ruta = tb.StringVar()
        self.entry_ruta = tb.Entry(fila_archivo, textvariable=self.var_ruta, state="readonly")
        self.entry_ruta.grid(row=1, column=0, sticky="ew", pady=(2, 0))
        tb.Button(fila_archivo, text="Elegir…", style="Suave.TButton", command=self._elegir_archivo).grid(
            row=1, column=1, padx=(8, 0), pady=(2, 0)
        )
        self.var_desde = tb.StringVar(value=desde_defecto)
        self.entry_desde = tb.Entry(fila_archivo, textvariable=self.var_desde, width=14)
        self.entry_desde.grid(row=1, column=2, padx=(12, 0), pady=(2, 0))
        self.entry_desde.bind("<FocusOut>", lambda e: self._cambio_fecha())
        self.entry_desde.bind("<Return>", lambda e: self._cambio_fecha())

        self.lbl_error.config(wraplength=720)
        self.lbl_error.grid(row=3, column=0, sticky="ew", pady=(8, 0))
        self.lbl_error.grid_remove()

        # Resultado de la lectura (se muestra después de elegir el archivo)
        self.zona = tb.Frame(self.marco)
        self.zona.grid(row=4, column=0, sticky="nsew", pady=(10, 0))
        self.zona.columnconfigure(0, weight=1)
        self.lbl_resumen = tb.Label(self.zona, text="", style="Info.TLabel", justify="left", wraplength=720)
        self.lbl_resumen.grid(row=0, column=0, sticky="ew")

        self.zona_repetidos = tb.Frame(self.zona)
        self.zona_repetidos.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        self.zona_repetidos.columnconfigure(1, weight=1)

        self.tabla = tb.Treeview(
            self.zona, columns=("tipo", "codigo", "nombre", "actual", "nuevo"), show="headings", height=9
        )
        for clave, titulo, ancho, ancla, estirar in (
            ("tipo", "Qué pasa", 80, "w", False),
            ("codigo", "Código", 90, "w", False),
            ("nombre", "Procedimiento", 330, "w", True),
            ("actual", "Valor actual", 110, "e", False),
            ("nuevo", "Valor en el Excel", 120, "e", False),
        ):
            self.tabla.heading(clave, text=titulo, anchor=ancla)
            self.tabla.column(clave, width=ancho, minwidth=60, anchor=ancla, stretch=estirar)
        self.tabla.grid(row=2, column=0, sticky="nsew", pady=(8, 0))
        barra = tb.Scrollbar(self.zona, orient=VERTICAL, command=self.tabla.yview)
        barra.grid(row=2, column=1, sticky="ns", pady=(8, 0))
        self.tabla.configure(yscrollcommand=barra.set)
        self.zona.grid_remove()

        botones = tb.Frame(self.marco)
        botones.grid(row=5, column=0, sticky="e", pady=(12, 0))
        tb.Button(botones, text="Cancelar", style="Suave.TButton", command=self.destroy).pack(side=LEFT, padx=(0, 8))
        self.btn_guardar = tb.Button(
            botones, text="Revisar y guardar", style="Primario.TButton", command=self._guardar, state="disabled"
        )
        self.btn_guardar.pack(side=LEFT)
        self._listo()

    # --- lectura del archivo ---
    def _elegir_archivo(self) -> None:
        ruta = filedialog.askopenfilename(
            parent=self,
            title="Elegir el Excel con el tarifario",
            filetypes=[("Archivos de Excel", "*.xlsx *.xlsm *.xls"), ("Todos los archivos", "*.*")],
        )
        if not ruta:
            return
        self.entry_ruta.config(state="normal")
        self.var_ruta.set(ruta)
        self.entry_ruta.config(state="readonly")
        self._leer(ruta)

    def _leer(self, ruta: str) -> None:
        self._mostrar_error("")
        self.previa = None
        self.btn_guardar.config(state="disabled")
        self.zona.grid_remove()
        self.lbl_resumen.config(text="")
        self.config(cursor="watch")
        self.update_idletasks()
        try:
            self.previa = self.edicion.previsualizar_importacion(self.especialidad, ruta, self.var_desde.get())
        except ErrorTarifas as exc:
            self._mostrar_error(str(exc))
            return
        finally:
            self.config(cursor="")
        self._armar_repetidos()
        self.zona.grid()
        self._refrescar()
        _centrar(self, self.padre)

    def _cambio_fecha(self) -> None:
        if self.previa is None:
            return
        self._aplicar_fecha()
        self._refrescar()

    def _aplicar_fecha(self) -> bool:
        """Pasa la fecha escrita a la importación. Si es inválida, muestra el error y devuelve False."""
        from honorarios_app.core.edicion_tarifas import parsear_fecha

        try:
            self.previa.desde = parsear_fecha(self.var_desde.get())
        except ErrorTarifas as exc:
            self._mostrar_error(str(exc))
            self.btn_guardar.config(state="disabled")
            return False
        return True

    # --- códigos repetidos ---
    def _armar_repetidos(self) -> None:
        for hijo in self.zona_repetidos.winfo_children():
            hijo.destroy()
        self._combos = []
        repetidos = self.previa.repetidos if self.previa else []
        if not repetidos:
            return
        tb.Label(
            self.zona_repetidos,
            text=(
                f"Ojo: {len(repetidos)} código(s) están repetidos en el Excel con valores distintos. "
                "Elige cuál valor usar para cada uno (por defecto, la última fila, como siempre ha hecho el programa)."
            ),
            style="Aviso.TLabel",
            justify="left",
            wraplength=720,
        ).grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 6))
        for numero, r in enumerate(repetidos, start=1):
            tb.Label(self.zona_repetidos, text=f"Código {r.codigo}", style="Suave.TLabel").grid(
                row=numero, column=0, sticky="w", padx=(0, 10), pady=2
            )
            opciones = [r.texto_opcion(i) for i in range(len(r.opciones))]
            combo = tb.Combobox(self.zona_repetidos, state="readonly", values=opciones, width=70)
            combo.current(r.elegido)
            combo.grid(row=numero, column=1, sticky="ew", pady=2)
            combo.bind("<<ComboboxSelected>>", lambda e, rep=r, cb=combo: self._elegir(rep, cb))
            self._combos.append((r, combo))

    def _elegir(self, repetido, combo) -> None:
        self.previa.elegir(repetido.tarifario, repetido.codigo, combo.current())
        self._refrescar()

    # --- tabla y resumen ---
    def _refrescar(self) -> None:
        if self.previa is None:
            return
        self._mostrar_error("")
        if not self._aplicar_fecha():
            return
        c = self.previa.clasificar()
        self.tabla.delete(*self.tabla.get_children())
        for x in c.cambios:
            self.tabla.insert(
                "", END,
                values=(
                    "Cambia", x.codigo, x.nombre,
                    "Sin tarifa" if x.actual is None else formatear_valor(x.actual),
                    formatear_valor(x.nuevo),
                ),
            )
        for n in c.nuevos:
            self.tabla.insert(
                "", END,
                values=("Nuevo", n.codigo, n.nombre, "", "Sin valor" if n.valor <= 0 else formatear_valor(n.valor)),
            )
        self.lbl_resumen.config(
            text=(
                "  ·  ".join(self.previa.lineas_resumen())
                + f"\nVigente desde el {formatear_fecha(self.previa.desde)}. "
                + ("Solo se muestran los que cambian o son nuevos." if (c.cambios or c.nuevos) else "")
            )
        )
        if c.conflictos:
            primero = c.conflictos[0]
            self._mostrar_error(
                f"El código {primero.codigo} {primero.conflicto}. Cambia la fecha «vigente desde» "
                f"({len(c.conflictos)} códigos tienen este problema)."
            )
        elif not (c.cambios or c.nuevos):
            self._mostrar_error("El Excel no trae nada nuevo: todos los códigos ya están en la base con el mismo valor.")
        self.btn_guardar.config(state="normal" if self.previa.puede_aplicar() else "disabled")

    def _guardar(self) -> None:
        if self.previa is None:
            return
        if not self._aplicar_fecha():
            return
        try:
            propuesta = self.previa.propuesta()
        except ErrorTarifas as exc:
            self._mostrar_error(str(exc))
            return
        if not self._confirmar(propuesta):
            return
        try:
            mensaje = propuesta.aplicar()
        except ErrorTarifas as exc:
            self._mostrar_error(str(exc))
            return
        except Exception as exc:  # noqa: BLE001
            self._mostrar_error(f"No se pudo guardar: {exc}")
            return
        self.destroy()
        self._al_guardar(mensaje)
