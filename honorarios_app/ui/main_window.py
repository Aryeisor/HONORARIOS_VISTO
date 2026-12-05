from __future__ import annotations

from datetime import datetime
from pathlib import Path
from tkinter import Canvas, Label as TkLabel, Listbox, Text, Toplevel, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

import ttkbootstrap as tb
from ttkbootstrap.constants import *

from honorarios_app.core.consulta_tarifas import (
    NOMBRES_TARIFARIO,
    ConsultaTarifas,
    fecha_de_mes,
    meses_para_elegir,
    texto_mes,
)
from honorarios_app.core.edicion_tarifas import EdicionTarifas, formatear_fecha
from honorarios_app.core.liquidaciones import LARGO_MINIMO_CLAVE, fecha_para_mostrar, formatear_total
from honorarios_app.config.constants import APP_VERSION
from honorarios_app.core.pendientes import leer_pendientes
from honorarios_app.core.tarifas import TARIFARIO_FIJO, ErrorTarifas
from honorarios_app.config.preferencias import guardar_preferencias, cargar_preferencias
from honorarios_app.services.specialty_factory import get_all_specialties
from honorarios_app.specialties.registro import requiere_prevalidacion_formulario
from honorarios_app.ui.ayuda_texto import buscar as ayuda_buscar, temas as ayuda_temas
from honorarios_app.ui.controller import AppController
from honorarios_app.ui.dialogos_historial import DialogoAuditoria, DialogoPendientes
from honorarios_app.ui.dialogos_tarifas import DialogoFormulario, DialogoImportar
from honorarios_app.ui.paleta import MODO_CLARO, MODO_OSCURO, paleta, tema_de_modo

SECCIONES = (
    ("liquidar", "Liquidar"),
    ("tarifas", "Tarifas"),
    ("historial", "Historial"),
    ("ayuda", "Ayuda"),
)

TEXTO_REVISION_INICIAL = "Elige la especialidad y el archivo: el programa lo revisa solo."


class ToolTip:
    def __init__(self, widget, text: str, colores=None) -> None:
        self.widget = widget
        self.text = text
        self.colores = colores or (lambda: paleta(MODO_CLARO))
        self.tipwindow = None
        self.widget.bind("<Enter>", self.show_tip)
        self.widget.bind("<Leave>", self.hide_tip)

    def show_tip(self, _event=None) -> None:
        if self.tipwindow or not self.text:
            return

        colores = self.colores()
        x = self.widget.winfo_rootx() + 20
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 5

        self.tipwindow = tw = Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")

        label = tb.Label(
            tw,
            text=self.text,
            justify="left",
            padding=8,
            background=colores["tip_fondo"],
            foreground=colores["tip_texto"],
            relief="solid",
            borderwidth=1,
            font=("Segoe UI", 9),
            wraplength=320,
        )
        label.pack()

    def hide_tip(self, _event=None) -> None:
        if self.tipwindow:
            self.tipwindow.destroy()
            self.tipwindow = None


class PaginaScroll(tb.Frame):
    """Página que se estira para llenar la ventana y, si no cabe, muestra barra de desplazamiento.

    Es lo que permite usar el programa en un portátil o con escalado alto de Windows:
    cuando la ventana es pequeña el contenido se desplaza en lugar de quedar cortado.
    """

    def __init__(self, parent) -> None:
        super().__init__(parent)
        self.canvas = Canvas(self, highlightthickness=0, borderwidth=0, yscrollincrement=30)
        self.barra = tb.Scrollbar(self, orient=VERTICAL, command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.barra.set)
        self.canvas.pack(side=LEFT, fill=BOTH, expand=YES)
        self._barra_visible = False

        self.interior = tb.Frame(self.canvas, padding=(16, 8))
        self._ventana = self.canvas.create_window((0, 0), window=self.interior, anchor="nw")
        self.interior.bind("<Configure>", self._ajustar)
        self.canvas.bind("<Configure>", self._ajustar)

    def _ajustar(self, _event=None) -> None:
        ancho = self.canvas.winfo_width()
        alto_canvas = self.canvas.winfo_height()
        alto_contenido = self.interior.winfo_reqheight()
        alto = max(alto_contenido, alto_canvas)
        self.canvas.itemconfigure(self._ventana, width=ancho, height=alto)
        self.canvas.configure(scrollregion=(0, 0, ancho, alto))

        necesita_barra = alto_contenido > alto_canvas > 1
        if necesita_barra and not self._barra_visible:
            self.barra.pack(side=RIGHT, fill=Y)
            self._barra_visible = True
        elif not necesita_barra and self._barra_visible:
            self.barra.pack_forget()
            self._barra_visible = False

    def desplazar(self, delta: int) -> None:
        if not self._barra_visible:
            return
        pasos = -1 if delta > 0 else 1
        self.canvas.yview_scroll(pasos * 2, "units")

    def colorear(self, fondo: str) -> None:
        self.canvas.configure(background=fondo)


class MainWindow:
    def __init__(self, root: tb.Window, settings: dict | None = None) -> None:
        self.root = root
        self.settings = settings or {}
        self.controller = AppController(self)
        self.style = tb.Style()

        preferencias = cargar_preferencias()
        self.modo = preferencias.get("modo", MODO_CLARO)
        self.colores = paleta(self.modo)

        self.paginas: dict[str, tb.Frame] = {}
        self.botones_menu: dict[str, tb.Button] = {}
        self.seccion_actual = "liquidar"
        self._especialidad_resumen = "—"
        self._registros_resumen: int | str = 0
        self._no_fact_resumen: int | str = 0
        self._sin_tarifa_pendientes: dict[str, tuple[str, list[str]]] = {}

        self._configurar_ventana()
        self._aplicar_modo(guardar=False)
        self._crear_footer()
        self._crear_status_bar()
        self._crear_cuerpo()
        self._crear_menu()
        self._crear_paginas()
        self.mostrar_seccion("liquidar")
        self.root.bind_all("<MouseWheel>", self._on_rueda, add="+")
        self.log("Sistema iniciado correctamente.", "ok")

    # =============================
    # CONFIGURACIÓN GENERAL
    # =============================
    def _configurar_ventana(self) -> None:
        self.root.title("HONORARIOS APP - Módulo 2")

    # =============================
    # MODO CLARO / OSCURO
    # =============================
    def _tema_para(self, modo: str) -> str:
        return tema_de_modo(modo, self.settings.get("theme"))

    def _aplicar_modo(self, guardar: bool = True) -> None:
        """Cambia el tema de ttkbootstrap y vuelve a pintar los estilos propios con la paleta del modo."""
        self.colores = paleta(self.modo)
        try:
            self.style.theme_use(self._tema_para(self.modo))
        except Exception:  # noqa: BLE001 - si el tema no existe, se queda con el actual
            pass
        self._crear_estilos()
        self._pintar_widgets_sin_estilo()
        if guardar:
            guardar_preferencias({"modo": self.modo})

    def alternar_modo(self) -> None:
        """Cambia de modo tapando la ventana con una cortina del color nuevo.

        ttkbootstrap tarda en reconstruir los estilos; sin cortina se ve repintar por partes.
        """
        nuevo = MODO_OSCURO if self.modo == MODO_CLARO else MODO_CLARO
        colores_nuevos = paleta(nuevo)
        cortina = TkLabel(
            self.root,
            text="Cambiando a modo " + nuevo + "…",
            font=("Segoe UI", 14),
            background=colores_nuevos["fondo"],
            foreground=colores_nuevos["texto_suave"],
        )
        cortina.place(x=0, y=0, relwidth=1, relheight=1)
        cortina.lift()
        self.root.update()
        try:
            self.modo = nuevo
            self._aplicar_modo(guardar=True)
            self._actualizar_texto_boton_modo()
            self.root.update_idletasks()
        finally:
            cortina.destroy()
        self.log(f"Modo {self.modo} activado.", "info")

    def _actualizar_texto_boton_modo(self) -> None:
        if hasattr(self, "btn_modo"):
            self.btn_modo.config(text="Modo claro" if self.modo == MODO_OSCURO else "Modo oscuro")

    def _pintar_widgets_sin_estilo(self) -> None:
        """Los widgets clásicos de Tk (no ttk) no siguen el tema: se pintan a mano."""
        c = self.colores
        try:
            self.root.configure(background=c["fondo"])
        except Exception:  # noqa: BLE001
            pass
        for pagina in self.paginas.values():
            if isinstance(pagina, PaginaScroll):
                pagina.colorear(c["fondo"])
        if hasattr(self, "txt_log"):
            self.txt_log.config(
                background=c["bitacora_fondo"],
                foreground=c["bitacora_texto"],
                insertbackground=c["bitacora_texto"],
            )
            self.txt_log.tag_configure("ok", foreground=c["ok_texto"])
            self.txt_log.tag_configure("warn", foreground=c["aviso_texto"])
            self.txt_log.tag_configure("error", foreground=c["error_texto"])
        if hasattr(self, "txt_ayuda"):
            self.txt_ayuda.config(
                background=c["ayuda_fondo"],
                foreground=c["ayuda_texto"],
                insertbackground=c["ayuda_texto"],
            )
        if hasattr(self, "lst_ayuda"):
            self.lst_ayuda.config(
                background=c["ayuda_fondo"],
                foreground=c["ayuda_texto"],
                selectbackground=c["ayuda_texto"],
                selectforeground=c["ayuda_fondo"],
            )

    # =============================
    # ESTILOS VISUALES
    # =============================
    def _boton(self, nombre: str, fondo: str, hover: str, texto: str, negrita: bool, relleno) -> None:
        self.style.configure(
            nombre,
            font=("Segoe UI", 10, "bold" if negrita else "normal"),
            foreground=texto,
            background=fondo,
            bordercolor=fondo,
            lightcolor=fondo,
            darkcolor=fondo,
            focuscolor=fondo,
            borderwidth=1,
            focusthickness=0,
            padding=relleno,
        )
        self.style.map(
            nombre,
            background=[("active", hover), ("pressed", hover)],
            bordercolor=[("active", hover)],
            lightcolor=[("active", hover)],
            darkcolor=[("active", hover)],
            foreground=[("disabled", self.colores["texto_suave"])],
        )

    def _crear_estilos(self) -> None:
        c = self.colores
        s = self.style

        # Base: todo lo que no lleva estilo propio toma el fondo y el texto del modo.
        s.configure("TFrame", background=c["fondo"])
        s.configure("TLabel", background=c["fondo"], foreground=c["texto"])
        s.configure("TLabelframe", background=c["fondo"], bordercolor=c["borde"])
        s.configure("TLabelframe.Label", background=c["fondo"], foreground=c["texto_suave"], font=("Segoe UI", 10))
        s.configure("TSeparator", background=c["borde"])

        # Menú lateral
        s.configure("Menu.TFrame", background=c["menu_fondo"])
        s.configure("MenuTitulo.TLabel", background=c["menu_fondo"], foreground=c["texto"], font=("Segoe UI", 13, "bold"))
        s.configure("MenuSub.TLabel", background=c["menu_fondo"], foreground=c["texto_suave"], font=("Segoe UI", 9))
        self._boton("Menu.TButton", c["menu_fondo"], c["menu_activo"], c["texto"], False, (14, 10))
        self._boton("MenuActivo.TButton", c["menu_activo"], c["menu_activo"], c["texto"], True, (14, 10))
        s.configure("Menu.TButton", anchor="w")
        s.configure("MenuActivo.TButton", anchor="w")
        self._boton("MenuModo.TButton", c["modo_fondo"], c["modo_hover"], c["texto"], False, (10, 8))

        # Tarjetas de los tres pasos
        s.configure("Tarjeta.TFrame", background=c["tarjeta"], bordercolor=c["borde"], borderwidth=1, relief="solid")
        s.configure("TarjetaPlana.TFrame", background=c["tarjeta"])
        s.configure("Tarjeta.TLabel", background=c["tarjeta"], foreground=c["texto"], font=("Segoe UI", 10))
        s.configure("TarjetaTitulo.TLabel", background=c["tarjeta"], foreground=c["texto"], font=("Segoe UI", 11, "bold"))
        s.configure("TarjetaSuave.TLabel", background=c["tarjeta"], foreground=c["texto_suave"], font=("Segoe UI", 9))
        s.configure(
            "Paso.TLabel",
            background=c["primario"],
            foreground=c["primario_texto"],
            font=("Segoe UI", 11, "bold"),
            anchor="center",
            padding=(9, 3),
        )

        # Textos de página
        s.configure("Titulo.TLabel", background=c["fondo"], foreground=c["texto"], font=("Segoe UI", 18, "bold"))
        s.configure("Suave.TLabel", background=c["fondo"], foreground=c["texto_suave"], font=("Segoe UI", 9))
        s.configure("Estado.TLabel", background=c["fondo"], foreground=c["primario"], font=("Segoe UI", 10, "bold"))

        # Avisos de color (revisión del archivo, mensajes de página)
        for nombre, fondo, texto in (
            ("Ok.TLabel", "ok_fondo", "ok_texto"),
            ("Aviso.TLabel", "aviso_fondo", "aviso_texto"),
            ("Error.TLabel", "error_fondo", "error_texto"),
            ("Info.TLabel", "info_fondo", "info_texto"),
        ):
            s.configure(nombre, background=c[fondo], foreground=c[texto], font=("Segoe UI", 9), padding=(10, 7))

        # Botones
        self._boton("Primario.TButton", c["primario"], c["primario_hover"], c["primario_texto"], True, 10)
        self._boton("Suave.TButton", c["suave"], c["suave_hover"], c["suave_texto"], False, 10)
        self._boton("Pequeno.TButton", c["primario"], c["primario_hover"], c["primario_texto"], True, 7)

        # Pie y barra de estado
        s.configure("Pie.TLabel", font=("Segoe UI", 9), foreground=c["texto_suave"], background=c["fondo"])
        s.configure("Barra.TLabel", font=("Segoe UI", 9), foreground=c["texto"], background=c["menu_fondo"])

    # =============================
    # ESTRUCTURA: MENÚ + CONTENIDO
    # =============================
    def _crear_cuerpo(self) -> None:
        self.cuerpo = tb.Frame(self.root)
        self.cuerpo.pack(fill=BOTH, expand=YES)
        self.cuerpo.columnconfigure(1, weight=1)
        self.cuerpo.rowconfigure(0, weight=1)

    def _crear_menu(self) -> None:
        menu = tb.Frame(self.cuerpo, style="Menu.TFrame", padding=(10, 16))
        menu.grid(row=0, column=0, sticky="ns")

        tb.Label(menu, text="HONORARIOS", style="MenuTitulo.TLabel").pack(anchor="w", padx=6)
        tb.Label(menu, text="Por lo visto · Módulo 2", style="MenuSub.TLabel").pack(anchor="w", padx=6, pady=(0, 16))

        for clave, texto in SECCIONES:
            boton = tb.Button(
                menu,
                text=texto,
                style="Menu.TButton",
                command=lambda k=clave: self.mostrar_seccion(k),
            )
            boton.pack(fill=X, pady=2)
            self.botones_menu[clave] = boton

        tb.Separator(menu).pack(fill=X, pady=(18, 12))
        self.btn_modo = tb.Button(
            menu,
            text="Modo claro" if self.modo == MODO_OSCURO else "Modo oscuro",
            style="MenuModo.TButton",
            command=self.alternar_modo,
        )
        self.btn_modo.pack(fill=X)
        ToolTip(
            self.btn_modo,
            "Cambia entre colores claros y oscuros. El programa recuerda tu elección.",
            lambda: self.colores,
        )

    def _crear_paginas(self) -> None:
        self.zona = tb.Frame(self.cuerpo)
        self.zona.grid(row=0, column=1, sticky="nsew")
        self.zona.columnconfigure(0, weight=1)
        self.zona.rowconfigure(0, weight=1)

        self.paginas["liquidar"] = self._crear_pagina_liquidar()
        self.paginas["tarifas"] = self._crear_pagina_tarifas()
        self.paginas["historial"] = self._crear_pagina_historial()
        self.paginas["ayuda"] = self._crear_pagina_ayuda()
        for pagina in self.paginas.values():
            pagina.grid(row=0, column=0, sticky="nsew")

        self._pintar_widgets_sin_estilo()

    def mostrar_seccion(self, clave: str) -> None:
        if clave not in self.paginas:
            return
        self.seccion_actual = clave
        self.paginas[clave].tkraise()
        for nombre, boton in self.botones_menu.items():
            boton.config(style="MenuActivo.TButton" if nombre == clave else "Menu.TButton")
        if clave == "historial":
            self.refrescar_historial()
        elif clave == "tarifas":
            self.abrir_tarifas()

    def _on_rueda(self, event) -> None:
        """La rueda del ratón desplaza la página, salvo sobre listas y cuadros de texto que ya la usan."""
        if isinstance(event.widget, (Text, ttk.Treeview, ttk.Combobox)):
            return
        pagina = self.paginas.get(self.seccion_actual)
        if isinstance(pagina, PaginaScroll):
            pagina.desplazar(event.delta)

    def _ajustar_texto(self, etiqueta, contenedor, margen: int = 70) -> None:
        """Hace que un texto largo se parta en líneas según el ancho disponible."""
        contenedor.bind(
            "<Configure>",
            lambda e: etiqueta.config(wraplength=max(220, e.width - margen)),
            add="+",
        )

    # =============================
    # PÁGINA: LIQUIDAR
    # =============================
    def _tarjeta_paso(self, padre, numero: int, titulo: str):
        tarjeta = tb.Frame(padre, style="Tarjeta.TFrame", padding=10)
        tarjeta.columnconfigure(1, weight=1)
        tb.Label(tarjeta, text=str(numero), style="Paso.TLabel").grid(row=0, column=0, sticky="n", padx=(0, 12))
        contenido = tb.Frame(tarjeta, style="TarjetaPlana.TFrame")
        contenido.grid(row=0, column=1, sticky="ew")
        contenido.columnconfigure(0, weight=1)
        tb.Label(contenido, text=titulo, style="TarjetaTitulo.TLabel").grid(row=0, column=0, columnspan=2, sticky="w")
        return tarjeta, contenido

    def _crear_pagina_liquidar(self) -> PaginaScroll:
        pagina = PaginaScroll(self.zona)
        marco = pagina.interior
        marco.columnconfigure(0, weight=1)

        encabezado = tb.Frame(marco)
        encabezado.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        encabezado.columnconfigure(0, weight=1)
        tb.Label(encabezado, text="Liquidar", style="Titulo.TLabel").grid(row=0, column=0, sticky="w")
        self.lbl_estado = tb.Label(encabezado, text="Estado: En espera", style="Estado.TLabel")
        self.lbl_estado.grid(row=0, column=1, sticky="e")

        # Paso 1 · Especialidad
        t1, c1 = self._tarjeta_paso(marco, 1, "Especialidad")
        t1.grid(row=1, column=0, sticky="ew", pady=3)
        self.combo_especialidad = tb.Combobox(c1, values=get_all_specialties(), state="readonly")
        self.combo_especialidad.grid(row=1, column=0, sticky="ew", pady=(6, 0))
        self.combo_especialidad.bind(
            "<<ComboboxSelected>>",
            lambda event: self.controller.on_specialty_changed(),
        )
        ToolTip(
            self.combo_especialidad,
            "Selecciona la especialidad médica que deseas liquidar. "
            "Esto define las hojas obligatorias y las reglas de pago.",
            lambda: self.colores,
        )
        btn_requisitos = tb.Button(
            c1,
            text="Ver requisitos",
            style="Suave.TButton",
            command=self.controller.validar_especialidad,
        )
        btn_requisitos.grid(row=1, column=1, padx=(8, 0), pady=(6, 0))
        ToolTip(btn_requisitos, "Muestra las hojas que debe traer el Excel de esta especialidad.", lambda: self.colores)

        # Paso 2 · Archivo de Hosvital
        t2, c2 = self._tarjeta_paso(marco, 2, "Archivo de Hosvital")
        t2.grid(row=2, column=0, sticky="ew", pady=3)
        self.entry_archivo = tb.Entry(c2)
        self.entry_archivo.grid(row=1, column=0, sticky="ew", pady=(6, 0))
        self.btn_archivo = tb.Button(
            c2,
            text="Elegir…",
            style="Pequeno.TButton",
            command=self.controller.seleccionar_archivo,
        )
        self.btn_archivo.grid(row=1, column=1, padx=(8, 0), pady=(6, 0))
        ToolTip(
            self.btn_archivo,
            "Carga el archivo Excel exportado de Hosvital. Se revisa automáticamente al elegirlo.",
            lambda: self.colores,
        )
        self.lbl_revision = tb.Label(c2, text=TEXTO_REVISION_INICIAL, style="Info.TLabel", justify="left")
        self.lbl_revision.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        self._ajustar_texto(self.lbl_revision, c2, margen=30)

        # Paso 3 · Dónde guardar
        t3, c3 = self._tarjeta_paso(marco, 3, "Dónde guardar")
        t3.grid(row=3, column=0, sticky="ew", pady=3)
        self.entry_salida = tb.Entry(c3)
        self.entry_salida.grid(row=1, column=0, sticky="ew", pady=(6, 0))
        self.btn_salida = tb.Button(
            c3,
            text="Elegir…",
            style="Pequeno.TButton",
            command=self.controller.seleccionar_carpeta_salida,
        )
        self.btn_salida.grid(row=1, column=1, padx=(8, 0), pady=(6, 0))
        ToolTip(self.btn_salida, "Carpeta donde se guardará el archivo generado.", lambda: self.colores)

        tb.Label(c3, text="Nombre del archivo", style="Tarjeta.TLabel").grid(
            row=2, column=0, columnspan=2, sticky="w", pady=(10, 0)
        )
        self.entry_output_name = tb.Entry(c3)
        self.entry_output_name.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(4, 0))
        ToolTip(
            self.entry_output_name,
            "El sistema propone un nombre según la especialidad y el archivo cargado. "
            "Puedes cambiarlo antes de liquidar.",
            lambda: self.colores,
        )

        # Acciones
        acciones = tb.Frame(marco)
        acciones.grid(row=4, column=0, sticky="ew", pady=(8, 2))
        acciones.columnconfigure((0, 1, 2, 3, 4), weight=1, uniform="acciones")

        self.btn_procesar = tb.Button(acciones, text="Liquidar", style="Primario.TButton", command=self._procesar)
        self.btn_procesar.grid(row=0, column=0, sticky="ew", padx=(0, 6))
        ToolTip(
            self.btn_procesar,
            "Ejecuta la liquidación completa y genera el Excel con las hojas de salida.",
            lambda: self.colores,
        )

        self.btn_limpiar = tb.Button(acciones, text="Limpiar", style="Suave.TButton", command=self.controller.limpiar)
        self.btn_limpiar.grid(row=0, column=1, sticky="ew", padx=6)
        ToolTip(
            self.btn_limpiar,
            "Limpia el formulario, el resumen y la bitácora para empezar de nuevo.",
            lambda: self.colores,
        )

        self.btn_abrir_resultado = tb.Button(
            acciones,
            text="Abrir último archivo",
            style="Suave.TButton",
            command=self.controller.abrir_ultimo_archivo,
        )
        self.btn_abrir_resultado.grid(row=0, column=2, sticky="ew", padx=6)

        self.btn_abrir_carpeta = tb.Button(
            acciones,
            text="Abrir carpeta",
            style="Suave.TButton",
            command=self.controller.abrir_carpeta_salida,
        )
        self.btn_abrir_carpeta.grid(row=0, column=3, sticky="ew", padx=6)

        btn_copiar = tb.Button(acciones, text="Copiar bitácora", style="Suave.TButton", command=self.copiar_bitacora)
        btn_copiar.grid(row=0, column=4, sticky="ew", padx=(6, 0))
        ToolTip(btn_copiar, "Copia toda la bitácora al portapapeles.", lambda: self.colores)

        # Progreso y resumen
        progreso = tb.Frame(marco)
        progreso.grid(row=5, column=0, sticky="ew", pady=(6, 0))
        progreso.columnconfigure(0, weight=1)
        self.progress = tb.Progressbar(
            progreso,
            orient=HORIZONTAL,
            mode="determinate",
            maximum=100,
            bootstyle="info-striped",
        )
        self.progress.grid(row=0, column=0, sticky="ew")
        self.lbl_progress_text = tb.Label(progreso, text="0% - En espera", style="Suave.TLabel")
        self.lbl_progress_text.grid(row=1, column=0, sticky="w", pady=(4, 0))
        self.lbl_resumen = tb.Label(progreso, text="", style="Suave.TLabel")
        self.lbl_resumen.grid(row=1, column=1, sticky="e", pady=(4, 0))
        self._actualizar_resumen()

        # Panel de resultado (aparece al terminar una liquidación)
        self._panel_actual = None
        self.panel_resultado = tb.Frame(marco, style="Tarjeta.TFrame", padding=10)
        self.panel_resultado.grid(row=6, column=0, sticky="ew", pady=(8, 0))
        self.panel_resultado.columnconfigure(0, weight=1)
        self.lbl_panel_titulo = tb.Label(self.panel_resultado, text="", style="Ok.TLabel")
        self.lbl_panel_titulo.grid(row=0, column=0, sticky="ew")
        self.lbl_panel_detalle = tb.Label(self.panel_resultado, text="", style="Tarjeta.TLabel", justify="left")
        self.lbl_panel_detalle.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        self._ajustar_texto(self.lbl_panel_detalle, self.panel_resultado, margen=40)
        self.btn_panel_tarifas = tb.Button(
            self.panel_resultado, text="Ver tarifas", style="Suave.TButton", command=self._panel_ir_a_tarifas
        )
        self.btn_panel_tarifas.grid(row=2, column=0, sticky="w", pady=(8, 0))
        self.panel_resultado.grid_remove()

        # Bitácora (siempre visible, ocupa el espacio que sobra)
        marco.rowconfigure(7, weight=1)
        bitacora = tb.Labelframe(marco, text="Bitácora del sistema", padding=6)
        bitacora.grid(row=7, column=0, sticky="nsew", pady=(8, 0))
        bitacora.columnconfigure(0, weight=1)
        bitacora.rowconfigure(0, weight=1)
        self.txt_log = ScrolledText(
            bitacora,
            height=4,
            wrap="word",
            font=("Consolas", 10),
            relief="solid",
            borderwidth=1,
        )
        self.txt_log.grid(row=0, column=0, sticky="nsew")
        self.txt_log.config(state="disabled")
        return pagina

    # =============================
    # PÁGINA: TARIFAS
    # =============================
    def _crear_pagina_tarifas(self) -> tb.Frame:
        self.consulta_tarifas: ConsultaTarifas | None = None
        self.edicion_tarifas: EdicionTarifas | None = None
        self._filas_tarifas: dict[str, object] = {}

        pagina = tb.Frame(self.zona, padding=(16, 8))
        pagina.columnconfigure(0, weight=1)
        pagina.rowconfigure(3, weight=1)

        encabezado = tb.Frame(pagina)
        encabezado.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        encabezado.columnconfigure(0, weight=1)
        tb.Label(encabezado, text="Tarifas", style="Titulo.TLabel").grid(row=0, column=0, sticky="w")
        acciones = tb.Frame(encabezado)
        acciones.grid(row=0, column=1, sticky="e")
        self.btn_tar_cambiar = tb.Button(
            acciones, text="Cambiar valor", style="Suave.TButton", command=self._tar_cambiar_valor, state="disabled"
        )
        self.btn_tar_agregar = tb.Button(acciones, text="Agregar código", style="Suave.TButton", command=self._tar_agregar)
        self.btn_tar_desactivar = tb.Button(
            acciones, text="Desactivar código", style="Suave.TButton", command=self._tar_desactivar, state="disabled"
        )
        self.btn_tar_importar = tb.Button(
            acciones, text="Importar desde Excel", style="Primario.TButton", command=self._tar_importar
        )
        for boton in (self.btn_tar_cambiar, self.btn_tar_agregar, self.btn_tar_desactivar, self.btn_tar_importar):
            boton.pack(side=LEFT, padx=(8, 0))
        ToolTip(self.btn_tar_cambiar, "Elige un código de la tabla y cámbiale el valor desde una fecha.", lambda: self.colores)
        ToolTip(self.btn_tar_agregar, "Agrega un código que todavía no está en este tarifario.", lambda: self.colores)
        ToolTip(
            self.btn_tar_desactivar,
            "Elige un código de la tabla y déjalo sin tarifa desde una fecha. El historial no se borra.",
            lambda: self.colores,
        )
        ToolTip(
            self.btn_tar_importar,
            "Carga el tarifario de la especialidad desde su Excel, avisando de los códigos repetidos.",
            lambda: self.colores,
        )

        filtros = tb.Frame(pagina)
        filtros.grid(row=1, column=0, sticky="ew", pady=(0, 6))
        filtros.columnconfigure(3, weight=1)

        def campo(columna: int, titulo: str, widget) -> None:
            tb.Label(filtros, text=titulo, style="Suave.TLabel").grid(row=0, column=columna, sticky="w", padx=(0, 8))
            widget.grid(row=1, column=columna, sticky="ew", padx=(0, 8))

        self.combo_tar_especialidad = tb.Combobox(filtros, state="readonly", width=16)
        self.combo_tar_tarifario = tb.Combobox(filtros, state="readonly", width=14)
        self.combo_tar_mes = tb.Combobox(filtros, state="readonly", width=10)
        self.var_tar_buscar = tb.StringVar()
        self.entry_tar_buscar = tb.Entry(filtros, textvariable=self.var_tar_buscar)
        campo(0, "Especialidad", self.combo_tar_especialidad)
        campo(1, "Tarifario", self.combo_tar_tarifario)
        campo(2, "Vigentes en", self.combo_tar_mes)
        campo(3, "Buscar por código o nombre", self.entry_tar_buscar)

        self.combo_tar_especialidad.bind("<<ComboboxSelected>>", lambda e: self._tarifas_cambio_especialidad())
        self.combo_tar_tarifario.bind("<<ComboboxSelected>>", lambda e: self.refrescar_tarifas())
        self.combo_tar_mes.bind("<<ComboboxSelected>>", lambda e: self.refrescar_tarifas())
        self.var_tar_buscar.trace_add("write", lambda *a: self.refrescar_tarifas())

        self.lbl_tar_aviso = tb.Label(pagina, text="", style="Aviso.TLabel", justify="left")
        self.lbl_tar_aviso.grid(row=2, column=0, sticky="ew", pady=(0, 6))
        self.lbl_tar_aviso.grid_remove()
        self._ajustar_texto(self.lbl_tar_aviso, pagina, margen=40)

        cuerpo = tb.Frame(pagina)
        cuerpo.grid(row=3, column=0, sticky="nsew")
        cuerpo.columnconfigure(0, weight=1)
        cuerpo.rowconfigure(0, weight=1)

        self.tabla_tarifas = tb.Treeview(cuerpo, columns=("codigo", "nombre", "valor", "desde"), show="headings", height=8)
        for clave, titulo, ancho, ancla, estirar in (
            ("codigo", "Código", 90, "w", False),
            ("nombre", "Procedimiento", 260, "w", True),
            ("valor", "Valor", 110, "e", False),
            ("desde", "Vigente desde", 110, "center", False),
        ):
            self.tabla_tarifas.heading(clave, text=titulo, anchor=ancla)
            self.tabla_tarifas.column(clave, width=ancho, minwidth=70, anchor=ancla, stretch=estirar)
        self.tabla_tarifas.grid(row=0, column=0, sticky="nsew")
        barra = tb.Scrollbar(cuerpo, orient=VERTICAL, command=self.tabla_tarifas.yview)
        barra.grid(row=0, column=1, sticky="ns")
        self.tabla_tarifas.configure(yscrollcommand=barra.set)
        self.tabla_tarifas.bind("<<TreeviewSelect>>", lambda e: self._seleccion_tarifa())

        lateral = tb.Frame(cuerpo, style="Tarjeta.TFrame", padding=10)
        lateral.grid(row=0, column=2, sticky="ns", padx=(10, 0))
        lateral.columnconfigure(0, weight=1)
        lateral.rowconfigure(1, weight=1)
        self.lbl_tar_historial = tb.Label(
            lateral, text="Historial del código", style="TarjetaTitulo.TLabel", wraplength=250, justify="left"
        )
        self.lbl_tar_historial.grid(row=0, column=0, sticky="w")
        self.tabla_tar_historial = tb.Treeview(
            lateral, columns=("desde", "hasta", "valor"), show="headings", height=6
        )
        for clave, titulo, ancho, ancla in (
            ("desde", "Desde", 82, "center"),
            ("hasta", "Hasta", 82, "center"),
            ("valor", "Valor", 90, "e"),
        ):
            self.tabla_tar_historial.heading(clave, text=titulo, anchor=ancla)
            self.tabla_tar_historial.column(clave, width=ancho, minwidth=60, anchor=ancla, stretch=False)
        self.tabla_tar_historial.grid(row=1, column=0, sticky="nsew", pady=(8, 0))
        tb.Label(
            lateral,
            text="Elige un código de la tabla para ver cómo cambió su valor. Los valores anteriores nunca se borran.",
            style="TarjetaSuave.TLabel",
            wraplength=250,
            justify="left",
        ).grid(row=2, column=0, sticky="w", pady=(8, 0))

        self.lbl_tar_resumen = tb.Label(pagina, text="", style="Suave.TLabel")
        self.lbl_tar_resumen.grid(row=4, column=0, sticky="w", pady=(6, 0))
        return pagina

    def abrir_tarifas(self) -> None:
        """Abre la base de tarifas la primera vez y deja los filtros listos."""
        if self.consulta_tarifas is None:
            try:
                self.consulta_tarifas = ConsultaTarifas()
                self.edicion_tarifas = EdicionTarifas(self.consulta_tarifas.almacen)
            except Exception as exc:  # noqa: BLE001 - un problema con la base no debe cerrar la ventana
                self._aviso_tarifas(f"No se pudo abrir la base de tarifas: {exc}")
                self.log(f"No se pudo abrir la base de tarifas: {exc}", "error")
                return
            self.combo_tar_especialidad.config(values=self.consulta_tarifas.especialidades())
            meses = meses_para_elegir()
            self.combo_tar_mes.config(values=meses)
            self.combo_tar_mes.set(texto_mes(datetime.now().year, datetime.now().month))
            actual = self.get_especialidad()
            self.combo_tar_especialidad.set(
                actual if actual in self.consulta_tarifas.especialidades() else self.consulta_tarifas.especialidades()[0]
            )
            self._tarifas_cambio_especialidad()
            return
        self.refrescar_tarifas()

    def _aviso_tarifas(self, texto: str) -> None:
        if texto:
            self.lbl_tar_aviso.config(text=texto)
            self.lbl_tar_aviso.grid()
        else:
            self.lbl_tar_aviso.grid_remove()

    def _tarifas_cambio_especialidad(self) -> None:
        if self.consulta_tarifas is None:
            return
        tarifarios = self.consulta_tarifas.tarifarios(self.combo_tar_especialidad.get())
        self._tarifarios_por_nombre = {NOMBRES_TARIFARIO.get(t, t.title()): t for t in tarifarios}
        self.combo_tar_tarifario.config(values=list(self._tarifarios_por_nombre))
        self.combo_tar_tarifario.set(next(iter(self._tarifarios_por_nombre)))
        self.refrescar_tarifas()

    def refrescar_tarifas(self) -> None:
        if self.consulta_tarifas is None:
            return
        especialidad = self.combo_tar_especialidad.get()
        tarifario = getattr(self, "_tarifarios_por_nombre", {}).get(self.combo_tar_tarifario.get(), "NORMAL")
        mes = self.combo_tar_mes.get()
        texto = self.var_tar_buscar.get()
        try:
            fecha = fecha_de_mes(mes)
            todas = self.consulta_tarifas.filas(especialidad, tarifario, fecha)
            filas = self.consulta_tarifas.filas(especialidad, tarifario, fecha, texto) if texto.strip() else todas
        except Exception as exc:  # noqa: BLE001
            self._aviso_tarifas(f"No se pudieron leer las tarifas: {exc}")
            return

        self.tabla_tarifas.delete(*self.tabla_tarifas.get_children())
        self.tabla_tar_historial.delete(*self.tabla_tar_historial.get_children())
        self.lbl_tar_historial.config(text="Historial del código")
        self._filas_tarifas = {}
        for fila in filas:
            self._filas_tarifas[fila.codigo] = fila
            self.tabla_tarifas.insert(
                "", END, iid=fila.codigo, values=(fila.codigo, fila.nombre, fila.valor_texto, fila.desde)
            )

        if not todas:
            self._aviso_tarifas(
                "Esta especialidad no tiene tarifas guardadas para este tarifario y mes. "
                "Puedes cargarlas con «Importar desde Excel», o se cargan solas al liquidar con la hoja de tarifas del Excel."
            )
        elif not filas:
            self._aviso_tarifas("Ningún código coincide con la búsqueda.")
        elif especialidad in self._sin_tarifa_pendientes:
            mes_liq, codigos = self._sin_tarifa_pendientes[especialidad]
            self._aviso_tarifas(
                f"En la última liquidación de {especialidad}" + (f" ({mes_liq})" if mes_liq else "")
                + f" quedaron sin tarifa: {', '.join(codigos[:8])}" + (f" y {len(codigos) - 8} más" if len(codigos) > 8 else "")
                + ". Usa «Agregar código» o «Importar desde Excel» y vuelve a liquidar."
            )
        else:
            self._aviso_tarifas("")
        self.lbl_tar_resumen.config(
            text=self.consulta_tarifas.resumen(len(filas), len(todas), tarifario, mes, texto)
        )
        self._actualizar_botones_tarifas()

    def _tarifario_actual(self) -> str:
        return getattr(self, "_tarifarios_por_nombre", {}).get(self.combo_tar_tarifario.get(), "NORMAL")

    def _seleccion_tarifa(self) -> None:
        self._mostrar_historial_codigo()
        self._actualizar_botones_tarifas()

    def _actualizar_botones_tarifas(self) -> None:
        """Cambiar y desactivar piden un código elegido; agregar y desactivar no aplican a los valores fijos."""
        if self.edicion_tarifas is None:
            return
        fijo = self._tarifario_actual() == TARIFARIO_FIJO
        hay_codigo = bool(self.tabla_tarifas.selection())
        self.btn_tar_cambiar.config(state="normal" if hay_codigo else "disabled")
        self.btn_tar_desactivar.config(state="normal" if hay_codigo and not fijo else "disabled")
        self.btn_tar_agregar.config(state="disabled" if fijo else "normal")
        importa = (not fijo) and self.edicion_tarifas.importa_desde_excel(self.combo_tar_especialidad.get())
        self.btn_tar_importar.config(state="normal" if importa else "disabled")

    # --- edición de tarifas (Fase 5C) ---
    def _tar_fecha_defecto(self) -> str:
        """Día 1 del mes que se está viendo: es el día que mira la liquidación."""
        try:
            return formatear_fecha(fecha_de_mes(self.combo_tar_mes.get()))
        except ValueError:
            return formatear_fecha(datetime.now().date().replace(day=1))

    def _tar_codigo_elegido(self):
        seleccion = self.tabla_tarifas.selection()
        return self._filas_tarifas.get(seleccion[0]) if seleccion else None

    def _tar_cambiar_valor(self) -> None:
        fila = self._tar_codigo_elegido()
        if fila is None or self.edicion_tarifas is None:
            return
        esp, tar = self.combo_tar_especialidad.get(), self._tarifario_actual()
        DialogoFormulario(
            self.root,
            "Cambiar valor",
            f"Código {fila.codigo}" + (f" · {fila.nombre}" if fila.nombre else "") + f"\nValor actual: {fila.valor_texto}",
            [("valor", "Valor nuevo (pesos)", ""), ("desde", "Vigente desde (DD/MM/AAAA)", self._tar_fecha_defecto())],
            lambda v: self.edicion_tarifas.preparar_cambio(esp, tar, fila.codigo, v["valor"], v["desde"]),
            lambda mensaje: self._tras_guardar_tarifas(mensaje, fila.codigo),
        )

    def _tar_agregar(self) -> None:
        if self.edicion_tarifas is None:
            return
        esp, tar = self.combo_tar_especialidad.get(), self._tarifario_actual()
        DialogoFormulario(
            self.root,
            "Agregar código",
            f"Se agrega al tarifario {self.combo_tar_tarifario.get()} de {esp}.",
            [
                ("codigo", "Código", ""),
                ("nombre", "Nombre del procedimiento", ""),
                ("valor", "Valor (pesos)", ""),
                ("desde", "Vigente desde (DD/MM/AAAA)", self._tar_fecha_defecto()),
            ],
            lambda v: self.edicion_tarifas.preparar_alta(esp, tar, v["codigo"], v["nombre"], v["valor"], v["desde"]),
            lambda mensaje: self._tras_guardar_tarifas(mensaje),
            ancho_campo=44,
        )

    def _tar_desactivar(self) -> None:
        fila = self._tar_codigo_elegido()
        if fila is None or self.edicion_tarifas is None:
            return
        esp, tar = self.combo_tar_especialidad.get(), self._tarifario_actual()
        DialogoFormulario(
            self.root,
            "Desactivar código",
            f"Código {fila.codigo}" + (f" · {fila.nombre}" if fila.nombre else "")
            + "\nDesde la fecha que elijas el código queda sin tarifa. Los valores anteriores se conservan.",
            [("desde", "Sin tarifa desde (DD/MM/AAAA)", self._tar_fecha_defecto())],
            lambda v: self.edicion_tarifas.preparar_baja(esp, tar, fila.codigo, v["desde"]),
            lambda mensaje: self._tras_guardar_tarifas(mensaje),
            texto_boton="Revisar y desactivar",
        )

    def _tar_importar(self) -> None:
        if self.edicion_tarifas is None:
            return
        DialogoImportar(
            self.root,
            self.edicion_tarifas,
            self.combo_tar_especialidad.get(),
            self._tar_fecha_defecto(),
            lambda mensaje: self._tras_guardar_tarifas(mensaje),
        )

    def _tras_guardar_tarifas(self, mensaje: str, codigo: str | None = None) -> None:
        """Vuelve a pintar la tabla con lo guardado y avisa que quedó listo."""
        self.log(mensaje, "info")
        self._sin_tarifa_pendientes.pop(self.combo_tar_especialidad.get(), None)
        self._tarifas_cambio_especialidad_sin_perder_filtros()
        if codigo and self.tabla_tarifas.exists(codigo):
            self.tabla_tarifas.selection_set(codigo)
            self.tabla_tarifas.see(codigo)
        self.mostrar_info("Tarifas", mensaje)

    def _tarifas_cambio_especialidad_sin_perder_filtros(self) -> None:
        """Después de guardar puede aparecer un tarifario nuevo: se actualiza la lista sin cambiar el elegido."""
        elegido = self.combo_tar_tarifario.get()
        tarifarios = self.consulta_tarifas.tarifarios(self.combo_tar_especialidad.get())
        self._tarifarios_por_nombre = {NOMBRES_TARIFARIO.get(t, t.title()): t for t in tarifarios}
        self.combo_tar_tarifario.config(values=list(self._tarifarios_por_nombre))
        if elegido not in self._tarifarios_por_nombre:
            self.combo_tar_tarifario.set(next(iter(self._tarifarios_por_nombre)))
        self.refrescar_tarifas()

    def _mostrar_historial_codigo(self) -> None:
        seleccion = self.tabla_tarifas.selection()
        if not seleccion or self.consulta_tarifas is None:
            return
        codigo = seleccion[0]
        tarifario = getattr(self, "_tarifarios_por_nombre", {}).get(self.combo_tar_tarifario.get(), "NORMAL")
        try:
            vigencias = self.consulta_tarifas.historial(self.combo_tar_especialidad.get(), tarifario, codigo)
        except Exception as exc:  # noqa: BLE001
            self._aviso_tarifas(f"No se pudo leer el historial: {exc}")
            return
        self.lbl_tar_historial.config(text=f"Historial del código {codigo}")
        self.tabla_tar_historial.delete(*self.tabla_tar_historial.get_children())
        for vigencia in vigencias:
            self.tabla_tar_historial.insert(
                "", END, values=(vigencia.desde, vigencia.hasta_texto, vigencia.valor_texto)
            )

    # =============================
    # PÁGINA: HISTORIAL
    # =============================
    def _crear_pagina_historial(self) -> tb.Frame:
        self._filas_historial: dict[str, object] = {}
        pagina = tb.Frame(self.zona, padding=(16, 8))
        pagina.columnconfigure(0, weight=1)
        pagina.rowconfigure(3, weight=1)
        tb.Label(pagina, text="Historial", style="Titulo.TLabel").grid(row=0, column=0, sticky="w")
        tb.Label(
            pagina,
            text=(
                "Cada liquidación queda guardada. Cuando termines de pagar, escribe el Total pagado con «Editar total» "
                "y márcala «Terminado» para dejarlo quieto. El Excel se puede abrir y modificar siempre."
            ),
            style="Suave.TLabel",
            wraplength=900,
            justify="left",
        ).grid(row=1, column=0, sticky="w", pady=(2, 8))

        filtros = tb.Frame(pagina)
        filtros.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(0, 6))
        self.combo_hist_especialidad = tb.Combobox(filtros, state="readonly", width=16, values=["Todas"])
        self.combo_hist_mes = tb.Combobox(filtros, state="readonly", width=12, values=["Todos"])
        self.combo_hist_mes_hecha = tb.Combobox(filtros, state="readonly", width=12, values=["Todos"])
        self.combo_hist_estado = tb.Combobox(filtros, state="readonly", width=12, values=["Todos", "En edición", "Terminado"])
        for columna, (titulo, combo) in enumerate(
            (
                ("Especialidad", self.combo_hist_especialidad),
                ("Mes liquidado", self.combo_hist_mes),
                ("Mes en que se hizo", self.combo_hist_mes_hecha),
                ("Estado", self.combo_hist_estado),
            )
        ):
            tb.Label(filtros, text=titulo, style="Suave.TLabel").grid(row=0, column=columna, sticky="w", padx=(0, 8))
            combo.grid(row=1, column=columna, sticky="w", padx=(0, 8))
            combo.set("Todas" if columna == 0 else "Todos")
            combo.bind("<<ComboboxSelected>>", lambda e: self.refrescar_historial())

        columnas = ("fecha", "especialidad", "mes", "registros", "pendientes", "total_app", "total_pagado", "estado")
        self.tabla_historial = tb.Treeview(pagina, columns=columnas, show="headings", height=10)
        for clave, titulo, ancho, ancla, estirar in (
            ("fecha", "Hecha el", 130, "w", False),
            ("especialidad", "Especialidad", 140, "w", True),
            ("mes", "Mes liquidado", 100, "center", False),
            ("registros", "Registros", 80, "center", False),
            ("pendientes", "Pendientes x fact", 120, "center", False),
            ("total_app", "Total de la app", 120, "e", False),
            ("total_pagado", "Total pagado", 120, "e", False),
            ("estado", "Estado", 90, "center", False),
        ):
            self.tabla_historial.heading(clave, text=titulo, anchor=ancla)
            self.tabla_historial.column(clave, width=ancho, minwidth=60, anchor=ancla, stretch=estirar)
        self.tabla_historial.grid(row=3, column=0, sticky="nsew")
        barra = tb.Scrollbar(pagina, orient=VERTICAL, command=self.tabla_historial.yview)
        barra.grid(row=3, column=1, sticky="ns")
        self.tabla_historial.configure(yscrollcommand=barra.set)
        self.tabla_historial.bind("<<TreeviewSelect>>", lambda e: self._actualizar_botones_historial())

        self.lbl_hist_totales = tb.Label(pagina, text="", style="Estado.TLabel")
        self.lbl_hist_totales.grid(row=4, column=0, columnspan=2, sticky="w", pady=(6, 0))

        pie = tb.Frame(pagina)
        pie.grid(row=5, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        self.btn_hist_editar = tb.Button(pie, text="Editar total", style="Primario.TButton", command=self._hist_editar_total)
        self.btn_hist_terminar = tb.Button(pie, text="Terminado", style="Suave.TButton", command=self._hist_terminar_o_reabrir)
        self.btn_hist_abrir = tb.Button(pie, text="Abrir archivo", style="Suave.TButton", command=self._abrir_archivo_historial)
        self.btn_hist_pendientes = tb.Button(
            pie, text="Pendientes por facturar", style="Suave.TButton", command=self._hist_ver_pendientes
        )
        self.btn_hist_registro = tb.Button(pie, text="Registro de cambios", style="Suave.TButton", command=self._hist_ver_registro)
        self.btn_hist_clave = tb.Button(pie, text="Clave…", style="Suave.TButton", command=self._hist_clave)
        for boton in (self.btn_hist_editar, self.btn_hist_terminar, self.btn_hist_abrir,
                      self.btn_hist_pendientes, self.btn_hist_registro, self.btn_hist_clave):
            boton.pack(side=LEFT, padx=(0, 8))
        ToolTip(self.btn_hist_editar, "Escribe o cambia el total pagado de la liquidación elegida.", lambda: self.colores)
        ToolTip(
            self.btn_hist_terminar,
            "Terminado deja el total quieto. Una liquidación Terminada solo se reabre con la clave.",
            lambda: self.colores,
        )
        ToolTip(self.btn_hist_pendientes, "Muestra la hoja PENDIENTES X FACT de la liquidación elegida.", lambda: self.colores)
        ToolTip(
            self.btn_hist_registro,
            "Cada cambio de total, terminado, reapertura e intento fallido de clave, con fecha, hora y usuario.",
            lambda: self.colores,
        )
        ToolTip(self.btn_hist_clave, "Crea o cambia la clave que reabre las liquidaciones Terminadas.", lambda: self.colores)
        self._actualizar_botones_historial()
        return pagina

    def _almacen_liq(self):
        """La base del historial; si no se puede abrir, avisa y devuelve None."""
        try:
            return self.controller.almacen_liquidaciones()
        except Exception as exc:  # noqa: BLE001 - un problema con la base no debe cerrar la ventana
            self.mostrar_error(f"No se pudo abrir el historial: {exc}")
            return None

    def refrescar_historial(self) -> None:
        almacen = self._almacen_liq()
        if almacen is None:
            return
        seleccion = self.tabla_historial.selection()
        # los filtros ofrecen solo lo que existe en el historial
        esp = self.combo_hist_especialidad.get()
        mes = self.combo_hist_mes.get()
        mes_hecha = self.combo_hist_mes_hecha.get()
        self.combo_hist_especialidad.config(values=["Todas", *almacen.especialidades()])
        self.combo_hist_mes.config(values=["Todos", *almacen.meses()])
        self.combo_hist_mes_hecha.config(values=["Todos", *almacen.meses_hechas()])
        try:
            filas = almacen.listar(
                especialidad=None if esp in ("", "Todas") else esp,
                mes=None if mes in ("", "Todos") else mes,
                mes_hecha=None if mes_hecha in ("", "Todos") else mes_hecha,
                estado=None if self.combo_hist_estado.get() in ("", "Todos") else self.combo_hist_estado.get(),
            )
        except Exception as exc:  # noqa: BLE001
            self.mostrar_error(f"No se pudo leer el historial: {exc}")
            return
        self.tabla_historial.delete(*self.tabla_historial.get_children())
        self._filas_historial = {}
        for fila in filas:
            identificador = str(fila.id)
            self._filas_historial[identificador] = fila
            self.tabla_historial.insert(
                "", END, iid=identificador,
                values=(
                    fecha_para_mostrar(fila.creado_en), fila.especialidad, fila.mes_texto, fila.registros,
                    "—" if fila.pendientes is None else fila.pendientes,
                    formatear_total(fila.total_app), formatear_total(fila.total_pagado), fila.estado,
                ),
            )
        for identificador in seleccion:
            if self.tabla_historial.exists(identificador):
                self.tabla_historial.selection_set(identificador)
        self.lbl_hist_totales.config(text=almacen.totales(filas).texto() if filas else "Todavía no hay liquidaciones guardadas.")
        self._actualizar_botones_historial()

    def _hist_elegida(self):
        seleccion = self.tabla_historial.selection()
        return self._filas_historial.get(seleccion[0]) if seleccion else None

    def _actualizar_botones_historial(self) -> None:
        fila = self._hist_elegida()
        hay = fila is not None
        self.btn_hist_editar.config(state="normal" if hay and not fila.terminado else "disabled")
        self.btn_hist_terminar.config(
            text="Reabrir…" if hay and fila.terminado else "Terminado",
            state="normal" if hay else "disabled",
        )
        self.btn_hist_abrir.config(state="normal" if hay else "disabled")
        self.btn_hist_pendientes.config(state="normal" if hay else "disabled")
        self.btn_hist_registro.config(state="normal")

    def _hist_despues_de_guardar(self, mensaje: str) -> None:
        self.log(mensaje, "info")
        self.refrescar_historial()
        self.mostrar_info("Historial", mensaje)

    def _hist_editar_total(self) -> None:
        fila, almacen = self._hist_elegida(), self._almacen_liq()
        if fila is None or almacen is None:
            return
        inicial = "" if fila.total_pagado is None else f"{fila.total_pagado:.0f}"
        DialogoFormulario(
            self.root,
            "Total pagado",
            f"{fila.especialidad} · {fila.mes_texto or 'mes sin definir'}\nTotal de la app (referencia): {formatear_total(fila.total_app)}",
            [("valor", "Total pagado (pesos)", inicial)],
            lambda v: almacen.preparar_total(fila.id, v["valor"]),
            self._hist_despues_de_guardar,
        )

    def _hist_terminar_o_reabrir(self) -> None:
        fila, almacen = self._hist_elegida(), self._almacen_liq()
        if fila is None or almacen is None:
            return
        if not fila.terminado:
            try:
                propuesta = almacen.preparar_terminar(fila.id)
            except ErrorTarifas as exc:
                self.mostrar_error(str(exc))
                return
            if self.confirmar(propuesta.titulo, propuesta.texto_confirmacion()):
                try:
                    self._hist_despues_de_guardar(propuesta.aplicar())
                except ErrorTarifas as exc:
                    self.mostrar_error(str(exc))
            return
        if not almacen.hay_clave():
            self.mostrar_info("Reabrir", "Todavía no hay clave. Créala primero con el botón «Clave…».")
            return
        DialogoFormulario(
            self.root,
            "Reabrir liquidación",
            f"{fila.especialidad} · {fila.mes_texto or 'mes sin definir'}\nEscribe la clave para volver a editar el total.",
            [("clave", "Clave", "", True)],
            lambda v: almacen.preparar_reabrir(fila.id, v["clave"]),
            self._hist_despues_de_guardar,
            texto_boton="Reabrir",
        )

    def _hist_clave(self) -> None:
        almacen = self._almacen_liq()
        if almacen is None:
            return
        if not almacen.hay_clave():
            DialogoFormulario(
                self.root,
                "Crear clave",
                f"Es la clave que reabre las liquidaciones Terminadas. Mínimo {LARGO_MINIMO_CLAVE} caracteres. "
                "Se guarda cifrada: el programa no puede mostrarla después, así que anótala en un lugar seguro.",
                [("nueva", "Clave nueva", "", True), ("confirmacion", "Repite la clave", "", True)],
                lambda v: almacen.preparar_crear_clave(v["nueva"], v["confirmacion"]),
                self._hist_despues_de_guardar,
                texto_boton="Crear clave",
            )
            return
        DialogoFormulario(
            self.root,
            "Cambiar clave",
            "Escribe la clave actual y la nueva.",
            [("actual", "Clave actual", "", True), ("nueva", "Clave nueva", "", True), ("confirmacion", "Repite la clave nueva", "", True)],
            lambda v: almacen.preparar_cambiar_clave(v["actual"], v["nueva"], v["confirmacion"]),
            self._hist_despues_de_guardar,
            texto_boton="Cambiar clave",
        )

    def _hist_ver_registro(self) -> None:
        fila, almacen = self._hist_elegida(), self._almacen_liq()
        if almacen is None:
            return
        if fila is not None:
            DialogoAuditoria(
                self.root, almacen.auditoria(fila.id),
                f"Cambios de {fila.especialidad} · {fila.mes_texto or 'mes sin definir'}.",
            )
        else:
            DialogoAuditoria(self.root, almacen.auditoria(), "Cambios de todas las liquidaciones (elige una fila para ver solo la suya).")

    def _hist_ver_pendientes(self) -> None:
        fila = self._hist_elegida()
        if fila is None:
            self.mostrar_info("Historial", "Elige una fila de la tabla para ver sus pendientes por facturar.")
            return
        try:
            hoja = leer_pendientes(fila.archivo_salida)
        except ErrorTarifas as exc:
            self.mostrar_error(str(exc))
            return
        DialogoPendientes(self.root, f"{fila.especialidad} · {fila.mes_texto or 'mes sin definir'}", hoja)

    def _abrir_archivo_historial(self) -> None:
        fila = self._hist_elegida()
        if fila is None:
            self.mostrar_info("Historial", "Elige una fila de la tabla para abrir su archivo.")
            return
        self.controller.abrir_archivo(fila.archivo_salida)

    # =============================
    # PÁGINA: AYUDA
    # =============================
    def _crear_pagina_ayuda(self) -> tb.Frame:
        pagina = tb.Frame(self.zona, padding=(18, 14))
        pagina.columnconfigure(1, weight=1)
        pagina.rowconfigure(1, weight=1)
        tb.Label(pagina, text="Ayuda", style="Titulo.TLabel").grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 10))

        # Índice de temas (izquierda) con cuadro de búsqueda.
        self._temas_ayuda = ayuda_temas()
        self._temas_visibles = list(self._temas_ayuda)
        indice = tb.Frame(pagina)
        indice.grid(row=1, column=0, sticky="ns", padx=(0, 12))
        indice.rowconfigure(2, weight=1)
        tb.Label(indice, text="Buscar", style="Suave.TLabel").grid(row=0, column=0, sticky="w")
        self.var_ayuda_buscar = tb.StringVar()
        entrada = tb.Entry(indice, textvariable=self.var_ayuda_buscar, width=28)
        entrada.grid(row=1, column=0, sticky="ew", pady=(2, 8))
        self.var_ayuda_buscar.trace_add("write", lambda *_: self._ayuda_filtrar())
        self.lst_ayuda = Listbox(
            indice, width=30, activestyle="none", exportselection=False,
            font=("Segoe UI", 10), relief="solid", borderwidth=1, highlightthickness=0,
        )
        self.lst_ayuda.grid(row=2, column=0, sticky="ns")
        self.lst_ayuda.bind("<<ListboxSelect>>", lambda e: self._ayuda_mostrar_elegido())
        self.lbl_ayuda_vacio = tb.Label(indice, text="", style="Suave.TLabel", wraplength=220, justify="left")
        self.lbl_ayuda_vacio.grid(row=3, column=0, sticky="w", pady=(6, 0))

        self.txt_ayuda = Text(pagina, wrap="word", font=("Segoe UI", 10), relief="solid", borderwidth=1, padx=12, pady=10)
        self.txt_ayuda.grid(row=1, column=1, sticky="nsew")
        self.txt_ayuda.tag_configure("titulo", font=("Segoe UI", 13, "bold"), spacing3=8)
        barra = tb.Scrollbar(pagina, orient=VERTICAL, command=self.txt_ayuda.yview)
        barra.grid(row=1, column=2, sticky="ns")
        self.txt_ayuda.configure(yscrollcommand=barra.set)
        self._ayuda_llenar_lista(elegir="inicio")

        pie = tb.Frame(pagina)
        pie.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(10, 0))
        tb.Button(pie, text="Manual de usuario (PDF)", style="Suave.TButton", command=self.controller.mostrar_manual).pack(side=LEFT)
        tb.Button(pie, text="Acerca del sistema", style="Suave.TButton", command=self.controller.mostrar_acerca_de).pack(side=LEFT, padx=8)
        return pagina

    def _ayuda_llenar_lista(self, elegir: str | None = None) -> None:
        self.lst_ayuda.delete(0, "end")
        for tema in self._temas_visibles:
            self.lst_ayuda.insert("end", "  " + tema.titulo)
        self.lbl_ayuda_vacio.config(text="" if self._temas_visibles else "Ningún tema contiene esas palabras.")
        if not self._temas_visibles:
            self._ayuda_escribir("", "")
            return
        pos = 0
        if elegir is not None:
            for k, tema in enumerate(self._temas_visibles):
                if tema.id == elegir:
                    pos = k
                    break
        self.lst_ayuda.selection_clear(0, "end")
        self.lst_ayuda.selection_set(pos)
        self.lst_ayuda.see(pos)
        self._ayuda_mostrar_elegido()

    def _ayuda_filtrar(self) -> None:
        self._temas_visibles = ayuda_buscar(self._temas_ayuda, self.var_ayuda_buscar.get())
        self._ayuda_llenar_lista()

    def _ayuda_mostrar_elegido(self) -> None:
        seleccion = self.lst_ayuda.curselection()
        if not seleccion or seleccion[0] >= len(self._temas_visibles):
            return
        tema = self._temas_visibles[seleccion[0]]
        self._ayuda_escribir(tema.titulo, tema.texto)

    def _ayuda_escribir(self, titulo: str, texto: str) -> None:
        self.txt_ayuda.config(state="normal")
        self.txt_ayuda.delete("1.0", "end")
        if texto:
            self.txt_ayuda.insert("1.0", texto)
            self.txt_ayuda.tag_add("titulo", "1.0", "1.end")
        self.txt_ayuda.config(state="disabled")
        self.txt_ayuda.yview_moveto(0)

    # =============================
    # FOOTER Y BARRA DE ESTADO
    # =============================
    def _crear_footer(self) -> None:
        footer = tb.Label(
            self.root,
            text=f"Derechos de autor: MIGUEL ANGEL MADARIAGA CANTOR. 2026 VERSION {APP_VERSION}",
            anchor="center",
            style="Pie.TLabel",
            padding=(5, 3),
        )
        footer.pack(side=BOTTOM, fill=X)

    def _crear_status_bar(self) -> None:
        self.status_var = tb.StringVar(value="Sistema listo.")
        status = tb.Label(
            self.root,
            textvariable=self.status_var,
            anchor="w",
            style="Barra.TLabel",
            padding=(10, 5),
        )
        status.pack(fill=X, side=BOTTOM)

    # =============================
    # MÉTODOS PÚBLICOS UI
    # =============================
    def _procesar(self) -> None:
        if (
            requiere_prevalidacion_formulario(self.get_especialidad())
            and not self._validar_formulario_basico()
        ):
            return
        self.controller.procesar()

    def _validar_formulario_basico(self) -> bool:
        archivo = self.get_archivo()
        carpeta_salida = self.get_carpeta_salida()

        if not archivo:
            self.mostrar_error("Debes seleccionar un archivo Excel.")
            return False
        if not Path(archivo).exists():
            self.mostrar_error("El archivo seleccionado no existe.")
            return False
        if not carpeta_salida:
            self.mostrar_error("Debes seleccionar una carpeta de salida.")
            return False
        if not Path(carpeta_salida).exists():
            self.mostrar_error("La carpeta de salida no existe.")
            return False
        if not self.get_output_filename():
            self.mostrar_error("Debes indicar el nombre del archivo de salida.")
            return False
        return True

    def set_archivo(self, ruta: str) -> None:
        self.entry_archivo.delete(0, END)
        self.entry_archivo.insert(0, ruta)

    def set_carpeta_salida(self, ruta: str) -> None:
        self.entry_salida.delete(0, END)
        self.entry_salida.insert(0, ruta)

    def set_output_filename(self, filename: str) -> None:
        self.entry_output_name.delete(0, END)
        self.entry_output_name.insert(0, filename)

    def get_archivo(self) -> str:
        return self.entry_archivo.get().strip()

    def get_carpeta_salida(self) -> str:
        return self.entry_salida.get().strip()

    def get_output_filename(self) -> str:
        return self.entry_output_name.get().strip()

    def get_especialidad(self) -> str:
        return self.combo_especialidad.get().strip()

    def programar(self, milisegundos: int, funcion) -> None:
        """Ejecuta `funcion` en el hilo de la ventana dentro de `milisegundos`."""
        self.root.after(milisegundos, funcion)

    def set_procesando(self, procesando: bool) -> None:
        estado = "disabled" if procesando else "normal"
        self.btn_procesar.config(state=estado)
        self.btn_limpiar.config(state=estado)

    def set_revision(self, tipo: str, texto: str) -> None:
        """Muestra bajo el archivo el resultado de la revisión automática (tipo: ok, warn, error o info)."""
        estilos = {
            "ok": "Ok.TLabel",
            "warn": "Aviso.TLabel",
            "error": "Error.TLabel",
            "info": "Info.TLabel",
        }
        self.lbl_revision.config(
            text=texto or TEXTO_REVISION_INICIAL,
            style=estilos.get(tipo, "Info.TLabel") if texto else "Info.TLabel",
        )

    def _centrar_sobre_ventana(self, ventana, ancho: int, alto: int) -> None:
        """Centra `ventana` sobre la ventana principal (sin salirse de la pantalla)."""
        self.root.update_idletasks()
        ancho = min(ancho, self.root.winfo_screenwidth() - 40)
        alto = min(alto, self.root.winfo_screenheight() - 80)
        x = self.root.winfo_rootx() + (self.root.winfo_width() - ancho) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - alto) // 2
        x = max(0, min(x, self.root.winfo_screenwidth() - ancho))
        y = max(0, min(y, self.root.winfo_screenheight() - alto))
        ventana.geometry(f"{ancho}x{alto}+{x}+{y}")

    def mostrar_error_detallado(self, paso: str, causa: str, detalle: str, log_file: str) -> None:
        """Ventana de error con Paso, Causa, Detalle y la ruta del registro técnico."""
        c = self.colores
        ventana = tb.Toplevel(self.root)
        ventana.title("Error en el procesamiento")
        ventana.transient(self.root)
        self._centrar_sobre_ventana(ventana, 640, 420)

        marco = tb.Frame(ventana, padding=14)
        marco.pack(fill=BOTH, expand=YES)

        tb.Label(
            marco,
            text="Ocurrió un error durante el procesamiento",
            font=("Segoe UI", 12, "bold"),
        ).pack(anchor="w", pady=(0, 8))

        texto = Text(
            marco,
            wrap="word",
            height=14,
            background=c["panel"],
            foreground=c["texto"],
            insertbackground=c["texto"],
        )
        texto.pack(fill=BOTH, expand=YES)
        lineas = []
        if paso:
            lineas.append(f"Paso: {paso}")
        lineas.append(f"Causa: {causa}")
        if detalle:
            lineas.append(f"Detalle: {detalle}")
        if log_file:
            lineas.append(f"Registro técnico: {log_file}")
        contenido = "\n\n".join(lineas)
        texto.insert("1.0", contenido)
        texto.config(state="disabled")

        botones = tb.Frame(marco)
        botones.pack(fill=X, pady=(10, 0))

        def copiar() -> None:
            self.root.clipboard_clear()
            self.root.clipboard_append(contenido)

        def abrir_registro() -> None:
            carpeta = Path(log_file).parent
            if carpeta.exists():
                self.controller._abrir_ruta(str(carpeta))

        tb.Button(botones, text="Copiar detalle", style="Suave.TButton", command=copiar).pack(side=LEFT)
        if log_file:
            tb.Button(botones, text="Abrir carpeta del registro", style="Suave.TButton", command=abrir_registro).pack(
                side=LEFT, padx=8
            )
        tb.Button(botones, text="Cerrar", style="Primario.TButton", command=ventana.destroy).pack(side=RIGHT)

    # --- panel de resultado (Fase 5D) ---
    def mostrar_panel_resultado(self, panel) -> None:
        self._panel_actual = panel
        self.lbl_panel_titulo.config(text=panel.titulo, style="Ok.TLabel" if panel.tipo == "ok" else "Aviso.TLabel")
        self.lbl_panel_detalle.config(text="\n".join(f"• {linea}" for linea in panel.lineas))
        if panel.tiene_enlace_tarifas:
            self.btn_panel_tarifas.config(text=panel.texto_enlace)
            self.btn_panel_tarifas.grid()
        else:
            self.btn_panel_tarifas.grid_remove()
        self.panel_resultado.grid()

    def ocultar_panel_resultado(self) -> None:
        self._panel_actual = None
        self.panel_resultado.grid_remove()

    def _panel_ir_a_tarifas(self) -> None:
        panel = self._panel_actual
        if panel is not None:
            self.ir_a_tarifas(panel.especialidad, panel.mes, list(panel.codigos_sin_tarifa))

    def ir_a_tarifas(self, especialidad: str, mes: str, codigos: list[str]) -> None:
        """Abre Tarifas en la especialidad y el mes de la liquidación, recordando qué códigos faltan."""
        self._sin_tarifa_pendientes[especialidad] = (mes, list(codigos))
        self.mostrar_seccion("tarifas")
        if self.consulta_tarifas is None:
            return
        if especialidad in self.consulta_tarifas.especialidades():
            self.combo_tar_especialidad.set(especialidad)
            self._tarifas_cambio_especialidad()
        if mes and mes in meses_para_elegir():
            self.combo_tar_mes.set(mes)
            self.refrescar_tarifas()

    def set_estado(self, texto: str) -> None:
        self.lbl_estado.config(text=f"Estado: {texto}")
        self.status_var.set(texto)

    def _actualizar_resumen(self) -> None:
        self.lbl_resumen.config(
            text=(
                f"{self._especialidad_resumen} · Registros: {self._registros_resumen} · "
                f"Pendientes x fact: {self._no_fact_resumen}"
            )
        )

    def set_especialidad_metric(self, texto: str) -> None:
        self._especialidad_resumen = texto or "—"
        self._actualizar_resumen()

    def set_registros_metric(self, valor: int | str) -> None:
        self._registros_resumen = valor
        self._actualizar_resumen()

    def set_no_fact_metric(self, valor: int | str) -> None:
        self._no_fact_resumen = valor
        self._actualizar_resumen()

    def set_progreso(self, valor: int, texto: str) -> None:
        valor = max(0, min(100, int(valor)))
        self.progress["value"] = valor
        self.lbl_progress_text.config(text=f"{valor}% - {texto}")
        self.root.update_idletasks()

    def log(self, mensaje: str, tipo: str = "info") -> None:
        timestamp = datetime.now().strftime("%H:%M:%S")

        prefijos = {
            "info": "[INFO]",
            "ok": "[OK]",
            "warn": "[WARN]",
            "error": "[ERROR]",
        }
        prefijo = prefijos.get(tipo, "[INFO]")

        linea = f"[{timestamp}] {prefijo} {mensaje}\n"

        self.txt_log.config(state="normal")
        self.txt_log.insert(END, linea, tipo if tipo in ("ok", "warn", "error") else ())
        self.txt_log.see(END)
        self.txt_log.config(state="disabled")

    def clear_log(self) -> None:
        self.txt_log.config(state="normal")
        self.txt_log.delete("1.0", END)
        self.txt_log.config(state="disabled")

    def copiar_bitacora(self) -> None:
        contenido = self.txt_log.get("1.0", END).strip()
        if not contenido:
            self.mostrar_info("Bitácora", "No hay contenido en la bitácora para copiar.")
            return

        self.root.clipboard_clear()
        self.root.clipboard_append(contenido)
        self.root.update()
        self.mostrar_info("Bitácora copiada", "La bitácora del sistema fue copiada al portapapeles.")

    def mostrar_error(self, mensaje: str) -> None:
        messagebox.showerror("Error", mensaje)

    def mostrar_info(self, titulo: str, mensaje: str) -> None:
        messagebox.showinfo(titulo, mensaje)

    def confirmar(self, titulo: str, mensaje: str) -> bool:
        return messagebox.askyesno(titulo, mensaje)
