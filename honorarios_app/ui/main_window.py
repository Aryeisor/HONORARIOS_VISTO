from __future__ import annotations

from datetime import datetime
from pathlib import Path
from tkinter import Canvas, Text, Toplevel, messagebox
from tkinter.scrolledtext import ScrolledText

import ttkbootstrap as tb
from ttkbootstrap.constants import *

from honorarios_app.services.specialty_factory import get_all_specialties
from honorarios_app.specialties.registro import requiere_prevalidacion_formulario
from honorarios_app.ui.controller import AppController


class ToolTip:
    def __init__(self, widget, text: str) -> None:
        self.widget = widget
        self.text = text
        self.tipwindow = None
        self.widget.bind("<Enter>", self.show_tip)
        self.widget.bind("<Leave>", self.hide_tip)

    def show_tip(self, _event=None) -> None:
        if self.tipwindow or not self.text:
            return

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
            background="#FFFDEB",
            foreground="#1F2D3D",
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


class MainWindow:
    def __init__(self, root: tb.Window, settings: dict | None = None) -> None:
        self.root = root
        self.settings = settings or {}
        self.controller = AppController(self)
        self.style = tb.Style()

        self._configurar_ventana()
        self._crear_estilos()
        self._crear_layout()
        self._crear_header()
        self._crear_metricas()
        self._crear_panel_principal()
        self._crear_bitacora()
        self._crear_footer()
        self._crear_status_bar()

    # =============================
    # CONFIGURACIÓN GENERAL
    # =============================
    def _configurar_ventana(self) -> None:
        self.root.title("HONORARIOS APP - Módulo 2")
        self.root.minsize(1180, 760)

    # =============================
    # ESTILOS VISUALES
    # =============================
    def _crear_estilos(self) -> None:
        self.colors = {
            "bg_soft": "#EEF5FB",
            "panel_bg": "#F7FBFF",
            "card_bg": "#DCEBFA",
            "card_border": "#BCD3EA",
            "primary": "#5B9BD5",
            "primary_dark": "#2F75B5",
            "primary_soft": "#D9EAF7",
            "primary_hover": "#7FB3E1",
            "secondary_bg": "#EAF3FB",
            "accent_warn": "#F6C344",
            "accent_success": "#4F9D69",
            "text_dark": "#0F2740",
            "text_muted": "#3F6283",
            "log_bg": "#F4F9FE",
            "border": "#C8DAEC",
            "footer_fg": "#5B6F82",
        }

        try:
            self.root.configure(background=self.colors["bg_soft"])
        except Exception:
            pass

        self.style.configure(
            "BluePrimary.TButton",
            font=("Segoe UI", 10, "bold"),
            foreground="#FFFFFF",
            background=self.colors["primary_dark"],
            borderwidth=1,
            focusthickness=0,
            padding=10,
        )
        self.style.map(
            "BluePrimary.TButton",
            background=[("active", self.colors["primary"]), ("pressed", self.colors["primary_dark"])],
            foreground=[("disabled", "#E6EEF7")],
        )

        self.style.configure(
            "BlueSoft.TButton",
            font=("Segoe UI", 10),
            foreground=self.colors["text_dark"],
            background=self.colors["primary_soft"],
            borderwidth=1,
            focusthickness=0,
            padding=10,
        )
        self.style.map(
            "BlueSoft.TButton",
            background=[("active", "#C7DDF2"), ("pressed", "#B8D3EE")],
            foreground=[("disabled", "#7A94AE")],
        )

        self.style.configure(
            "BlueInfo.TButton",
            font=("Segoe UI", 9, "bold"),
            foreground="#FFFFFF",
            background=self.colors["primary"],
            borderwidth=1,
            focusthickness=0,
            padding=8,
        )
        self.style.map(
            "BlueInfo.TButton",
            background=[("active", self.colors["primary_hover"]), ("pressed", self.colors["primary_dark"])],
        )

        self.style.configure(
            "WarningSoft.TButton",
            font=("Segoe UI", 10),
            foreground=self.colors["text_dark"],
            background="#FCECC2",
            borderwidth=1,
            focusthickness=0,
            padding=10,
        )
        self.style.map(
            "WarningSoft.TButton",
            background=[("active", "#F7E09B"), ("pressed", "#F3D36A")],
        )

        self.style.configure(
            "Card.TFrame",
            background=self.colors["card_bg"],
            borderwidth=1,
            relief="solid",
        )

        self.style.configure(
            "SoftPanel.TLabelframe",
            background=self.colors["panel_bg"],
            borderwidth=1,
            relief="solid",
        )
        self.style.configure(
            "SoftPanel.TLabelframe.Label",
            background=self.colors["bg_soft"],
            foreground=self.colors["text_muted"],
            font=("Segoe UI", 10),
        )

        self.style.configure(
            "Footer.TLabel",
            font=("Segoe UI", 9),
            foreground=self.colors["footer_fg"],
            background=self.colors["bg_soft"],
        )

    # =============================
    # LAYOUT BASE
    # =============================
    def _crear_layout(self) -> None:
        self.container = tb.Frame(self.root, padding=15)
        self.container.pack(fill=BOTH, expand=YES)

    # =============================
    # HEADER
    # =============================
    def _crear_header(self) -> None:
        header_frame = tb.Frame(self.container)
        header_frame.pack(fill=X, pady=(0, 15))

        title = tb.Label(
            header_frame,
            text="HONORARIOS POR LO VISTO - MÓDULO 2",
            font=("Segoe UI", 20, "bold"),
            anchor="center",
            foreground=self.colors["text_dark"],
        )
        title.pack(fill=X)

        subtitle = tb.Label(
            header_frame,
            text="Liquidación de Honorarios por lo Visto",
            font=("Segoe UI", 11),
            anchor="center",
            foreground=self.colors["primary_dark"],
        )
        subtitle.pack(fill=X, pady=(2, 0))

    # =============================
    # MÉTRICAS
    # =============================
    def _crear_metricas(self) -> None:
        metrics_frame = tb.Frame(self.container)
        metrics_frame.pack(fill=X, pady=10)

        metrics_frame.columnconfigure((0, 1, 2, 3), weight=1)

        self.metric_especialidad = self._crear_tarjeta(metrics_frame, "Especialidad", "—", 0)
        self.metric_registros = self._crear_tarjeta(metrics_frame, "Registros", "0", 1)
        self.metric_no_fact = self._crear_tarjeta(metrics_frame, "No Facturables", "0", 2)
        self.metric_estado = self._crear_tarjeta(metrics_frame, "Estado", "En espera", 3)

    def _crear_tarjeta(self, parent, titulo: str, valor: str, col: int):
        frame = tb.Frame(parent, padding=12, style="Card.TFrame")
        frame.grid(row=0, column=col, padx=5, sticky="nsew")

        label_titulo = tb.Label(
            frame,
            text=titulo,
            font=("Segoe UI", 9),
            foreground=self.colors["text_muted"],
            background=self.colors["card_bg"],
        )
        label_titulo.pack(anchor="w")

        label_valor = tb.Label(
            frame,
            text=valor,
            font=("Segoe UI", 15, "bold"),
            foreground=self.colors["text_dark"],
            background=self.colors["card_bg"],
        )
        label_valor.pack(anchor="w", pady=(6, 0))

        return label_valor

    # =============================
    # PANEL PRINCIPAL
    # =============================
    def _crear_panel_principal(self) -> None:
        main_frame = tb.Frame(self.container)
        main_frame.pack(fill=BOTH, expand=YES, pady=10)

        main_frame.columnconfigure(0, weight=4)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(0, weight=1)

        # Panel formulario
        form_frame = tb.Labelframe(
            main_frame,
            text="Parámetros de procesamiento",
            padding=15,
            style="SoftPanel.TLabelframe",
        )
        form_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

        tb.Label(form_frame, text="Especialidad:").grid(row=0, column=0, sticky="w", pady=6)

        self.combo_especialidad = tb.Combobox(
            form_frame,
            values=get_all_specialties(),
            state="readonly",
        )
        self.combo_especialidad.grid(row=0, column=1, columnspan=2, sticky="ew", pady=6)
        self.combo_especialidad.bind(
            "<<ComboboxSelected>>",
            lambda event: self.controller.on_specialty_changed(),
        )
        ToolTip(
            self.combo_especialidad,
            "Selecciona la especialidad médica que deseas procesar. "
            "Esto define la lógica de validación, las hojas obligatorias y las reglas de negocio.",
        )

        tb.Label(form_frame, text="Archivo Excel:").grid(row=2, column=0, sticky="w", pady=6)

        self.entry_archivo = tb.Entry(form_frame)
        self.entry_archivo.grid(row=2, column=1, sticky="ew", pady=6)

        self.btn_archivo = tb.Button(
            form_frame,
            text="Seleccionar",
            style="BlueInfo.TButton",
            command=self.controller.seleccionar_archivo,
        )
        self.btn_archivo.grid(row=2, column=2, padx=5)
        ToolTip(
            self.btn_archivo,
            "Carga el archivo Excel de entrada que será validado y procesado por la especialidad seleccionada.",
        )

        tb.Label(form_frame, text="Carpeta de salida:").grid(row=3, column=0, sticky="w", pady=6)

        self.entry_salida = tb.Entry(form_frame)
        self.entry_salida.grid(row=3, column=1, sticky="ew", pady=6)

        self.btn_salida = tb.Button(
            form_frame,
            text="Seleccionar",
            style="BlueInfo.TButton",
            command=self.controller.seleccionar_carpeta_salida,
        )
        self.btn_salida.grid(row=3, column=2, padx=5)
        ToolTip(
            self.btn_salida,
            "Selecciona la carpeta donde se guardará el archivo final generado por el sistema.",
        )

        tb.Label(form_frame, text="Archivo de salida:").grid(row=4, column=0, sticky="w", pady=6)

        self.entry_output_name = tb.Entry(form_frame)
        self.entry_output_name.grid(row=4, column=1, columnspan=2, sticky="ew", pady=6)
        ToolTip(
            self.entry_output_name,
            "El sistema propone un nombre automático según la especialidad, archivo cargado y médico. "
            "Puedes cambiarlo manualmente antes de procesar.",
        )

        self.lbl_output_hint = tb.Label(
            form_frame,
            text=(
                "El sistema sugiere automáticamente el nombre del archivo de salida según la especialidad, "
                "el archivo cargado y, si aplica, el médico seleccionado. Puedes modificarlo manualmente antes de procesar."
            ),
            font=("Segoe UI", 9),
            foreground=self.colors["text_muted"],
            wraplength=900,
            justify="left",
        )
        self.lbl_output_hint.grid(row=5, column=0, columnspan=3, sticky="w", pady=(4, 10))

        tb.Label(form_frame, text="Progreso:").grid(row=6, column=0, sticky="w", pady=(15, 6))

        progress_container = tb.Frame(form_frame)
        progress_container.grid(row=6, column=1, columnspan=2, sticky="ew", pady=(15, 6))

        self.progress = tb.Progressbar(
            progress_container,
            orient=HORIZONTAL,
            mode="determinate",
            maximum=100,
            bootstyle="info-striped",
        )
        self.progress.pack(fill=X)

        self.lbl_progress_text = tb.Label(
            progress_container,
            text="0% - En espera",
            font=("Segoe UI", 9),
            foreground=self.colors["primary_dark"],
        )
        self.lbl_progress_text.pack(anchor="w", pady=(4, 0))

        buttons_frame = tb.Frame(form_frame)
        buttons_frame.grid(row=7, column=0, columnspan=3, sticky="ew", pady=18)

        buttons_frame.columnconfigure((0, 1, 2), weight=1)

        self.btn_procesar = tb.Button(
            buttons_frame,
            text="Procesar archivo y generar liquidación",
            style="BluePrimary.TButton",
            command=self._procesar,
        )
        self.btn_procesar.grid(row=0, column=0, sticky="ew", padx=(0, 8))
        ToolTip(
            self.btn_procesar,
            "Ejecuta el procesamiento completo del archivo y genera el Excel final con las hojas de salida.",
        )

        self.btn_limpiar = tb.Button(
            buttons_frame,
            text="Limpiar formulario",
            style="BlueSoft.TButton",
            command=self.controller.limpiar,
        )
        self.btn_limpiar.grid(row=0, column=1, sticky="ew", padx=8)
        ToolTip(
            self.btn_limpiar,
            "Limpia los campos del formulario, las métricas visibles y reinicia el estado del módulo.",
        )

        self.btn_abrir_resultado = tb.Button(
            buttons_frame,
            text="Abrir último archivo generado",
            style="BlueSoft.TButton",
            command=self.controller.abrir_ultimo_archivo,
        )
        self.btn_abrir_resultado.grid(row=0, column=2, sticky="ew", padx=(8, 0))
        ToolTip(
            self.btn_abrir_resultado,
            "Abre el último archivo Excel generado por el sistema.",
        )

        form_frame.columnconfigure(1, weight=1)

        # =============================
        # PANEL DERECHO CON SCROLL
        # =============================
        side_container = tb.Labelframe(
            main_frame,
            text="Acciones y soporte",
            padding=0,
            style="SoftPanel.TLabelframe",
        )
        side_container.grid(row=0, column=1, sticky="nsew")

        canvas = Canvas(
            side_container,
            background=self.colors["panel_bg"],
            highlightthickness=0,
            borderwidth=0,
        )
        canvas.pack(side=LEFT, fill=BOTH, expand=YES)

        scrollbar = tb.Scrollbar(side_container, orient=VERTICAL, command=canvas.yview)
        scrollbar.pack(side=RIGHT, fill=Y)

        canvas.configure(yscrollcommand=scrollbar.set)

        side_frame = tb.Frame(canvas, padding=10)
        canvas_window = canvas.create_window((0, 0), window=side_frame, anchor="nw")

        def _on_frame_configure(_event=None):
            canvas.configure(scrollregion=canvas.bbox("all"))

        def _on_canvas_configure(event):
            canvas.itemconfig(canvas_window, width=event.width)

        side_frame.bind("<Configure>", _on_frame_configure)
        canvas.bind("<Configure>", _on_canvas_configure)

        lbl_soporte = tb.Label(
            side_frame,
            text="Soporte y consulta",
            font=("Segoe UI", 10, "bold"),
            foreground=self.colors["text_dark"],
        )
        lbl_soporte.pack(anchor="w", pady=(0, 6))

        btn_ayuda = tb.Button(
            side_frame,
            text="Ayuda rápida (¿Cómo usar el sistema?)",
            style="BlueSoft.TButton",
            command=self.controller.mostrar_ayuda,
        )
        btn_ayuda.pack(fill=X, pady=4)
        ToolTip(
            btn_ayuda,
            "Muestra una guía rápida con los pasos básicos para usar el módulo correctamente.",
        )

        btn_manual = tb.Button(
            side_frame,
            text="Manual de usuario (PDF)",
            style="BlueSoft.TButton",
            command=self.controller.mostrar_manual,
        )
        btn_manual.pack(fill=X, pady=4)
        ToolTip(
            btn_manual,
            "Abre el manual completo del sistema en formato PDF.",
        )

        btn_acerca = tb.Button(
            side_frame,
            text="Acerca del sistema",
            style="BlueSoft.TButton",
            command=self.controller.mostrar_acerca_de,
        )
        btn_acerca.pack(fill=X, pady=4)
        ToolTip(
            btn_acerca,
            "Muestra información general del aplicativo, su versión y propósito funcional.",
        )

        sep1 = tb.Separator(side_frame)
        sep1.pack(fill=X, pady=8)

        lbl_validacion = tb.Label(
            side_frame,
            text="Validaciones",
            font=("Segoe UI", 10, "bold"),
            foreground=self.colors["text_dark"],
        )
        lbl_validacion.pack(anchor="w", pady=(0, 6))

        btn_validar_archivo = tb.Button(
            side_frame,
            text="Validar estructura del archivo",
            style="BluePrimary.TButton",
            command=self.controller.validar_archivo,
        )
        btn_validar_archivo.pack(fill=X, pady=4)
        ToolTip(
            btn_validar_archivo,
            "Verifica que el archivo Excel tenga las hojas obligatorias y una estructura válida para la especialidad.",
        )

        btn_validar_especialidad = tb.Button(
            side_frame,
            text="Validar reglas de la especialidad",
            style="BlueSoft.TButton",
            command=self.controller.validar_especialidad,
        )
        btn_validar_especialidad.pack(fill=X, pady=4)
        ToolTip(
            btn_validar_especialidad,
            "Muestra las hojas requeridas y condiciones específicas que debe cumplir la especialidad seleccionada.",
        )

        btn_diagnostico = tb.Button(
            side_frame,
            text="Diagnóstico del archivo",
            style="BlueSoft.TButton",
            command=lambda: self._run_controller_action(
                "diagnosticar_archivo",
                "Esta funcionalidad mostrará inconsistencias del archivo cuando esté conectada en el controlador.",
            ),
        )
        btn_diagnostico.pack(fill=X, pady=4)
        ToolTip(
            btn_diagnostico,
            "Analiza el archivo cargado y reporta inconsistencias, columnas faltantes o posibles errores de estructura.",
        )

        sep2 = tb.Separator(side_frame)
        sep2.pack(fill=X, pady=8)

        lbl_resultados = tb.Label(
            side_frame,
            text="Resultados y control",
            font=("Segoe UI", 10, "bold"),
            foreground=self.colors["text_dark"],
        )
        lbl_resultados.pack(anchor="w", pady=(0, 6))

        btn_abrir_carpeta = tb.Button(
            side_frame,
            text="Abrir carpeta de resultados",
            style="BlueSoft.TButton",
            command=self.controller.abrir_carpeta_salida,
        )
        btn_abrir_carpeta.pack(fill=X, pady=4)
        ToolTip(
            btn_abrir_carpeta,
            "Abre la carpeta donde fue configurada la salida de archivos del sistema.",
        )

        btn_historial = tb.Button(
            side_frame,
            text="Historial de ejecuciones",
            style="BlueSoft.TButton",
            command=lambda: self._run_controller_action(
                "ver_historial",
                "Esta funcionalidad mostrará el historial cuando esté conectada en el controlador.",
            ),
        )
        btn_historial.pack(fill=X, pady=4)
        ToolTip(
            btn_historial,
            "Muestra el historial de archivos procesados, especialidades y fechas de ejecución.",
        )

        sep3 = tb.Separator(side_frame)
        sep3.pack(fill=X, pady=8)

        lbl_herramientas = tb.Label(
            side_frame,
            text="Herramientas adicionales",
            font=("Segoe UI", 10, "bold"),
            foreground=self.colors["text_dark"],
        )
        lbl_herramientas.pack(anchor="w", pady=(0, 6))

        btn_inconsistencias = tb.Button(
            side_frame,
            text="Ver inconsistencias detectadas",
            style="WarningSoft.TButton",
            command=lambda: self._run_controller_action(
                "ver_inconsistencias",
                "Esta funcionalidad mostrará inconsistencias detectadas cuando esté conectada en el controlador.",
            ),
        )
        btn_inconsistencias.pack(fill=X, pady=4)
        ToolTip(
            btn_inconsistencias,
            "Muestra errores e inconsistencias detectadas como anulados, duplicados o registros sin nombre.",
        )

        btn_simular = tb.Button(
            side_frame,
            text="Simular procesamiento",
            style="BlueSoft.TButton",
            command=lambda: self._run_controller_action(
                "simular_procesamiento",
                "Esta funcionalidad ejecutará una simulación cuando esté conectada en el controlador.",
            ),
        )
        btn_simular.pack(fill=X, pady=4)
        ToolTip(
            btn_simular,
            "Ejecuta una simulación del proceso sin generar archivo definitivo.",
        )

        btn_copiar_bitacora = tb.Button(
            side_frame,
            text="Copiar bitácora",
            style="BlueSoft.TButton",
            command=self.copiar_bitacora,
        )
        btn_copiar_bitacora.pack(fill=X, pady=4)
        ToolTip(
            btn_copiar_bitacora,
            "Copia el contenido completo de la bitácora al portapapeles.",
        )

        btn_config = tb.Button(
            side_frame,
            text="Configuración del sistema",
            style="BlueSoft.TButton",
            command=lambda: self._run_controller_action(
                "abrir_configuracion",
                "Esta funcionalidad abrirá la configuración cuando esté conectada en el controlador.",
            ),
        )
        btn_config.pack(fill=X, pady=4)
        ToolTip(
            btn_config,
            "Permite configurar rutas por defecto, nombres automáticos u opciones avanzadas del sistema.",
        )

        def _on_mousewheel(event):
            try:
                canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
            except Exception:
                pass

        canvas.bind_all("<MouseWheel>", _on_mousewheel)

    # =============================
    # BITÁCORA
    # =============================
    def _crear_bitacora(self) -> None:
        log_frame = tb.Labelframe(
            self.container,
            text="Bitácora del sistema",
            padding=10,
            style="SoftPanel.TLabelframe",
        )
        log_frame.pack(fill=BOTH, expand=YES, pady=(10, 0))

        self.txt_log = ScrolledText(
            log_frame,
            height=12,
            wrap="word",
            font=("Consolas", 10),
            background=self.colors["log_bg"],
            foreground="#0B1F33",
            insertbackground="#0B1F33",
            relief="solid",
            borderwidth=1,
        )
        self.txt_log.pack(fill=BOTH, expand=YES)

        self.txt_log.config(state="disabled")
        self.log("Sistema iniciado correctamente.", "ok")

    # =============================
    # FOOTER
    # =============================
    def _crear_footer(self) -> None:
        footer = tb.Label(
            self.root,
            text="Derechos de autor: MIGUEL ANGEL MADARIAGA CANTOR. 2026 VERSION 1",
            anchor="center",
            style="Footer.TLabel",
            padding=(5, 3),
        )
        footer.pack(side=BOTTOM, fill=X)

    # =============================
    # STATUS BAR
    # =============================
    def _crear_status_bar(self) -> None:
        self.status_var = tb.StringVar(value="Sistema listo.")
        status = tb.Label(
            self.root,
            textvariable=self.status_var,
            anchor="w",
            bootstyle="light",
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

    def _centrar_sobre_ventana(self, ventana, ancho: int, alto: int) -> None:
        """Centra `ventana` sobre la ventana principal (sin salirse de la pantalla)."""
        self.root.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - ancho) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - alto) // 2
        x = max(0, min(x, self.root.winfo_screenwidth() - ancho))
        y = max(0, min(y, self.root.winfo_screenheight() - alto))
        ventana.geometry(f"{ancho}x{alto}+{x}+{y}")

    def mostrar_error_detallado(self, paso: str, causa: str, detalle: str, log_file: str) -> None:
        """Ventana de error con Paso, Causa, Detalle y la ruta del registro técnico."""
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

        texto = Text(marco, wrap="word", height=14)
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

        tb.Button(botones, text="Copiar detalle", command=copiar).pack(side=LEFT)
        if log_file:
            tb.Button(botones, text="Abrir carpeta del registro", command=abrir_registro).pack(
                side=LEFT, padx=8
            )
        tb.Button(botones, text="Cerrar", command=ventana.destroy).pack(side=RIGHT)

    def set_estado(self, texto: str) -> None:
        self.metric_estado.config(text=texto)
        self.status_var.set(texto)

    def set_especialidad_metric(self, texto: str) -> None:
        self.metric_especialidad.config(text=texto or "—")

    def set_registros_metric(self, valor: int | str) -> None:
        self.metric_registros.config(text=str(valor))

    def set_no_fact_metric(self, valor: int | str) -> None:
        self.metric_no_fact.config(text=str(valor))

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
        self.txt_log.insert(END, linea)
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

    def _run_controller_action(self, method_name: str, fallback_message: str) -> None:
        method = getattr(self.controller, method_name, None)
        if callable(method):
            method()
            return
        self.mostrar_info("Funcionalidad en preparación", fallback_message)

    def mostrar_error(self, mensaje: str) -> None:
        messagebox.showerror("Error", mensaje)

    def mostrar_info(self, titulo: str, mensaje: str) -> None:
        messagebox.showinfo(titulo, mensaje)

    def confirmar(self, titulo: str, mensaje: str) -> bool:
        return messagebox.askyesno(titulo, mensaje)
